# -*- coding: utf-8 -*-
"""
historico.py - reconstroi a EVOLUCAO MENSAL a partir do SRM (com embarcador), mes a mes.

  python historico.py exportar 2026-03   -> exporta o SLA do mes (3 grupos de estados) e salva
                                            o resumo em historico_saida/2026-03.csv
  python historico.py publicar           -> junta os CSVs de historico_saida/ no cache e regrava as
                                            planilhas "_EVOLUCAO_MENSAL_DADOS" e "📈 EVOLUÇÃO MENSAL"
Usado pelo workflow historico.yml (um job por mes, depois um job que publica).
"""
import calendar
import os
import sys
import time
from pathlib import Path

import pandas as pd

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

import evolucao_mensal as ev  # noqa: E402
from API.srm_api import SRM, TEMPO_ESTIMADO_ENTREGA, exportar_periodo  # noqa: E402
from run_cloud import GRUPOS_SLA, PASTA_SLA, TEMP, ler, limpar_temp, log, separar_por_uf  # noqa: E402

SAIDA = BASE / "historico_saida"


def planilhas_do_mes(mes, ano=None):
    """{UF: (id, nome)} dos BD_<UF> (ou 'Copia de BD_<UF>') na pasta 'N. Mes' do SLA."""
    import re
    import drive_api
    svc = drive_api._svc()
    achadas = [(a, i) for a, m, i in ev.pastas_dos_meses(svc, PASTA_SLA) if m == mes and ano in (None, a)]
    pasta = {"id": max(achadas)[1]} if achadas else None
    if not pasta:
        return None, {}
    out = {}
    for f in ev._filhos(svc, pasta["id"], f"and mimeType = '{ev.PLANILHA_MIME}'"):
        u = re.search(r"BD[_ -]?([A-Z]{2})(_2)?\s*$", f["name"])
        if u:
            out[u.group(1) + (u.group(2) or "")] = f["name"]   # "DF_2" = 2ª parte do DF (estado grande dividido)
    return pasta["id"], out


def linhas_planilha(pasta_id, nome):
    """Quantas linhas de dados a planilha 'nome' da pasta tem hoje (0 se nao achar)."""
    import drive_api
    from google.auth.transport.requests import AuthorizedSession
    svc = drive_api._svc()
    fid = ev._achar(svc, pasta_id, nome)
    if not fid:
        return 0
    try:
        return len(ev.ler_planilha(AuthorizedSession(svc._http.credentials), fid))
    except Exception:
        return 0


def exportar(ano_mes):
    from drive_api import atualizar_planilha
    from FUNCTIONS.enxugar import enxugar_bd
    ano, mes = (int(x) for x in ano_mes.split("-"))
    ini = f"{ano}-{mes:02d}-01"
    fim = f"{ano}-{mes:02d}-{calendar.monthrange(ano, mes)[1]:02d}"
    srm = SRM(log=log)
    SAIDA.mkdir(exist_ok=True)
    pasta_mes, nomes = planilhas_do_mes(mes, ano)
    log(f"{ano_mes}: pasta do mes {'encontrada' if pasta_mes else 'NAO encontrada'} - BDs: {', '.join(sorted(nomes)) or '-'}")
    resumos = []
    for grupo in GRUPOS_SLA:
        t0 = time.time()
        limpar_temp("SLA")
        arquivos = exportar_periodo(srm, grupo, ini, fim, TEMPO_ESTIMADO_ENTREGA, TEMP, "SLA")
        if not arquivos:
            log(f"{ano_mes} {'+'.join(grupo)}: sem dados")
            continue
        for uf, df in separar_por_uf(ler(arquivos), grupo).items():
            if not len(df):
                continue
            resumos.append(ev.resumo(df, ano, mes, uf, f"srm:{time.strftime('%Y-%m-%d')}"))
            log(f"{ano_mes} {uf}: {len(df):,} linhas".replace(",", "."))
            # BD do mes na pasta "N. Mes": atualiza a planilha que ja existe (mesmo ID; versao antiga
            # fica no historico de versoes do Google). Conta de servico nao cria arquivo novo.
            # Nunca troca um BD do mes por um menor: o SRM nao guarda os meses antigos completos
            # (jan-mar/2026 vieram com ~1% dos pacotes e apagaram os BDs originais).
            atual = linhas_planilha(pasta_mes, nomes[uf]) if uf in nomes else 0
            if uf in nomes and len(df) < 0.95 * atual:
                log(f"{ano_mes} {uf}: [AVISO] SRM trouxe {len(df):,} linhas e a planilha tem {atual:,} - BD mantido".replace(",", "."))
                resumos.pop()   # a evolucao continua com o resumo que ja tem (feito do BD completo)
            elif uf in nomes:
                # HISTORICO_COMPLETO=1: guarda todas as colunas do SRM quando cabe no Google (GO/DF nao cabem)
                if os.environ.get("HISTORICO_COMPLETO") == "1" and len(df) * len(df.columns) <= 9_000_000:
                    enx, info = df, f"completo: {len(df.columns)} colunas"
                else:
                    enx, info = enxugar_bd(df)
                tmp = TEMP / f"MES_{uf}.xlsx"
                enx.to_excel(tmp, index=False)
                atualizar_planilha(tmp, pasta_mes, nomes[uf])
                tmp.unlink(missing_ok=True)
                log(f"{ano_mes} {uf}: '{nomes[uf]}' atualizado ({info})")
            else:
                log(f"{ano_mes} {uf}: [AVISO] sem BD_{uf} na pasta do mes - so o resumo foi salvo")
        limpar_temp("SLA")
        log(f"{ano_mes} {'+'.join(grupo)}: {time.time() - t0:.0f}s")
    if not resumos:
        sys.exit(f"{ano_mes}: nenhum dado")
    pd.concat(resumos).to_csv(SAIDA / f"{ano_mes}.csv", index=False)
    log(f"OK {ano_mes} salvo")


def publicar():
    import drive_api
    from google.auth.transport.requests import AuthorizedSession
    svc = drive_api._svc()
    sessao = AuthorizedSession(svc._http.credentials)
    csvs = sorted(SAIDA.rglob("*.csv"))
    if not csvs:
        sys.exit("nenhum CSV em historico_saida/")
    novos = [pd.read_csv(c, dtype={"base": str, "embarcador": str, "uf": str}) for c in csvs]
    log(f"publicando {len(csvs)} mes(es): {', '.join(c.stem for c in csvs)}")
    ev.publicar(PASTA_SLA, drive_api.atualizar_planilha, ev.carregar_cache(svc, sessao, PASTA_SLA, log), novos, log)
    log("OK publicado")


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "exportar":
        exportar(sys.argv[2])
    elif len(sys.argv) >= 2 and sys.argv[1] == "publicar":
        publicar()
    else:
        sys.exit(__doc__)
