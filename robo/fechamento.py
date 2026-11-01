# -*- coding: utf-8 -*-
"""
fechamento.py - fechamento do mes por base.

  python fechamento.py baixar 2026-10   -> exporta o SLA do mes do SRM (todas as colunas) e guarda
                                           em C:/GISELE/DADOS/fechamento/2026-10/BD_<UF>.xlsx
  python fechamento.py publicar 2026-10 -> com esses arquivos: recalcula o mes e as perdas no
                                           "_EVOLUCAO_MENSAL_DADOS" e atualiza os BDs da pasta do mes
"""
import calendar
import sys
import time
from pathlib import Path

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

import pandas as pd  # noqa: E402

import evolucao_mensal as ev  # noqa: E402
from API.srm_api import SRM, TEMPO_ESTIMADO_ENTREGA, exportar_periodo  # noqa: E402
from run_cloud import GRUPOS_SLA, PASTA_SLA, TEMP, ler, limpar_temp, log, separar_por_uf  # noqa: E402

DADOS = Path("C:/GISELE/DADOS/fechamento")


def baixar(ano_mes):
    ano, mes = (int(x) for x in ano_mes.split("-"))
    ini, fim = f"{ano}-{mes:02d}-01", f"{ano}-{mes:02d}-{calendar.monthrange(ano, mes)[1]:02d}"
    pasta = DADOS / ano_mes
    pasta.mkdir(parents=True, exist_ok=True)
    srm = SRM(log=log)
    for grupo in GRUPOS_SLA:
        t0 = time.time()
        limpar_temp("SLA")
        arquivos = exportar_periodo(srm, grupo, ini, fim, TEMPO_ESTIMADO_ENTREGA, TEMP, "SLA")
        if not arquivos:
            log(f"{ano_mes} {'+'.join(grupo)}: sem dados")
            continue
        for uf, df in separar_por_uf(ler(arquivos), grupo).items():
            if len(df):
                df.to_excel(pasta / f"BD_{uf}.xlsx", index=False)
                log(f"{ano_mes} {uf}: {len(df):,} linhas x {len(df.columns)} colunas".replace(",", "."))
        limpar_temp("SLA")
        log(f"{ano_mes} {'+'.join(grupo)}: {time.time() - t0:.0f}s")
    log(f"OK {ano_mes} em {pasta}")


def publicar(ano_mes):
    import drive_api
    from google.auth.transport.requests import AuthorizedSession
    from FUNCTIONS.enxugar import enxugar_bd
    from historico import planilhas_do_mes
    ano, mes = (int(x) for x in ano_mes.split("-"))
    svc = drive_api._svc()
    sessao = AuthorizedSession(svc._http.credentials)
    pasta_mes, nomes = planilhas_do_mes(mes)
    novos = []
    for arq in sorted((DADOS / ano_mes).glob("BD_*.xlsx")):
        uf = arq.stem[3:]
        df = pd.read_excel(arq)
        novos.append(ev.resumos(df, ano, mes, uf, f"srm:{time.strftime('%Y-%m-%d')}"))
        log(f"{ano_mes} {uf}: {len(df):,} linhas".replace(",", "."))
        if uf in nomes:   # copia da planilha na pasta do mes (a conta de servico nao cria arquivo)
            enx, info = (df, "completo") if len(df) * len(df.columns) <= 9_000_000 else enxugar_bd(df)
            tmp = TEMP / f"MES_{uf}.xlsx"
            enx.to_excel(tmp, index=False)
            drive_api.atualizar_planilha(tmp, pasta_mes, nomes[uf])
            tmp.unlink(missing_ok=True)
            log(f"{ano_mes} {uf}: '{nomes[uf]}' atualizado ({info})")
        else:
            log(f"{ano_mes} {uf}: [AVISO] sem BD_{uf} na pasta do mes - guardado so no notebook")
    cache = ev.carregar_cache(svc, sessao, PASTA_SLA, log)
    novos.extend(ev.perdas_novas(svc, sessao, cache, log))
    ev.publicar(PASTA_SLA, drive_api.atualizar_planilha, cache, novos, log)
    log(f"OK {ano_mes} publicado")


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "baixar":
        baixar(sys.argv[2])
    elif len(sys.argv) >= 3 and sys.argv[1] == "publicar":
        publicar(sys.argv[2])
    else:
        sys.exit(__doc__)
