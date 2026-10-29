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


def exportar(ano_mes):
    ano, mes = (int(x) for x in ano_mes.split("-"))
    ini = f"{ano}-{mes:02d}-01"
    fim = f"{ano}-{mes:02d}-{calendar.monthrange(ano, mes)[1]:02d}"
    srm = SRM(log=log)
    SAIDA.mkdir(exist_ok=True)
    resumos = []
    for grupo in GRUPOS_SLA:
        t0 = time.time()
        limpar_temp("SLA")
        arquivos = exportar_periodo(srm, grupo, ini, fim, TEMPO_ESTIMADO_ENTREGA, TEMP, "SLA")
        if not arquivos:
            log(f"{ano_mes} {'+'.join(grupo)}: sem dados")
            continue
        for uf, df in separar_por_uf(ler(arquivos), grupo).items():
            if len(df):
                resumos.append(ev.resumo(df, ano, mes, uf, f"srm:{time.strftime('%Y-%m-%d')}"))
                log(f"{ano_mes} {uf}: {len(df):,} linhas".replace(",", "."))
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
