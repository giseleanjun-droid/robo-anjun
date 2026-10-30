# -*- coding: utf-8 -*-
"""
restaurar_meses.py - devolve aos BD_<UF> das pastas mensais a versao ORIGINAL (da Gisele) quando
a exportacao do historico gravou por cima uma versao menor (o SRM nao guarda os meses antigos completos).

  python restaurar_meses.py PASTA_CSVS
     PASTA_CSVS: CSVs da versao original, nomeados MM_UF_<fileId>.csv (1a aba de cada planilha)

Para cada planilha com original > 105% das linhas atuais:
  - troca o conteudo pela versao original do historico de versoes (xlsx, com todas as abas; mesmo ID)
  - recalcula a linha da evolucao (fonte "srm-restaurado": a rodada diaria nao mexe mais)
No fim regrava "_EVOLUCAO_MENSAL_DADOS" e "📈 EVOLUÇÃO MENSAL".
"""
import sys
import tempfile
import time
from pathlib import Path

import pandas as pd

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

import drive_api  # noqa: E402
import evolucao_mensal as ev  # noqa: E402
from run_cloud import PASTA_SLA  # noqa: E402


def revisao_original(svc, fid):
    for _ in range(6):   # a lista de versoes do Google as vezes volta vazia
        revs = svc.revisions().list(fileId=fid, fields="revisions(id,modifiedTime,lastModifyingUser/emailAddress,exportLinks)") \
            .execute().get("revisions", [])
        orig = [r for r in revs if "gisele" in r.get("lastModifyingUser", {}).get("emailAddress", "")]
        if orig:
            return orig[-1]
        try:   # quando a lista vem vazia, pedir a versao 1 direto costuma funcionar
            r = svc.revisions().get(fileId=fid, revisionId="1",
                                    fields="id,modifiedTime,lastModifyingUser/emailAddress,exportLinks").execute()
            if "gisele" in r.get("lastModifyingUser", {}).get("emailAddress", ""):
                return r
        except Exception:
            pass
        time.sleep(5)
    return None


def main(pasta_csvs):
    from google.auth.transport.requests import AuthorizedSession
    from googleapiclient.http import MediaIoBaseUpload
    svc = drive_api._svc()
    sessao = AuthorizedSession(svc._http.credentials)
    ano = pd.Timestamp.today().year
    novos = []
    for csv in sorted(Path(pasta_csvs).glob("*.csv")):
        mes, uf, fid = csv.stem.split("_", 2)
        mes = int(mes)
        orig = pd.read_csv(csv, dtype=str, keep_default_na=False, na_values=[""])
        atual = len(ev.ler_planilha(sessao, fid))
        if len(orig) <= 1.05 * atual:
            print(f"{mes:02d} {uf}: atual {atual:,} x original {len(orig):,} - mantido".replace(",", "."))
            continue
        rev = revisao_original(svc, fid)
        if not rev:
            print(f"{mes:02d} {uf}: [ERRO] versao original sumiu do historico")
            continue
        r = sessao.get(rev["exportLinks"][drive_api.XLSX_MIME], timeout=900)
        r.raise_for_status()
        tmp = Path(tempfile.gettempdir()) / f"restauro_{mes:02d}_{uf}.xlsx"
        tmp.write_bytes(r.content)
        with open(tmp, "rb") as fh:
            drive_api._enviar(svc, fh, fid, None, None, MediaIoBaseUpload)
        tmp.unlink(missing_ok=True)
        novos.append(ev.resumo(orig, ano, mes, uf, "srm-restaurado"))
        print(f"{mes:02d} {uf}: RESTAURADO {atual:,} -> {len(orig):,} linhas".replace(",", "."), flush=True)
    if novos:
        ev.publicar(PASTA_SLA, drive_api.atualizar_planilha, ev.carregar_cache(svc, sessao, PASTA_SLA), novos)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("uso: python restaurar_meses.py PASTA_CSVS")
    main(sys.argv[1])
