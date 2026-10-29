# -*- coding: utf-8 -*-
"""
bq_loader.py - le os BD_*.xlsx gerados pelo robo e carrega no BigQuery.

Cria/atualiza no dataset configurado:
  - {ds}.sla_pacotes       -> dados crus de SLA     (substitui tudo a cada carga)
  - {ds}.backlog_pacotes   -> dados crus de BACKLOG (substitui tudo a cada carga)
  - {ds}.resumo_diario     -> 1 linha por dia + estado + base + status  (para os dashboards)
  - {ds}.carga_log         -> historico de cargas (append)

Config:  NUVEM/config.json   (copie de config.example.json)
Auth:    caminho do JSON de service account no config,
         OU rode antes:  gcloud auth application-default login

Observacao: as colunas dos relatorios do SRM vem bilingues (chines + portugues).
Este script limpa os cabecalhos automaticamente: pega o texto entre parenteses
(a parte em portugues) e vira snake_case sem acento. A normalizacao ASCII ja
remove qualquer caractere chines, entao funciona mesmo sem sabermos os nomes
exatos de antemao.
"""
import json
import re
import sys
import unicodedata
import datetime as dt
from pathlib import Path

import pandas as pd

try:
    from google.cloud import bigquery
    from google.oauth2 import service_account
except ImportError:
    sys.exit("Faltam libs. Rode:  python -m pip install -r NUVEM/requirements.txt")

BASE = Path(__file__).resolve().parent
CFG_PATH = BASE / "config.json"
if not CFG_PATH.exists():
    sys.exit(f"Nao achei {CFG_PATH}. Copie config.example.json para config.json e preencha.")
CFG = json.loads(CFG_PATH.read_text(encoding="utf-8"))


# --------------------------------------------------------------------------- #
# limpeza de cabecalhos
# --------------------------------------------------------------------------- #
def col_limpa(c) -> str:
    """'袋号(número da saca)' -> 'numero_da_saca' ; 'Target' -> 'target'"""
    c = str(c)
    dentro = re.findall(r"\(([^()]*)\)", c)          # texto entre parenteses (parte PT)
    if dentro and dentro[-1].strip():
        c = dentro[-1]
    c = unicodedata.normalize("NFKD", c).encode("ascii", "ignore").decode()  # tira acento e CJK
    c = re.sub(r"[^A-Za-z0-9]+", "_", c).strip("_").lower()
    return c or "coluna"


def dedupe(cols):
    vistos, saida = {}, []
    for c in cols:
        if c in vistos:
            vistos[c] += 1
            saida.append(f"{c}_{vistos[c]}")
        else:
            vistos[c] = 1
            saida.append(c)
    return saida


def acha(cols, *chaves):
    """primeira coluna cujo nome contem TODAS as chaves"""
    for c in cols:
        if all(k in c for k in chaves):
            return c
    return None


# --------------------------------------------------------------------------- #
# leitura dos xlsx
# --------------------------------------------------------------------------- #
def carrega_pasta(pasta: str, fonte: str) -> pd.DataFrame:
    p = Path(pasta)
    if not p.exists():
        print(f"  ! pasta nao existe: {pasta}")
        return pd.DataFrame()

    frames = []
    for f in sorted(p.glob("BD_*.xlsx")):
        if f.stem.upper() == "BD_GERAL":
            continue
        estado = f.stem.split("_")[-1].upper()
        try:
            df = pd.read_excel(f, dtype=str)
        except Exception as e:
            print(f"  ! erro lendo {f.name}: {e}")
            continue
        if df.empty:
            print(f"  - {f.name}: vazio")
            continue

        df.columns = dedupe([col_limpa(c) for c in df.columns])
        for c in df.columns:
            df[c] = df[c].astype("string")
        df["estado"] = estado
        df["fonte"] = fonte
        df["arquivo_origem"] = f.name
        frames.append(df)
        print(f"  + {f.name}: {len(df):>7} linhas, {df.shape[1]} colunas  (estado {estado})")

    if not frames:
        return pd.DataFrame()

    out = pd.concat(frames, ignore_index=True)
    out["carga_ts"] = pd.Timestamp.now(tz="UTC")
    return out


# --------------------------------------------------------------------------- #
# tabela de prazos por cidade (para o "SLA Base")
# --------------------------------------------------------------------------- #
def carrega_prazos_cidade(caminho: str) -> pd.DataFrame:
    """Le um xlsx com colunas que contenham CIDADE e PRAZO. dias_sla = 1/2/3 achado no texto do prazo."""
    if not caminho:
        return pd.DataFrame()
    p = Path(caminho)
    if not p.exists():
        print(f"  ! prazos_xlsx nao existe: {caminho}")
        return pd.DataFrame()
    try:
        raw = pd.read_excel(p, dtype=str)
    except Exception as e:
        print(f"  ! erro lendo prazos_xlsx: {e}")
        return pd.DataFrame()

    raw.columns = [col_limpa(c) for c in raw.columns]
    col_cid = acha(list(raw.columns), "cidade") or acha(list(raw.columns), "city")
    col_prz = acha(list(raw.columns), "prazo") or acha(list(raw.columns), "target") or acha(list(raw.columns), "dias")
    if not col_cid or not col_prz:
        print(f"  ! prazos_xlsx: nao achei colunas CIDADE/PRAZO. colunas={list(raw.columns)}")
        return pd.DataFrame()

    def _dias(txt):
        s = str(txt)
        for n in ("1", "2", "3", "4", "5"):
            if n in s:
                return int(n)
        return 2

    out = pd.DataFrame({
        "cidade": raw[col_cid].astype("string").str.strip().str.upper(),
        "dias_sla": raw[col_prz].map(_dias).astype("int64"),
    }).dropna(subset=["cidade"])
    out = out[out["cidade"] != ""].drop_duplicates(subset=["cidade"], keep="last")
    print(f"  = prazos_cidade: {len(out)} cidades")
    return out


# --------------------------------------------------------------------------- #
# resumo diario (o que os dashboards consomem)
# --------------------------------------------------------------------------- #
def resumo_diario(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame()
    cols = list(df.columns)

    col_dt = (acha(cols, "tempo", "opera") or acha(cols, "hora", "trajet")
              or acha(cols, "operacao") or acha(cols, "data") or acha(cols, "time"))
    col_status = acha(cols, "status")
    col_base = (acha(cols, "pre", "entrega") or acha(cols, "pontos", "rede")
                or acha(cols, "ponto", "rede") or acha(cols, "network") or acha(cols, "base"))

    if not col_dt:
        print("  ! resumo_diario: nao identifiquei coluna de data/hora - resumo pulado.")
        print("    colunas disponiveis:", cols)
        return pd.DataFrame()

    d = df.copy()
    d["dia"] = pd.to_datetime(d[col_dt], errors="coerce").dt.tz_localize(None).dt.floor("D")
    d = d.dropna(subset=["dia"])
    d["base"] = d[col_base].astype("string") if col_base else d["estado"]
    if col_status:
        d["status"] = d[col_status].astype("string")
    else:
        d["status"] = pd.array(["(sem status)"] * len(d), dtype="string")

    g = (d.groupby(["dia", "estado", "base", "status", "fonte"], dropna=False)
           .size().reset_index(name="qtd"))
    g["carga_ts"] = pd.Timestamp.now(tz="UTC")
    print(f"  = resumo_diario: {len(g)} linhas  "
          f"(col_data='{col_dt}', col_base='{col_base}', col_status='{col_status}')")
    return g


# --------------------------------------------------------------------------- #
# BigQuery
# --------------------------------------------------------------------------- #
def cliente():
    cred_path = CFG.get("credentials_json")
    if cred_path and Path(cred_path).exists():
        cred = service_account.Credentials.from_service_account_file(cred_path)
        return bigquery.Client(project=CFG["project_id"], credentials=cred, location=CFG["location"])
    print("  (usando Application Default Credentials - gcloud auth application-default login)")
    return bigquery.Client(project=CFG["project_id"], location=CFG["location"])


def garante_dataset(client):
    ds = bigquery.Dataset(f"{CFG['project_id']}.{CFG['dataset']}")
    ds.location = CFG["location"]
    client.create_dataset(ds, exists_ok=True)


def sobe(client, df, tabela, modo="WRITE_TRUNCATE", particao=None, cluster=None):
    if df is None or df.empty:
        print(f"  - {tabela}: nada a subir")
        return
    ref = f"{CFG['project_id']}.{CFG['dataset']}.{tabela}"
    jc = bigquery.LoadJobConfig(write_disposition=modo, autodetect=True)
    if particao:
        jc.time_partitioning = bigquery.TimePartitioning(
            field=particao, type_=bigquery.TimePartitioningType.DAY)
    if cluster:
        jc.clustering_fields = list(cluster)
    client.load_table_from_dataframe(df, ref, job_config=jc).result()
    print(f"  OK {tabela}: {len(df)} linhas ({modo})")


def main() -> int:
    print("bq_loader - inicio", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    client = cliente()
    garante_dataset(client)

    resumos, linhas = [], {}
    for fonte, pasta in CFG["pastas"].items():
        print(f"\n[{fonte.upper()}]  {pasta}")
        cru = carrega_pasta(pasta, fonte)
        linhas[fonte] = 0 if cru.empty else len(cru)
        sobe(client, cru, f"{fonte}_pacotes", "WRITE_TRUNCATE",
             particao="carga_ts", cluster=["estado"])
        r = resumo_diario(cru)
        if not r.empty:
            resumos.append(r)

    resumo = pd.concat(resumos, ignore_index=True) if resumos else pd.DataFrame()
    sobe(client, resumo, "resumo_diario", "WRITE_TRUNCATE",
         particao="dia", cluster=["estado", "base"])

    prazos = carrega_prazos_cidade(CFG.get("prazos_xlsx", ""))
    sobe(client, prazos, "prazos_cidade", "WRITE_TRUNCATE")

    log_df = pd.DataFrame([{
        "carga_ts": pd.Timestamp.now(tz="UTC"),
        "sla_linhas": linhas.get("sla", 0),
        "backlog_linhas": linhas.get("backlog", 0),
        "resumo_linhas": 0 if resumo.empty else len(resumo),
    }])
    sobe(client, log_df, "carga_log", "WRITE_APPEND")

    print("\nbq_loader - concluido OK")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:
        import traceback
        traceback.print_exc()
        print("\nbq_loader - FALHOU:", e)
        sys.exit(1)
