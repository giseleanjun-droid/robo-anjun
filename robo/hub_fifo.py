# -*- coding: utf-8 -*-
"""
hub_fifo.py - FIFO / FEFO dos pacotes PARADOS NOS HUBs da regional, por base de destino (17/12, pedido da Gisele).

Lê (SÓ LEITURA) o Express: /admin/orderWaybillTimeRecord/page, status 6 "Recebido no hub", destino nos 7 estados.
  - HUB onde o pacote está ......... lastTrackSiteName (só os HUBs da regional: GO-74, MT-78, MS-79, TO-77, DF-71...)
  - chegada no HUB (FIFO) .......... lastTrackTime (bipe de entrada no HUB)
  - prazo do cliente (FEFO) ........ customerAgingEndTime
  - base de destino ................ preDeliverStationName
Grava _HUB_FIFO.json na pasta do SLA (o arquivo é criado pelo Painel HUB; a conta de serviço só atualiza).
O Painel HUB (Apps Script) mostra a aba "📦 FIFO / FEFO".
"""
import datetime as dt
import io
import json
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from zoneinfo import ZoneInfo

from API.express_api import Express

UFS = ["AC", "MS", "MT", "TO", "RO", "GO", "DF"]
PASTA_SLA = os.environ.get("PASTA_SLA", "1TbyGzripz0UWUOeLjuy0qbyVToOt3uyi")
ARQ = "_HUB_FIFO.json"
DIAS = 30            # a consulta aceita no máximo 31 dias (data de criação do pedido)
LISTA_MAX = 400      # pacotes por base em cada ordem (FEFO e FIFO); o resto só entra nos totais
TZ = ZoneInfo("America/Sao_Paulo")


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def eh_hub_nosso(site):
    s = str(site or "").upper()
    return s[:2] in UFS and "-W-" not in s and "-A-" not in s   # bases/pontos têm -W- / -A- no código


def buscar(e, agora):
    ini = (agora - dt.timedelta(days=DIAS)).strftime("%Y-%m-%d 00:00:00")
    fim = agora.strftime("%Y-%m-%d 23:59:59")
    campos = ["waybillNumber", "preDeliverStationName", "lastTrackSiteName", "lastTrackTime", "customerAgingEndTime",
              "receiveState", "receiveCity", "merchantName"]

    def pagina(n):
        corpo = {"params": {"startTime": ini, "endTime": fim, "waybillNumberList": [], "scanOrderNumberList": [],
                            "collectBagNumberList": [], "transitBagNumberList": [], "orderNumberList": [], "timeType": 1,
                            "siteBusinessModel": None, "providerType": 1, "customerType": 1, "stateType": 0, "stateList": UFS,
                            "waybillStatus": [6], "customerIds": [], "customerChannelList": [], "isTimeOut": -1,
                            "merchantCodeList": [], "regionId": "", "queryFields": campos},
                 "pageNumber": n, "pageSize": 1000}
        for t in range(4):
            try:
                return e._post("/admin/orderWaybillTimeRecord/page", corpo, timeout=240) or {}
            except Exception as ex:
                if t == 3:
                    raise
                log(f"página {n} falhou ({str(ex)[:80]}), tentando de novo")
                time.sleep(10 * (t + 1))

    p1 = pagina(1)
    total = int(p1.get("total") or 0)
    npag = (total + 999) // 1000
    log(f"Recebido no hub (destino na regional): {total} pacotes em {npag} páginas")
    recs = list(p1.get("records") or [])
    with ThreadPoolExecutor(6) as ex:
        for r in ex.map(pagina, range(2, npag + 1)):
            recs += r.get("records") or []
    log(f"lidos {len(recs)}")
    return [{k: r.get(k) for k in campos} for r in recs if eh_hub_nosso(r.get("lastTrackSiteName"))]


def montar(pacs, agora):
    hoje = agora.date()

    def classe(pz):
        if not pz:
            return "sem_prazo"
        d = (dt.date.fromisoformat(pz[:10]) - hoje).days
        return "vencido" if d < 0 else "hoje" if d == 0 else "amanha" if d == 1 else "semana" if d <= 7 else "depois"

    def horas(ch):
        try:
            return round((agora.replace(tzinfo=None) - dt.datetime.fromisoformat(ch)).total_seconds() / 3600, 1)
        except Exception:
            return None

    grupos = {}
    for p in pacs:
        hub = str(p["lastTrackSiteName"]).upper()
        base = str(p.get("preDeliverStationName") or "SEM BASE").upper()
        p["_c"], p["_h"] = classe(p.get("customerAgingEndTime")), horas(p.get("lastTrackTime"))
        grupos.setdefault((hub, base), []).append(p)

    COLS = ["hub", "base", "uf", "total", "vencido", "hoje", "amanha", "semana", "depois", "sem_prazo",
            "chegada_mais_antiga", "horas_max", "horas_media", "prazo_mais_proximo"]
    resumo, listas = [], {}
    ordem_fefo = {"vencido": 0, "hoje": 1, "amanha": 2, "semana": 3, "depois": 4, "sem_prazo": 5}
    for (hub, base), L in grupos.items():
        hs = [p["_h"] for p in L if p["_h"] is not None]
        cont = {k: 0 for k in ordem_fefo}
        for p in L:
            cont[p["_c"]] += 1
        chegadas = sorted(p["lastTrackTime"] for p in L if p.get("lastTrackTime"))
        prazos = sorted(p["customerAgingEndTime"] for p in L if p.get("customerAgingEndTime"))
        resumo.append([hub, base, base[:2] if base != "SEM BASE" else hub[:2], len(L), cont["vencido"], cont["hoje"],
                       cont["amanha"], cont["semana"], cont["depois"], cont["sem_prazo"],
                       chegadas[0] if chegadas else None, max(hs) if hs else None,
                       round(sum(hs) / len(hs), 1) if hs else None, prazos[0] if prazos else None])
        # FEFO: prazo mais próximo primeiro; empate -> quem chegou primeiro no HUB (FIFO)
        # a lista guarda os mais urgentes pelas DUAS ordens (a dash tem o botão FEFO / FIFO): união dos 400 de cada
        fefo = sorted(L, key=lambda p: (p.get("customerAgingEndTime") or "9999", p.get("lastTrackTime") or "9999"))[:LISTA_MAX]
        fifo = sorted(L, key=lambda p: (p.get("lastTrackTime") or "9999", p.get("customerAgingEndTime") or "9999"))[:LISTA_MAX]
        vistos, uniao = set(), []
        for p in fefo + fifo:
            if p["waybillNumber"] not in vistos:
                vistos.add(p["waybillNumber"])
                uniao.append(p)
        listas[f"{hub}|{base}"] = [[p["waybillNumber"], (p.get("customerAgingEndTime") or "")[:10], p.get("lastTrackTime"),
                                    p["_h"], p["_c"], p.get("receiveCity"), p.get("merchantName")] for p in uniao]
    resumo.sort(key=lambda r: (-r[4], -r[5], -r[3]))
    return {"gerado": agora.strftime("%d/%m/%Y %H:%M"), "hoje": hoje.isoformat(), "total": len(pacs),
            "resumo": {"c": COLS, "d": resumo},
            "lista_c": ["waybill", "prazo", "chegada_hub", "horas_no_hub", "classe", "cidade", "loja"], "listas": listas}


def gravar(obj):
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseUpload
    cred = service_account.Credentials.from_service_account_file(os.environ["DRIVE_TOKEN"], scopes=["https://www.googleapis.com/auth/drive"])
    svc = build("drive", "v3", credentials=cred, cache_discovery=False)
    q = f"'{PASTA_SLA}' in parents and name = '{ARQ}' and trashed = false"
    f = svc.files().list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute()["files"]
    if not f:
        sys.exit(f"{ARQ} não existe na pasta: abra o Painel HUB uma vez (ele cria o arquivo) e rode de novo")
    corpo = io.BytesIO(json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
    svc.files().update(fileId=f[0]["id"], media_body=MediaIoBaseUpload(corpo, mimetype="application/json"),
                       supportsAllDrives=True).execute()
    log(f"{ARQ} gravado ({corpo.getbuffer().nbytes // 1024} KB)")


def main():
    agora = dt.datetime.now(TZ)
    e = Express(session_file=os.environ.get("MANAGE_SESSAO", "MANAGE.json"))
    pacs = buscar(e, agora)
    obj = montar(pacs, agora)
    r = obj["resumo"]["d"]
    log(f"nos HUBs da regional: {obj['total']} pacotes · {len(r)} grupos HUB x base · vencidos {sum(x[4] for x in r)} · "
        f"vence hoje {sum(x[5] for x in r)}")
    gravar(obj)


if __name__ == "__main__":
    main()
