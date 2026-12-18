# -*- coding: utf-8 -*-
"""
hub_fifo.py - FIFO / FEFO dos pacotes PARADOS NOS HUBs da regional, por base de destino (17/12, pedido da Gisele).

Lê (SÓ LEITURA) o Express: /admin/orderWaybillTimeRecord/page, status 6 "Recebido no hub", destino nos 7 estados.
  - HUB onde o pacote está ......... lastTrackSiteName (só os HUBs da regional: GO-74, MT-78, MS-79, TO-77, DF-71...)
  - chegada no HUB (FIFO) .......... transferInStorageTime (bipe "chegou ao Centro de Distribuição"); sem ele, lastTrackTime
Também (18/12): chegou vencido x venceu no HUB, ritmo por turno, corte de saída dos caminhões, parados sem bipe,
erros de destino e o que está chegando (status 7 lacrado com destino a um HUB da regional + /admin/loadUnloadSum).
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


AREA_HUB = {"MS-79": {"MS"}, "MT-78": {"MT", "RO", "AC"}, "DF-71": {"DF"}, "TO-77": {"TO"}}   # GO-74 atende tudo
TURNOS = [("00h-06h", 0), ("06h-12h", 6), ("12h-18h", 12), ("18h-24h", 18)]
CAMPOS = ["waybillNumber", "preDeliverStationName", "lastTrackSiteName", "lastTrackTime", "lastTrackStatus", "customerAgingEndTime",
          "receiveState", "receiveCity", "merchantName", "transferSiteName", "transferInStorageTime", "lastTrackNodeData",
          "waybillStatus", "status", "channel", "customerName"]
# pacotes "em aberto" (ainda na operação): coletado, no hub, expedido, na base, em rota, anomalia, devolução, armazenado
ABERTOS = [3, 6, 7, 8, 9, 11, 15, 17, 18, 19, 29]
JANELAS = [(0, 30), (31, 61), (62, 92)]    # a consulta aceita no máximo 31 dias por vez: 3 janelas = ~3 meses
FAIXAS = ["0–2 dias", "3–4 dias", "5–6 dias", "7–8 dias", "9–10 dias", "11–15 dias", "16–20 dias", "21–30 dias", "30+ dias"]
LIM_PARADO = 48      # horas sem nenhum bipe = "parado sem movimentação"
PRAZO_EXPED = 24     # 18/12 (Gisele): o HUB tem no máximo 24h para expedir o que chegou


def buscar(e, agora, status, janela=(0, DIAS)):
    ini = (agora - dt.timedelta(days=janela[1])).strftime("%Y-%m-%d 00:00:00")
    fim = (agora - dt.timedelta(days=janela[0])).strftime("%Y-%m-%d 23:59:59")
    status = status if isinstance(status, list) else [status]

    def pagina(n):
        corpo = {"params": {"startTime": ini, "endTime": fim, "waybillNumberList": [], "scanOrderNumberList": [],
                            "collectBagNumberList": [], "transitBagNumberList": [], "orderNumberList": [], "timeType": 1,
                            "siteBusinessModel": None, "providerType": 1, "customerType": 1, "stateType": 0, "stateList": UFS,
                            "waybillStatus": status, "customerIds": [], "customerChannelList": [], "isTimeOut": -1,
                            "merchantCodeList": [], "regionId": "", "queryFields": CAMPOS},
                 "pageNumber": n, "pageSize": 1000}
        for t in range(4):
            try:
                r = e._post("/admin/orderWaybillTimeRecord/page", corpo, timeout=240) or {}
                return [{k: x.get(k) for k in CAMPOS} for x in (r.get("records") or [])], int(r.get("total") or 0)
            except Exception as ex:
                if t == 3:
                    raise
                log(f"status {status} página {n} falhou ({str(ex)[:80]}), tentando de novo")
                time.sleep(10 * (t + 1))

    recs, total = pagina(1)
    npag = (total + 999) // 1000
    with ThreadPoolExecutor(6) as ex:
        for r, _ in ex.map(pagina, range(2, npag + 1)):
            recs += r
    log(f"status {status} criados entre {ini[:10]} e {fim[:10]} (destino na regional): {total} pacotes, lidos {len(recs)}")
    return recs


def caminhoes(e, agora):
    """Caminhões carregados nos últimos 4 dias que saem de / chegam em HUB da regional (soma por caminhão)."""
    out = []
    for k in range(4, -1, -1):
        d = (agora - dt.timedelta(days=k)).strftime("%Y-%m-%d")
        for pag in range(1, 30):
            v = (e._post("/admin/loadUnloadSum/pageQuery", {"params": {
                "loadStartTime": d + " 00:00:00", "loadEndTime": d + " 23:59:59", "queryType": 1, "loadSiteIdList": [],
                "nextSiteIdList": [], "numberList": [], "loadUserIdList": [], "loadSiteStates": [], "loadSiteDepartmentIds": [],
                "scanNumberType": 1, "scanNumberList": []}, "pageSize": 500, "pageNumber": pag}, timeout=120) or {}).get("loadUnloadSumVO") or {}
            recs = v.get("records") or []
            out += [x for x in recs if eh_hub_nosso(x.get("loadSiteName")) or eh_hub_nosso(x.get("nextSiteName"))]
            if len(recs) < 500:
                break
    log(f"caminhões de/para HUB da regional (5 dias): {len(out)}")
    return out


def _dt(s):
    try:
        return dt.datetime.fromisoformat(str(s)[:19])
    except Exception:
        return None


def sem_movimentacao(abertos, agora, classe):
    """Todos os pacotes em aberto com destino na regional: dias sem nenhuma atualização de rastreio, por faixa."""
    hoje = agora.date()

    def faixa(d):
        lim = [2, 4, 6, 8, 10, 15, 20, 30]
        for i, l in enumerate(lim):
            if d <= l:
                return i
        return 8

    def responsavel(p):
        st, site = p.get("waybillStatus"), str(p.get("lastTrackSiteName") or "").upper()
        if st == 7:   # lacrado num caminhão: quem tem que receber é o próximo site
            try:
                nd = json.loads(p.get("lastTrackNodeData") or "{}")
                if nd.get("nextSiteName"):
                    return str(nd["nextSiteName"]).upper()
            except Exception:
                pass
        if st in (8, 9, 11, 17) and p.get("preDeliverStationName"):
            return str(p["preDeliverStationName"]).upper()
        return site or "SEM SITE"

    agg, lista = {}, []
    for p in abertos:
        x = _dt(p.get("lastTrackTime"))
        if not x:
            continue
        dias = (hoje - x.date()).days
        f = faixa(dias)
        resp = responsavel(p)
        etapa = p.get("status") or str(p.get("waybillStatus"))
        cli = str(p.get("channel") or p.get("customerName") or "–").upper()
        c = classe(p.get("customerAgingEndTime"))
        k = (resp, etapa, cli, f)
        a = agg.setdefault(k, [0, 0])
        a[0] += 1
        a[1] += c == "vencido" and (p.get("customerAgingEndTime") or "")[:7] == hoje.isoformat()[:7]   # só o que pesa no SLA DESTE mês
        if dias >= 3:
            lista.append([p["waybillNumber"], resp, str(p.get("lastTrackSiteName") or "").upper(), etapa, cli,
                          str(p.get("preDeliverStationName") or "").upper(), p.get("lastTrackTime"), dias,
                          (p.get("customerAgingEndTime") or "")[:10], c, p.get("receiveCity"), str(p.get("receiveState") or "")])
    # lista: os mais antigos de cada responsável (até 120 por site) para caber no painel
    lista.sort(key=lambda r: -r[7])
    por, enxuta = {}, []
    for r in lista:
        if por.get(r[1], 0) < 120:
            por[r[1]] = por.get(r[1], 0) + 1
            enxuta.append(r)
    tot = [0] * 9
    for (_, _, _, f), (n, _) in agg.items():
        tot[f] += n
    return {"faixas": FAIXAS, "total": sum(tot), "por_faixa": tot, "ge3": sum(tot[1:]), "lista_total": len(lista),
            "c": ["responsavel", "etapa", "cliente", "faixa", "qtd", "vencidos"],
            "d": [[r, e, c, f, n, v] for (r, e, c, f), (n, v) in agg.items()],
            "lista_c": ["waybill", "responsavel", "ultimo_site", "etapa", "cliente", "base", "ultimo_bipe", "dias", "prazo", "classe", "cidade", "uf"],
            "lista": enxuta}


def montar(pacs, agora, vindo=(), cams=(), abertos=()):
    hoje = agora.date()
    agora_n = agora.replace(tzinfo=None)

    def classe(pz):
        if not pz:
            return "sem_prazo"
        d = (dt.date.fromisoformat(pz[:10]) - hoje).days
        return "vencido" if d < 0 else "hoje" if d == 0 else "amanha" if d == 1 else "semana" if d <= 7 else "depois"

    def horas(ch):
        x = _dt(ch)
        return round((agora_n - x).total_seconds() / 3600, 1) if x else None

    # ---------- pacotes no HUB ----------
    grupos, parados, erros = {}, [], []
    for p in pacs:
        hub = str(p["lastTrackSiteName"]).upper()
        base = str(p.get("preDeliverStationName") or "SEM BASE").upper()
        # chegada no HUB = bipe "chegou ao Centro de Distribuição" (transferInStorageTime); sem ele, o último bipe
        p["_ch"] = p.get("transferInStorageTime") if str(p.get("transferSiteName") or "").upper() == hub and p.get("transferInStorageTime") else p.get("lastTrackTime")
        p["_c"], p["_h"], p["_sb"] = classe(p.get("customerAgingEndTime")), horas(p["_ch"]), horas(p.get("lastTrackTime"))
        p["_ens"] = p.get("lastTrackStatus") == "warehouse_pack"          # já unitizado (ensacado) para a base
        p["_ov"] = ""
        if p["_c"] == "vencido":
            p["_ov"] = "chegou_vencido" if (p.get("customerAgingEndTime") or "")[:10] < str(p["_ch"] or "")[:10] else "venceu_no_hub"
        uf_b, uf_end = (base[:2] if base != "SEM BASE" else ""), str(p.get("receiveState") or "").upper()
        tipo = ("Sem base de destino" if not uf_b else
                "Base em outro estado do endereço" if uf_end and uf_b != uf_end else
                "Fora da área do HUB" if hub in AREA_HUB and uf_b not in AREA_HUB[hub] else "")
        p["_err"] = tipo
        if tipo:
            erros.append([tipo, p["waybillNumber"], hub, base, uf_end, p.get("receiveCity"), (p.get("customerAgingEndTime") or "")[:10], p["_c"], p["_ch"]])
        if p["_sb"] is not None and p["_sb"] >= LIM_PARADO:
            parados.append([p["waybillNumber"], hub, base, p.get("lastTrackTime"), p["_sb"], "ensacado" if p["_ens"] else "não separado",
                            (p.get("customerAgingEndTime") or "")[:10], p["_c"], p.get("receiveCity")])
        grupos.setdefault((hub, base), []).append(p)

    COLS = ["hub", "base", "uf", "total", "vencido", "hoje", "amanha", "semana", "depois", "sem_prazo",
            "chegada_mais_antiga", "horas_max", "horas_media", "prazo_mais_proximo",
            "venc_chegou", "venc_no_hub", "ensacados", "parados", "erros", "acima_24h", "acima_48h"]
    resumo, listas = [], {}
    ordem_fefo = {"vencido": 0, "hoje": 1, "amanha": 2, "semana": 3, "depois": 4, "sem_prazo": 5}
    for (hub, base), L in grupos.items():
        hs = [p["_h"] for p in L if p["_h"] is not None]
        cont = {k: 0 for k in ordem_fefo}
        for p in L:
            cont[p["_c"]] += 1
        chegadas = sorted(p["_ch"] for p in L if p.get("_ch"))
        prazos = sorted(p["customerAgingEndTime"] for p in L if p.get("customerAgingEndTime"))
        resumo.append([hub, base, base[:2] if base != "SEM BASE" else hub[:2], len(L), cont["vencido"], cont["hoje"],
                       cont["amanha"], cont["semana"], cont["depois"], cont["sem_prazo"],
                       chegadas[0] if chegadas else None, max(hs) if hs else None,
                       round(sum(hs) / len(hs), 1) if hs else None, prazos[0] if prazos else None,
                       sum(p["_ov"] == "chegou_vencido" for p in L), sum(p["_ov"] == "venceu_no_hub" for p in L),
                       sum(p["_ens"] for p in L), sum((p["_sb"] or 0) >= LIM_PARADO for p in L), sum(bool(p["_err"]) for p in L),
                       sum(h > PRAZO_EXPED for h in hs), sum(h > 2 * PRAZO_EXPED for h in hs)])
        # a lista guarda os primeiros da fila nas DUAS ordens (botão FEFO / FIFO da dash): união dos 400 de cada
        fefo = sorted(L, key=lambda p: (p.get("customerAgingEndTime") or "9999", p["_ch"] or "9999"))[:LISTA_MAX]
        fifo = sorted(L, key=lambda p: (p["_ch"] or "9999", p.get("customerAgingEndTime") or "9999"))[:LISTA_MAX]
        vistos, uniao = set(), []
        for p in fefo + fifo:
            if p["waybillNumber"] not in vistos:
                vistos.add(p["waybillNumber"])
                uniao.append(p)
        listas[f"{hub}|{base}"] = [[p["waybillNumber"], (p.get("customerAgingEndTime") or "")[:10], p["_ch"],
                                    p["_h"], p["_c"], p.get("receiveCity"), p.get("merchantName"),
                                    p.get("lastTrackTime"), p["_sb"], 1 if p["_ens"] else 0, p["_ov"]] for p in uniao]
    resumo.sort(key=lambda r: (-r[4], -r[5], -r[3]))
    por_hb = {(r[0], r[1]): r for r in resumo}

    # ---------- 2. ritmo por turno (entrada = descarga no HUB, saída = lacre do caminhão no HUB) ----------
    dias = [(hoje - dt.timedelta(days=k)).isoformat() for k in range(3, -1, -1)]
    ritmo = {}
    def soma(hub, quando, campo, qtd):
        x = _dt(quando)
        if not x or x.date().isoformat() not in dias:
            return
        t = max(i for i, (_, h) in enumerate(TURNOS) if x.hour >= h)
        r = ritmo.setdefault((hub, x.date().isoformat(), t), {"entrada": 0, "saida": 0, "cam_in": 0, "cam_out": 0})
        r[campo] += qtd or 0
        r["cam_in" if campo == "entrada" else "cam_out"] += 1
    transito = {}
    for c in cams:
        o, d = str(c.get("loadSiteName") or "").upper(), str(c.get("nextSiteName") or "").upper()
        if o == d:          # carregamento interno (GO-74 -> GO-74): não é entrada nem saída
            continue
        if eh_hub_nosso(d) and c.get("unsealVehicleTime"):
            soma(d, c["unsealVehicleTime"], "entrada", c.get("unLoadPackageNumber") or c.get("loadPackageNumber"))
            a, b = _dt(c.get("sealVehicleTime") or c.get("loadTime")), _dt(c["unsealVehicleTime"])
            if a and b and b > a:
                transito.setdefault((o, d), []).append((b - a).total_seconds() / 3600)
        if eh_hub_nosso(o) and c.get("sealVehicleTime"):
            soma(o, c["sealVehicleTime"], "saida", c.get("loadPackageNumber"))
    ritmo_d = [[h, d, TURNOS[t][0], v["entrada"], v["saida"], v["cam_in"], v["cam_out"]] for (h, d, t), v in sorted(ritmo.items())]

    # ---------- 3. corte de saída: horários típicos dos caminhões HUB -> base x urgentes no estoque ----------
    saidas = {}
    for c in cams:
        o, d = str(c.get("loadSiteName") or "").upper(), str(c.get("nextSiteName") or "").upper()
        x = _dt(c.get("sealVehicleTime"))
        if eh_hub_nosso(o) and o != d and x and x >= agora_n - dt.timedelta(days=3):
            saidas.setdefault((o, d), []).append((x, c.get("loadPackageNumber") or 0))
    # o pacote de uma base de outro estado sai do HUB num caminhão para o HUB daquele estado (ex.: GO-74 -> DF-71 -> DF-W-D016)
    HUB_DA_UF = {"DF": "DF-71", "MS": "MS-79", "MT": "MT-78", "RO": "MT-78", "AC": "MT-78", "TO": "TO-77"}
    corte = []
    for chave in set(saidas) | {k for k in por_hb if por_hb[k][3]}:
        hub, base = chave
        r = por_hb.get(chave)
        rota = base
        if not saidas.get(chave):
            hu = HUB_DA_UF.get(base[:2])
            if hu and hu != hub and saidas.get((hub, hu)):
                rota = hu
            elif len(base.split("-")) >= 3 and base.split("-")[2].startswith("A") and base[:2] == hub[:2]:   # agência (XX-W-A001) no prédio do HUB
                rota = "agência no HUB"
        S = sorted(saidas.get((hub, rota), []))
        horas_h = {}
        for x, _ in S:
            horas_h[x.hour] = horas_h.get(x.hour, 0) + 1
        tip = (sorted(h for h, n in horas_h.items() if n >= 2) or sorted({x.hour for x, _ in S if x.date() == S[-1][0].date()})) if S else []
        prox = None
        if tip:
            hj = [h for h in tip if h > agora_n.hour]
            prox = f"hoje {hj[0]:02d}h" if hj else f"amanhã {tip[0]:02d}h"
        corte.append([hub, base, len(S), ", ".join(f"{h:02d}h" for h in tip), prox,
                      S[-1][0].strftime("%Y-%m-%d %H:%M") if S else None,
                      round(sum(n for _, n in S) / len(S)) if S else None,
                      r[3] if r else 0, (r[4] + r[5] + r[6]) if r else 0, r[16] if r else 0, rota])
    corte.sort(key=lambda x: (-x[8], -x[7]))

    # ---------- 6. chegando: pacotes lacrados em outro site com destino a um HUB da regional ----------
    tmed = {k: sorted(v)[len(v) // 2] for k, v in transito.items()}
    cheg = {}
    for p in vindo:
        try:
            nd = json.loads(p.get("lastTrackNodeData") or "{}")
        except Exception:
            nd = {}
        hub, orig = str(nd.get("nextSiteName") or "").upper(), str(p.get("lastTrackSiteName") or "").upper()
        if not eh_hub_nosso(hub) or hub == orig or not nd.get("vehicleNumber"):   # só o que já está lacrado num caminhão
            continue
        saiu = nd.get("dateTime") or p.get("lastTrackTime")
        g = cheg.setdefault((orig, hub, nd.get("vehicleNumber"), str(saiu)[:13] + ":00"),
                            {"total": 0, "vencido": 0, "hoje": 0, "amanha": 0, "bases": {}})
        c = classe(p.get("customerAgingEndTime"))
        g["total"] += 1
        if c in g:
            g[c] += 1
        b = str(p.get("preDeliverStationName") or "SEM BASE").upper()
        g["bases"][b] = g["bases"].get(b, 0) + 1
    chegando, antigos = [], {}
    for (orig, hub, placa, saiu), g in cheg.items():
        x, tm = _dt(saiu), tmed.get((orig, hub))
        if not x or x < agora_n - dt.timedelta(hours=72):   # lacrado há mais de 3 dias e nunca chegou: verificar (extravio/bipe)
            a = antigos.setdefault((orig, hub), [0, 0])
            a[0] += g["total"]; a[1] += 1
            continue
        prev = (x + dt.timedelta(hours=tm)).strftime("%Y-%m-%d %H:%M") if x and tm else None
        top = ", ".join(f"{b} ({n})" for b, n in sorted(g["bases"].items(), key=lambda z: -z[1])[:4])
        chegando.append([orig, hub, placa, saiu, prev, round(tm, 1) if tm else None, g["total"], g["vencido"], g["hoje"], g["amanha"], top])
    chegando.sort(key=lambda x: x[3] or "")

    parados.sort(key=lambda x: -(x[4] or 0))
    ordem_c = {"vencido": 0, "hoje": 1, "amanha": 2, "semana": 3, "depois": 4, "sem_prazo": 5}
    erros_cont = {}
    for x in erros:
        erros_cont[(x[0], x[2])] = erros_cont.get((x[0], x[2]), 0) + 1
    erros.sort(key=lambda x: (x[0], ordem_c.get(x[7], 9), x[6] or "9999"))
    semmov = sem_movimentacao(abertos, agora, classe) if abertos else None
    return {"gerado": agora.strftime("%d/%m/%Y %H:%M"), "hoje": hoje.isoformat(), "total": len(pacs), "semmov": semmov,
            "resumo": {"c": COLS, "d": resumo},
            "lista_c": ["waybill", "prazo", "chegada_hub", "horas_no_hub", "classe", "cidade", "loja",
                        "ultimo_bipe", "horas_sem_bipe", "ensacado", "origem_venc"], "listas": listas,
            "ritmo": {"c": ["hub", "dia", "turno", "entrada", "saida", "cam_in", "cam_out"], "d": ritmo_d},
            "corte": {"c": ["hub", "base", "saidas_3d", "horarios", "proxima", "ultima_saida", "media_pacotes", "estoque", "urgentes", "ensacados", "rota"], "d": corte},
            "parados": {"c": ["waybill", "hub", "base", "ultimo_bipe", "horas_sem_bipe", "situacao", "prazo", "classe", "cidade"],
                        "total": len(parados), "d": parados[:3000]},
            "erros": {"c": ["tipo", "waybill", "hub", "base", "uf_endereco", "cidade", "prazo", "classe", "chegada_hub"],
                      "total": len(erros), "cont": [[t, h, n] for (t, h), n in sorted(erros_cont.items())], "d": erros[:3000]},
            "chegando": {"c": ["origem", "hub", "placa", "saiu", "previsao", "horas_viagem", "total", "vencido", "hoje", "amanha", "bases"],
                         "d": chegando, "antigos": [[o, h, n, c] for (o, h), (n, c) in sorted(antigos.items(), key=lambda z: -z[1][0])]}}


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
    # histórico da "sem movimentação" (1 foto por rodada, últimas 40 = ~5 dias) para comparar com o dia anterior
    try:
        ant = json.loads(svc.files().get_media(fileId=f[0]["id"], supportsAllDrives=True).execute().decode("utf-8") or "{}")
    except Exception as ex:
        log(f"histórico anterior não lido ({str(ex)[:80]})")
        ant = None
    # 18/12: registro dos "Erros encontrados" (30 dias; o que foi resolvido fica marcado)
    if obj.get("erros_carga"):
        import hub_erros
        obj["erros_reg"] = hub_erros.registrar(obj["erros_carga"], (ant or {}).get("erros_reg"), dt.datetime.now(TZ))
    elif ant and ant.get("erros_reg"):
        obj["erros_reg"] = ant["erros_reg"]
    if obj.get("semmov"):
        hist = (ant or {}).get("semmov_hist") or []
        sm = obj["semmov"]
        porresp = {}
        for r, _, _, fx, n, _ in sm["d"]:
            if fx >= 1:
                porresp[r] = porresp.get(r, 0) + n
        hist.append({"quando": obj["gerado"], "por_faixa": sm["por_faixa"], "ge3_resp": porresp})
        obj["semmov_hist"] = hist[-40:]
    corpo = io.BytesIO(json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
    svc.files().update(fileId=f[0]["id"], media_body=MediaIoBaseUpload(corpo, mimetype="application/json"),
                       supportsAllDrives=True).execute()
    log(f"{ARQ} gravado ({corpo.getbuffer().nbytes // 1024} KB)")


def main():
    agora = dt.datetime.now(TZ)
    e = Express(session_file=os.environ.get("MANAGE_SESSAO", "MANAGE.json"))
    # uma consulta por status (juntos, as páginas do fim passam de 300 e o Express devolve 504)
    abertos = []
    for jan in JANELAS:
        for st in ABERTOS:
            abertos += buscar(e, agora, st, jan)
    pacs = [p for p in abertos if p.get("waybillStatus") == 6 and eh_hub_nosso(p.get("lastTrackSiteName"))]
    vindo = [p for p in abertos if p.get("waybillStatus") == 7]
    cams = caminhoes(e, agora)
    obj = montar(pacs, agora, vindo, cams, abertos)
    # 18/12: "🚨 Erros encontrados" nas cargas que chegam nos HUBs (sem lacre, sem abertura, sem bipe, etiqueta duplicada...)
    try:
        import hub_erros
        obj["erros_carga"] = hub_erros.erros_cargas(e, agora, cams, log)
    except Exception as ex:
        log(f"erros encontrados: falhou ({str(ex)[:120]})")
    r = obj["resumo"]["d"]
    log(f"nos HUBs: {obj['total']} pacotes · vencidos {sum(x[4] for x in r)} (chegaram vencidos {sum(x[14] for x in r)}) · "
        f"hoje {sum(x[5] for x in r)} · parados {obj['parados']['total']} · erros {obj['erros']['total']} · "
        f"chegando {sum(x[6] for x in obj['chegando']['d'])} em {len(obj['chegando']['d'])} caminhões · corte {len(obj['corte']['d'])} · "
        f"em aberto {obj['semmov']['total']} (sem movimento 3+ dias: {obj['semmov']['ge3']})")
    gravar(obj)


if __name__ == "__main__":
    main()
