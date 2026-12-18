# -*- coding: utf-8 -*-
"""
hub_erros.py - "🚨 Erros encontrados" nas cargas que CHEGAM nos HUBs da regional (18/12, pedido da Gisele depois da
carga TPW5C78 SP-13 -> GO-74 que chegou batida e com pacotes sem identificação).

Para cada carregamento (loadUnloadSum) com destino a um HUB da regional nos últimos DIAS_ERROS dias, olha pacote a pacote
(/admin/loadUnloadDetailed/loadMonitorPackageNumberQueryDetail + /admin/orderWaybillTimeRecord/page + /admin/track) e aponta:
  SEM_LACRE ......... caminhão saiu da origem sem lacre registrado                          (erro da origem)
  SEM_ABERTURA ...... carregado há 24h+ e o HUB não registrou a abertura do veículo         (erro do HUB)
  SEM_BIPE .......... HUB abriu o veículo e o pacote não teve NENHUM bipe depois            (procurar no piso: batido / sem etiqueta)
  FANTASMA .......... origem bipou o pacote na carga, mas ele estava em outro lugar          (etiqueta duplicada/reimpressa na origem)
  FORA_REGIAO ....... pacote com endereço fora da regional veio para o HUB                  (erro de triagem da origem)
  VENCIDO ........... carga que chegou com pacotes já vencidos (prazo do cliente)          (informativo)
Usado pelo hub_fifo.py (grava junto no _HUB_FIFO.json, chave "erros_carga" + histórico "erros_reg").
"""
import datetime as dt
import json
from concurrent.futures import ThreadPoolExecutor

from API import express_api

UFS = {"AC", "MS", "MT", "TO", "RO", "GO", "DF"}
DIAS_ERROS = 3
H_ABERTURA = 24        # carregado há mais disso e sem abertura no HUB = SEM_ABERTURA
H_BIPE = 4             # depois da abertura, o HUB tem essas horas para bipar antes de virar SEM_BIPE
LISTA_MAX = 400        # pacotes guardados por erro (o resto só conta)
MAX_TRACK = 1500       # rastreios por rodada (suspeitos de etiqueta duplicada)
CAMPOS = ["waybillNumber", "lastTrackStatus", "lastTrackSiteName", "lastTrackTime", "receiveState", "receiveCity",
          "preDeliverStationName", "channel", "customerName", "customerAgingEndTime", "collectScanTime"]
TIPOS = {"SEM_LACRE": ("Saiu da origem sem lacre", "origem", 2), "SEM_ABERTURA": ("Chegada sem abertura do veículo registrada", "HUB", 2),
         "SEM_BIPE": ("Pacotes sem nenhum bipe depois da abertura (procurar no piso)", "HUB", 1),
         "FANTASMA": ("Bipado na carga sem estar nela (etiqueta duplicada/reimpressa)", "origem", 1),
         "FORA_REGIAO": ("Pacote de fora da regional na carga", "origem", 2), "VENCIDO": ("Chegou com pacotes vencidos", "origem", 3)}


def _dt(s):
    if not s:
        return None
    s = str(s)
    try:
        if s[2] == "-":   # formato do /track: dd-mm-aaaa hh:mm:ss
            return dt.datetime.strptime(s[:19], "%d-%m-%Y %H:%M:%S")
        return dt.datetime.fromisoformat(s[:19])
    except Exception:
        return None


def eh_hub_nosso(site):
    s = str(site or "").upper()
    return s[:2] in UFS and "-W-" not in s and "-A-" not in s


def _detalhe(e, c):
    for t in range(3):
        try:
            r = e._post("/admin/loadUnloadDetailed/loadMonitorPackageNumberQueryDetail", {"pageNumber": 1, "pageSize": 5000, "params": {
                "id": c["id"], "nextSiteId": c["nextSiteId"], "queryType": 0, "vehicleNumber": c["vehicleNumber"],
                "tagNumber": c.get("vehicleTagNumber"), "numberList": [], "sumIsUnload": None, "numberType": 1}}, timeout=120) or {}
            return r.get("records") or []
        except express_api.SessaoExpirada:
            raise
        except Exception:
            if t == 2:
                return []


def _info(e, wbs):
    out = {}
    lotes = [wbs[i:i + 1000] for i in range(0, len(wbs), 1000)]

    def um(l):
        for t in range(3):
            try:
                r = e._post("/admin/orderWaybillTimeRecord/page", {"params": {"startTime": "", "endTime": "", "waybillNumberList": l,
                    "scanOrderNumberList": [], "collectBagNumberList": [], "transitBagNumberList": [], "orderNumberList": [], "timeType": 1,
                    "siteBusinessModel": None, "providerType": 1, "customerType": 1, "stateType": 0, "stateList": [], "waybillStatus": [],
                    "customerIds": [], "customerChannelList": [], "isTimeOut": -1, "merchantCodeList": [], "regionId": "",
                    "queryFields": CAMPOS}, "pageNumber": 1, "pageSize": 1000}, timeout=240) or {}
                return r.get("records") or []
            except express_api.SessaoExpirada:
                raise
            except Exception:
                if t == 2:
                    return []
    with ThreadPoolExecutor(4) as ex:
        for recs in ex.map(um, lotes):
            for x in recs:
                out[x.get("waybillNumber")] = x
    return out


def _track(e, wb):
    for t in range(3):
        try:
            j = e.http.get(express_api.BASE_URL + "/admin/track/" + wb, timeout=60).json()
            if j.get("code") == 200:
                return j.get("data") or []
        except Exception:
            pass
    return None


def _fantasma(ev, origem, destino, carregou):
    """Antes do bipe de carregamento na origem, o pacote já estava numa BASE (recebido, em rota ou entregue) ou já tinha chegado
    no próprio HUB de destino? Então a origem bipou um pacote que não estava ali (etiqueta duplicada/reimpressa ou bipe de saca/lista).
    Bipe em outro HUB no meio do caminho NÃO conta (costuma ser só falta de bipe de entrada na origem)."""
    if not ev:
        return False, ""
    antes = [x for x in ev if _dt(x.get("dateTime")) and _dt(x.get("dateTime")) < carregou - dt.timedelta(minutes=1)]
    if not antes:
        return False, ""
    ult = max(antes, key=lambda x: _dt(x.get("dateTime")))
    site, st = str(ult.get("siteName") or "").upper(), ult.get("statusCode")
    na_base = ("-W-" in site or "-A-" in site) and st in ("delivery_site_in_storage", "delivering", "signed", "unseal_vehicle")
    no_destino = site == str(destino or "").upper() and st in ("transfer_in_storage", "unseal_vehicle")
    if st == "signed" or na_base or no_destino:
        return True, f"antes estava em {site} ({st}, {str(ult.get('dateTime'))[:16]})"
    return False, ""


def erros_cargas(e, agora, cams, log=print):
    agora = agora.replace(tzinfo=None)
    lim = agora - dt.timedelta(days=DIAS_ERROS)
    ent = [c for c in cams if eh_hub_nosso(c.get("nextSiteName")) and c.get("loadSiteName") != c.get("nextSiteName")
           and (_dt(c.get("loadTime")) or agora) >= lim]
    log(f"erros: {len(ent)} carregamentos com destino a HUB da regional ({DIAS_ERROS} dias)")
    with ThreadPoolExecutor(6) as ex:
        dets = list(ex.map(lambda c: _detalhe(e, c), ent))
    wbs = sorted({p.get("waybillNumber") for d in dets for p in d if p.get("waybillNumber")})
    info = _info(e, wbs)
    log(f"erros: {len(wbs)} pacotes nas cargas, {len(info)} com dados")

    regs, susp = [], []
    for c, d in zip(ent, dets):
        lt, ab = _dt(c.get("loadTime")), _dt(c.get("unsealVehicleTime"))
        base = {"origem": c.get("loadSiteName"), "hub": c.get("nextSiteName"), "placa": c.get("vehicleNumber"),
                "etiqueta": c.get("vehicleTagNumber"), "motorista": c.get("vehicleDriver") or "", "carregou": str(c.get("loadTime") or "")[:16],
                "lacre": str(c.get("sealVehicleTime") or "")[:16], "abertura": str(c.get("unsealVehicleTime") or "")[:16],
                "pacotes": int(c.get("loadPackageNumber") or len(d) or 0)}
        if not c.get("sealVehicleTime"):
            regs.append(dict(base, tipo="SEM_LACRE", n=base["pacotes"], wbs=[]))
        if not ab and lt and (agora - lt).total_seconds() / 3600 >= H_ABERTURA:
            regs.append(dict(base, tipo="SEM_ABERTURA", n=base["pacotes"], wbs=[]))
        sem, fora, venc = [], [], []
        for p in d:
            wb = p.get("waybillNumber")
            x = info.get(wb) or {}
            if x.get("receiveState") and x.get("receiveState") not in UFS:
                fora.append(wb)
            pz = _dt(x.get("customerAgingEndTime"))
            if pz and pz < (ab or agora):
                venc.append(wb)
            if p.get("sumIsUnload") == 1 or not ab or (agora - ab).total_seconds() / 3600 < H_BIPE:
                continue
            st, ls, ult = x.get("lastTrackStatus"), str(x.get("lastTrackSiteName") or "").upper(), _dt(x.get("lastTrackTime"))
            hub, orig = str(c.get("nextSiteName")).upper(), str(c.get("loadSiteName")).upper()
            if (st == "unseal_vehicle" and ls == hub) or (ls == orig and ult and lt and ult <= lt + dt.timedelta(minutes=5)):
                sem.append(wb)                       # nada depois da abertura (ou o último bipe ainda é o carregamento na origem)
            elif ls not in (hub, orig) or st == "signed":
                susp.append((len(regs), base, wb, _dt(p.get("loadTime")) or lt))  # está em outro lugar: confere no rastreio se é etiqueta duplicada
        if sem:
            regs.append(dict(base, tipo="SEM_BIPE", n=len(sem), wbs=sem[:LISTA_MAX]))
        if fora:
            regs.append(dict(base, tipo="FORA_REGIAO", n=len(fora), wbs=fora[:LISTA_MAX]))
        if venc and len(venc) >= max(20, 0.2 * max(1, len(d))):
            regs.append(dict(base, tipo="VENCIDO", n=len(venc), wbs=[]))

    # fantasmas: rastreio dos suspeitos. Primeiro os já ENTREGUES ou fora dos HUBs (os que só seguiram viagem sem bipe de
    # entrada costumam estar num HUB/base da rota e raramente são fantasmas)
    pri = lambda s: 0 if (info.get(s[2]) or {}).get("lastTrackStatus") == "signed" else 1 if not eh_hub_nosso((info.get(s[2]) or {}).get("lastTrackSiteName")) else 2
    susp = sorted(susp, key=pri)[:MAX_TRACK]
    log(f"erros: conferindo {len(susp)} suspeitos de etiqueta duplicada no rastreio")
    fant = {}
    with ThreadPoolExecutor(8) as ex:
        evs = list(ex.map(lambda s: _track(e, s[2]), susp))
    for (i, b, wb, lt), ev in zip(susp, evs):
        ok, onde = _fantasma(ev, b["origem"], b["hub"], lt) if lt else (False, "")
        if ok:
            k = (b["etiqueta"], b["hub"], b["placa"])
            fant.setdefault(k, (b, []))[1].append(f"{wb} · {onde}")
    for b, l in fant.values():
        regs.append(dict(b, tipo="FANTASMA", n=len(l), wbs=l[:LISTA_MAX]))
    log(f"erros: {len(regs)} registros · " + ", ".join(f"{t} {sum(1 for r in regs if r['tipo'] == t)}" for t in TIPOS))

    det = {}
    for r in regs:
        if r["wbs"]:
            x = [[w.split(" · ")[0], *(lambda i: [i.get("preDeliverStationName"), i.get("receiveCity"), i.get("receiveState"), i.get("channel"),
                  i.get("customerName"), str(i.get("collectScanTime") or "")[:10], str(i.get("customerAgingEndTime") or "")[:16],
                  i.get("lastTrackStatus"), i.get("lastTrackSiteName"), str(i.get("lastTrackTime") or "")[:16]])(info.get(w.split(" · ")[0]) or {}),
                  w.split(" · ")[1] if " · " in w else ""] for w in r["wbs"]]
            det[f"{r['tipo']}|{r['etiqueta']}|{r['hub']}"] = x
    cols = ["tipo", "erro", "responsavel", "gravidade", "origem", "hub", "placa", "etiqueta", "motorista", "carregou", "lacre", "abertura", "pacotes", "n"]
    linhas = [[r["tipo"], TIPOS[r["tipo"]][0], TIPOS[r["tipo"]][1], TIPOS[r["tipo"]][2], r["origem"], r["hub"], r["placa"], r["etiqueta"],
               r["motorista"], r["carregou"], r["lacre"], r["abertura"], r["pacotes"], r["n"]] for r in regs]
    linhas.sort(key=lambda x: (x[3], x[9]), reverse=False)
    return {"gerado": agora.strftime("%d/%m/%Y %H:%M"), "dias": DIAS_ERROS, "c": cols, "d": linhas,
            "det_c": ["waybill", "base", "cidade", "uf", "canal", "cliente", "coleta", "prazo", "ultimo_status", "ultimo_local", "ultimo_bipe", "obs"],
            "det": det}


def registrar(novo, ant_reg, agora):
    """Histórico 'Erros encontrados' (30 dias): o que sumiu da varredura dentro da janela vira 'resolvido' (pacotes bipados)."""
    hoje = agora.strftime("%Y-%m-%d %H:%M")
    reg = {r["k"]: r for r in (ant_reg or [])}
    vistos = set()
    c = novo["c"]
    for l in novo["d"]:
        o = dict(zip(c, l))
        k = f"{o['tipo']}|{o['etiqueta']}|{o['hub']}"
        vistos.add(k)
        r = reg.get(k) or {"k": k, "primeiro": hoje, "max": 0}
        r.update({kk: o[kk] for kk in ("tipo", "erro", "responsavel", "gravidade", "origem", "hub", "placa", "etiqueta", "motorista",
                                       "carregou", "lacre", "abertura", "pacotes")})
        r["n"] = o["n"]
        r["max"] = max(r.get("max") or 0, o["n"])
        r["ultimo"] = hoje
        r["status"] = "aberto"
        reg[k] = r
    lim = agora.replace(tzinfo=None) - dt.timedelta(days=DIAS_ERROS)
    for k, r in reg.items():
        if k not in vistos and r.get("status") == "aberto" and (_dt(r.get("carregou")) or lim) >= lim:
            r["status"] = "resolvido"
            r["resolvido"] = hoje
            r["n"] = 0
    corte = agora.replace(tzinfo=None) - dt.timedelta(days=30)
    return sorted([r for r in reg.values() if (_dt(r.get("carregou")) or corte) >= corte], key=lambda r: r.get("carregou") or "", reverse=True)
