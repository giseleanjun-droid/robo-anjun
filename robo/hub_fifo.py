# -*- coding: utf-8 -*-
"""
hub_fifo.py - FIFO / FEFO dos pacotes PARADOS NOS HUBs da regional, por base de destino (17/12, pedido da Gisele).

Lê (SÓ LEITURA) o Express: exportação de /admin/orderWaybillTimeRecord (24/12), status 6 "Recebido no hub", destino nos 7 estados.
  - HUB onde o pacote está ......... lastTrackSiteName (só os HUBs da regional: GO-74, MT-78, MS-79, TO-77, DF-71...)
  - chegada no HUB (FIFO) .......... transferInStorageTime (bipe "chegou ao Centro de Distribuição"); sem ele, lastTrackTime
Também (18/12): chegou vencido x venceu no HUB, ritmo por turno, corte de saída dos caminhões, parados sem bipe,
erros de destino e o que está chegando (status 7 lacrado com destino a um HUB da regional + /admin/loadUnloadSum).
  - prazo do cliente (FEFO) ........ customerAgingEndTime
  - base de destino ................ preDeliverStationName
28/12 (Gisele): embarcador (canal do cliente) em tudo: "resumo_emb" = os mesmos números do resumo por HUB x base x embarcador.
Grava _HUB_FIFO.json na pasta do SLA (o arquivo é criado pelo Painel HUB; a conta de serviço só atualiza).
O Painel HUB (Apps Script) mostra a aba "📦 FIFO / FEFO".
"""
import base64
import datetime as dt
import gzip
import io
import json
import os
import re
import sys
import tempfile
import time
import unicodedata
from zoneinfo import ZoneInfo

import requests

from API.express_api import Express, SessaoExpirada

UFS = ["AC", "MS", "MT", "TO", "RO", "GO", "DF"]
PASTA_SLA = os.environ.get("PASTA_SLA", "1TbyGzripz0UWUOeLjuy0qbyVToOt3uyi")
ARQ = "_HUB_FIFO.json"
ARQ_SEMBIPE = "_DASH_SEMBIPE.json"
ARQ_LOCAL = "_HUB_LOCAL.json"         # 28/12: estoque dos HUBs por embarcador, cidade e bairro (filtros da Dash Master)
ARQ_BASES = "_EXPRESS_BASES.json"     # 28/12: backlog das BASES pelo Express, AJ por AJ (Dash Master)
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
RX_LACRE = re.compile(r"ve[ií]culo foi bloqueado em \[[^\]]*\], será enviado para \[([^\]]+)\]")
# pacotes "em aberto" (ainda na operação): coletado, no hub, expedido, na base, em rota, anomalia, devolução, armazenado
ABERTOS = [3, 6, 7, 8, 9, 11, 15, 17, 18, 19, 29]
JANELAS = [(0, 30), (31, 61), (62, 92)]    # a consulta aceita no máximo 31 dias por vez: 3 janelas = ~3 meses
FAIXAS = ["0–2 dias", "3–4 dias", "5–6 dias", "7–8 dias", "9–10 dias", "11–15 dias", "16–20 dias", "21–30 dias", "30+ dias"]
LIM_PARADO = 48      # horas sem nenhum bipe = "parado sem movimentação"
PRAZO_EXPED = 24     # 18/12 (Gisele): o HUB tem no máximo 24h para expedir o que chegou


# 24/12: o Express passou a mostrar só os primeiros 1000 registros por consulta ("Exporte para ver mais"). Agora é UMA
# exportação por janela (o botão Exportar da mesma tela), em vez de centenas de páginas. Colunas do arquivo -> campos:
COLUNAS = {"Número do Waybill": "waybillNumber", "Status do Pacote": "status", "Último data de rastreio": "lastTrackTime",
           "Último ponto de rastreio": "lastTrackSiteName", "Último rastreio": "lastTrackContent", "Estado do destinatário": "receiveState",
           "Cidade do destinatário": "receiveCity", "Canal do cliente": "channel", "Nome do cliente": "customerName",
           "Nome do Cliente Merchant": "merchantName", "Ponto de Pré-entrega": "preDeliverStationName",
           "Entrada no centro nível 02": "transferInStorageTime", "Centro real de chegada": "transferSiteName",
           "Horário em que deve ser entregue": "customerAgingEndTime"}
# 28/12 (Dash Master): colunas a mais. O nome no arquivo pode variar, por isso vale o texto em chinês OU em português; se faltar, a rodada segue.
COL_EXTRA = {"dispatchReceiptTime": ("网点入库时间", "Tempo de inbound no ponto"), "startDeliveryTime": ("首派时间", "Tempo de entrega primeira"),
             "lastDeliveryTime": ("网点派件时间", "Horário de Entrega do Ponto"), "deliveredTime": ("签收时间", "Hora da assinatura"),
             "delivererName": ("派送员", "Entregador"), "deliveryFailedReason": ("问题件原因", "Motivo do problema"),
             "receiveArea": ("收件人区", "Bairro do destinatário"),
             "deliverStationName": ("实际派送网点", "Ponto de entrega"), "transferOutStorageTime": ("二级分拨发件时间", "Saída do centro nível 02")}
CAMPOS_HUB = list(COLUNAS.values()) + ["dispatchReceiptTime", "startDeliveryTime", "lastDeliveryTime", "delivererName", "deliveryFailedReason", "receiveArea"]
STATUS_COD = {"Coletado": 3, "Recebido no hub": 6, "Expedido no hub": 7, "Recebido no ponto de entrega": 8, "Em rota de entrega": 9,
              "Pedido com anomalia": 11, "Em devolução ao embarcador": 15, "Devolvido pelo ponto": 17, "Recebido na devolução": 18,
              "Pacote armazenado": 29}
NOME_TAREFA = "monitoramento da pontualidade"


def exportar(e, agora, janela, destino, limite_min=45, por_prazo=None, campos=None):
    """Pede a exportação dos pacotes em aberto criados na janela, espera a tarefa e baixa o xlsx."""
    if por_prazo:      # sla_express.py: todos os pacotes cujo prazo cai nestes dias, abertos ou não
        ini, fim = f"{por_prazo[0]} 00:00:00", f"{por_prazo[1]} 23:59:59"
    else:
        ini = (agora - dt.timedelta(days=janela[1])).strftime("%Y-%m-%d 00:00:00")
        fim = (agora - dt.timedelta(days=janela[0])).strftime("%Y-%m-%d 23:59:59")
    antes = {t["id"] for t in e._tarefas()}
    e._post("/admin/orderWaybillTimeRecord/export", {
        "startTime": ini, "endTime": fim, "waybillNumberList": [], "scanOrderNumberList": [], "collectBagNumberList": [],
        "transitBagNumberList": [], "orderNumberList": [], "timeType": 12 if por_prazo else 1, "siteBusinessModel": None, "providerType": 1,
        "customerType": 1, "stateType": 0, "stateList": UFS, "waybillStatus": [] if por_prazo else ABERTOS, "customerIds": [], "customerChannelList": [],
        "isTimeOut": -1, "merchantCodeList": [], "regionId": "", "queryFields": campos or CAMPOS_HUB, "exportType": "CSV"}, timeout=300)
    t0, meu, tarefa = time.time(), None, None
    while time.time() - t0 < limite_min * 60:
        time.sleep(15)
        try:
            tarefas = e._tarefas()
        except SessaoExpirada:
            raise
        except Exception as ex:
            log(f"lista de tarefas falhou ({str(ex)[:60]}), tentando de novo")
            continue
        if meu is None:   # a minha é a 1ª nova desta tela
            novas = sorted(t["id"] for t in tarefas if t["id"] not in antes and NOME_TAREFA in (t.get("fileName") or ""))
            meu = novas[0] if novas else None
        tarefa = next((t for t in tarefas if t["id"] == meu), None)
        if tarefa and tarefa["status"] not in (0, 1):
            break
    if not tarefa or tarefa.get("isFailed") or tarefa.get("status") != 2:
        raise RuntimeError(f"exportação de {ini[:10]} a {fim[:10]} não terminou: {tarefa and (tarefa.get('status'), tarefa.get('failedMessage'))}")
    for _ in range(5):   # o link pode demorar uns segundos depois do status 2
        url = e.link_tarefa(tarefa)
        if url:
            break
        time.sleep(10)
    else:
        raise RuntimeError("exportação pronta, mas sem link para baixar")
    with requests.get(url, timeout=600, stream=True) as r:   # sem o token: o link já é assinado
        r.raise_for_status()
        with open(destino, "wb") as f:
            for b in r.iter_content(1 << 20):
                f.write(b)
    log(f"exportação {ini[:10]} a {fim[:10]}: {tarefa.get('successCount')} de {tarefa.get('estimateCount')} pacotes em {round((time.time() - t0) / 60, 1)} min")
    return int(tarefa.get("successCount") or 0)


def ler_export(arq, esperado=None, pedidos=None):
    """xlsx -> lista de dicionários com os mesmos campos que a consulta devolvia."""
    import openpyxl
    wb = openpyxl.load_workbook(arq, read_only=True)
    out = []
    for ws in wb.worksheets:
        ws.reset_dimensions()
        it = ws.iter_rows(values_only=True)
        bruto = [str(c or "").replace("（", "(").replace("）", ")") for c in next(it, [])]
        cab = [c.split("(", 1)[-1].rstrip(")").strip() for c in bruto]
        campos = [COLUNAS.get(c) or next((k for k, v in COL_EXTRA.items() if z.split("(", 1)[0].strip() == v[0] or c == v[1]), None) for c, z in zip(cab, bruto)]
        falta = (set(COLUNAS.values()) & set(pedidos or COLUNAS.values())) - set(campos)
        sem = set(pedidos or CAMPOS_HUB) - set(campos) - falta
        if sem:
            log(f"AVISO: o arquivo veio sem {sorted(sem)}; colunas: {cab}")
        if falta:
            raise RuntimeError(f"exportação sem as colunas {sorted(falta)} (vieram: {cab})")
        for l in it:
            p = {k: (str(v).strip() or None) if v is not None else None for k, v in zip(campos, l) if k}
            if not p.get("waybillNumber"):
                continue
            p["waybillStatus"] = STATUS_COD.get(p.get("status"))
            txt = p.pop("lastTrackContent", None) or ""
            p["lastTrackStatus"] = "warehouse_pack" if "unitizado" in txt else None
            m = RX_LACRE.search(txt)
            p["_prox"] = m.group(1).upper() if m else None      # lacrado num caminhão com destino a este site
            out.append(p)
    wb.close()
    if esperado and len(out) < 0.98 * esperado:
        raise RuntimeError(f"arquivo incompleto: {len(out)} de {esperado} pacotes")
    return out


def pacotes_abertos(e, agora):
    prontos = [a for a in os.environ.get("HUB_ARQUIVOS", "").split(";") if a]   # teste com exportações já baixadas
    if prontos:
        return [p for a in prontos for p in ler_export(a)]
    out = []
    with tempfile.TemporaryDirectory() as tmp:
        for i, jan in enumerate(JANELAS):
            arq = os.path.join(os.environ.get("HUB_GUARDAR") or tmp, f"abertos_{i}.xlsx")
            n = exportar(e, agora, jan, arq)
            out += ler_export(arq, n)
    desconhecidos = {p["status"] for p in out if p["waybillStatus"] is None}
    if desconhecidos:
        log(f"AVISO: status sem código: {sorted(map(str, desconhecidos))}")
    return out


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


def bairro(p):
    x = unicodedata.normalize("NFD", str(p.get("receiveArea") or ""))
    return " ".join("".join(c for c in x if unicodedata.category(c) != "Mn").upper().split())[:40] or "N/D"


def embarcador(p):
    return str(p.get("channel") or p.get("customerName") or "–").upper()


def sem_bipe_colunas(lista, agora):
    """28/12 (Dash Master): todas as AJ sem bipe ha 3+ dias, em colunas e com dicionario, para o arquivo ficar leve."""
    dic, col = {k: [] for k in ("r", "e", "c", "b", "m")}, {k: [] for k in ("w", "r", "e", "c", "b", "m", "u", "d", "p", "v")}
    pos = {k: {} for k in dic}

    def cod(k, v):
        v = str(v or "")
        if v not in pos[k]:
            pos[k][v] = len(dic[k])
            dic[k].append(v)
        return pos[k][v]

    for w, resp, _, etapa, cli, base, ult, dias, prazo, classe, cidade, _ in lista:
        for k, v in (("r", resp), ("e", etapa), ("c", cli), ("b", base), ("m", cidade)):
            col[k].append(cod(k, v))
        col["w"].append(w)
        col["u"].append(str(ult or "")[:16])
        col["d"].append(dias)
        col["p"].append(prazo)
        col["v"].append(1 if classe == "vencido" else 0)
    return {"gerado": agora.strftime("%d/%m/%Y %H:%M"), "n": len(lista), "dic": dic, "col": col}


NA_BASE = (8, 9, 11, 29)     # recebido na base, em rota, com problema, armazenado


def ultimo_local(p):
    """29/12 (Gisele): onde foi o último bipe. A interceptação é marcada num ponto de teste com nome em chinês: aí o local físico não aparece."""
    s = str(p.get("lastTrackSiteName") or "").strip().upper()
    return s if s.isascii() else "INTERCEPTADO"


def bases_colunas(abertos, agora):
    """28/12 (Gisele: "foca no Express"): tudo o que está na mão das bases agora. Em colunas e com dicionário; datas em dias até hoje."""
    hoje = agora.date()
    dic, pos = {k: [] for k in "bucmtfnr"}, {k: {} for k in "bucmtfnr"}
    col = {k: [] for k in ("w", "b", "u", "c", "m", "s", "a", "p", "l", "t", "f", "g", "n", "r")}

    def cod(k, v):
        v = str(v or "").strip()
        if v not in pos[k]:
            pos[k][v] = len(dic[k])
            dic[k].append(v)
        return pos[k][v]

    def dias(x):
        x = _dt(x)
        return (hoje - x.date()).days if x else None

    vindo = {}
    for p in abertos:
        st, base = p.get("waybillStatus"), str(p.get("preDeliverStationName") or "SEM BASE").upper()
        if st == 7 and p.get("_prox") and "-W-" in p["_prox"]:      # lacrado no caminhão a caminho da base
            v = vindo.setdefault(p["_prox"], [0, 0])
            v[0] += 1
            v[1] += (dias(p.get("lastTrackTime")) or 0) >= 2        # saiu há 2 dias ou mais e a base não bipou
        if st not in NA_BASE:
            continue
        chegou = dias(p.get("dispatchReceiptTime"))
        for k, v in (("w", p["waybillNumber"]), ("b", cod("b", base)), ("u", cod("u", p.get("receiveState"))), ("c", cod("c", embarcador(p))),
                     ("m", cod("m", p.get("receiveCity"))), ("s", st), ("a", chegou), ("p", dias(p.get("customerAgingEndTime"))), ("l", dias(p.get("lastTrackTime"))),
                     ("t", cod("t", p.get("delivererName"))), ("f", cod("f", (p.get("deliveryFailedReason") or "")[:60])), ("g", 1 if p.get("startDeliveryTime") else 0),
                     ("n", cod("n", bairro(p))), ("r", cod("r", ultimo_local(p)))):
            col[k].append(v)
    return {"gerado": agora.strftime("%d/%m/%Y %H:%M"), "hoje": hoje.isoformat(), "n": len(col["w"]), "dic": dic, "col": col, "vindo": [[k] + v for k, v in vindo.items()]}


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
            if p.get("_prox"):
                return p["_prox"]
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
        cli = embarcador(p)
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
            "lista": enxuta, "_tudo": sem_bipe_colunas(lista, agora)}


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
            erros.append([tipo, p["waybillNumber"], hub, base, uf_end, p.get("receiveCity"), (p.get("customerAgingEndTime") or "")[:10], p["_c"], p["_ch"], embarcador(p), bairro(p)])
        if p["_sb"] is not None and p["_sb"] >= LIM_PARADO:
            parados.append([p["waybillNumber"], hub, base, p.get("lastTrackTime"), p["_sb"], "ensacado" if p["_ens"] else "não separado",
                            (p.get("customerAgingEndTime") or "")[:10], p["_c"], p.get("receiveCity"), embarcador(p), bairro(p)])
        grupos.setdefault((hub, base), []).append(p)

    COLS = ["hub", "base", "uf", "total", "vencido", "hoje", "amanha", "semana", "depois", "sem_prazo",
            "chegada_mais_antiga", "horas_max", "horas_media", "prazo_mais_proximo",
            "venc_chegou", "venc_no_hub", "ensacados", "parados", "erros", "acima_24h", "acima_48h"]
    resumo, resumo_emb, resumo_loc, listas = [], [], [], {}
    ordem_fefo = {"vencido": 0, "hoje": 1, "amanha": 2, "semana": 3, "depois": 4, "sem_prazo": 5}

    def numeros(hub, base, L):   # uma linha com as colunas COLS
        hs = [p["_h"] for p in L if p["_h"] is not None]
        cont = {k: 0 for k in ordem_fefo}
        for p in L:
            cont[p["_c"]] += 1
        chegadas = sorted(p["_ch"] for p in L if p.get("_ch"))
        prazos = sorted(p["customerAgingEndTime"] for p in L if p.get("customerAgingEndTime"))
        return [hub, base, base[:2] if base != "SEM BASE" else hub[:2], len(L), cont["vencido"], cont["hoje"],
                       cont["amanha"], cont["semana"], cont["depois"], cont["sem_prazo"],
                       chegadas[0] if chegadas else None, max(hs) if hs else None,
                       round(sum(hs) / len(hs), 1) if hs else None, prazos[0] if prazos else None,
                       sum(p["_ov"] == "chegou_vencido" for p in L), sum(p["_ov"] == "venceu_no_hub" for p in L),
                       sum(p["_ens"] for p in L), sum((p["_sb"] or 0) >= LIM_PARADO for p in L), sum(bool(p["_err"]) for p in L),
                       sum(h > PRAZO_EXPED for h in hs), sum(h > 2 * PRAZO_EXPED for h in hs)]

    for (hub, base), L in grupos.items():
        resumo.append(numeros(hub, base, L))
        por_emb, por_loc = {}, {}
        for p in L:
            por_emb.setdefault(embarcador(p), []).append(p)
            por_loc.setdefault((embarcador(p), str(p.get("receiveCity") or "").upper(), bairro(p)), []).append(p)
        resumo_emb += [[emb] + numeros(hub, base, l) for emb, l in por_emb.items()]
        resumo_loc += [list(k) + numeros(hub, base, l) for k, l in por_loc.items()]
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
                                    p.get("lastTrackTime"), p["_sb"], 1 if p["_ens"] else 0, p["_ov"], embarcador(p), bairro(p)] for p in uniao]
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
    # 24/12: a exportação não traz a placa; ela vem do caminhão da mesma rota lacrado na mesma hora (até 10 min)
    lacres = {}
    for c in cams:
        x = _dt(c.get("sealVehicleTime"))
        if x and c.get("vehicleNumber"):
            lacres.setdefault((str(c.get("loadSiteName") or "").upper(), str(c.get("nextSiteName") or "").upper()), []).append((x, c["vehicleNumber"]))
    def placa(orig, hub, quando):
        x = _dt(quando)
        perto = min(((abs((x - q).total_seconds()), v) for q, v in lacres.get((orig, hub), [])), default=None) if x else None
        return perto[1] if perto and perto[0] <= 600 else "sem placa"
    cheg = {}
    for p in vindo:
        hub, orig = p.get("_prox") or "", str(p.get("lastTrackSiteName") or "").upper()
        if not eh_hub_nosso(hub) or hub == orig:   # só o que já está lacrado num caminhão
            continue
        saiu = p.get("lastTrackTime")
        g = cheg.setdefault((orig, hub, placa(orig, hub, saiu), str(saiu)[:13] + ":00"),
                            {"total": 0, "vencido": 0, "hoje": 0, "amanha": 0, "bases": {}, "embs": {}})
        c = classe(p.get("customerAgingEndTime"))
        g["total"] += 1
        if c in g:
            g[c] += 1
        ge = g["embs"].setdefault(embarcador(p), [0, 0, 0, 0])   # total, vencido, hoje, amanhã
        ge[0] += 1
        if c in ("vencido", "hoje", "amanha"):
            ge[1 + ("vencido", "hoje", "amanha").index(c)] += 1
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
        chegando.append([orig, hub, placa, saiu, prev, round(tm, 1) if tm else None, g["total"], g["vencido"], g["hoje"], g["amanha"], top, g["embs"]])
    chegando.sort(key=lambda x: x[3] or "")

    parados.sort(key=lambda x: -(x[4] or 0))
    ordem_c = {"vencido": 0, "hoje": 1, "amanha": 2, "semana": 3, "depois": 4, "sem_prazo": 5}
    erros_cont = {}
    for x in erros:
        erros_cont[(x[0], x[2])] = erros_cont.get((x[0], x[2]), 0) + 1
    erros.sort(key=lambda x: (x[0], ordem_c.get(x[7], 9), x[6] or "9999"))
    semmov = sem_movimentacao(abertos, agora, classe) if abertos else None
    return {"gerado": agora.strftime("%d/%m/%Y %H:%M"), "hoje": hoje.isoformat(), "total": len(pacs), "semmov": semmov,
            "resumo": {"c": COLS, "d": resumo}, "resumo_emb": {"c": ["emb"] + COLS, "d": resumo_emb},
            "_local": {"c": ["emb", "cidade", "bairro"] + COLS, "d": resumo_loc, "n": len(pacs), "gerado": agora.strftime("%d/%m/%Y %H:%M")},
            "lista_c": ["waybill", "prazo", "chegada_hub", "horas_no_hub", "classe", "cidade", "loja",
                        "ultimo_bipe", "horas_sem_bipe", "ensacado", "origem_venc", "embarcador", "bairro"], "listas": listas,
            "ritmo": {"c": ["hub", "dia", "turno", "entrada", "saida", "cam_in", "cam_out"], "d": ritmo_d},
            "corte": {"c": ["hub", "base", "saidas_3d", "horarios", "proxima", "ultima_saida", "media_pacotes", "estoque", "urgentes", "ensacados", "rota"], "d": corte},
            "parados": {"c": ["waybill", "hub", "base", "ultimo_bipe", "horas_sem_bipe", "situacao", "prazo", "classe", "cidade", "embarcador", "bairro"],
                        "total": len(parados), "d": parados[:3000]},
            "erros": {"c": ["tipo", "waybill", "hub", "base", "uf_endereco", "cidade", "prazo", "classe", "chegada_hub", "embarcador", "bairro"],
                      "total": len(erros), "cont": [[t, h, n] for (t, h), n in sorted(erros_cont.items())], "d": erros[:3000]},
            "chegando": {"c": ["origem", "hub", "placa", "saiu", "previsao", "horas_viagem", "total", "vencido", "hoje", "amanha", "bases", "embs"],
                         "d": chegando, "antigos": [[o, h, n, c] for (o, h), (n, c) in sorted(antigos.items(), key=lambda z: -z[1][0])]}}


def drive():
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    cred = service_account.Credentials.from_service_account_file(os.environ["DRIVE_TOKEN"], scopes=["https://www.googleapis.com/auth/drive"])
    return build("drive", "v3", credentials=cred, cache_discovery=False)


def gravar(obj):
    from googleapiclient.http import MediaIoBaseUpload
    svc = drive()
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
    # arquivos separados: só a Dash Master lê, e só quando abrem a aba
    for nome, tudo in ((ARQ_SEMBIPE, (obj.get("semmov") or {}).pop("_tudo", None)), (ARQ_BASES, obj.pop("_bases", None)), (ARQ_LOCAL, obj.pop("_local", None))):
        if not tudo:
            continue
        try:
            q = f"'{PASTA_SLA}' in parents and name = '{nome}' and trashed = false"
            g = svc.files().list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute()["files"]
            if g:
                if nome == ARQ_LOCAL:      # grande: vai compactado (gzip em base64)
                    tudo = {"n": tudo["n"], "gerado": tudo["gerado"], "z": base64.b64encode(gzip.compress(json.dumps(tudo, ensure_ascii=False, separators=(",", ":")).encode("utf-8"), 9)).decode("ascii")}
                c2 = io.BytesIO(json.dumps(tudo, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
                svc.files().update(fileId=g[0]["id"], media_body=MediaIoBaseUpload(c2, mimetype="application/json"), supportsAllDrives=True).execute()
                log(f"{nome} gravado ({tudo['n']} pacotes, {c2.getbuffer().nbytes // 1024} KB)")
            else:
                log(f"{nome} ainda nao existe (a Dash Master cria)")
        except Exception as ex:
            log(f"{nome}: falhou ({str(ex)[:100]})")
    corpo = io.BytesIO(json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
    svc.files().update(fileId=f[0]["id"], media_body=MediaIoBaseUpload(corpo, mimetype="application/json"),
                       supportsAllDrives=True).execute()
    log(f"{ARQ} gravado ({corpo.getbuffer().nbytes // 1024} KB)")


def main():
    agora = dt.datetime.now(TZ)
    e = Express(session_file=os.environ.get("MANAGE_SESSAO", "MANAGE.json"))
    abertos = pacotes_abertos(e, agora)
    log(f"pacotes em aberto com destino na regional: {len(abertos)}")
    if len(abertos) < 50000:   # normal: 300 a 450 mil
        sys.exit("exportação muito menor que o normal: NADA foi gravado")
    pacs = [p for p in abertos if p.get("waybillStatus") == 6 and eh_hub_nosso(p.get("lastTrackSiteName"))]
    vindo = [p for p in abertos if p.get("waybillStatus") == 7]
    cams = caminhoes(e, agora)
    obj = montar(pacs, agora, vindo, cams, abertos)
    try:
        obj["_bases"] = bases_colunas(abertos, agora)
        log(f"na mão das bases: {obj['_bases']['n']} pacotes")
    except Exception as ex:
        log(f"backlog das bases: falhou ({str(ex)[:120]})")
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
