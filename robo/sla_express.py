# -*- coding: utf-8 -*-
"""
sla_express.py - SLA por BASE direto do EXPRESS (28/12, pedido da Gisele: "foca no Express").

Lê (SÓ LEITURA) a mesma tela do HUB FIFO (Estatística de pontualidade, /admin/orderWaybillTimeRecord), agora pela DATA DO PRAZO
("Horário em que deve ser entregue"): todos os pacotes da regional cujo prazo caiu no dia. Um dia que já passou não muda mais o
"no prazo", então cada dia é lido UMA vez e fica guardado (e relido 1x depois, para atualizar o que ainda estava aberto).
Resultado de cada pacote:
  no prazo ........... entregue até a hora do prazo
  atraso, com a causa (a primeira que explicar):
    1 chegou vencido no HUB da regional   (origem / linha de São Paulo)
    2 chegou vencido na base              (HUB da regional ou caminhão HUB -> base)
    3 a base não saiu para entrega até o prazo
    4 saiu, mas não entregou até o prazo  (insucesso)
Grava _EXPRESS_SLA.json na pasta do SLA (o arquivo é criado pela Dash Master; aqui só atualiza).
"""
import collections
import datetime as dt
import io
import json
import os
import sys
import tempfile
import time

import hub_fifo as H
from API.express_api import Express

ARQ = "_EXPRESS_SLA.json"
CAMPOS = ["waybillNumber", "status", "receiveCity", "receiveState", "channel", "customerName", "preDeliverStationName", "deliverStationName", "delivererName",
          "transferInStorageTime", "transferSiteName", "dispatchReceiptTime", "startDeliveryTime", "deliveredTime", "deliveryFailedReason", "customerAgingEndTime"]
FORA = ("cancel",)                  # pedido cancelado não entra na conta
DEVOL = ("devolu", "devolvido")
MAX_DIAS_RODADA = int(os.environ.get("SLA_DIAS", "8"))   # por rodada, para não pesar no Express
BLOCO = 4                            # dias por exportação


def hora(s):
    return str(s)[:19] if s else ""


def causa(p, prazo):
    hub, base, sai = hora(p.get("transferInStorageTime")), hora(p.get("dispatchReceiptTime")), hora(p.get("startDeliveryTime"))
    if hub and hub > prazo:
        return 0
    if not base and not hub:
        return 0
    if not base or base > prazo:
        return 1
    if not sai or sai > prazo:
        return 2
    return 3


def resumir(pacs):
    """dia -> linhas por base x embarcador; mês -> por cidade, motorista e HUB."""
    dias, cid, mot, mtv = collections.defaultdict(lambda: [0] * 9), collections.defaultdict(lambda: [0] * 4), collections.defaultdict(lambda: [0] * 4), collections.Counter()
    for p in pacs:
        st = str(p.get("status") or "").lower()
        prazo = hora(p.get("customerAgingEndTime"))
        if not prazo or any(x in st for x in FORA):
            continue
        dia, ent = prazo[:10], hora(p.get("deliveredTime"))
        base = str(p.get("deliverStationName") or p.get("preDeliverStationName") or "SEM BASE").upper()
        ok = bool(ent) and ent <= prazo
        a = dias[(dia, base, H.embarcador(p))]
        a[0] += 1
        c = None
        if ok:
            a[1] += 1
        else:
            c = causa(p, prazo)
            a[2 + c] += 1
            if ent:
                a[6] += 1                                   # entregue com atraso
            elif any(x in st for x in DEVOL):
                a[7] += 1                                   # virou devolução
            else:
                a[8] += 1                                   # ainda aberto
            if c == 3 and p.get("deliveryFailedReason"):
                mtv[(dia, base, str(p["deliveryFailedReason"])[:60])] += 1
        for d, k in ((cid, str(p.get("receiveCity") or "").upper()), (mot, p.get("delivererName"))):
            if k:
                b = d[(dia, base, str(k).strip())]
                b[0] += 1
                b[1] += ok
                b[2] += c in (2, 3)
                b[3] += c in (0, 1)
    return dias, cid, mot, mtv


def juntar(D, novo, corte, ok):
    """Troca os dias relidos e guarda tudo com dicionário (número no lugar do nome), para o arquivo ficar leve."""
    velho, dic, pos = D.get("dic") or {}, {k: [] for k in ("dia", "base", "dia_x", "cid_x", "mot_x", "mtv_x")}, {}

    def cod(k, v):
        p = pos.setdefault(k, {})
        if v not in p:
            p[v] = len(dic[k])
            dic[k].append(v)
        return p[v]

    for k in novo:
        L = [[velho["dia"][x[0]], velho["base"][x[1]], velho[k + "_x"][x[2]]] + x[3:] for x in (D.get(k) or [])]
        L = [x for x in L if x[0] >= corte and x[0] not in ok] + novo[k]
        D[k] = [[cod("dia", x[0]), cod("base", x[1]), cod(k + "_x", x[2])] + x[3:] for x in L]
    D["dic"] = dic


def main():
    from googleapiclient.http import MediaIoBaseUpload
    agora = dt.datetime.now(H.TZ)
    svc = H.drive()
    f = svc.files().list(q=f"'{H.PASTA_SLA}' in parents and name = '{ARQ}' and trashed = false", fields="files(id)", supportsAllDrives=True,
                         includeItemsFromAllDrives=True).execute()["files"]
    if not f:
        sys.exit(f"{ARQ} ainda não existe (a Dash Master cria): nada a fazer")
    try:
        D = json.loads(svc.files().get_media(fileId=f[0]["id"], supportsAllDrives=True).execute().decode("utf-8") or "{}")
    except Exception as ex:
        sys.exit(f"não consegui ler o que já estava guardado ({str(ex)[:80]}): NADA foi gravado")
    lidos = D.get("lidos") or {}
    hoje = agora.date()
    ini = (hoje.replace(day=1) - dt.timedelta(days=1)).replace(day=1) if hoje.day <= 5 else hoje.replace(day=1)
    falta = []
    d = hoje - dt.timedelta(days=1)
    while d >= ini:
        v = lidos.get(d.isoformat())
        if not v or (v < 2 and (hoje - d).days >= 4):      # 1ª leitura no dia seguinte; a 2ª depois de 4 dias
            falta.append(d)
        d -= dt.timedelta(days=1)
    falta = falta[:MAX_DIAS_RODADA]
    if not falta:
        H.log("SLA do Express: todos os dias já lidos")
        return
    blocos = []
    for d in sorted(falta):
        if blocos and (d - blocos[-1][-1]).days == 1 and len(blocos[-1]) < BLOCO:
            blocos[-1].append(d)
        else:
            blocos.append([d])
    e = Express(session_file=os.environ.get("MANAGE_SESSAO", "MANAGE.json"))
    novo, ok = {k: [] for k in ("dia", "cid", "mot", "mtv")}, set()
    for b in blocos[::-1]:
        try:
            with tempfile.TemporaryDirectory() as tmp:
                arq = os.path.join(tmp, "sla.xlsx")
                n = H.exportar(e, agora, None, arq, limite_min=20, por_prazo=(b[0], b[-1]), campos=CAMPOS)
                pacs = H.ler_export(arq, n, CAMPOS)
            if len(pacs) < 2000 * len(b):
                raise RuntimeError(f"só {len(pacs)} pacotes")
            r = resumir(pacs)
            for k, x in zip(("dia", "cid", "mot", "mtv"), r):
                novo[k] += [list(c) + (v if isinstance(v, list) else [v]) for c, v in x.items()]
            ok |= {x.isoformat() for x in b}
        except H.SessaoExpirada:
            raise
        except Exception as ex:
            H.log(f"SLA {b[0]} a {b[-1]}: falhou ({str(ex)[:120]})")
    if not ok:
        sys.exit("nenhum dia lido: NADA foi gravado")
    corte = ini.isoformat()
    juntar(D, novo, corte, ok)
    D["lidos"] = {k: v for k, v in lidos.items() if k >= corte}
    for x in ok:
        D["lidos"][x] = 2 if (hoje - dt.date.fromisoformat(x)).days >= 4 else 1
    D.update(gerado=agora.strftime("%d/%m/%Y %H:%M"), c=["dia", "base", "embarcador", "prazo", "no_prazo", "hub_vencido", "base_vencida", "nao_saiu", "insucesso", "entregue_atraso", "devolucao", "aberto"])
    corpo = io.BytesIO(json.dumps(D, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
    # 01/01: as exportações levam ~25 min e a conexão aberta no começo já caiu ("Broken pipe"): grava com conexão nova, até 3 vezes
    for vez in range(3):
        try:
            corpo.seek(0)
            H.drive().files().update(fileId=f[0]["id"], media_body=MediaIoBaseUpload(corpo, mimetype="application/json"), supportsAllDrives=True).execute()
            break
        except Exception as ex:
            H.log(f"gravação {vez + 1} de 3 falhou: {str(ex)[:100]}")
            if vez == 2:
                raise
            time.sleep(10)
    H.log(f"{ARQ} gravado: {len(ok)} dia(s) novos, {len(D['lidos'])} no total, {corpo.getbuffer().nbytes // 1024} KB")


if __name__ == "__main__":
    main()
