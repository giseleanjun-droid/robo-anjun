# -*- coding: utf-8 -*-
"""
devolucao.py - MONITOR DE DEVOLUÇÃO das bases (roda no GitHub, 1x por dia de manhã, ou no notebook).

1) Exporta do Express ("Logística pedidos todos exportar" = /admin/order/waybillExportAll) os pacotes EM BASE
   (Recebido no ponto / Em rota / Pedido com anomalia) das UFs da regional.
2) Regra (Gisele, 12/12):  Ponto de entrada = quem RECEBEU · Ponto de pré-entrega = quem DEVE entregar.
     1º 🟣 INTERCEPTADO (Causa do problema = package_intercepted)      -> devolver HOJE (prioridade)
     2º 🔄 NÃO PERTENCE À BASE (entrada ≠ pré-entrega)                  -> devolver até amanhã
     3º 🔴 VENCIDO (20+ dias na base: é quando o Controle de Perdas lança "Prazo excedido pela base de entrega")
     4º 🟠 7+ dias na base / avariado-retorno                           -> devolver em até 2 dias (senão vira extravio)
   Fora da lista: perda já lançada (Controle de Perdas do mês atual e do anterior, ou "Perda confirmada" no Express).
3) CONTROLE: todo pacote que já entrou na lista fica no histórico. Quem saiu da base tem o rastreio consultado
   (/admin/track/{AJ}) para saber: devolvido pela base e NÃO chegou no HUB (🚨 cobrar HUB) · recebido no HUB ·
   chegou na base correta · entregue.
   29/12 (Gisele, caso GO-W-D037): depois do HUB o pacote continua sendo acompanhado (parado no HUB, HUB enviou, voltou para a
   mesma base, foi para outra base errada). E a lista passa a cobrar quem fez o ÚLTIMO BIPE, mesmo sem ter dado entrada; a aba
   📍 EM OUTRO LUGAR diz à base dona onde foi parar o pacote dela (fonte: _EXPRESS_BASES.json do robô do HUB + consulta em lote).
4) Grava tudo na planilha GERAL e PRIVADA "Devolução de pacotes - bases" (pasta do SLA, criada 1x pela Gisele; a
   conta de serviço só atualiza). As bases NÃO veem essa planilha: o bases.py (robo-whatsapp) põe na planilha de
   cada base só as linhas dela (aba 🚨 DEVOLUÇÃO URGENTE), e o aviso.py manda a aba 📲 MENSAGENS nos grupos.

Variáveis: DRIVE_TOKEN (conta de serviço), MANAGE_SESSAO (sessão do Express), PASTA_SLA, UFS_DEVOLUCAO.
"""
import concurrent.futures as cf
import datetime as dt
import io
import json
import os
import re
import sys
import tempfile
import time
from pathlib import Path

import pandas as pd
import requests

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
from API import express_api  # noqa: E402

PASTA_SLA = os.environ.get("PASTA_SLA", "1TbyGzripz0UWUOeLjuy0qbyVToOt3uyi")
NOME_PLANILHA = os.environ.get("AVISO_PLANILHA", "Devolução de pacotes - bases")
UFS = os.environ.get("UFS_DEVOLUCAO", "GO DF TO MS MT AC RO").split()
# 30/12 (Gisele): dash e planilhas de devolução continuam atualizando para TODOS os estados (ela reporta à diretoria); só as MENSAGENS
# ficaram em GO, DF e TO (aviso.py). UFS_BASES_DEVOLUCAO permite limitar a conferência, se um dia for preciso.
UFS_BASE = os.environ.get("UFS_BASES_DEVOLUCAO", " ".join(UFS)).split()
# 31/12 (Gisele): "vai fazendo devagarzinho". De madrugada há tempo: menos consultas ao mesmo tempo no Express
PARALELO = int(os.environ.get("DEVOL_PARALELO") or (4 if dt.datetime.now().hour < 7 else 6))
PAUSADO = "⏸️ Sem acompanhamento"
_FORA = [u for u in UFS if u not in UFS_BASE]
AVISO_PARADOS = f" · {', '.join(_FORA)} sem acompanhamento" if _FORA else ""
DIAS_CRIACAO = int(os.environ.get("DIAS_CRIACAO_DEVOLUCAO", "75"))
STATUS_EM_BASE = [8, 9, 11]   # Recebido no ponto de entrega / Em rota de entrega / Pedido com anomalia
DIAS_COBRAR_HUB = 2           # devolvido pela base há 2+ dias sem bipe de chegada no HUB -> cobrar o HUB
FINAIS = ("✅ Entregue", "🏠 Chegou na base correta", "🔁 Pré-entrega mudou", "📮")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PLANILHA = "application/vnd.google-apps.spreadsheet"


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


# ------------------------------------------------------------------ Express
def exportar_em_base(e, destino):
    """Dispara a exportação dos pacotes em base e baixa o xlsx quando a tarefa terminar (até 90 min)."""
    hoje = dt.date.today()
    ini = f"{hoje - dt.timedelta(days=DIAS_CRIACAO)} 00:00:00"
    fim = f"{hoje} 23:59:59"
    antes = {t["id"] for t in e._tarefas()}
    reusar = int(os.environ.get("DEVOL_TAREFA_ID") or 0) or None   # reaproveita uma exportação já pedida (ex.: presa na fila)
    if reusar:
        log(f"reaproveitando a exportação {reusar}")
    else:
      e._post("/admin/order/waybillExportAll", {
        "customerIds": [], "customerChannelList": [], "waybillStatus": STATUS_EM_BASE, "receiveStateList": UFS,
        "createStartTime": ini, "createEndTime": fim, "numList": [], "numList01": ini, "numList02": fim,
        "waybillNumbers": [], "dataType": 1, "isOriginalReturn": None, "type": "CSV", "sourceType": 2,
        "operator": os.environ.get("EXPRESS_OPERADOR", "gfbfreitas"), "operatorId": int(os.environ.get("EXPRESS_OPERADOR_ID", "12382"))}, timeout=300)
      log(f"exportação pedida: {' '.join(UFS)} · criados de {ini[:10]} a {fim[:10]}")
    limite = time.time() + 100 * 60
    tarefa, meu_id = None, reusar
    while time.time() < limite:
        time.sleep(60)
        try:
            tarefas = e._tarefas()
        except Exception as ex:   # a API às vezes derruba a conexão: tenta de novo no próximo minuto
            log("lista de tarefas falhou, tentando de novo:", str(ex)[:80])
            continue
        if meu_id is None:
            # a MINHA tarefa é a 1ª nova de "pedidos todos exportar" que aparece depois do pedido (a mais antiga das novas).
            # Outras exportações da mesma conta (Painel HUB, a Gisele) podem aparecer depois: o id fica preso nesta.
            novas = sorted((t for t in tarefas if t["id"] not in antes and "pedidos todos" in (t.get("fileName") or "")), key=lambda t: t["id"])
            if not novas:
                continue
            meu_id = novas[0]["id"]
        tarefa = next((t for t in tarefas if t["id"] == meu_id), None)
        if not tarefa:
            continue
        log(f"exportação {meu_id}: {tarefa.get('successCount')} de {tarefa.get('estimateCount')} · fila {tarefa.get('queueCount')}")
        if tarefa["status"] not in (0, 1):   # 0 = na fila do Express (queueCount), 1 = gerando
            break
    url = None
    for _ in range(5):   # o link pode demorar uns segundos para sair depois do status 2
        url = tarefa and e.link_tarefa(tarefa)
        if url or not tarefa or tarefa.get("status") != 2:
            break
        time.sleep(30)
    if not url:
        raise RuntimeError(f"exportação do Express não terminou: {tarefa}")
    r = requests.get(url, timeout=900)   # link assinado do COS: sem o cabeçalho do Express
    r.raise_for_status()
    Path(destino).write_bytes(r.content)
    return destino


def rastreio(e, wb):
    for n in range(4):
        try:
            j = e.http.get(express_api.BASE_URL + "/admin/track/" + wb, timeout=60).json()
            if j.get("code") == 200:
                return j.get("data") or []
            if "login" in str(j.get("msg", "")).lower():
                raise express_api.SessaoExpirada(j.get("msg"))
        except express_api.SessaoExpirada:
            raise
        except Exception:
            pass
        time.sleep(2 * (n + 1))
    return None


def eh_hub(site):
    # bases: XX-W-...; HUB/centro de distribuição: GO-74, DF-71... ("ANJUN" = sistema; nome chinês = ponto de teste da interceptação)
    return bool(site) and site.isascii() and "-W-" not in site and site.upper() != "ANJUN"


def chegou_no_hub(x):
    """Bipe FÍSICO de chegada no HUB (não conta 'veículo bloqueado' do sistema nem marca de interceptação)."""
    st = x.get("status") or ""
    return eh_hub(x.get("siteName")) and any(k in st for k in ("chegou ao Centro", "desbloqueado", "unitizado", "recebido"))


def situacao_rastreio(ev, base):
    """Eventos do /track (mais novo primeiro) -> (situação, data, detalhe)."""
    if not ev:
        return "❔ Sem rastreio", "", ""
    for x in ev:
        if "assinado" in (x.get("status") or "").lower():
            return "✅ Entregue", x.get("dateTime", ""), f"{x.get('siteName')}: {x.get('status', '')[:60]}"
    # devolução da base: "saiu de [BASE] e foi devolvido ao centro de trânsito" / "saiu do centro de transbordo [BASE] e foi enviado para [HUB]"
    i_dev = None
    for i, x in enumerate(ev):
        st = x.get("status") or ""
        if x.get("siteName") == base and ("devolvido ao centro" in st or ("saiu do centro de transbordo" in st and "enviado para" in st)):
            i_dev = i
            break
    if i_dev is None:
        u = ev[0]
        return "❔ Saiu da lista (ver rastreio)", u.get("dateTime", ""), f"{u.get('siteName')}: {(u.get('status') or '')[:70]}"
    dev = ev[i_dev]
    depois = ev[:i_dev]   # eventos mais novos que a devolução
    for x in reversed(depois):   # do mais antigo para o mais novo
        if chegou_no_hub(x):
            outra = next((y for y in depois if "recebido pelo ponto" in (y.get("status") or "") and y.get("siteName") != base), None)
            if outra:
                return "🏠 Chegou na base correta", outra.get("dateTime", ""), f"{outra.get('siteName')}"
            return "📥 Recebido no HUB", x.get("dateTime", ""), f"{x.get('siteName')}: {(x.get('status') or '')[:60]}"
    return "🚚 Devolvido pela base · não chegou no HUB", dev.get("dateTime", ""), (dev.get("status") or "")[:90]


LOGIN_RE = re.compile(r"(?:Digitalizar pessoas|Entregador)\[([^\]]+)\]")
SAIDA = ("saiu de [", "devolvido ao centro", "saiu do centro de transbordo")


def _marca_sistema(x, base):
    """Evento que NÃO é movimento físico: interceptação lançada pelo sistema num 'ponto de teste' (nome chinês / sem ponto)."""
    s, st = x.get("siteName"), (x.get("status") or "").lower()
    return s != base and (not s or not s.isascii() or "intercept" in st)


def conferir_na_base(ev, base):
    """Rastreio -> (está fisicamente na base?, motivo se não, último login que mexeu na base, quando)."""
    if not ev:
        return True, "", "", ""   # sem rastreio: não dá para conferir, mantém na lista
    fis = next((x for x in ev if not _marca_sistema(x, base)), None)
    na_base = [x for x in ev if x.get("siteName") == base]
    login, quando = "", ""
    for x in na_base:
        m = LOGIN_RE.search(x.get("status") or "")
        if m:
            login, quando = m.group(1).strip(), x.get("dateTime", "")
            break
    if fis is None:
        return True, "", login, quando
    st = fis.get("status") or ""
    if fis.get("siteName") != base:
        return False, f"rastreio: está em {fis.get('siteName')}", login, quando
    if any(k in st for k in SAIDA):
        return False, "rastreio: base já devolveu", login, quando
    return True, "", login, quando


def confirmar_lista(A, B, e):
    """Confere no rastreio cada pacote da lista: tira quem não está mais na base e põe o último login."""
    todos = pd.concat([A[["Número do Waybill", "Ponto de entrada"]], B[["Número do Waybill", "Ponto de entrada"]]]).drop_duplicates("Número do Waybill")
    res = {}
    def um(a):
        return a[0], conferir_na_base(rastreio(e, a[0]), a[1])
    with cf.ThreadPoolExecutor(max_workers=PARALELO) as ex:
        for wb, r in ex.map(um, zip(todos["Número do Waybill"], todos["Ponto de entrada"])):
            res[wb] = r
    fora = pd.Series({wb: r[1] for wb, r in res.items() if not r[0]}, dtype=str)
    log(f"conferência no rastreio: {len(res)} pacotes · {len(fora)} saíram (não estão mais na base) {fora.value_counts().head(5).to_dict()}")
    def aplica(D):
        D = D[~D["Número do Waybill"].isin(fora.index)].copy()
        D["Último login"] = D["Número do Waybill"].map(lambda w: res.get(w, (0, 0, ""))[2])
        D["Último movimento na base"] = D["Número do Waybill"].map(lambda w: res.get(w, (0, 0, "", ""))[3])
        return D
    return aplica(A), aplica(B)


# ---- data de chegada na base (estadia atual), guardada dia a dia na aba 🗂 CHEGADA
def datas_chegada(df, hist):
    """Status 'Recebido no ponto' = a hora do status é a chegada. Em rota / anomalia: a hora do status muda a cada tentativa,
    então vale a 1ª vez que o robô viu o pacote nessa base (aba 🗂 CHEGADA); pacote novo na lista = hora do status."""
    chave = df["Número do Waybill"].astype(str) + "|" + df["Ponto de entrada"].fillna("")
    h = {}
    if len(hist) and {"AJ", "Base", "Chegou em"} <= set(hist.columns):
        h = dict(zip(hist["AJ"].astype(str) + "|" + hist["Base"].astype(str), hist["Chegou em"].astype(str)))
    st = df["hora do status mais recente"].fillna("")
    receb = df["Status do Pacote"].eq("Recebido no ponto de entrega")
    cheg = [s if r or not h.get(k) else h[k] for k, s, r in zip(chave, st, receb)]
    return pd.Series(cheg, index=df.index)


def _data_track(s):
    return pd.to_datetime(s, format="%d-%m-%Y %H:%M:%S", errors="coerce")


# ------------------------------------------------------------------ regra
def classificar(df, perdas):
    """Export do Express -> (A = não pertence à base, B = devolver por prazo/prioridade)."""
    agora = pd.Timestamp(dt.datetime.now())
    t = lambda c: pd.to_datetime(df[c], format="%d-%m-%Y %H:%M:%S", errors="coerce")
    df = df.copy()
    df["status_hora"] = t("hora do status mais recente")
    if "Chegou na base em" not in df.columns:
        df["Chegou na base em"] = df["hora do status mais recente"]
    df["chegada"] = t("Chegou na base em").fillna(df["status_hora"])
    df["Dias na base"] = (agora - df["chegada"]).dt.days
    df["UF"] = df["Ponto de entrada"].fillna("").str[:2]
    ult = df["Conteúdo da Última Rota"].fillna("")
    causa = df["Causa do problema"].fillna("")
    desc = df["Descrição da causa do problema do pacote"].fillna("")
    devolvido = ult.str.contains("devolvido ao centro|saiu do centro de transbordo|bloqueado em", case=False) | df["Devolvido ou não"].notna()
    perda = desc.str.contains("Perda confirmada", case=False) | df["Número do Waybill"].isin(perdas)
    base = df["UF"].isin(UFS) & df["Status do Pacote"].isin(["Recebido no ponto de entrega", "Em rota de entrega", "Pedido com anomalia"])
    ok = base & ~devolvido & ~perda
    intercept = causa.eq("package_intercepted") | desc.str.contains("interceptado", case=False)
    errado = df["Ponto de entrada"].notna() & df["Ponto de Pré-entrega"].notna() & (df["Ponto de entrada"] != df["Ponto de Pré-entrega"])
    retorno = desc.str.contains("Retorno", case=False)
    d = df["Dias na base"]
    hoje, amanha, lim2 = dt.date.today(), dt.date.today() + dt.timedelta(days=1), dt.date.today() + dt.timedelta(days=2)

    A = df[ok & errado & ~intercept].copy()
    A["Motivo"] = "NÃO PERTENCE À BASE – devolver ao HUB (é da " + A["Ponto de Pré-entrega"] + ")"
    A["Prioridade"] = 2
    A["Devolver até"] = amanha.strftime("%d/%m/%Y")

    B = df[ok & ~(errado & ~intercept) & (intercept | retorno | (d >= 7))].copy()
    m = pd.Series("7+ dias na base – devolver (senão vira extravio)", index=B.index)
    m[retorno.reindex(B.index)] = "Avariado – retorno – devolver"
    m[B["Dias na base"] >= 20] = "VENCIDO (20+ dias na base) – devolver hoje"
    m[intercept.reindex(B.index)] = "INTERCEPTADO – PRIORIDADE – devolver hoje"
    B["Motivo"] = m
    B["Prioridade"] = m.map(lambda s: 1 if s.startswith("INTER") else 3 if s.startswith("VENC") else 4)
    lim = (B["chegada"] + pd.Timedelta(days=19)).dt.date
    B["Devolver até"] = [min(lim2, max(amanha, x)).strftime("%d/%m/%Y") if pd.notna(x) else lim2.strftime("%d/%m/%Y") for x in lim]
    B.loc[B["Prioridade"].isin([1, 3]), "Devolver até"] = hoje.strftime("%d/%m/%Y")
    return A, B


# ------------------------------------------------------------------ Drive
def drive():
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    cred = service_account.Credentials.from_service_account_file(os.environ["DRIVE_TOKEN"], scopes=["https://www.googleapis.com/auth/drive"])
    return build("drive", "v3", credentials=cred, cache_discovery=False)


def achar(svc, nome, pasta=PASTA_SLA, mime=PLANILHA):
    q = f"'{pasta}' in parents and name = '{nome}' and trashed = false and mimeType = '{mime}'"
    f = svc.files().list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute()["files"]
    return f[0]["id"] if f else None


def exportar_xlsx(svc, fid):
    """Baixa a planilha como xlsx. A conexão do Drive cai depois de minutos parada (exportação do Express):
    em erro, abre conexão nova e tenta de novo (15/12 a devolução falhou o dia todo por "Broken pipe" aqui)."""
    from googleapiclient.http import MediaIoBaseDownload
    for tentativa in range(4):
        try:
            buf = io.BytesIO()
            dl = MediaIoBaseDownload(buf, svc.files().export_media(fileId=fid, mimeType=XLSX))
            feito = False
            while not feito:
                _, feito = dl.next_chunk()
            return buf.getvalue()
        except Exception as e:
            if tentativa == 3:
                raise
            print(f"download da planilha falhou ({e}); conexão nova e tentando de novo")
            time.sleep(10 * (tentativa + 1))
            svc = drive()


def ler_abas(svc, fid, nomes):
    x = pd.read_excel(io.BytesIO(exportar_xlsx(svc, fid)), sheet_name=None, dtype=str)
    return {n: x[n].fillna("") if n in x else pd.DataFrame() for n in nomes}


def perdas_lancadas(svc):
    """AJs com perda lançada no Controle de Perdas do mês atual e do anterior (pasta "3. Controle de Perdas")."""
    import evolucao_mensal as ev
    hoje = dt.date.today()
    meses = {hoje.month, (hoje.replace(day=1) - dt.timedelta(days=1)).month}
    out = set()
    for f in ev._filhos(svc, ev.PASTA_PERDAS, f"and mimeType = '{PLANILHA}'"):
        m = re.match(r"\s*(\d+)\s*\.\s*Perdas_", f["name"])
        if m and int(m.group(1)) in meses:
            x = pd.read_excel(io.BytesIO(exportar_xlsx(svc, f["id"])), dtype=str)
            out |= set(ev._col(x, "numerodowaybill").dropna().astype(str).str.strip())
    return out


def links_bases(svc):
    import matriz_nuvem as mn
    return mn.planilhas_das_bases(svc, PASTA_SLA)[0]


# ------------------------------------------------------------------ último bipe: onde foi parar o que não está na base de destino
ARQ_EXPRESS = "_EXPRESS_BASES.json"
NOME_STATUS = {6: "Recebido no hub", 7: "Expedido no hub", 8: "Recebido no ponto de entrega", 9: "Em rota de entrega", 10: "Entregue", 11: "Pedido com anomalia",
               15: "Em devolução ao embarcador", 17: "Devolvido pelo ponto", 18: "Recebido na devolução", 29: "Pacote armazenado"}
CAMPOS_LOTE = ["waybillNumber", "waybillStatus", "lastTrackSiteName", "lastTrackTime", "lastTrackContent", "preDeliverStationName", "receiveCity"]
COLS_OUTRO = ["Base dona (destino)", "Número do Waybill", "Cidade do destinatário", "Tipo", "Onde está (último bipe)", "Último bipe em", "Quem bipou",
              "Status do Pacote", "Último rastreio", "Dias vencido"]
MAX_RASTREIO_OUTRO = 3000
JA_SAIU = re.compile("devolvido ao centro|saiu do centro de transbordo|bloqueado em|unitizado em", re.I)


def eh_base(site):
    return bool(re.match(r"^[A-Z]{2}-W-(?!H)", site or ""))


def consulta_lote(e, wbs):
    """{AJ: situação de agora} em lotes de 1000 (2 por vez: consulta leve, não pesa no Express)."""
    wbs = list(dict.fromkeys(wbs))

    def um(l):
        for t in range(3):
            try:
                r = e._post("/admin/orderWaybillTimeRecord/page", {"params": {"startTime": "", "endTime": "", "waybillNumberList": l,
                    "scanOrderNumberList": [], "collectBagNumberList": [], "transitBagNumberList": [], "orderNumberList": [], "timeType": 1,
                    "siteBusinessModel": None, "providerType": 1, "customerType": 1, "stateType": 0, "stateList": [], "waybillStatus": [],
                    "customerIds": [], "customerChannelList": [], "isTimeOut": -1, "merchantCodeList": [], "regionId": "",
                    "queryFields": CAMPOS_LOTE}, "pageNumber": 1, "pageSize": 1000}, timeout=120) or {}
                return r.get("records") or []
            except express_api.SessaoExpirada:
                raise
            except Exception as ex:
                if t == 2:
                    log("consulta em lote falhou:", type(ex).__name__)
                    return []
                time.sleep(5 * (t + 1))
    out = {}
    with cf.ThreadPoolExecutor(max_workers=2) as ex:
        for L in ex.map(um, [wbs[i:i + 1000] for i in range(0, len(wbs), 1000)]):
            for x in L:
                out[x.get("waybillNumber")] = {k: x.get(k) for k in CAMPOS_LOTE}
    return out


def tipo_lugar(site):
    if site and not site.isascii():
        return "Interceptado"
    return ("Outra base" if site[:2] in UFS else "Base de outro estado") if eh_base(site) else "HUB ou transporte"


def candidatos_fora(ds):
    """AJ que a leitura do Express viu com o último bipe fora da base de destino (em rota fica de fora: está com o motorista)."""
    C, D = ds.get("col") or {}, ds.get("dic") or {}
    if "r" not in C:
        return {}
    out = {}
    for i, w in enumerate(C["w"]):
        d, r = D["b"][C["b"][i]], D["r"][C["r"][i]]
        if C["s"][i] != 9 and r and r != d and d[:2] in UFS and eh_base(d) and (d[:2] in UFS_BASE or r[:2] in UFS_BASE):
            motivo = D["f"][C["f"][i]] if "f" in C else ""
            if not re.match(r"perda confirmada|pacote roubado", motivo, re.I):      # perda já lançada: não há o que devolver
                out[w] = (C["p"][i], motivo)
    return out


def ler_express(svc):
    from googleapiclient.http import MediaIoBaseDownload
    f = svc.files().list(q=f"'{PASTA_SLA}' in parents and name = '{ARQ_EXPRESS}' and trashed = false", fields="files(id)",
                         supportsAllDrives=True, includeItemsFromAllDrives=True).execute()["files"]
    if not f:
        return {}
    buf = io.BytesIO()
    dl = MediaIoBaseDownload(buf, svc.files().get_media(fileId=f[0]["id"], supportsAllDrives=True))
    feito = False
    while not feito:
        _, feito = dl.next_chunk()
    return json.loads(buf.getvalue().decode("utf-8"))


def em_outro_lugar(e, ds, A, B, df, perdas):
    """-> (OUTRO: onde está cada pacote que não está com a base dona, A com os que faltavam cobrar de quem bipou por último)."""
    cand = candidatos_fora(ds)
    if not cand:
        log("em outro lugar: a leitura do Express ainda não trouxe o último bipe; aba vazia nesta rodada")
        return pd.DataFrame(columns=COLS_OUTRO), A
    agora = consulta_lote(e, cand)
    linhas = []
    for w, x in agora.items():
        site, dona = str(x["lastTrackSiteName"] or "").strip().upper(), str(x["preDeliverStationName"] or "").strip().upper()
        st, txt = x["waybillStatus"], x["lastTrackContent"] or ""
        if st not in (8, 11, 29) or not site or site == dona or not eh_base(dona) or w in perdas or "perda confirmada" in txt.lower():
            continue
        linhas.append([dona, w, x["receiveCity"] or "", tipo_lugar(site), site if site.isascii() else "sem local (interceptado pelo sistema)",
                       pd.to_datetime(x["lastTrackTime"], errors="coerce"), "", NOME_STATUS.get(st, str(st)), txt.strip(" ,") + (f", {cand[w][1]}" if st == 11 and cand[w][1] else ""), cand[w][0]])
    O = pd.DataFrame(linhas, columns=COLS_OUTRO)
    # quem bipou: a lista A já tem o login; o resto vem do rastreio (interceptado não tem bipe físico)
    login = {w: l for D in (A, B) if "Último login" in D.columns for w, l in zip(D["Número do Waybill"], D["Último login"]) if l}
    falta = [w for w, t in zip(O["Número do Waybill"], O["Tipo"]) if t != "Interceptado" and w not in login][:MAX_RASTREIO_OUTRO]

    def quem(w):
        ev = rastreio(e, w) or []
        m = next((m for m in (LOGIN_RE.search(x.get("status") or "") for x in ev if (x.get("siteName") or "").isascii()) if m), None)
        return w, m.group(1).strip() if m else ""
    with cf.ThreadPoolExecutor(max_workers=PARALELO) as ex:
        login.update(ex.map(quem, falta))
    O["Quem bipou"] = O["Número do Waybill"].map(login).fillna("")
    # os que faltavam na lista: o último bipe é de uma base nossa e o pacote é de outra
    ja = set(A["Número do Waybill"]) | set(B["Número do Waybill"])
    N = O[O["Tipo"].eq("Outra base") & O["Onde está (último bipe)"].str[:2].isin(UFS_BASE) & ~O["Número do Waybill"].isin(ja) & ~O["Último rastreio"].str.contains(JA_SAIU)]
    m = df.drop_duplicates("Número do Waybill").set_index("Número do Waybill")
    pega = lambda c: N["Número do Waybill"].map(m[c]) if c in m.columns else ""
    quando = N["Último bipe em"].dt.strftime("%d-%m-%Y %H:%M:%S").fillna("")
    novos = pd.DataFrame({
        "Número do Waybill": N["Número do Waybill"], "UF": N["Onde está (último bipe)"].str[:2], "Ponto de entrada": N["Onde está (último bipe)"],
        "Ponto de Pré-entrega": N["Base dona (destino)"], "Status do Pacote": N["Status do Pacote"], "hora do status mais recente": quando,
        "Dias na base": (pd.Timestamp(dt.datetime.now()) - N["Último bipe em"]).dt.days, "Último login": N["Quem bipou"], "Último movimento na base": quando,
        "Conteúdo da Última Rota": N["Último rastreio"], "Nome do Cliente Merchant": pega("Nome do Cliente Merchant"), "Valor declarado": pega("Valor declarado"),
        "Cidade do destinatário": N["Cidade do destinatário"], "Prioridade": 2, "Devolver até": (dt.date.today() + dt.timedelta(days=1)).strftime("%d/%m/%Y"),
        "Motivo": "NÃO PERTENCE À BASE – devolver ao HUB (é da " + N["Base dona (destino)"] + ")"})
    O["Último bipe em"] = O["Último bipe em"].dt.strftime("%d/%m/%Y %H:%M").fillna("")
    O = O.sort_values(["Base dona (destino)", "Tipo", "Onde está (último bipe)", "Número do Waybill"]).reset_index(drop=True)
    log(f"em outro lugar: {len(O)} {O['Tipo'].value_counts().to_dict()} · entraram na lista de quem bipou por último: {len(novos)}")
    return O, pd.concat([A, novos], ignore_index=True)


SEGUE_HUB = ("📥", "🏭", "📤", "↩️", "🔀")     # já passou pelo HUB: continua acompanhado, pela consulta em lote


def acompanhar_hub(ctrl, e):
    """O que o HUB recebeu não some mais do controle: diz se saiu, se está parado ou para onde foi."""
    alvo = ctrl[ctrl["Situação"].astype(str).str.startswith(SEGUE_HUB)]
    agora = consulta_lote(e, alvo["AJ"]) if len(alvo) else {}
    hoje = pd.Timestamp(dt.date.today())
    for i, aj, base in zip(alvo.index, alvo["AJ"], alvo["Base"]):
        x = agora.get(aj)
        if not x:
            continue
        site, dona, st = str(x["lastTrackSiteName"] or "").strip().upper(), str(x["preDeliverStationName"] or "").strip().upper(), x["waybillStatus"]
        q = pd.to_datetime(x["lastTrackTime"], errors="coerce")
        parado = pd.notna(q) and (hoje - q.normalize()).days >= DIAS_COBRAR_HUB
        if st == 10:
            sit = "✅ Entregue"
        elif st in (15, 18):
            sit = "📮 Em devolução ao embarcador"
        elif st == 7:
            sit = "📤 HUB enviou para a base"
        elif eh_base(site) and st in (8, 9, 11, 29):
            sit = "🏠 Chegou na base correta" if site == dona else "↩️ Voltou para a mesma base" if site == base else "🔀 Foi para outra base errada"
        elif eh_base(site) and st == 17:
            sit = "🚚 Devolvido pela base · não chegou no HUB"
        elif not site.isascii():
            sit = "📥 Recebido no HUB"
        else:
            sit = "🏭 Parado no HUB há 2+ dias" if parado else "📥 Recebido no HUB"
        ctrl.at[i, "Situação"] = sit
        ctrl.at[i, "Situação desde"] = q.strftime("%d/%m/%Y") if pd.notna(q) else ""
        ctrl.at[i, "Detalhe do rastreio"] = f"{site if site.isascii() else 'interceptado'}: {(x['lastTrackContent'] or '')[:70]}"
    log(f"depois do HUB: {len(alvo)} acompanhados {ctrl.loc[alvo.index, 'Situação'].value_counts().to_dict()}")
    return ctrl


# ------------------------------------------------------------------ controle / histórico
COLS_CTRL = ["AJ", "UF", "Base", "Motivo", "Prioridade", "Base correta (pré-entrega)", "Último login", "Entrou na lista em", "Última vez na lista",
             "Dias na lista", "Situação", "Situação desde", "Detalhe do rastreio", "Cliente", "Valor declarado"]


def atualizar_controle(ctrl, A, B, e, df=None):
    hoje = dt.date.today().strftime("%d/%m/%Y")
    lista = pd.concat([
        A.assign(Base=A["Ponto de entrada"]), B.assign(Base=B["Ponto de entrada"])])
    lista = lista.sort_values("Prioridade").drop_duplicates("Número do Waybill")
    novo = pd.DataFrame({"AJ": lista["Número do Waybill"], "UF": lista["UF"], "Base": lista["Base"], "Motivo": lista["Motivo"],
                         "Prioridade": lista["Prioridade"].astype(str), "Base correta (pré-entrega)": lista["Ponto de Pré-entrega"],
                         "Último login": lista.get("Último login", ""),
                         "Cliente": lista["Nome do Cliente Merchant"], "Valor declarado": lista["Valor declarado"]})
    ctrl = ctrl.reindex(columns=COLS_CTRL).fillna("") if len(ctrl) else pd.DataFrame(columns=COLS_CTRL)
    ctrl["Situação"] = ctrl["Situação"].astype(str).str.replace("🔁 Base trocou a pré-entrega para ela", "🔁 Pré-entrega mudou para esta base", regex=False)
    ctrl = ctrl.set_index("AJ")
    novo = novo.set_index("AJ")
    for aj, r in novo.iterrows():
        if aj in ctrl.index:
            for c in ("UF", "Base", "Motivo", "Prioridade", "Base correta (pré-entrega)", "Último login", "Cliente", "Valor declarado"):
                ctrl.at[aj, c] = r[c]
        else:
            ctrl.loc[aj] = {**{c: "" for c in COLS_CTRL if c != "AJ"}, **r.to_dict(), "Entrou na lista em": hoje}
        ctrl.at[aj, "Última vez na lista"] = hoje
        if ctrl.at[aj, "Situação"] != "⏳ Pendente na base":
            ctrl.at[aj, "Situação desde"] = hoje
        ctrl.at[aj, "Situação"] = "⏳ Pendente na base"
        ctrl.at[aj, "Detalhe do rastreio"] = ""
    # estado que saiu do acompanhamento: para de consultar e não conta mais como pendente
    st = ctrl["Situação"].astype(str)
    sai = ~ctrl["UF"].astype(str).isin(UFS_BASE) & ~st.str.startswith(FINAIS + (PAUSADO,))
    ctrl.loc[sai, "Detalhe do rastreio"] = "última situação: " + st[sai]
    ctrl.loc[sai, "Situação desde"] = hoje
    ctrl.loc[sai, "Situação"] = f"{PAUSADO} desde {hoje}"
    # quem NÃO está mais na lista de hoje e ainda não tem situação final: consulta o rastreio
    fora = [aj for aj in ctrl.index if aj not in novo.index and ctrl.at[aj, "UF"] in UFS_BASE and not str(ctrl.at[aj, "Situação"]).startswith(FINAIS + SEGUE_HUB)]
    log(f"controle: {len(novo)} na lista hoje · {len(fora)} saíram da lista e serão rastreados")

    def um(aj):
        return aj, rastreio(e, aj)
    # como está o pacote no export de hoje (quem continua em base mas saiu da lista porque a PRÉ-ENTREGA mudou)
    mapa = {}
    if df is not None:
        m = df[df["Status do Pacote"].isin(["Recebido no ponto de entrega", "Em rota de entrega", "Pedido com anomalia"])]
        mapa = dict(zip(m["Número do Waybill"], zip(m["Ponto de entrada"].fillna(""), m["Ponto de Pré-entrega"].fillna(""))))
    with cf.ThreadPoolExecutor(max_workers=PARALELO) as ex:
        for aj, ev in ex.map(um, fora):
            base = ctrl.at[aj, "Base"]
            sit, quando, det = situacao_rastreio(ev, base)
            if sit.startswith("❔") and aj in mapa:
                ent, pre = mapa[aj]
                antes = str(ctrl.at[aj, "Base correta (pré-entrega)"])
                if ent == base and pre == base and antes and antes != base:
                    sit = "🔁 Pré-entrega mudou para esta base (era da " + antes + ")"
                elif ent and ent != base and "-W-" in ent:
                    sit = "🏠 Chegou na base correta"
                    det = f"{ent} (pré-entrega {pre})"
            q = _data_track(quando)
            if sit.startswith("🚚") and pd.notna(q) and (pd.Timestamp.now() - q).days >= DIAS_COBRAR_HUB:
                sit = "🚨 COBRAR HUB · devolvido pela base e não chegou"
            ctrl.at[aj, "Situação"] = sit
            ctrl.at[aj, "Situação desde"] = q.strftime("%d/%m/%Y") if pd.notna(q) else quando
            ctrl.at[aj, "Detalhe do rastreio"] = det
    ctrl = acompanhar_hub(ctrl.reset_index(), e)
    ent = pd.to_datetime(ctrl["Entrou na lista em"], format="%d/%m/%Y", errors="coerce")
    ctrl["Dias na lista"] = (pd.Timestamp(dt.date.today()) - ent).dt.days.fillna(0).astype(int).astype(str)
    return ctrl[COLS_CTRL]


def linha_evolucao(ctrl):
    s = ctrl["Situação"].astype(str)
    pend = ctrl[s == "⏳ Pendente na base"]
    mot = pend["Motivo"].astype(str)
    return {"Data": dt.datetime.now().strftime("%d/%m/%Y"), "Hora": dt.datetime.now().strftime("%H:%M"),
            "Pendentes na base": len(pend),
            "Interceptados": int(mot.str.startswith("INTER").sum()), "Não pertence à base": int(mot.str.startswith("NÃO").sum()),
            "Vencidos 20+": int(mot.str.startswith("VENC").sum()), "7+ dias / avariado": int(mot.str.startswith(("7+", "Avariado")).sum()),
            "Devolvidos · a caminho do HUB": int(s.str.startswith("🚚").sum()), "🚨 Cobrar HUB": int(s.str.startswith("🚨").sum()),
            "Recebidos no HUB": int(s.str.startswith("📥").sum()), "Chegaram na base correta": int(s.str.startswith("🏠").sum()),
            "Entregues": int(s.str.startswith("✅").sum()), "Pré-entrega mudou p/ a base": int(s.str.startswith("🔁").sum()),
            "Total já listado": len(ctrl), **novas_colunas(s)}


def novas_colunas(s):
    """Sempre depois das antigas: a Dash Master lê as colunas antigas pela posição."""
    return {"Parados no HUB 2+ dias": int(s.str.startswith("🏭").sum()), "HUB enviou para a base": int(s.str.startswith("📤").sum()),
            "Voltaram / outra base errada": int(s.str.startswith(("↩️", "🔀")).sum())}


# ------------------------------------------------------------------ planilha
def montar_planilha(caminho, A, B, ctrl, evol, links, chegada, evuf=None, O=None):
    O = pd.DataFrame(columns=COLS_OUTRO) if O is None else O
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    agora = dt.datetime.now()
    hoje, amanha = agora.date(), agora.date() + dt.timedelta(days=1)
    azul = PatternFill("solid", fgColor="1F4E78")

    A2 = A.rename(columns={"Ponto de entrada": "Base que recebeu (entrada)", "Ponto de Pré-entrega": "Base correta (pré-entrega)",
                           "hora do status mais recente": "Último status em"})
    A2 = A2[["UF", "Base que recebeu (entrada)", "Número do Waybill", "Base correta (pré-entrega)", "Status do Pacote", "Último status em",
             "Dias na base", "Último login", "Último movimento na base", "Conteúdo da Última Rota", "Nome do Cliente Merchant", "Cidade do destinatário", "Devolver até", "Motivo"]]
    A2 = A2.rename(columns={"Motivo": "Tratativa"}).sort_values(["UF", "Base que recebeu (entrada)"])
    B2 = B.rename(columns={"Ponto de entrada": "Base", "hora do status mais recente": "Último status em", "Motivo": "Motivo devolução"})
    B2 = B2[["UF", "Base", "Prioridade", "Número do Waybill", "Status do Pacote", "Último status em", "Dias na base", "Chegou na base em",
             "Último login", "Último movimento na base", "Motivo devolução",
             "Conteúdo da Última Rota", "Descrição da causa do problema do pacote", "Nome do Cliente Merchant", "Cidade do destinatário",
             "Devolver até"]].sort_values(["UF", "Base", "Prioridade", "Dias na base"], ascending=[True, True, True, False])

    s = ctrl["Situação"].astype(str)
    mot = ctrl["Motivo"].astype(str)
    pend = s == "⏳ Pendente na base"
    R = pd.DataFrame({
        "Interceptados (prioridade)": ctrl[pend & mot.str.startswith("INTER")].groupby("Base").size(),
        "Outra base (devolver)": ctrl[pend & mot.str.startswith("NÃO")].groupby("Base").size(),
        "Vencidos 20+ dias": ctrl[pend & mot.str.startswith("VENC")].groupby("Base").size(),
        "7+ dias / avariado": ctrl[pend & mot.str.startswith(("7+", "Avariado"))].groupby("Base").size(),
        "Devolvidos · a caminho do HUB": ctrl[s.str.startswith("🚚")].groupby("Base").size(),
        "🚨 Cobrar HUB": ctrl[s.str.startswith("🚨")].groupby("Base").size(),
        "Recebidos no HUB / base correta": ctrl[s.str.startswith(("📥", "🏠"))].groupby("Base").size(),
        "🔁 Pré-entrega mudou": ctrl[s.str.startswith("🔁")].groupby("Base").size(),
    }).fillna(0).astype(int)
    R["Pendentes na base"] = R.iloc[:, :4].sum(axis=1)
    # colunas novas só no fim: a Dash Master lê as antigas pela posição
    R = R.join(pd.DataFrame({"🏭 Parados no HUB": ctrl[s.str.startswith("🏭")].groupby("Base").size(),
                             "📍 Em outro lugar": O.groupby("Base dona (destino)").size()}), how="outer").fillna(0).astype(int)
    R = R.sort_values(["Pendentes na base", "🚨 Cobrar HUB"], ascending=False)
    R.index.name = "Base"
    R = R.reset_index()
    R.insert(0, "UF", R["Base"].str[:2])

    wb = Workbook()
    ws = wb.active
    ws.title = "📢 AVISO"
    aviso = [
        "📢 CONTROLE DE DEVOLUÇÃO DAS BASES (planilha da Gisele · as bases veem só a aba 🚨 DEVOLUÇÃO URGENTE na planilha delas)",
        f"Atualizado em {agora:%d/%m/%Y %H:%M} · fonte: Express (consulta de pacotes) · pacotes em base de {', '.join(UFS_BASE)}{AVISO_PARADOS}",
        "",
        "REGRA (prioridade): 1º 🟣 INTERCEPTADO = devolver HOJE · 2º 🔄 NÃO PERTENCE À BASE (Ponto de entrada ≠ Ponto de pré-entrega) = até amanhã",
        "                    3º 🔴 VENCIDO (20+ dias na base) = HOJE · 4º 🟠 7+ dias na base / avariado-retorno = em até 2 dias (senão vira extravio)",
        f"PRAZO: outra base até {amanha:%d/%m/%Y}; interceptados e vencidos HOJE; os demais até a coluna 'Devolver até'.",
        "⚠️ Pacote que não for devolvido no prazo vai gerar PERDA PARA A BASE no Controle de Perdas, com desconto do valor do pacote.",
        "🚫 As bases NÃO devem segurar pacotes que não pertencem a elas: devolver ao HUB na próxima expedição (base errada vira extravio).",
        "",
        "ACOMPANHAMENTO (aba 📋 CONTROLE): todo pacote que entrou na lista fica no histórico e o rastreio é consultado todo dia:",
        f"   ⏳ Pendente na base · 🚚 Devolvido pela base (a caminho do HUB) · 🚨 COBRAR HUB (devolvido há {DIAS_COBRAR_HUB}+ dias sem chegar) ·",
        "   📥 Recebido no HUB · 🏭 Parado no HUB há 2+ dias · 📤 HUB enviou para a base · 🏠 Chegou na base correta · ✅ Entregue · ❔ Saiu da lista (ver rastreio)",
        "   ↩️ Voltou para a mesma base · 🔀 Foi para outra base errada · 📮 Em devolução ao embarcador",
        "📍 EM OUTRO LUGAR: pacotes de cada base que não estão com ela (último bipe em outra base, HUB, transporte ou interceptado). Só para saber onde estão.",
        "   🔁 Pré-entrega mudou para esta base: era de outra base e o sistema passou o pacote para a base que está com ele (redistribuição ou troca manual)",
        "Perda já lançada no Controle de Perdas fica fora da lista (não cobra a base duas vezes).",
        "DIAS NA BASE = desde a chegada na base (não zera a cada tentativa de entrega). Todo pacote da lista é conferido no rastreio:",
        "   se não está mais fisicamente na base (já devolveu / está em outro lugar) sai da lista. 'Último login' = quem bipou o pacote por último na base.",
    ]
    for i, t in enumerate(aviso, 1):
        c = ws.cell(i, 1, t)
        c.font = Font(name="Arial", size=13 if i == 1 else 11, bold=i in (1, 4, 7, 8, 10), color="C00000" if t.startswith(("⚠️", "🚫")) else "000000")
    ws.column_dimensions["A"].width = 170

    def tabela(nome, D, larg):
        w = wb.create_sheet(nome)
        w.append(list(D.columns))
        for r in D.itertuples(index=False):
            w.append(["" if (isinstance(v, float) and pd.isna(v)) else v for v in r])
        for c in w[1]:
            c.font, c.fill = Font(name="Arial", bold=True, color="FFFFFF"), azul
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for i, l in enumerate(larg, 1):
            w.column_dimensions[get_column_letter(i)].width = l
        w.freeze_panes = "A2"
        w.auto_filter.ref = w.dimensions
        return w

    tabela("📊 RESUMO POR BASE", R, [5, 14, 16, 16, 14, 16, 18, 14, 20, 14, 14, 14, 14])
    tabela("🚨 COBRAR HUB", ctrl[s.str.startswith(("🚨", "🚚"))].sort_values(["Situação", "Situação desde"]), [20, 5, 13, 40, 9, 16, 20, 14, 14, 9, 40, 14, 60, 34, 12])
    tabela("🔄 NÃO PERTENCE À BASE", A2, [5, 22, 20, 22, 22, 19, 10, 20, 19, 55, 40, 18, 13, 40])
    tabela("📍 EM OUTRO LUGAR", O, [18, 20, 24, 20, 26, 17, 26, 24, 60, 12])
    tabela("⏰ DEVOLVER (PRAZO)", B2, [5, 13, 10, 20, 22, 19, 10, 19, 20, 19, 42, 55, 30, 40, 18, 13])
    tabela("📋 CONTROLE", ctrl.sort_values(["Situação", "UF", "Base"]), [20, 5, 13, 40, 9, 16, 20, 14, 14, 9, 40, 14, 60, 34, 12])
    if evuf is not None and len(evuf):
        tabela("📈 EVOLUÇÃO UF", evuf, [12, 7, 5] + [14] * (len(evuf.columns) - 3))
    w = tabela("🗂 CHEGADA", chegada, [20, 13, 20])
    w.sheet_state = "hidden"   # memória do robô: 1ª vez que viu o pacote em cada base
    we = tabela("📈 EVOLUÇÃO", evol, [12, 7] + [14] * (len(evol.columns) - 2))
    if len(evol) >= 2:
        ch = LineChart()
        ch.title, ch.height, ch.width = "Evolução da devolução", 9, 26
        cols = [c for c in ("Pendentes na base", "🚨 Cobrar HUB", "Recebidos no HUB", "Entregues") if c in evol.columns]
        for c in cols:
            j = list(evol.columns).index(c) + 1
            ch.add_data(Reference(we, min_col=j, min_row=1, max_row=len(evol) + 1), titles_from_data=True)
        ch.set_categories(Reference(we, min_col=1, min_row=2, max_row=len(evol) + 1))
        ch.legend.position = "b"
        we.add_chart(ch, f"A{len(evol) + 4}")

    # mensagens do WhatsApp (aviso.py manda): só bases com pendência e com planilha
    wm = wb.create_sheet("📲 MENSAGENS")
    wm.append(["BASE", "DATA", "MENSAGEM"])
    for r in R.itertuples(index=False):
        base = r.Base
        if base not in links or not r[10]:   # Pendentes na base
            continue
        inter, outra, venc, sete = r[2], r[3], r[4], r[5]
        t = (f"🔄 *DEVOLUÇÃO DE PACOTES – {base}*\n\nOlá, time! Levantamento de hoje ({hoje:%d/%m}) no Express dos pacotes que estão na base "
             "de vocês e precisam ser *devolvidos ao HUB*:\n\n")
        if inter:
            t += f"🟣 *{inter}* pacote(s) *INTERCEPTADOS* ➜ *PRIORIDADE*: devolver *HOJE*\n"
        if outra:
            t += f"🔄 *{outra}* pacote(s) que *NÃO pertencem à base* (recebidos por vocês, mas são de outra base) ➜ devolver até *{amanha:%d/%m}*\n"
        if venc:
            t += f"🔴 *{venc}* pacote(s) *VENCIDOS* (20+ dias na base) ➜ devolver *HOJE*\n"
        if sete:
            t += f"🟠 *{sete}* pacote(s) com *7+ dias na base* ➜ devolver até a data da coluna *\"Devolver até\"*, senão vão ser *extraviados*\n"
        t += (f"\n📋 A lista com as AJs está na *planilha SLA + BACKLOG de vocês*, aba *🚨 DEVOLUÇÃO URGENTE*:\n{links[base]}\n\n"
              "⚠️ *Pacote que não for devolvido no prazo vai gerar PERDA PARA A BASE* no Controle de Perdas, com desconto do valor do pacote.\n\n"
              "🚫 *Não segurem em base pacotes que não pertencem a vocês.* Devolvam ao HUB na próxima expedição para seguirem para a "
              "base correta: pacote parado em base errada vira *extravio*.\n\n"
              "📦 Ao devolver, *bipem a saída* para o HUB: assim a devolução fica registrada e não é cobrada da base.\n\n"
              "Qualquer dúvida, chamem aqui no grupo. Obrigada! 🙏")
        wm.append([base, hoje.isoformat(), t])
    wm.column_dimensions["C"].width = 120
    wb.save(caminho)
    return R


def main():
    svc = drive()
    fid = achar(svc, NOME_PLANILHA)
    if not fid:
        sys.exit(f"planilha '{NOME_PLANILHA}' não existe na pasta do SLA (crie uma vazia; o robô só atualiza)")
    e = express_api.Express(log=log)
    tmp = Path(tempfile.mkdtemp(prefix="devol_"))
    arq = os.environ.get("DEVOL_ARQUIVO") or exportar_em_base(e, tmp / "em_base.xlsx")   # DEVOL_ARQUIVO: teste com export já baixado
    df = pd.read_excel(arq, sheet_name=0, dtype=str)
    log(f"pacotes em base: {len(df)}")
    svc = drive()   # conexão nova: a de antes da exportação do Express (~15 min) já caiu
    ant = ler_abas(svc, fid, ["📋 CONTROLE", "📈 EVOLUÇÃO", "🗂 CHEGADA", "📈 EVOLUÇÃO UF"])
    if os.environ.get("DEVOL_CHEGADA_BOOT"):   # semente da memória de chegada (levantada pelo rastreio)
        ant["🗂 CHEGADA"] = pd.read_csv(os.environ["DEVOL_CHEGADA_BOOT"], dtype=str).fillna("")
    if os.environ.get("DEVOL_RESET") == "1":   # recomeça o controle do zero (ex.: rodada que gravou dado errado)
        ant = {k: (v if k == "🗂 CHEGADA" else pd.DataFrame()) for k, v in ant.items()}
    # trava: exportação muito menor que a da última rodada = arquivo errado/incompleto -> não grava nada
    ev_ant = ant["📈 EVOLUÇÃO"]
    if len(df) < 5000 or (len(ev_ant) and "Total em base (export)" in ev_ant.columns
                          and len(df) < 0.5 * float(ev_ant["Total em base (export)"].iloc[-1] or 0)):
        sys.exit(f"exportação com só {len(df)} pacotes (muito menor que o normal): NADA foi gravado. Rode de novo.")
    perdas = perdas_lancadas(svc)
    log(f"perdas lançadas (mês atual + anterior): {len(perdas)}")
    em_base = df["Status do Pacote"].isin(["Recebido no ponto de entrega", "Em rota de entrega", "Pedido com anomalia"]) & df["Ponto de entrada"].fillna("").str[:2].isin(UFS)
    df["Chegou na base em"] = datas_chegada(df, ant["🗂 CHEGADA"])
    chegada = pd.DataFrame({"AJ": df.loc[em_base, "Número do Waybill"], "Base": df.loc[em_base, "Ponto de entrada"],
                            "Chegou em": df.loc[em_base, "Chegou na base em"]})
    A, B = classificar(df, perdas)
    log(f"pela regra: não pertence à base {len(A)} · devolver {len(B)}")
    A, B = A[A["UF"].isin(UFS_BASE)].copy(), B[B["UF"].isin(UFS_BASE)].copy()
    log(f"só bases de {' '.join(UFS_BASE)}: não pertence à base {len(A)} · devolver {len(B)}")
    A, B = confirmar_lista(A, B, e)
    log(f"não pertence à base: {len(A)} · devolver: {len(B)} {B['Motivo'].str[:12].value_counts().to_dict()}")
    try:
        ds = ler_express(drive())
    except Exception as ex:
        log("leitura do Express não lida:", type(ex).__name__)
        ds = {}
    O, A = em_outro_lugar(e, ds, A, B, df, perdas)
    ctrl = atualizar_controle(ant["📋 CONTROLE"], A, B, e, df)
    evol = ant["📈 EVOLUÇÃO"]
    lin = linha_evolucao(ctrl)
    lin["Total em base (export)"] = len(df)
    lin = {k: v for k, v in lin.items() if k not in novas_colunas(ctrl["Situação"].astype(str))} | novas_colunas(ctrl["Situação"].astype(str)) | {"Em outro lugar": len(O)}
    if len(evol) and "Data" in evol.columns:
        evol = evol[evol["Data"] != lin["Data"]]   # 1 linha por dia (a última rodada do dia)
    evol = pd.concat([evol, pd.DataFrame([lin])], ignore_index=True)
    evol = evol.drop(columns=["Base trocou a pré-entrega"], errors="ignore")   # nome antigo (13/12)
    for c in evol.columns[2:]:
        evol[c] = pd.to_numeric(evol[c], errors="coerce").fillna(0).astype(int)
    log("evolução:", {k: v for k, v in lin.items() if k not in ("Data", "Hora")})
    # evolução por estado (filtro de UF da dash): 1 linha por dia e UF
    evuf = ant["📈 EVOLUÇÃO UF"]
    if len(evuf) and "Data" in evuf.columns:
        evuf = evuf[evuf["Data"] != lin["Data"]]
    linhas = []
    for uf in sorted(set(ctrl["UF"].astype(str)) & set(UFS_BASE)):
        l = linha_evolucao(ctrl[ctrl["UF"].astype(str) == uf])
        linhas.append({"Data": l["Data"], "Hora": l["Hora"], "UF": uf, **{k: v for k, v in l.items() if k not in ("Data", "Hora")}})
    evuf = pd.concat([evuf, pd.DataFrame(linhas)], ignore_index=True)
    for c in evuf.columns[3:]:
        evuf[c] = pd.to_numeric(evuf[c], errors="coerce").fillna(0).astype(int)
    svc = drive()   # conexão nova: a antiga cai durante os minutos de rastreio
    saida = tmp / "devolucao.xlsx"
    montar_planilha(saida, A, B, ctrl, evol, links_bases(svc), chegada, evuf, O)
    from googleapiclient.http import MediaFileUpload
    svc.files().update(fileId=fid, media_body=MediaFileUpload(str(saida), mimetype=XLSX, resumable=True), supportsAllDrives=True).execute()
    log("planilha de devolução atualizada")
    for p in tmp.iterdir():
        p.unlink(missing_ok=True)


if __name__ == "__main__":
    main()
