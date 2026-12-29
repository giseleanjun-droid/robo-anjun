# -*- coding: utf-8 -*-
"""
cobrar.py - "Cobrar entrega" dos motoristas (29/12, autorizado pela Gisele): só bases de GO e DF.

Lê no SRM o que está EM ROTA com motorista e já venceu ou vence hoje, e aciona o mesmo botão da tela Consulta de pacotes
(/supplier/package/urgeDispatch), que põe o pacote no topo da fila do motorista. Em lotes, como na tela (até 1000 por vez).

MODO=contar (padrão) só mostra as contagens. MODO=enviar cobra. Travas: 08h às 19h de Brasília, no máximo LIMITE pacotes, 1º lote
pequeno, para no primeiro erro e nunca repete um lote (sem resposta = não sabemos se foi; repetir cobraria duas vezes).
Só guarda na memória os campos da cobrança; nome, telefone e endereço do cliente são descartados na leitura. O log só tem contagens.
"""
import collections
import datetime as dt
import os
import io
import json
import re
import sys
import time
from zoneinfo import ZoneInfo

from API.srm_api import SRM, TEMPO_ESTIMADO_ENTREGA, ErroSRM, filtro_pacotes

TZ = ZoneInfo("America/Sao_Paulo")
UFS = ["GO", "DF"]
EM_ROTA = 3
PAGINA, LOTE, PRIMEIRO, LIMITE, PAUSA = 1000, 500, 50, 25000, 3
PASTA_SLA = os.environ.get("PASTA_SLA", "1TbyGzripz0UWUOeLjuy0qbyVToOt3uyi")
ARQ = "_COBRANCA_DIA.json"     # o que foi cobrado hoje: {dia, turnos, aj: {AJ: [base, motorista, vezes]}} (o Despertador cria o arquivo)
CAMPOS = ("waybillNumber", "scanOrderNumber", "packageStatus", "delivererId", "siteId")


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def ler(srm, hoje):
    """{AJ: (dados da cobrança, base, motorista, dias de atraso)}. O SRM devolve as páginas em ordem aleatória (a 2ª repete a 1ª), por isso
    cada consulta é cortada por período, e depois por base, até caber inteira numa página de 1000."""
    out, bases, esperado = {}, {}, 0

    def guardar(L):
        for x in L:
            base, venc = str(x.get("siteName") or "").strip().upper(), str(x.get("expectedDeliveredTime") or "")[:10]
            if x.get("siteId"):
                bases[x["siteId"]] = base
            if not re.match(r"^(GO|DF)-W-(?!H)", base) or x.get("packageStatus") != EM_ROTA or not venc or any(not x.get(c) for c in CAMPOS):
                continue
            atraso = (hoje - dt.date.fromisoformat(venc)).days
            if atraso >= 0:
                out[x["waybillNumber"]] = ({c: x[c] for c in CAMPOS}, base, x["delivererId"], atraso, str(x.get("delivererName") or "").strip())

    def buscar(uf, a, b, sites=()):
        """Lê o período se couber numa página; devolve quantos pacotes ele tem (negativo = grande demais, não leu)."""
        q = filtro_pacotes(uf, a, b, TEMPO_ESTIMADO_ENTREGA, [EM_ROTA])
        q["siteIdList"] = list(sites)
        n = srm.contar(q)
        time.sleep(0.7)
        if n > PAGINA:
            return -n
        if n:
            guardar(srm._post("/admin/package/pageQuery", {"pageNumber": 1, "pageSize": PAGINA, "params": q}).get("records") or [])
            time.sleep(1)
        return n

    def periodo(uf, a, b):
        n = buscar(uf, a, b)
        if n >= 0:
            return n
        if a == b:
            grandes.append((uf, a, -n))
            return -n
        meio = a + (b - a) // 2
        return periodo(uf, a, meio) + periodo(uf, meio + dt.timedelta(days=1), b)

    def por_base(uf, dia, ids):
        n = buscar(uf, dia, dia, ids)
        if n >= 0 or len(ids) == 1:
            return abs(n)
        k = len(ids) // 2
        return por_base(uf, dia, ids[:k]) + por_base(uf, dia, ids[k:])

    grandes = []
    for uf in UFS:
        for a, b in ((59, 30), (29, 0)):
            esperado += periodo(uf, hoje - dt.timedelta(days=a), hoje - dt.timedelta(days=b))
    for uf, dia, n in grandes:      # um dia só com mais de 1000: base por base (as que apareceram nos outros dias)
        lido = por_base(uf, dia, sorted(bases))
        log(f"{uf} {dia:%d/%m}: {n} pacotes, {lido} nas bases conhecidas")
    log(f"no SRM: {esperado} em rota vencidos ou vencendo hoje; lidos das bases de GO e DF: {len(out)}")
    return out


def lotes(itens):
    """O mais atrasado primeiro e o que vence hoje por último (cada cobrança vai para o topo da fila). 1º lote pequeno, de prova."""
    fila = [x[0] for x in sorted(itens.values(), key=lambda x: (-x[3], x[1], x[2]))]
    return [fila[:PRIMEIRO]] + [fila[i:i + LOTE] for i in range(PRIMEIRO, len(fila), LOTE)]


def cobrar(srm, itens, pausa=PAUSA, feitos=None):
    """feitos (lista) recebe as AJ de cada lote aceito, para o registro valer mesmo se parar no meio."""
    ok = falha = 0
    L = lotes(itens)
    for i, lote in enumerate(L, 1):
        d = srm._post("/supplier/package/urgeDispatch", {"urgeDispatchList": lote}, timeout=300) or {}   # erro = para tudo
        o, f = int(d.get("successTotal") or 0), int(d.get("failTotal") or 0)
        ok, falha = ok + o, falha + f
        log(f"lote {i}/{len(L)}: {len(lote)} pacotes, cobrados {o}, recusados {f}")
        if o + f == 0 or f > 0.5 * len(lote):
            raise ErroSRM(f"lote {i}: resposta fora do normal; parei. Cobrados até aqui: {ok}")
        if feitos is not None:
            feitos += [x["waybillNumber"] for x in lote]
        time.sleep(pausa)
    return ok, falha


def drive():
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    cred = service_account.Credentials.from_service_account_file(os.environ["DRIVE_TOKEN"], scopes=["https://www.googleapis.com/auth/drive"])
    svc = build("drive", "v3", credentials=cred, cache_discovery=False)
    f = svc.files().list(q=f"'{PASTA_SLA}' in parents and name = '{ARQ}' and trashed = false", fields="files(id)", supportsAllDrives=True,
                         includeItemsFromAllDrives=True).execute()["files"]
    return svc, f[0]["id"] if f else None


def somar(reg, dia, turno, feitos, itens):
    """Junta este turno ao registro do dia (registro de outro dia recomeça)."""
    if reg.get("dia") != dia:
        reg = {"dia": dia, "turnos": {}, "aj": {}}
    for w in feitos:
        vezes = (reg["aj"].get(w) or [0, 0, 0])[2]
        reg["aj"][w] = [itens[w][1], itens[w][4], vezes + 1]
    reg["turnos"][turno] = len(feitos)
    return reg


def registrar(dia, turno, feitos, itens):
    from googleapiclient.http import MediaIoBaseUpload
    svc, fid = drive()
    if not fid:
        log(f"AVISO: {ARQ} não existe na pasta; o resultado das 18h18 sai sem os motoristas cobrados")
        return
    reg = json.loads(svc.files().get_media(fileId=fid, supportsAllDrives=True).execute().decode("utf-8") or "{}")
    corpo = json.dumps(somar(reg, dia, turno, feitos, itens), ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    svc.files().update(fileId=fid, media_body=MediaIoBaseUpload(io.BytesIO(corpo), mimetype="application/json"), supportsAllDrives=True).execute()
    log(f"registro do dia gravado ({len(feitos)} pacotes neste turno)")


def main():
    agora, enviar = dt.datetime.now(TZ), os.environ.get("MODO") == "enviar"
    if enviar and not 8 <= agora.hour < 19:
        sys.exit("cobrança só das 08h às 19h: nada foi feito")
    srm = SRM(log=log)
    itens = ler(srm, agora.date())
    hoje = sum(1 for x in itens.values() if x[3] == 0)
    log(f"em rota com motorista: vencidos {len(itens) - hoje}, vencem hoje {hoje}, motoristas {len({x[2] for x in itens.values()})}, bases {len({x[1] for x in itens.values()})}")
    por = collections.Counter(x[1] for x in itens.values())
    log("maiores bases: " + ", ".join(f"{b} {n}" for b, n in por.most_common(8)))
    if not itens:
        return
    if len(itens) > LIMITE:
        sys.exit(f"{len(itens)} pacotes passa do limite de {LIMITE}: nada foi cobrado, confira antes")
    if not enviar:
        if os.environ.get("DRIVE_TOKEN"):
            log(f"arquivo do registro no Drive: {'ok' if drive()[1] else 'AINDA NÃO EXISTE'}")
        log(f"SÓ CONTAGEM: seriam {len(lotes(itens))} lotes. Nada foi cobrado")
        return
    feitos = []
    try:
        ok, falha = cobrar(srm, itens, feitos=feitos)
    finally:
        if feitos:
            try:
                registrar(agora.strftime("%Y-%m-%d"), os.environ.get("TURNO") or agora.strftime("%Hh%M"), feitos, itens)
            except Exception as ex:      # o registro não pode derrubar a cobrança
                log(f"AVISO: registro do dia não gravado ({str(ex)[:120]})")
    log(f"COBRANÇA FEITA: {ok} pacotes, recusados {falha}")


if __name__ == "__main__":
    main()
