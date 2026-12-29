# -*- coding: utf-8 -*-
"""
matriz_nuvem.py - liga a MATRIZ única (SLA + BACKLOG) ao robô da nuvem.

O robô chama:
  coletar("SLA", uf, bruto)        logo depois de baixar o SLA de cada estado
  coletar("BACKLOG", uf, df)       logo depois de baixar o Backlog de cada estado
  publicar(...)                    no fim da rodada (só com todos os estados)

Nada aqui mexe nos BD_<UF> nem nas dashboards: se algo falhar, só a matriz deixa de atualizar.

Planilhas usadas (na pasta "Bases Consolidadas" do SLA; a conta de serviço só ATUALIZA, então
precisam ser criadas uma vez pela Gisele, vazias):
  NOME_MATRIZ  - a matriz (o robô troca o conteúdo; a aba _HISTORICO é lida antes, para o "melhorou/piorou")
  NOME_GRUPOS  - BASE x GRUPO WHATSAPP x LINK (a Gisele preenche; o robô só acrescenta bases novas)

As rodadas das 14h/19h só baixam o Backlog: o SLA das 04h fica guardado em CACHE_DIR (o GitHub
guarda essa pasta entre as rodadas com actions/cache).
"""
import io
import os
import pickle
import sys
import tempfile
import time
import datetime as dt
from pathlib import Path
from urllib.parse import quote

import pandas as pd

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI / "MATRIZ"))
import motor    # noqa: E402
import matriz   # noqa: E402

NOME_MATRIZ = os.environ.get("NOME_MATRIZ", "MATRIZ SLA + BACKLOG")
NOME_GRUPOS = os.environ.get("NOME_GRUPOS", "GRUPOS WHATSAPP")
CACHE_DIR = Path(os.environ.get("MATRIZ_CACHE", AQUI / "_cache_matriz"))
PLANILHA_MIME = "application/vnd.google-apps.spreadsheet"

_RES = {"SLA": [], "BACKLOG": []}
PERDAS_REAIS = {}   # waybill -> {"valor","data","tipo"} - ver definir_perdas_reais()
ACAR_TODAS = []      # 28/12: abertas + finalizadas, para a Dash Master do diretor (_acar_resumo)
ACAREACOES = []      # registros abertos do Tratamento de Acareação - ver definir_acareacoes()


def definir_perdas_reais(srm, inicio, fim, log=print):
    """Busca o Controle de Perdas de verdade no SRM (não inferido do export) e guarda para
    calcular_backlog usar via coletar(). 'inicio'/'fim' em "YYYY-MM-DD"."""
    global PERDAS_REAIS
    try:
        recs = srm.perdas(inicio, fim)
        PERDAS_REAIS = {r["waybillNumber"]: {
            "valor": r.get("preFineAmount"), "data": r.get("responsibilityTime"), "tipo": r.get("responsibilityTypeName"),
        } for r in recs if r.get("waybillNumber")}
        log(f"   [MATRIZ] Controle de Perdas (SRM): {len(PERDAS_REAIS)} registros ({inicio} a {fim})")
    except Exception as e:
        PERDAS_REAIS = {}
        log(f"   [MATRIZ] Controle de Perdas (SRM): não lido ({e})")


def definir_acareacoes(srm, inicio, fim, log=print):
    """Busca os casos ABERTOS do Tratamento de Acareação (Fake delivery/Reclamação Comercial/Reclame Aqui)
    para a aba de cada base. 'inicio'/'fim' em "YYYY-MM-DD"."""
    global ACAREACOES, ACAR_TODAS
    try:
        ACAR_TODAS = srm.acareacoes(inicio, fim, todas=True)
        ACAREACOES = [r for r in ACAR_TODAS if not r.get("closedLoopTime")]
        log(f"   [MATRIZ] Acareação (SRM): {len(ACAREACOES)} casos abertos ({inicio} a {fim})")
    except Exception as e:
        ACAREACOES = ACAR_TODAS = []
        log(f"   [MATRIZ] Acareação (SRM): não lida ({e})")


CONTATOS_SRM = {}   # waybill -> telefone (só dígitos) - ver definir_contatos_srm()


def definir_contatos_srm(srm, waybills, log=print):
    """Telefone do destinatário pela exportação oficial do SRM ("Exportar dados dos destinatários"): uma
    chamada só por rodada. Guarda num cache (actions/cache) pra só pedir quem ainda não foi buscado.
    24/12: o SRM tirou essa exportação do ar e passou a limitar a consulta de contato pacote a pacote ("Operações
    muito frequentes"). O robô NÃO consulta mais um por um (nem SRM, nem Express): isso pode travar a tela das pessoas."""
    global CONTATOS_SRM
    cache = _cache_ler("contatos") or {}
    novos = [wb for wb in dict.fromkeys(w for w in waybills if w) if wb not in cache]
    if novos and srm is not None:
        try:
            import tempfile
            lote = srm.telefones_lote(novos[:100000], tempfile.mkdtemp(prefix="dest_"))
            log(f"   [MATRIZ] contatos (SRM, exportação de destinatários): {len(lote)}/{min(len(novos), 100000)} novos")
            if lote:
                cache.update(lote)
                _cache_salvar("contatos", cache)
        except Exception as e:
            log(f"   [MATRIZ] contatos: exportação de destinatários indisponível no SRM ({e}) - sem telefone nesta rodada")
    CONTATOS_SRM = cache


def produtos_na_mensagem(B, express, log=print):
    """02/12 (pedido da Gisele): a mensagem de validação de entrega diz QUAL produto é, logo depois da
    plataforma. Fonte: Express > Consulta de pedidos > Exportação em lote > "Informações dos Produtos"
    (uma exportação só para todos os AJs novos; o que já foi buscado fica no cache entre rodadas)."""
    col = "Mensagem pronta (copiar)"
    lista = B.get("lista")
    if lista is None or col not in lista.columns:
        return
    cache = _cache_ler("produtos") or {}
    novos = [wb for wb in dict.fromkeys(w for w in lista["Waybill"].tolist() if w) if wb not in cache]
    if novos and express is not None:
        import tempfile
        try:
            achados = express.produtos(novos[:100000], tempfile.mkdtemp(prefix="prod_"))
            for wb in novos[:100000]:
                cache[wb] = achados.get(wb, "")   # "" = já procurado, sem produto (não busca de novo)
            _cache_salvar("produtos", cache)
            log(f"   [MATRIZ] produtos (Express): {len(achados)}/{min(len(novos), 100000)} novos · cache {len(cache)}")
        except Exception as e:
            log(f"   [MATRIZ] produtos (Express): erro ({e})")
    prod = lista["Waybill"].map(cache).fillna("")
    tem = prod != ""
    lista.loc[tem, col] = [m.replace("\n\nPor gentileza", f"\nProduto: {p}\n\nPor gentileza", 1) if isinstance(m, str) else m
                           for m, p in zip(lista.loc[tem, col], prod[tem])]
    log(f"   [MATRIZ] produtos na mensagem: {int(tem.sum())}/{len(lista)} pacotes")


def coletar(tipo, uf, df, log=print):
    """Calcula na hora (o df bruto não fica guardado). Erro aqui nunca derruba a rodada."""
    try:
        if tipo == "SLA":
            _RES[tipo].append(motor.calcular_sla(df))
        else:
            _RES[tipo].append(motor.calcular_backlog(df, perdas_reais=PERDAS_REAIS))
    except Exception as e:
        log(f"   [MATRIZ] {tipo} {uf}: não calculado ({e})")


def _juntar(lista):
    return matriz._juntar(lista) if lista else None


def _cache_salvar(nome, obj):
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    with open(CACHE_DIR / f"{nome}.pkl", "wb") as fh:
        pickle.dump(obj, fh)


def _cache_ler(nome):
    p = CACHE_DIR / f"{nome}.pkl"
    if not p.exists():
        return None
    with open(p, "rb") as fh:
        return pickle.load(fh)


def _achar(svc, pasta, nome):
    q = (f"'{pasta}' in parents and name = '{nome.replace(chr(39), chr(92) + chr(39))}' "
         f"and trashed = false and mimeType = '{PLANILHA_MIME}'")
    r = svc.files().list(q=q, fields="files(id)", orderBy="modifiedTime desc", pageSize=5,
                         supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get("files", [])
    return r[0]["id"] if r else None


def _ler_aba(sessao, file_id, aba, intervalo=None):
    """Uma aba da Planilha Google como DataFrame (CSV pelo export do Google, sem a API do Sheets)."""
    url = f"https://docs.google.com/spreadsheets/d/{file_id}/gviz/tq?tqx=out:csv&headers=1&sheet={quote(aba)}"
    if intervalo:   # abas da matriz têm título na linha 1 e cabeçalho na linha 2
        url += f"&range={intervalo}"
    r = sessao.get(url, timeout=300)
    r.raise_for_status()
    return pd.read_csv(io.BytesIO(r.content), dtype=str, keep_default_na=False)


def _num_br(v):
    """'87,3%' -> 0.873 · 'R$ 1.234,56' -> 1234.56 · '1.234' -> 1234 (números como o Google Sheets exporta)."""
    t = str(v or "").strip().replace("R$", "").replace(" ", "").replace(" ", "")
    if not t:
        return float("nan")
    pct = t.endswith("%")
    t = t.rstrip("%")
    if "," in t and "." in t:          # o último separador é o decimal ('216,418.65' ou '216.418,65')
        dec = "." if t.rfind(".") > t.rfind(",") else ","
        t = t.replace("," if dec == "." else ".", "").replace(",", ".")
    elif "," in t:                       # só vírgula: milhar se tiver 3 dígitos depois, senão decimal
        t = t.replace(",", "") if len(t.split(",")[-1]) == 3 else t.replace(",", ".")
    try:
        x = float(t)
    except ValueError:
        return float("nan")
    return x / 100 if pct else x


def ler_historico(sessao, file_id, log=print):
    try:
        h = _ler_aba(sessao, file_id, "_HISTORICO", "A2:Z")
        h.columns = [str(c).strip() for c in h.columns]
        if "data" not in h.columns:   # aba ainda não existe (1ª rodada): o gviz devolve a 1ª aba
            return None
        h = h[[c for c in matriz.COLS_HIST if c in h.columns]]
        for c in h.columns:
            if c not in ("data", "uf", "base"):
                h[c] = h[c].map(_num_br)
        log(f"   [MATRIZ] histórico lido: {len(h)} linhas")
        return h
    except Exception as e:
        log(f"   [MATRIZ] histórico não lido ({e}) - começa do zero")
        return None


def ler_rodadas(sessao, file_id, log=print):
    """Fotos de cada rodada (aba _RODADAS da matriz): base da comparação 'desde a rodada anterior / desde 04h'."""
    try:
        h = _ler_aba(sessao, file_id, "_RODADAS", "A2:Z")
        h.columns = [str(c).strip() for c in h.columns]
        if "rodada" not in h.columns:   # aba ainda não existe
            return None
        h = h[[c for c in matriz.COLS_RODADAS if c in h.columns]]
        for c in h.columns:
            if c not in ("data", "hora", "rodada", "uf", "base"):
                h[c] = h[c].map(_num_br)
        log(f"   [MATRIZ] fotos das rodadas lidas: {len(h)} linhas")
        return h
    except Exception as e:
        log(f"   [MATRIZ] fotos das rodadas não lidas ({e})")
        return None


def ler_grupos(sessao, file_id, log=print):
    """{base: {'nome':..., 'link':...}} da planilha GRUPOS WHATSAPP (colunas BASE, GRUPO WHATSAPP, LINK DO GRUPO)."""
    try:
        g = _ler_aba(sessao, file_id, "GRUPOS")
    except Exception:
        try:
            r = sessao.get(f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=csv", timeout=120)
            r.raise_for_status()
            g = pd.read_csv(io.BytesIO(r.content), dtype=str, keep_default_na=False)
        except Exception as e:
            log(f"   [MATRIZ] grupos não lidos ({e})")
            return {}, pd.DataFrame()
    originais = list(g.columns)          # nomes como a Gisele escreveu (para regravar sem perder colunas, ex.: E-MAIL)
    g.columns = [motor._norm(c) for c in g.columns]
    if "base" not in g.columns:
        return {}, pd.DataFrame()
    nome = next((c for c in g.columns if "grupo" in c and "link" not in c), None)
    link = next((c for c in g.columns if "link" in c), None)
    out = {}
    for r in g.to_dict("records"):
        b = str(r.get("base", "")).strip().upper()
        if b:
            out[b] = {"nome": str(r.get(nome, "") or "").strip(), "link": str(r.get(link, "") or "").strip(),
                      "_linha": {o: r.get(n, "") for o, n in zip(originais, g.columns)}}
    return out, g


NOME_PASTA_BASES = os.environ.get("NOME_PASTA_BASES", "PLANILHAS DAS BASES (SLA + BACKLOG)")
SUFIXO_BASE = " - SLA + BACKLOG"
NOME_DADOS = "_DADOS_BASES.bin"


def planilhas_das_bases(svc, pasta):
    """({base: link}, id do _DADOS_BASES.bin) da pasta das planilhas das bases."""
    q = (f"'{pasta}' in parents and name = '{NOME_PASTA_BASES}' and trashed = false "
         f"and mimeType = 'application/vnd.google-apps.folder'")
    p = svc.files().list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get("files", [])
    if not p:
        return {}, None
    links, id_dados, token = {}, None, None
    while True:
        r = svc.files().list(q=f"'{p[0]['id']}' in parents and trashed = false", fields="nextPageToken,files(id,name,mimeType)",
                             pageSize=1000, pageToken=token, supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
        for f in r.get("files", []):
            if f["name"] == NOME_DADOS:
                id_dados = f["id"]
            elif f["name"].endswith(SUFIXO_BASE) and f["mimeType"] == PLANILHA_MIME:
                links[f["name"][:-len(SUFIXO_BASE)].strip().upper()] = f"https://docs.google.com/spreadsheets/d/{f['id']}/edit"
        token = r.get("nextPageToken")
        if not token:
            return links, id_dados


def acareacoes_por_base(S, B):
    """{base: [(AJ, valor)]} dos casos ABERTOS de acareação (vencimento mais próximo primeiro), para a evolução do dia.
    O valor vem da lista de SLA/Backlog do robô; se o pacote não estiver lá, tenta os campos do próprio caso."""
    valores = {}
    for X in (S, B):
        l = X.get("lista") if isinstance(X, dict) else None
        if l is not None and "Waybill" in l.columns and "Valor" in l.columns:
            for w, v in zip(l["Waybill"].astype(str), l["Valor"]):
                if v == v and v is not None:
                    valores.setdefault(w, v)
    out = {}
    for r in sorted(ACAREACOES, key=lambda r: r.get("abortTime") or ""):
        aj = str(r.get("waybillNumber") or r.get("scanNumber") or "").strip()
        if not aj:
            continue
        v = valores.get(aj)
        if v is None:
            v = next((r[k] for k in ("goodsValue", "declaredValue", "orderAmount", "amount", "goodsPrice", "price")
                      if r.get(k) not in (None, "")), None)
        try:
            v = float(v) if v is not None else None
        except (TypeError, ValueError):
            v = None
        out.setdefault(str(r.get("siteName") or "").strip().upper(), []).append((aj, v))
    return out


def enviar_dados_bases(svc, file_id, S, B, acareacoes=None, contatos=None):
    import gzip
    from googleapiclient.http import MediaIoBaseUpload
    dados = gzip.compress(pickle.dumps({"S": S, "B": B, "ACAREACOES": acareacoes or [], "CONTATOS": contatos or {},
                                        "versao": 3}, protocol=5), compresslevel=6)
    media = MediaIoBaseUpload(io.BytesIO(dados), mimetype="application/octet-stream", resumable=True)
    svc.files().update(fileId=file_id, media_body=media, supportsAllDrives=True).execute()


NOME_EXTRA = "_DASH_EXTRA.json"   # criado uma vez pela Gisele (dashCriarArquivoExtra no Apps Script); o robô só atualiza


def _tab(df, cols, arred=None):
    """DataFrame -> {"c": colunas, "d": linhas} (JSON enxuto para a dashboard)."""
    if df is None or len(df) == 0:
        return {"c": cols, "d": []}
    x = df.reindex(columns=cols).copy()
    for c in x.columns:
        if pd.api.types.is_float_dtype(x[c]):
            x[c] = x[c].round((arred or {}).get(c, 3))
    x = x.astype(object).where(x.notna(), None)
    return {"c": cols, "d": x.values.tolist()}


def montar_extra(S, B, hist):
    """Dados que só o robô calcula, para as abas novas da dashboard."""
    import datetime as _dt
    km = motor.km_da_malha()
    dv = S.get("dist_vol", pd.DataFrame()).copy()
    if len(dv):
        dv["km"] = [km.get((b, c)) for b, c in zip(dv["base"], motor._sem_acento_upper(dv["cidade"]))]
    e = S.get("entradas", pd.DataFrame())
    di = S.get("diario", pd.DataFrame()).copy()      # GEROT: recebimento após 09h e impacto no SLA, dia a dia
    if len(di):
        di["uf"] = di["base"].str[:2]
        if S["hoje"].day > 1:   # 29/12: as dashes somam só dias fechados (igual ao SLA do mês)
            di = di[di["dia"] < S["hoje"].day]
    ps = S.get("piso", pd.DataFrame()).copy()        # AJ que entraram após 09h e ainda não saíram (piso=1: passou das 10h do dia seguinte)
    if len(ps):
        for c in ("entrada", "limite", "prazo", "prazo_b"):
            ps[c] = ps[c].dt.strftime("%Y-%m-%d %H:%M")
    return {
        "gerado": _dt.datetime.now(motor.FUSO).strftime("%d/%m/%Y %H:%M"),
        "sla_ref": f"{S['hoje']:%d/%m %H:%M}", "bl_ref": f"{B['hoje']:%d/%m %H:%M}",
        "mes": f"{S['hoje']:%Y-%m}", "min_rota": motor.MIN_ROTA, "hora_corte": motor.HORA_CORTE,
        "bases": _tab(S["bases"], ["uf", "base", "dem_mes", "suc_mes", "demb_mes", "sucb_mes", "demm_mes", "sucm_mes", "justm_mes",
                                   "dem_ontem", "suc_ontem", "demb_ontem", "sucb_ontem", "dem_apos9", "falha_apos9", "atrasado", "hoje", "amanha", "semana",
                                   "backlog", "na_base", "em_rota", "extravio",
                                   "cri_mes", "criados", "ds_mes", "ds_ok", "ds_ontem", "ds_ok_ontem", "ds_piso", "ds_sair"]),
        "piso": _tab(ps, ["base", "waybill", "cidade", "emb", "entrada", "limite", "prazo_b", "dias", "status", "piso"]),
        "regra_sla": 2,   # 2 = regra única de 29/12: mês até ontem, sem pedido criado, +1 dia no SLA Base para quem entrou após 09h
        "prod": _tab(S.get("prod"), ["uf", "base", "entregas_dia", "motoristas_dia", "por_motorista", "dias"], {"entregas_dia": 1, "motoristas_dia": 1, "por_motorista": 1}),
        "bl": _tab(B["bases"], ["uf", "base", "total", "valor", "vencidos", "vence_hoje", "extravio", "perdas", "valor_perdas",
                                "rota", "estoque", "outra_regiao", "outros", "age_mais7", "age7", "age6", "age5", "age4", "age3", "age2", "age1"],
                   {"valor": 2, "valor_perdas": 2}),
        "dist": _tab(dv, ["uf", "base", "cidade", "km", "prazo_dias", "pacotes", "no_prazo", "justificadas", "falhas", "media_dia", "dias", "dias_abaixo"],
                     {"km": 0, "media_dia": 1}),
        "entradas": _tab(e, ["uf", "hub", "base", "dia", "recebidos", "apos_corte", "primeira", "ultima"], {"primeira": 2, "ultima": 2}),
        "reinc": _tab(S.get("reinc"), ["uf", "base", "tipo", "nome", "dias", "pacotes"]),
        "diario": _tab(di, ["uf", "base", "dia", "dem", "suc", "dem_ap9", "suc_ap9", "dem_ne", "suc_ne", "recebido", "recebido_apos9", "demb", "sucb", "ds", "ds_ok"]),   # demb/sucb: SLA Base por dia (calendário da Dash Master)
        "hist": _tab(hist, ["data", "uf", "base", "sla_a_ontem", "sla_b_ontem", "sla_a_mes", "sla_b_mes", "atrasado", "bl_total",
                            "bl_extravio", "bl_perdas", "bl_valor_perdas"]
                     + [c for c in ("bl_vencidos", "bl_valor", "tiktok_aberto") if hist is not None and c in hist.columns]),
        "perdas": _tab(B.get("perdas"), ["uf", "base", "waybill", "emb", "motorista", "cidade", "valor", "motivo", "dias", "dia"], {"valor": 2}),
        "npb": _tab(B.get("nao_pertence"), ["uf", "base", "cidade", "cep", "base_malha", "diag", "waybill", "dia"]),
        # pacotes que ainda não chegaram em nenhuma base (parados no hub) - não entram no Backlog por base
        # porque não têm base ainda; a base de destino não dá pra saber só com o SRM (pedido da Gisele:
        # próximo passo é o Painel HUB resolver via Express e completar essa coluna).
        "preso_hub": _tab(B.get("preso_hub"), ["uf", "hub", "waybill", "cidade", "valor", "dias_parado"], {"valor": 2}),
        # Painel da Base (Central): motoristas com pacotes em mãos (em rota) e pacotes perto de virar perda
        "ofens": _tab(B.get("ofensores"), ["uf", "base", "motorista", "qtd", "valor"], {"valor": 2}),
        "quase_perda": _tab(_quase_perda(B), ["uf", "base", "qtd", "valor"], {"valor": 2}),
        # quando vence o login do SRM (o robô do WhatsApp avisa a Gisele no grupo de teste 48 h antes)
        "sessoes": _sessoes(),
        # 21/12: acareações em PROCESSAMENTO (a base já respondeu, falta a análise) -> lista no grupo DF-71 às 15h
        "acar_proc": _acar_proc(),
        "acar": _acar_resumo(ACAR_TODAS),
    }


ACAR_TIPOS = {0: "Suspeita de perda", 1: "Fake delivery", 2: "Itens errados ou faltantes", 3: "Itens danificados", 4: "Reclamação comercial", 5: "Reclame Aqui"}
# resultado do tratamento, com os nomes da tela do SRM (dicionário da própria tela, conferido em 28/12)
ACAR_RESULT = {0: "Fake delivery", 1: "Acareação válida", 2: "Extravio", 3: "Falta item", 5: "Produto não corresponde", 6: "Dados do destinatário errados", 7: "Sem resposta no prazo",
               8: "Resposta inválida", 10: "Perda confirmada", 11: "Rastreamento atualizado", 12: "Procedente", 13: "Improcedente"}
ACAR_RUINS = {0, 2, 3, 7, 8, 10, 12}


def _acar_resumo(todas):
    """28/12: acareações para a Dash Master. ab = abertas, uma a uma; fe = finalizadas somadas; ru = finalizadas com
    resultado ruim no mês atual, uma a uma. Sem nome, telefone nem texto do cliente."""
    if not todas:
        return None
    mes, ab, fe, ru = motor.agora().strftime("%Y-%m"), [], {}, []
    for r in todas:
        base, tipo = r.get("siteName") or "", ACAR_TIPOS.get(r.get("workOrderType"), "Outro")
        aj = r.get("waybillNumber") or r.get("scanNumber") or ""
        if not r.get("closedLoopTime"):
            if str(r.get("processingState")) != "3":   # 3 = cancelada
                ab.append([base, aj, tipo, int(r.get("processingState") or 0), str(r.get("createTime") or "")[:10], str(r.get("abortTime") or "")[:10],
                           1 if (r.get("newReplyTime") or r.get("delivererReplyTime")) else 0])
            continue
        res, fim = r.get("processingResult"), str(r.get("closedLoopTime"))[:10]
        k = (base, tipo, ACAR_RESULT.get(res, "Outro resultado"), fim[:7])
        fe[k] = fe.get(k, 0) + 1
        if res in ACAR_RUINS and fim[:7] == mes:
            ru.append([base, aj, tipo, ACAR_RESULT[res], fim])
    ab.sort(key=lambda x: (x[5], x[0]))
    ru.sort(key=lambda x: x[4], reverse=True)
    return {"gerado": motor.agora().strftime("%d/%m/%Y %H:%M"), "ab": ab, "fe": [list(k) + [v] for k, v in fe.items()], "ru": ru[:4000], "ru_total": len(ru)}


def _acar_proc():
    cols = ["uf", "base", "aj", "vence", "resposta", "resp_em", "motorista", "cliente", "valor", "tipo"]
    lin = []
    for r in ACAREACOES or []:
        if str(r.get("processingState")) != "1":
            continue
        lin.append([r.get("state") or "", r.get("siteName") or "", r.get("waybillNumber") or "",
                    str(r.get("abortTime") or "")[:10], (r.get("delivererNewReply") or r.get("newReply") or "").strip()[:120],
                    str(r.get("delivererReplyTime") or "")[:16], r.get("delivererName") or "", r.get("customerName") or "",
                    r.get("totalParcelDeclaredValue") or r.get("goodsTotal"), r.get("workOrderType")])
    lin.sort(key=lambda x: (x[0], x[1], x[3]))
    return {"c": cols, "d": lin}


def _sessoes():
    try:
        import vigia_srm
        v = vigia_srm.validade()
        return {"srm": v.strftime("%Y-%m-%d %H:%M") if v else None, "srm_ok": True}
    except Exception:
        return {"srm": None, "srm_ok": None}


def _quase_perda(B, de=10, ate=19):
    """Backlog vencido há 10-19 dias (vira perda com 20 dias vencido), por base."""
    try:
        l = B.get("lista")
        if l is None or not len(l):
            return pd.DataFrame(columns=["uf", "base", "qtd", "valor"])
        venc = (pd.Timestamp(B["hoje"]).normalize() - pd.to_datetime(l["SLA Anjun"], errors="coerce").dt.normalize()).dt.days
        x = l[(venc >= de) & (venc <= ate)]
        return (x.groupby(["UF", "BASE"]).agg(qtd=("Waybill", "size"), valor=("Valor", "sum")).reset_index()
                .rename(columns={"UF": "uf", "BASE": "base"}))
    except Exception:
        return pd.DataFrame(columns=["uf", "base", "qtd", "valor"])


def montar_emb(S):
    """SLA e causas por embarcador, com dicionário (arquivo leve) - filtro Embarcador da Dash Master."""
    import datetime as _dt
    dic, pos = {"b": [], "e": []}, {"b": {}, "e": {}}

    def cod(k, v):
        v = str(v)
        if v not in pos[k]:
            pos[k][v] = len(dic[k])
            dic[k].append(v)
        return pos[k][v]
    d, c = S.get("emb_dia", pd.DataFrame()), S.get("emb_causa", pd.DataFrame())
    return {"gerado": _dt.datetime.now(motor.FUSO).strftime("%d/%m/%Y %H:%M"), "mes": f"{S['hoje']:%Y-%m}", "dic": dic,
            "dia": [[cod("b", x[0]), cod("e", x[1])] + [int(v) for v in x[2:]] for x in d.itertuples(index=False)],
            "cau": [[cod("b", x[0]), cod("e", x[1]), int(x[2]), int(x[3])] for x in c.itertuples(index=False)]}


def montar_cubo(S, uf):
    """SLA e causas de um estado por embarcador, cidade, bairro, motorista e dia: filtros da Dash Master. Em colunas, com
    dicionário, e compactado (gzip em base64), porque aberto passa de vários MB."""
    import base64
    import datetime as _dt
    import gzip
    import json as _json
    nomes = {"b": "base", "e": "emb", "c": "cidade", "a": "bairro", "m": "motorista"}
    d, c = S.get("cubo", pd.DataFrame()), S.get("cubo_causa", pd.DataFrame())
    if not len(d):
        return None
    d, c = d[d["base"].str[:2] == uf].sort_values(list(nomes.values()) + ["dia"]), c[c["base"].str[:2] == uf]
    if not len(d):
        return None
    dic, D, C = {}, {}, {}
    for k, col in nomes.items():
        vals = sorted(set(d[col]) | set(c[col]))
        pos = {v: i for i, v in enumerate(vals)}
        dic[k], D[k], C[k] = vals, d[col].map(pos).tolist(), c[col].map(pos).tolist()
    for k, col in (("d", "dia"), ("p", "dem"), ("q", "suc"), ("r", "demb"), ("s", "sucb")):
        D[k] = d[col].astype(int).tolist()
    C["x"], C["n"] = c["causa"].astype(int).tolist(), c["pacotes"].astype(int).tolist()
    corpo = _json.dumps({"dic": dic, "dia": D, "cau": C}, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return {"gerado": _dt.datetime.now(motor.FUSO).strftime("%d/%m/%Y %H:%M"), "mes": f"{S['hoje']:%Y-%m}", "n": len(d),
            "z": base64.b64encode(gzip.compress(corpo, 9)).decode("ascii")}


def enviar_extra(svc, pasta, extra, log=print, nome=None):
    import json as _json
    from googleapiclient.http import MediaIoBaseUpload
    fid = None
    q = f"'{pasta}' in parents and name = '{nome or NOME_EXTRA}' and trashed = false"
    r = svc.files().list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute().get("files", [])
    if not r:
        log(f"   [MATRIZ] {nome or NOME_EXTRA} não existe na pasta do SLA (rode dashCriarArquivoExtra no Apps Script) - abas novas da dash sem dados")
        return
    fid = r[0]["id"]
    corpo = _json.dumps(extra, ensure_ascii=False, separators=(",", ":"), default=str).encode("utf-8")
    svc.files().update(fileId=fid, media_body=MediaIoBaseUpload(io.BytesIO(corpo), mimetype="application/json", resumable=True),
                       supportsAllDrives=True).execute()
    log(f"   [MATRIZ] {nome or 'dados extras da dashboard'} enviados ({len(corpo) // 1024} KB)")


def atualizar_grupos(svc, pasta, enviar, grupos, bases, conhecidas=(), log=print):
    """Acrescenta na planilha de grupos só as bases NOVAS de verdade (nunca vistas no histórico).
    Base que a Gisele apagou da planilha (inativa) não volta. Não apaga nada que ela escreveu."""
    novas = [b for b in bases if b not in grupos and b not in conhecidas]
    if not novas:
        return
    # regrava TODAS as colunas que a Gisele tem na planilha (ex.: E-MAIL DO RESPONSÁVEL), não só as 4 do robô
    linhas = [v.get("_linha") or {"UF": b[:2], "BASE": b, "GRUPO WHATSAPP": v.get("nome", ""), "LINK DO GRUPO": v.get("link", "")}
              for b, v in grupos.items()]
    cols = list(dict.fromkeys([c for l in linhas for c in l] or ["UF", "BASE", "GRUPO WHATSAPP", "LINK DO GRUPO"]))
    col_uf = next((c for c in cols if motor._norm(c) == "uf"), "UF")
    col_base = next((c for c in cols if motor._norm(c) == "base"), "BASE")
    linhas += [{col_uf: b[:2], col_base: b} for b in novas]
    df = pd.DataFrame(linhas).reindex(columns=cols).fillna("").sort_values([col_uf, col_base])
    tmp = Path(tempfile.gettempdir()) / "GRUPOS_WHATSAPP.xlsx"
    with pd.ExcelWriter(tmp) as w:
        df.to_excel(w, sheet_name="GRUPOS", index=False)
    enviar(tmp, pasta, NOME_GRUPOS)
    tmp.unlink(missing_ok=True)
    log(f"   [MATRIZ] {len(novas)} base(s) nova(s) na planilha {NOME_GRUPOS}")


def publicar(svc, sessao, pasta, enviar, completo, log=print, srm=None, express=None, rodada=""):
    """
    completo = a rodada baixou SLA e Backlog de todos os estados.
    Rodada só de Backlog: usa o SLA guardado da rodada das 04h.
    """
    S = _juntar(_RES["SLA"])
    B = _juntar(_RES["BACKLOG"])
    if S is not None:
        _cache_salvar("sla", S)
    else:
        S = _cache_ler("sla")
        if S is None:
            raise RuntimeError("sem SLA nesta rodada e sem SLA guardado (rode uma rodada completa)")
        log(f"   [MATRIZ] usando o SLA guardado de {S['hoje']:%d/%m %H:%M}")
    if B is not None:
        _cache_salvar("backlog", B)
    else:
        B = _cache_ler("backlog")
        if B is None:
            raise RuntimeError("sem Backlog nesta rodada e sem Backlog guardado")

    id_matriz = _achar(svc, pasta, NOME_MATRIZ)
    if not id_matriz:
        raise RuntimeError(f"planilha '{NOME_MATRIZ}' não existe na pasta do SLA (crie uma vazia; o robô não cria arquivos)")
    hist = ler_historico(sessao, id_matriz, log)
    rodadas = ler_rodadas(sessao, id_matriz, log)
    id_grupos = _achar(svc, pasta, NOME_GRUPOS)
    grupos = {}
    if id_grupos:
        grupos, _ = ler_grupos(sessao, id_grupos, log)
    else:
        log(f"   [MATRIZ] planilha '{NOME_GRUPOS}' não existe ainda - mensagens sem grupo")

    if srm is not None:
        try:
            definir_contatos_srm(srm, B["lista"]["Waybill"].tolist(), log)
        except Exception as e:
            log(f"   [MATRIZ] contatos: não buscados ({e})")
    try:
        produtos_na_mensagem(B, express, log)
    except Exception as e:
        log(f"   [MATRIZ] produtos: não colocados na mensagem ({e})")

    # planilhas das bases (criadas pela Gisele com o CriarPlanilhasBases.gs): links + dados para o robô público
    # (15/12: depois de ~55 min de rodada a conexão com o Drive caiu - "Broken pipe" - e a evolução saiu SEM o link;
    #  agora reconecta com as mesmas credenciais e tenta de novo)
    links, id_dados = {}, None
    for tentativa in range(4):
        try:
            links, id_dados = planilhas_das_bases(svc, pasta)
            log(f"   [MATRIZ] planilhas das bases: {len(links)} encontradas")
            break
        except Exception as e:
            log(f"   [MATRIZ] pasta das planilhas das bases não lida (tentativa {tentativa + 1}/4: {e})")
            time.sleep(10 * (tentativa + 1))
            try:
                from googleapiclient.discovery import build
                svc = build("drive", "v3", credentials=svc._http.credentials, cache_discovery=False)
            except Exception as e2:
                log(f"   [MATRIZ] reconexão com o Drive falhou ({e2})")

    # só a rodada completa (04h) tira a foto do dia: o "melhorou/piorou" compara 04h com 04h
    tmp = Path(tempfile.gettempdir()) / "MATRIZ_SLA_BACKLOG.xlsx"
    # foto do dia (o "melhorou/piorou" do boletim compara 04h com 04h): só na rodada da manhã ou numa rodada manual
    foto_dia = completo and rodada in ("", matriz.RODADA_MANHA)
    _, msgs, hist_novo = matriz.gerar(S, B, tmp, hist_antigo=hist, grupos=grupos, links=links,
                                      acareacoes=acareacoes_por_base(S, B),
                                      tirar_foto=foto_dia, rodadas_antigas=rodadas, rodada=rodada)
    enviar(tmp, pasta, NOME_MATRIZ)
    tmp.unlink(missing_ok=True)
    log(f"   [MATRIZ] OK: {len(msgs)} bases, histórico {len(hist_novo)} linhas")

    try:   # dados extras para as abas novas da dashboard (distância, transporte, previsão, alertas, perdas, CEP, ranking)
        enviar_extra(svc, pasta, montar_extra(S, B, hist_novo), log)
    except Exception as e:
        log(f"   [MATRIZ] dados extras da dashboard não enviados ({e})")
    try:   # a Dash Master cria o arquivo (masterPesado); aqui só atualiza. Sem dado, mantém o que já está lá
        E = montar_emb(S)
        if E["dia"]:
            enviar_extra(svc, pasta, E, log, "_DASH_EMB.json")
    except Exception as e:
        log(f"   [MATRIZ] SLA por embarcador não enviado ({e})")
    for uf in ("AC", "MS", "MT", "TO", "RO", "GO", "DF"):   # cidade, bairro e motorista: um arquivo por estado
        try:
            E = montar_cubo(S, uf)
            if E:
                enviar_extra(svc, pasta, E, log, f"_DASH_LOCAL_{uf}.json")
        except Exception as e:
            log(f"   [MATRIZ] SLA por cidade, bairro e motorista de {uf} não enviado ({type(e).__name__})")

    if id_dados:   # SLA + Backlog de todas as bases, compactado, para o robô público gravar as 95 planilhas
        try:
            enviar_dados_bases(svc, id_dados, S, B, ACAREACOES, CONTATOS_SRM)
            log("   [MATRIZ] dados das bases enviados")
        except Exception as e:
            log(f"   [MATRIZ] dados das bases não enviados ({e})")

    if id_grupos:
        bases = sorted(set(S["bases"]["base"]) | set(B["bases"]["base"]))
        try:
            conhecidas = set(hist["base"]) if hist is not None and len(hist) else set()
            atualizar_grupos(svc, pasta, enviar, grupos, bases, conhecidas, log)
        except Exception as e:
            log(f"   [MATRIZ] grupos não atualizados ({e})")
