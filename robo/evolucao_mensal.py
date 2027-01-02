# -*- coding: utf-8 -*-
"""
evolucao_mensal.py - evolucao mes a mes do ano (SLA Anjun, SLA Base, volume) por estado e por base.

Fontes:
  - meses fechados: pastas "1. Janeiro" ... dentro de "Bases Consolidadas" do SLA (BD_<UF> de cada mes)
  - mes atual: os BDs que o robo acabou de baixar (ou os BD_<UF> da raiz da pasta)
Saidas (na pasta "Bases Consolidadas" do SLA; criadas uma vez pelo criar_planilhas_evolucao.py):
  - "_EVOLUCAO_MENSAL_DADOS"  : tabela longa (cache; meses fechados nao sao recalculados)
  - "📈 EVOLUÇÃO MENSAL"       : planilha visual (estados x meses, bases x meses, graficos)

Regras (iguais ao Codigo.gs da Matriz):
  SLA Anjun = pacotes com "Horario em que deve ser entregue" no mes (sem devolvidos);
              no prazo = entregue/assinado com "Tempo de Assinatura" <= prazo.
  SLA Base  = "Horario de entrega solicitado" no mes (vazio: entrada + dias da cidade, padrao 2).
"""
import io
import os
import re
import datetime as dt

import numpy as np
import pandas as pd

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
         "Setembro", "Outubro", "Novembro", "Dezembro"]
NOME_DADOS = "_EVOLUCAO_MENSAL_DADOS"
NOME_VISUAL = "📈 EVOLUÇÃO MENSAL"
COLS = ["ano", "mes", "uf", "base", "embarcador", "pacotes", "no_prazo", "pacotes_base", "no_prazo_base",
        "entregues", "recebidos", "chegou_vencido", "fonte", "atualizado"]
COLS_DIA = ["ano", "mes", "uf", "base", "dia", "pacotes", "no_prazo", "pacotes_base", "no_prazo_base",
            "chegou_vencido", "nao_entregue", "ocorrencias", "recebidos", "entregues", "fonte", "atualizado"]
COLS_DEMB = ["ano", "mes", "uf", "dia", "embarcador", "pacotes", "no_prazo", "chegou_vencido", "fonte", "atualizado"]
COLS_MOT = ["ano", "mes", "uf", "base", "entregador", "pacotes", "no_prazo", "entregues", "chegou_vencido",
            "nao_entregue", "falhas", "falhas_base", "fonte", "atualizado"]
COLS_HUB = ["ano", "mes", "uf", "hub", "pacotes", "no_prazo", "chegou_vencido", "fonte", "atualizado"]
COLS_CID = ["ano", "mes", "uf", "base", "cidade", "pacotes", "no_prazo", "pacotes_base", "no_prazo_base",
            "chegou_vencido", "entregues", "recebidos", "nao_entregue", "falhas", "falhas_base", "fonte", "atualizado"]
COLS_OCO = ["ano", "mes", "uf", "base", "motivo", "pacotes", "fonte", "atualizado"]
COLS_CAU = ["ano", "mes", "uf", "base", "causa", "pacotes", "fonte", "atualizado"]
COLS_PER = ["ano", "mes", "uf", "base", "tipo", "motorista", "qtd", "valor", "fonte", "atualizado"]
COLS_PDET = ["ano", "mes", "uf", "base", "data", "waybill", "tipo", "motorista", "valor", "ultimo_rastreio", "fonte", "atualizado"]
COLS_POND = ["ano", "mes", "uf", "base", "ponto", "rastreio", "qtd", "valor", "fonte", "atualizado"]
PASTA_PERDAS = "1U74-x2g1O_nn_4zKgq4Hd7tT6d5ELhWb"   # "3. Controle de Perdas": planilhas "10. Perdas_Outubro"...
MESES_PDET = 3   # meses guardados pacote a pacote na aba PERDAS_DET
ABAS = {"MENSAL": COLS, "DIARIO": COLS_DIA, "CIDADES": COLS_CID, "OCORRENCIAS": COLS_OCO,
        "DIARIO_EMB": COLS_DEMB, "MOTORISTAS": COLS_MOT, "HUBS": COLS_HUB,
        "CAUSAS": COLS_CAU, "PERDAS": COLS_PER, "PERDAS_DET": COLS_PDET, "PERDAS_ONDE": COLS_POND}   # abas do "_EVOLUCAO_MENSAL_DADOS" (MENSAL 1a)
NUM = ["pacotes","no_prazo", "pacotes_base", "no_prazo_base", "entregues", "recebidos", "chegou_vencido"]

# Mesmas regras do Embarcadores.gs (EMB_CONFIG.REGRAS): 1a coluna que casar vence.
REGRAS_EMB = [
    ("SHEIN", r"SHEIN"), ("TIKTOK", r"TIK\s*[-_]?\s*TOK"), ("KWAI", r"KWAI"), ("TEMU", r"TEMU"),
    ("SHOPEE", r"SHOPEE"), ("MERCADO LIVRE", r"MERCADO\s*LIVRE|MERCADOLIVRE"), ("AMAZON", r"AMAZON"),
    ("ALIEXPRESS", r"ALI\s*EXPRESS|ALIBABA|HANGYU[\s_-]*AE|[（(]AE(?![A-Z])"), ("C&A", r"^(?:C&A|C&_|CEA)"),
    ("CASAS BAHIA", r"CASAS\s*BAHIA"), ("MAGALU", r"MAGALU|MAGAZINE\s*LUIZA"),
]
MAX_EMB = 15   # por estado/mes; o resto vira OUTROS


def _limpo(s):
    import unicodedata
    s = s.astype("string").fillna("").map(lambda v: unicodedata.normalize("NFD", v))
    return s.str.replace(r"[̀-ͯ]", "", regex=True).str.upper().str.replace(r"\s+", " ", regex=True).str.strip()


def embarcador(df):
    """Nome do embarcador por linha (SHEIN, TIKTOK...). Sem as colunas no BD: 'N/D'."""
    c1 = _limpo(_col(df, "nomedocliente"))
    c2 = _limpo(_col(df, "nomedoclientemerchant"))
    if (c1 == "").all() and (c2 == "").all():
        return pd.Series("N/D", index=df.index, dtype="string")
    out = pd.Series(pd.NA, index=df.index, dtype="string")
    for col in (c1, c2):
        for nome, rx in REGRAS_EMB:
            out[out.isna() & col.str.contains(rx, regex=True)] = nome
    resto = out.isna()
    out[resto] = c1[resto].where(c1[resto] != "", c2[resto]).str[:40].replace("", "N/D")
    return out
PASTA_MIME = "application/vnd.google-apps.folder"
PLANILHA_MIME = "application/vnd.google-apps.spreadsheet"


def _norm(c):
    import unicodedata
    c = unicodedata.normalize("NFD", str(c).lower())
    return "".join(ch for ch in c if ch.isascii() and ch.isalnum())


def _col(df, *nomes):
    m = {_norm(c): c for c in df.columns}
    for n in nomes:
        if n in m:
            return df[m[n]]
    for n in nomes:   # 'contem' (ex.: "Tempo de entrada  no ponto" com espaco duplo)
        for k, c in m.items():
            if n in k:
                return df[c]
    return pd.Series([None] * len(df), index=df.index)


def _data(s):
    s = s.astype("string").str.strip()
    iso = pd.to_datetime(s, format="%Y-%m-%d %H:%M:%S", errors="coerce")
    falta = iso.isna() & s.notna() & (s != "")
    if falta.any():
        iso[falta] = pd.to_datetime(s[falta], dayfirst=True, errors="coerce")
    return iso


def _agora():
    """Hora de Brasília (AGORA_FIXO só nos testes)."""
    fixo = os.environ.get("AGORA_FIXO")
    return pd.Timestamp(fixo) if fixo else pd.Timestamp.now(tz="America/Sao_Paulo").tz_localize(None)


def resumo(df, ano, mes, uf, fonte):
    """Uma linha por base: indicadores do mes 'mes/ano' a partir de um BD de SLA."""
    return resumos(df, ano, mes, uf, fonte)["MENSAL"]


def resumos(df, ano, mes, uf, fonte):
    """
    Indicadores do mes 'mes/ano' a partir de um BD de SLA, em 3 tabelas:
      MENSAL : base x embarcador
      DIARIO : base x dia do mes (pacotes/no prazo/chegou vencido pelo dia do prazo,
               recebidos pelo dia da entrada, entregues pelo dia da assinatura)
      CIDADES: base x cidade do destinatario
      OCORRENCIAS: base x motivo da ocorrencia (pacotes com prazo no mes)
      DIARIO_EMB: estado x dia x embarcador · MOTORISTAS: base x entregador · HUBS: HUB de transito
    """
    base =_col(df, "pontoresponsavel").astype("string").str.strip().str.upper().fillna("N/D")
    status = _col(df, "statusdopacote").astype("string").str.lower().fillna("")
    prazo = _data(_col(df, "horarioemquedeveserentregue"))
    prazo_b = _data(_col(df, "horariodeentregasolicitado"))
    entrada = _data(_col(df, "tempodeentradanoponto", "tempodeentrada"))
    entrega = _data(_col(df, "tempodeassinatura"))
    ult = _data(_col(df, "ultimodataderastreio"))
    cidade = _col(df, "cidadedodestinatario").astype("string").str.upper().fillna("N/D")

    entregue = status.str.contains("entregue|assinado", regex=True)
    devolvido = status.str.contains("devolvido|cancelado|retorna", regex=True)
    criado = status.str.contains("pedido criado", regex=False) & entrada.isna()   # 29/12: ainda com o embarcador, fora do SLA
    entrega = entrega.where(entrega.notna() | ~entregue, ult)

    # SLA Base vazio: entrada + dias mais comuns da cidade (aprendidos do proprio BD), senao 2
    dias = ((prazo_b - entrada).dt.total_seconds() / 86400).round()
    ok = dias.notna() & (dias > 0)
    moda = pd.DataFrame({"c": cidade[ok], "d": dias[ok]}).groupby("c")["d"].agg(lambda x: x.mode().iloc[0]) \
        if ok.any() else pd.Series(dtype=float)
    estim = entrada + pd.to_timedelta(cidade.map(moda).fillna(2), unit="D")
    prazo_b = prazo_b.fillna(estim)

    no_mes = lambda d: (d.dt.year == ano) & (d.dt.month == mes)
    a = no_mes(prazo) & ~devolvido & ~criado
    b = no_mes(prazo_b) & ~devolvido
    emb = embarcador(df)
    t = pd.DataFrame({
        "base": base,
        "embarcador": emb,
        "pacotes": a,
        "no_prazo": a & entregue & (entrega <= prazo),
        "pacotes_base": b,
        "no_prazo_base": b & entregue & (entrega <= prazo_b),
        "entregues": entregue & no_mes(entrega),
        "recebidos": no_mes(entrada),
        "chegou_vencido": a & (entrada > prazo),
        "nao_entregue": a & ~entregue,
    })
    # falhas de verdade: prazo JÁ ENCERRADO (antes de hoje) e não entregue no prazo. "pacotes - no_prazo" contava
    # também pacote que ainda está dentro do prazo. falhas_base = as que chegaram na base a tempo (base/motorista).
    hoje0 = _agora().normalize()
    fechado = a & (prazo < hoje0)
    t["falhas"] = fechado & ~t["no_prazo"]
    t["falhas_base"] = t["falhas"] & ~(entrada > prazo)
    motivo = _col(df, "motivodaocorrencia").astype("string").str.strip()
    t["ocorrencias"] = a & motivo.notna() & (motivo != "")
    # embarcadores pequenos viram OUTROS (mantem a tabela enxuta)
    vol = t.loc[t["pacotes"], "embarcador"].value_counts()
    grandes = set(vol.index[:MAX_EMB]) | {"SHEIN", "TIKTOK"}
    t["embarcador"] = t["embarcador"].where(t["embarcador"].isin(grandes), "OUTROS")
    agora = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    # 29/12 (Gisele): os totais do mês contam só dias FECHADOS (até ontem), como no boletim. O DIARIO guarda todos os dias. Mês passado não muda.
    m = t.copy()
    for col in ("pacotes", "no_prazo", "chegou_vencido", "nao_entregue", "ocorrencias"):
        m[col] = m[col] & fechado
    for col in ("pacotes_base", "no_prazo_base"):
        m[col] = m[col] & (prazo_b < hoje0)

    def fechar(g, cols):
        g.insert(0, "uf", uf)
        g.insert(0, "mes", mes)
        g.insert(0, "ano", ano)
        g["fonte"] = fonte
        g["atualizado"] = agora
        return g[cols].reset_index(drop=True)

    g = m.groupby(["base", "embarcador"]).sum(numeric_only=True).reset_index()
    g = g[(g["pacotes"] > 0) | (g["recebidos"] > 0) | (g["entregues"] > 0)]

    # por dia: cada indicador no dia da sua propria data
    def por_dia(data, cols):
        x = t.loc[data.notna(), ["base"] + cols].assign(dia=data.dt.day)
        return x.groupby(["base", "dia"])[cols].sum()
    d = pd.concat([
        por_dia(prazo.where(no_mes(prazo)), ["pacotes", "no_prazo", "chegou_vencido", "nao_entregue", "ocorrencias"]),
        por_dia(prazo_b.where(no_mes(prazo_b)), ["pacotes_base", "no_prazo_base"]),
        por_dia(entrada.where(no_mes(entrada)), ["recebidos"]),
        por_dia(entrega.where(no_mes(entrega) & entregue), ["entregues"]),
    ], axis=1).fillna(0).astype(int).reset_index()
    d["dia"] = d["dia"].astype(int)

    c = m.assign(cidade=cidade).groupby(["base", "cidade"])[COLS_CID[5:-2]].sum().reset_index()
    c = c[(c["pacotes"] > 0) | (c["pacotes_base"] > 0) | (c["recebidos"] > 0)]

    tem = m["ocorrencias"]
    o = pd.DataFrame({"base": base[tem], "motivo": motivo[tem].str[:60]}).value_counts().rename("pacotes").reset_index()

    x = t[a].assign(dia=prazo[a].dt.day.astype(int))
    de = x.groupby(["dia", "embarcador"])[["pacotes", "no_prazo", "chegou_vencido"]].sum().reset_index()

    ent = _col(df, "entregador").astype("string").str.strip().str.upper().fillna("N/D").replace("", "N/D")
    mo = m.assign(entregador=ent).groupby(["base", "entregador"])[COLS_MOT[5:-2]].sum().reset_index()
    mo = mo[(mo["pacotes"] > 0) | (mo["entregues"] > 0)]

    hub = _col(df, "hubdetransito").astype("string").str.strip().str.upper().fillna("N/D").replace("", "N/D")
    h = m[fechado].assign(hub=hub[fechado]).groupby("hub")[["pacotes", "no_prazo", "chegou_vencido"]].sum().reset_index()

    # causa de cada falha, com a mesma regra da aba GEROT (dashCausa_ no Dashboard_Back.gs)
    falhou = fechado & ~t["no_prazo"]
    saida = _data(_col(df, "tempodeentreganoponto"))
    liberado = _data(_col(df, "tempodeliberacaodoveiculo"))
    rota = _col(df, "conteudodaultimarota").astype("string").fillna("").str.upper()
    mot = motivo.fillna("").str.upper()
    dia1 = pd.Timedelta(hours=24)
    causa = np.select([
        entrada > prazo,
        entrada.isna() & (liberado.notna() | rota.str.contains(r"SAIU DO CENTRO DE TRANSBORDO|VE[IÍ]CULO FOI (?:DES)?BLOQUEADO|A CAMINHO", regex=True)),
        entrada.isna(),
        mot.str.contains("PERTENCE", regex=False) | rota.str.contains("PERTENCE", regex=False),
        mot.str.contains("PERDA", regex=False) | status.str.contains("perda", regex=False),
        entrada > prazo - dia1,
        mot != "",
        saida > prazo,
        saida > prazo - dia1,
        saida.notna(),
        entregue,
    ], [1, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11], default=8)
    ca = pd.DataFrame({"base": base[falhou], "causa": causa[falhou.to_numpy()]}).value_counts().rename("pacotes").reset_index()
    return {"MENSAL": fechar(g, COLS), "DIARIO": fechar(d, COLS_DIA), "CIDADES": fechar(c, COLS_CID),
            "OCORRENCIAS": fechar(o, COLS_OCO), "DIARIO_EMB": fechar(de, COLS_DEMB),
            "MOTORISTAS": fechar(mo, COLS_MOT), "HUBS": fechar(h, COLS_HUB), "CAUSAS": fechar(ca, COLS_CAU)}


# ---------------------------------------------------------------- Drive
def _filhos(svc, pasta, q=""):
    r = svc.files().list(q=f"'{pasta}' in parents and trashed = false {q}", pageSize=200,
                         fields="files(id,name,mimeType,modifiedTime,createdTime)",
                         supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
    return r.get("files", [])


def ler_planilha(sessao, file_id):
    r = sessao.get(f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=csv", timeout=600)
    r.raise_for_status()
    return pd.read_csv(io.BytesIO(r.content), dtype=str, keep_default_na=False, na_values=[""])


def pastas_dos_meses(svc, pasta_sla):
    """[(ano, mes, id da pasta)] das pastas '1. Janeiro' ... '12. Dezembro'.
    01/01/2027 (Gisele): os meses de cada ano ficam numa pasta com o ano no nome ("2026"); as soltas na raiz também valem.
    Ano da solta = o de quando ela foi criada (pasta de dezembro criada em janeiro é do ano anterior)."""
    def mes_de(p):
        if re.search(r"(?<!\d)20\d{2}(?!\d)", p["name"]):   # "1. SLA_2026" é a pasta do ANO, não a de janeiro
            return None
        m = re.match(r"\s*(\d{1,2})\s*\.", p["name"])
        return int(m.group(1)) if m and 1 <= int(m.group(1)) <= 12 else None
    achadas = {}
    for p in _filhos(svc, pasta_sla, f"and mimeType = '{PASTA_MIME}'"):
        mes = mes_de(p)
        if mes:
            criada = p.get("createdTime") or dt.date.today().isoformat()
            ano = int(criada[:4]) - (1 if mes > int(criada[5:7]) else 0)
            achadas.setdefault((ano, mes), p["id"])
            continue
        a = re.search(r"(?<!\d)(20\d{2})(?!\d)", p["name"])
        if a:
            for f in _filhos(svc, p["id"], f"and mimeType = '{PASTA_MIME}'"):
                if mes_de(f):
                    achadas[(int(a.group(1)), mes_de(f))] = f["id"]   # dentro da pasta do ano vale mais que a solta
    return [(a, m, i) for (a, m), i in sorted(achadas.items())]


def planilhas_perdas(svc):
    """Planilhas "N. Perdas_Mês" com mes, ano e pasta. 01/01/2027: a Gisele guardou as de 2026 em "1. Perdas_2026"; as soltas também valem.
    Ano da solta = o de quando foi criada (a de dezembro criada em janeiro é do ano anterior)."""
    def le(pasta, ano=None):
        out = []
        for f in _filhos(svc, pasta, f"and mimeType = '{PLANILHA_MIME}'"):
            m = re.match(r"\s*(\d+)\s*\.\s*Perdas_", f["name"])
            if m and 1 <= int(m.group(1)) <= 12:
                mes, c = int(m.group(1)), f["createdTime"]
                out.append({**f, "mes": mes, "pasta": pasta, "ano": ano or int(c[:4]) - (1 if mes > int(c[5:7]) else 0)})
        return out
    achadas = le(PASTA_PERDAS)
    for p in _filhos(svc, PASTA_PERDAS, f"and mimeType = '{PASTA_MIME}'"):
        a = re.search(r"(?<!\d)(20\d{2})(?!\d)", p["name"])
        if a:
            do_ano = le(p["id"], int(a.group(1)))
            tem = {(f["ano"], f["mes"]) for f in do_ano}
            achadas = [f for f in achadas if (f["ano"], f["mes"]) not in tem] + do_ano   # dentro da pasta do ano vale mais que a solta
    return achadas


def fontes_mensais(svc, pasta_sla):
    """[(ano, mes, uf, file_id, modifiedTime)] dos BD_<UF> das pastas dos meses."""
    out = []
    for ano, mes, pid in pastas_dos_meses(svc, pasta_sla):
        grupos = {}   # BD_DF e BD_DF_2 (17/12: estado grande dividido pelo prazo) = o mesmo estado
        for f in _filhos(svc, pid, f"and mimeType = '{PLANILHA_MIME}'"):
            u = re.search(r"BD[_ -]?([A-Z]{2})(_2)?\s*$", f["name"])
            if u:
                grupos.setdefault(u.group(1), []).append((bool(u.group(2)), f["id"], f["modifiedTime"]))
        for uf, fs in grupos.items():
            fs.sort()
            out.append((ano, mes, uf, "+".join(x[1] for x in fs), "+".join(x[2] for x in fs)))
    return out


def ler_varias(sessao, ids):
    """'id1+id2' -> as planilhas empilhadas (a 2ª parte de um estado dividido vem junto)."""
    dfs = []
    for i in [x for x in str(ids).split("+") if x]:
        try:
            dfs.append(ler_planilha(sessao, i))
        except pd.errors.EmptyDataError:   # BD_<UF>_2 recém-criado, sem nada
            pass
    dfs = [d for d in dfs if len(d)]
    return pd.concat(dfs, ignore_index=True) if len(dfs) > 1 else (dfs[0] if dfs else pd.DataFrame())


def _achar(svc, pasta, nome):
    f = _filhos(svc, pasta, f"and name = '{nome}' and mimeType = '{PLANILHA_MIME}'")
    return f[0]["id"] if f else None


# ---------------------------------------------------------------- dash de Perdas
def perdas_para_dash(t, ano):
    """01/01/2027: a dash de Perdas lê um arquivo por ano (_PERDAS_ANO_2026.json, _PERDAS_ANO_2027.json...), com o seletor de ano na tela."""
    u = t[t["ano"] == ano]
    return {"ano": int(ano), "atualizadoEm": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "registros": [[int(m), uf, b, "", tp, "Não informado" if mo in ("", "Sem motorista") else mo, int(q), round(float(v), 2)]
                          for m, uf, b, tp, mo, q, v in u[["mes", "uf", "base", "tipo", "motorista", "qtd", "valor"]].fillna("").itertuples(index=False)]}


def gravar_perdas_dash(pasta_sla, t, log=print):
    """Só atualiza arquivo que já existe (o Despertador cria o de cada ano). Nunca derruba a rodada."""
    try:
        import io
        import json
        import drive_api
        from googleapiclient.http import MediaIoBaseUpload
        svc = drive_api._svc()
        for f in _filhos(svc, pasta_sla, "and name contains '_PERDAS_ANO_'"):
            m = re.fullmatch(r"_PERDAS_ANO_(20\d{2})\.json", f["name"])
            if not m or (not (t["ano"] == int(m.group(1))).any() and int(m.group(1)) < dt.date.today().year):
                continue   # ano que já saiu do cache: fica como está
            o = perdas_para_dash(t, int(m.group(1)))
            c = io.BytesIO(json.dumps(o, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
            svc.files().update(fileId=f["id"], media_body=MediaIoBaseUpload(c, mimetype="application/json"), supportsAllDrives=True).execute()
            log(f"   [PERDAS] {f['name']}: {len(o['registros'])} linhas")
    except Exception as e:
        log(f"   [PERDAS] [AVISO] dash de perdas nao atualizada ({str(e)[:120]})")


# ---------------------------------------------------------------- planilha visual
def montar_xlsx(dados, caminho):
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    d = dados.copy()
    for c in NUM:
        d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0)
    meses = sorted(d["mes"].astype(int).unique())
    rot = [MESES[m - 1][:3].upper() for m in meses]
    cab_fill = PatternFill("solid", fgColor="202124")
    branco = Font(color="FFFFFF", bold=True)
    verde, amarelo, vermelho = (PatternFill("solid", fgColor=c) for c in ("D9EAD3", "FFF2CC", "F4CCCC"))

    def semaforo(ws, rng):
        ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThanOrEqual", formula=["0.98"], fill=verde))
        ws.conditional_formatting.add(rng, CellIsRule(operator="between", formula=["0.85", "0.9799"], fill=amarelo))
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0.85"], fill=vermelho))

    def bloco(ws, linha, titulo, chaves, tab, num, den, fmt):
        ws.cell(linha, 1, titulo).font = Font(bold=True, size=12)
        linha += 1
        for j, v in enumerate([tab.index.name or ""] + rot + (["ANO"] if den else ["TOTAL"]), 1):
            c = ws.cell(linha, j, v)
            c.fill, c.font, c.alignment = cab_fill, branco, Alignment(horizontal="center")
        ini = linha + 1
        for k in chaves:
            linha += 1
            ws.cell(linha, 1, k).font = Font(bold=True)
            for j, m in enumerate(meses, 2):
                n = num.get((k, m), 0)
                v = (n / den[(k, m)] if den.get((k, m)) else None) if den else n
                ws.cell(linha, j, v).number_format = fmt
            tot_n = sum(num.get((k, m), 0) for m in meses)
            tot = (tot_n / sum(den.get((k, m), 0) for m in meses) if sum(den.get((k, m), 0) for m in meses) else None) if den else tot_n
            c = ws.cell(linha, len(meses) + 2, tot)
            c.number_format, c.font = fmt, Font(bold=True)
        if den:
            semaforo(ws, f"B{ini}:{get_column_letter(len(meses) + 2)}{linha}")
        return linha + 2, ini

    wb = Workbook()
    # --- ESTADOS (inclui REGIONAL = soma de todos)
    ws = wb.active
    ws.title = "ESTADOS"
    r = d.copy()
    r["uf"] = "REGIONAL"
    t2 = pd.concat([d, r])
    est = {c: t2.groupby(["uf", "mes"])[c].sum().to_dict() for c in NUM}
    ufs = sorted(d["uf"].unique()) + ["REGIONAL"]
    tab = pd.DataFrame(index=pd.Index([], name="ESTADO"))
    ws.cell(1, 1, f"EVOLUÇÃO MENSAL {d['ano'].max()} — atualizado {dt.datetime.now():%d/%m/%Y %H:%M} · meta 98%").font = Font(bold=True, size=14)
    linha = 3
    linha, ini_sla = bloco(ws, linha, "SLA ANJUN %", ufs, tab, est["no_prazo"], est["pacotes"], "0.0%")
    linha, _ = bloco(ws, linha, "SLA BASE %", ufs, tab, est["no_prazo_base"], est["pacotes_base"], "0.0%")
    linha, _ = bloco(ws, linha, "PACOTES (SLA ANJUN)", ufs, tab, est["pacotes"], None, "#,##0")
    linha, _ = bloco(ws, linha, "ENTREGUES", ufs, tab, est["entregues"], None, "#,##0")
    linha, _ = bloco(ws, linha, "CHEGOU VENCIDO NA BASE", ufs, tab, est["chegou_vencido"], None, "#,##0")
    ws.column_dimensions["A"].width = 16
    for j in range(2, len(meses) + 3):
        ws.column_dimensions[get_column_letter(j)].width = 10
    ws.freeze_panes = "B3"

    # grafico SLA Anjun por estado
    ch = LineChart()
    ch.title, ch.y_axis.title, ch.height, ch.width = "SLA Anjun % por estado", "SLA", 9, 22
    ch.y_axis.number_format = "0%"
    dados_ref = Reference(ws, min_col=1, max_col=len(meses) + 1, min_row=ini_sla, max_row=ini_sla + len(ufs) - 1)
    ch.add_data(dados_ref, from_rows=True, titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, max_col=len(meses) + 1, min_row=ini_sla - 1))
    ws.add_chart(ch, f"{get_column_letter(len(meses) + 4)}3")

    # --- BASES (ordenadas por estado; SLA + volume)
    wb2 = wb.create_sheet("BASES")
    bs = {c: d.groupby(["base", "mes"])[c].sum().to_dict() for c in NUM}
    uf_base = d.groupby("base")["uf"].first()
    vol = d.groupby("base")["pacotes"].sum()
    bases = sorted(uf_base.index, key=lambda b: (uf_base[b], -vol.get(b, 0)))
    wb2.cell(1, 1, "SLA ANJUN % POR BASE (meta 98%) — clique no filtro da coluna A para escolher o estado").font = Font(bold=True, size=12)
    cab = ["BASE", "UF"] + rot + ["ANO", "Δ ÚLT. MÊS", "PACOTES ANO"]
    for j, v in enumerate(cab, 1):
        c = wb2.cell(3, j, v)
        c.fill, c.font, c.alignment = cab_fill, branco, Alignment(horizontal="center")
    li = 3
    for b in bases:
        li += 1
        wb2.cell(li, 1, b).font = Font(bold=True)
        wb2.cell(li, 2, uf_base[b])
        vals = []
        for j, m in enumerate(meses, 3):
            p = bs["pacotes"].get((b, m), 0)
            v = bs["no_prazo"].get((b, m), 0) / p if p else None
            vals.append(v)
            wb2.cell(li, j, v).number_format = "0.0%"
        tp = sum(bs["pacotes"].get((b, m), 0) for m in meses)
        wb2.cell(li, len(meses) + 3, sum(bs["no_prazo"].get((b, m), 0) for m in meses) / tp if tp else None).number_format = "0.0%"
        ult = [v for v in vals if v is not None]
        wb2.cell(li, len(meses) + 4, (ult[-1] - ult[-2]) if len(ult) >= 2 else None).number_format = "+0.0%;-0.0%;0.0%"
        wb2.cell(li, len(meses) + 5, tp).number_format = "#,##0"
    semaforo(wb2, f"C4:{get_column_letter(len(meses) + 3)}{li}")
    wb2.auto_filter.ref = f"A3:{get_column_letter(len(cab))}{li}"
    wb2.freeze_panes = "C4"
    wb2.column_dimensions["A"].width = 14
    for j in range(2, len(cab) + 1):
        wb2.column_dimensions[get_column_letter(j)].width = 10

    # --- BASES SLA BASE
    wb3 = wb.create_sheet("BASES SLA BASE")
    for j, v in enumerate(["BASE", "UF"] + rot + ["ANO"], 1):
        c = wb3.cell(1, j, v)
        c.fill, c.font = cab_fill, branco
    li = 1
    for b in bases:
        li += 1
        wb3.cell(li, 1, b).font = Font(bold=True)
        wb3.cell(li, 2, uf_base[b])
        for j, m in enumerate(meses, 3):
            p = bs["pacotes_base"].get((b, m), 0)
            wb3.cell(li, j, bs["no_prazo_base"].get((b, m), 0) / p if p else None).number_format = "0.0%"
        tp = sum(bs["pacotes_base"].get((b, m), 0) for m in meses)
        wb3.cell(li, len(meses) + 3, sum(bs["no_prazo_base"].get((b, m), 0) for m in meses) / tp if tp else None).number_format = "0.0%"
    semaforo(wb3, f"C2:{get_column_letter(len(meses) + 3)}{li}")
    wb3.auto_filter.ref = f"A1:{get_column_letter(len(meses) + 3)}{li}"
    wb3.freeze_panes = "C2"

    # --- EMBARCADORES (regional e por estado): SLA Anjun % e volume por mes
    tem_emb = (d["embarcador"].fillna("N/D") != "N/D")
    we = wb.create_sheet("EMBARCADORES")
    we.cell(1, 1, "SLA ANJUN % POR EMBARCADOR — meses sem o nome do cliente no BD aparecem vazios").font = Font(bold=True, size=12)
    cab = ["UF", "EMBARCADOR"] + rot + ["ANO", "PACOTES ANO"]
    for j, v in enumerate(cab, 1):
        c = we.cell(3, j, v)
        c.fill, c.font, c.alignment = cab_fill, branco, Alignment(horizontal="center")
    de = d[tem_emb]
    li = 3
    if len(de):
        reg = de.assign(uf="REGIONAL")
        eg = pd.concat([reg, de]).groupby(["uf", "embarcador", "mes"])[["pacotes", "no_prazo"]].sum()
        tot = eg.groupby(level=[0, 1])["pacotes"].sum()
        ordem_uf = ["REGIONAL"] + sorted(de["uf"].unique())
        for uf in ordem_uf:
            embs = tot[uf].sort_values(ascending=False).index if uf in tot.index.get_level_values(0) else []
            for e in embs:
                li += 1
                we.cell(li, 1, uf).font = Font(bold=uf == "REGIONAL")
                we.cell(li, 2, e).font = Font(bold=e in ("SHEIN", "TIKTOK"))
                for j, m in enumerate(meses, 3):
                    p, n = (eg.loc[(uf, e, m)] if (uf, e, m) in eg.index else (0, 0))
                    we.cell(li, j, n / p if p else None).number_format = "0.0%"
                p_ano = tot[(uf, e)]
                n_ano = eg.loc[(uf, e)]["no_prazo"].sum()
                we.cell(li, len(meses) + 3, n_ano / p_ano if p_ano else None).number_format = "0.0%"
                we.cell(li, len(meses) + 4, int(p_ano)).number_format = "#,##0"
        semaforo(we, f"C4:{get_column_letter(len(meses) + 3)}{li}")
    we.auto_filter.ref = f"A3:{get_column_letter(len(cab))}{max(li, 4)}"
    we.freeze_panes = "C4"
    we.column_dimensions["B"].width = 22

    # --- DADOS (tabela longa, para tabela dinamica)
    wb4 = wb.create_sheet("DADOS")
    saida = d.copy()
    saida["mes_nome"] = saida["mes"].astype(int).map(lambda m: MESES[m - 1])
    saida["sla_anjun"] = saida["no_prazo"] / saida["pacotes"].where(saida["pacotes"] > 0)
    saida["sla_base"] = saida["no_prazo_base"] / saida["pacotes_base"].where(saida["pacotes_base"] > 0)
    cols = ["ano", "mes", "mes_nome", "uf", "base", "embarcador", "pacotes", "no_prazo", "sla_anjun",
            "pacotes_base", "no_prazo_base", "sla_base", "entregues", "recebidos", "chegou_vencido"]
    wb4.append(cols)
    for row in saida.sort_values(["ano", "mes", "uf", "base"])[cols].itertuples(index=False):
        wb4.append([None if (v is pd.NA or v is None or (isinstance(v, float) and pd.isna(v))) else v for v in row])
    wb4.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{wb4.max_row}"
    wb.save(caminho)


# ---------------------------------------------------------------- orquestracao
def carregar_cache(svc, sessao, pasta_sla, log=print):
    """{aba: DataFrame} do "_EVOLUCAO_MENSAL_DADOS" (abas MENSAL, DIARIO, CIDADES, OCORRENCIAS)."""
    cache = {aba: pd.DataFrame(columns=cols) for aba, cols in ABAS.items()}
    id_dados = _achar(svc, pasta_sla, NOME_DADOS)   # 1a vez: nao existe (precisa da conta da Gisele para criar)
    if id_dados:
        try:
            r = sessao.get(f"https://docs.google.com/spreadsheets/d/{id_dados}/export?format=xlsx", timeout=900)
            r.raise_for_status()
            abas = pd.read_excel(io.BytesIO(r.content), sheet_name=None, dtype=str, keep_default_na=False, na_values=[""])
            nomes = list(abas)
            for aba, cols in ABAS.items():
                lido = abas.get(aba)
                if lido is None and aba == "MENSAL" and nomes:   # versao antiga: 1 aba so
                    lido = abas[nomes[0]]
                if lido is None or not len(lido) or "uf" not in lido.columns:
                    continue
                for c in cols:
                    if c not in lido.columns:
                        lido[c] = "N/D" if c == "embarcador" else None
                cache[aba] = lido[cols]
        except Exception as e:
            log(f"   [EVOLUCAO] cache ilegivel ({e}) - recalculando tudo")
    for t in cache.values():
        for c in ("ano", "mes"):
            t[c] = pd.to_numeric(t[c], errors="coerce")
    return cache


def publicar(pasta_sla, enviar, cache, novos, log=print):
    """Troca no cache os (ano, mes, uf) recalculados (por aba) e regrava as 2 planilhas.
    novos: lista de resumos(...) (dict por aba) ou de resumo(...) (so a aba MENSAL)."""
    import tempfile
    from pathlib import Path
    tmpdir = Path(tempfile.gettempdir())
    if isinstance(cache, pd.DataFrame):
        cache = {"MENSAL": cache}
    novos = [n if isinstance(n, dict) else {"MENSAL": n} for n in novos]
    saida = {}
    for aba, cols in ABAS.items():
        antigo = cache.get(aba, pd.DataFrame(columns=cols))
        partes = [n[aba] for n in novos if aba in n and len(n[aba])]
        chaves = {(int(n[aba]["ano"].iloc[0]), int(n[aba]["mes"].iloc[0]), n[aba]["uf"].iloc[0])
                  for n in novos if aba in n and len(n[aba])}
        if len(antigo) and chaves:
            antigo = antigo[[(int(a), int(m), u) not in chaves
                             for a, m, u in antigo[["ano", "mes", "uf"]].itertuples(index=False)]]
        t = pd.concat([antigo] + partes, ignore_index=True) if partes else antigo
        if len(t):
            t["ano"], t["mes"] = t["ano"].astype(int), t["mes"].astype(int)
        saida[aba] = t
    # 01/01/2027: aqui ficava só o ano mais novo; o 1º dado de 2027 apagou 2026 inteiro. Agora ficam os 2 últimos anos.
    ano = int(saida["MENSAL"]["ano"].max()) if len(saida["MENSAL"]) else dt.date.today().year
    perdidos = {(int(a), int(m)) for a, m in cache["MENSAL"][["ano", "mes"]].dropna().itertuples(index=False) if a >= ano - 1} - \
               {(int(a), int(m)) for a, m in saida["MENSAL"][["ano", "mes"]].itertuples(index=False)} if "MENSAL" in cache else set()
    if perdidos:
        raise RuntimeError(f"a gravação apagaria meses que já existem ({sorted(perdidos)}): nada gravado")
    for aba in ("PERDAS", "PERDAS_DET", "PERDAS_ONDE"):   # lidas do cache como texto
        for c in ("qtd", "valor"):
            if c in saida[aba].columns:
                saida[aba][c] = pd.to_numeric(saida[aba][c], errors="coerce").fillna(0)
    d = saida["PERDAS_DET"]
    if len(d):
        ym = d["ano"] * 12 + d["mes"]
        saida["PERDAS_DET"] = d[ym > ym.max() - MESES_PDET]
    saida = {aba: t[t["ano"] >= ano - 1].sort_values([c for c in ("ano", "mes", "uf", "base", "dia") if c in t.columns]) if len(t) else t
             for aba, t in saida.items()}
    t1 = tmpdir / "evolucao_dados.xlsx"
    with pd.ExcelWriter(t1) as xw:
        for aba, cols in ABAS.items():   # MENSAL primeiro: o Apps Script le a 1a aba
            saida[aba][cols].to_excel(xw, sheet_name=aba, index=False)
    enviar(t1, pasta_sla, NOME_DADOS)
    gravar_perdas_dash(pasta_sla, saida["PERDAS"], log)
    t2 = tmpdir / "evolucao_mensal.xlsx"
    vis = saida["MENSAL"]   # a planilha visual tem colunas por mês: mostra um ano (janeiro em andamento ainda mostra o ano que fechou)
    ano_vis = ano - 1 if dt.date.today().month == 1 and (vis["ano"] == ano - 1).any() else ano
    montar_xlsx(vis[vis["ano"] == ano_vis], t2)
    enviar(t2, pasta_sla, NOME_VISUAL)
    t1.unlink(missing_ok=True)
    t2.unlink(missing_ok=True)
    log(f"   [EVOLUCAO] " + " · ".join(f"{a} {len(t)}" for a, t in saida.items())
        + f" linhas (meses: {sorted({f'{int(a)}-{int(m):02d}' for a, m in saida['MENSAL'][['ano', 'mes']].itertuples(index=False)})})")


def _reais(s):
    """O CSV do Google vem no formato da planilha: 39,84 ou 1.234,56 (ou 39.84)."""
    s = s.astype("string").fillna("").str.replace(r"[^\d,.\-]", "", regex=True)
    br = s.str.contains(",")
    s = s.where(~br, s.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    return pd.to_numeric(s, errors="coerce").fillna(0)


def perdas_mes(df, ano, mes, fonte):
    """Planilha "N. Perdas_Mes" -> lista de {PERDAS, PERDAS_DET}, uma por estado."""
    txt = lambda c: _col(df, c).astype("string").fillna("").str.strip()
    t = pd.DataFrame({
        "base": txt("pontoresponsavel"), "tipo": txt("tipodeocorrencia"),
        "motorista": txt("distribuidor").replace("", "Sem motorista"),
        "valor": _reais(_col(df, "deducaopenal")),
        "data": txt("datahoradadeterminacaodaresponsabilidade").str[:10], "waybill": txt("numerodowaybill"),
        "ultimo_rastreio": txt("ultimorastreio").str[:60],
        "ponto": txt("ultimopontoderastreio").replace("", "N/D")})
    t = t[t["base"] != ""]
    agora = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    def fechar(x, uf, cols):
        return x.assign(ano=ano, mes=mes, uf=uf, fonte=fonte, atualizado=agora)[cols]
    saida = []
    for uf, u in t.groupby(t["base"].str[:2]):
        p = u.groupby(["base", "tipo", "motorista"], as_index=False).agg(qtd=("valor", "size"), valor=("valor", "sum"))
        sem = u[u["motorista"] == "Sem motorista"].assign(rastreio=lambda x: x["ultimo_rastreio"].str[:40].replace("", "N/D"))
        o = sem.groupby(["base", "ponto", "rastreio"], as_index=False).agg(qtd=("valor", "size"), valor=("valor", "sum"))
        saida.append({"PERDAS": fechar(p, uf, COLS_PER), "PERDAS_DET": fechar(u, uf, COLS_PDET), "PERDAS_ONDE": fechar(o, uf, COLS_POND)})
    return saida


def perdas_novas(svc, sessao, cache, log=print):
    """Refaz os meses cuja planilha de perdas mudou. O ano vem da data da determinacao."""
    t = cache["PERDAS"]
    feitos = {str(f) for f in t["fonte"]} if len(t) else set()   # pela planilha (id + data), nao pelo numero do mes: ha 2 anos no cache
    t = cache["PERDAS_ONDE"]
    f_onde = {str(f) for f in t["fonte"]} if len(t) else set()
    novos = []
    for f in planilhas_perdas(svc):
        mes, fonte = f["mes"], f"perdas:{f['id']}:{f['modifiedTime']}"
        if fonte in feitos and fonte in f_onde:
            continue
        log(f"   [EVOLUCAO] perdas de {MESES[mes - 1]}")
        df = ler_planilha(sessao, f["id"])
        anos = pd.to_datetime(_col(df, "datahoradadeterminacaodaresponsabilidade"), errors="coerce").dt.year.dropna()
        if len(anos):
            novos.extend(perdas_mes(df, int(anos.mode()[0]), mes, fonte))
    return novos


def atualizar(svc, sessao, pasta_sla, enviar, atuais=None, log=print):
    """
    Rodada diaria: recalcula o mes atual e os meses fechados cujo BD da pasta mensal mudou.
    As pastas "1. Janeiro"... sao a fonte dos meses fechados: trocou a planilha la, o mes e refeito.
    enviar: drive_api.atualizar_planilha(caminho_xlsx, pasta, nome).
    atuais: [resumos(...) do mes atual] ja calculados pelo robo. None = le os BD_<UF> da raiz.
    """
    hoje = dt.date.today()
    cache = carregar_cache(svc, sessao, pasta_sla, log)

    def feitos(aba):
        t = cache[aba]
        return {(int(a), int(m), u): str(f) for a, m, u, f in t[["ano", "mes", "uf", "fonte"]].itertuples(index=False)} if len(t) else {}
    f_mes, f_dia, f_cau = feitos("MENSAL"), feitos("DIARIO"), feitos("CAUSAS")
    novos = []
    for ano, mes, uf, fid, mod in fontes_mensais(svc, pasta_sla):
        if (ano, mes) == (hoje.year, hoje.month):
            continue
        fonte = f"pasta:{fid}:{mod}"
        if f_mes.get((ano, mes, uf)) == fonte and f_dia.get((ano, mes, uf)) == fonte and f_cau.get((ano, mes, uf)) == fonte:
            continue
        log(f"   [EVOLUCAO] {MESES[mes - 1]} {uf} (pasta do mes)")
        try:
            bd = ler_varias(sessao, fid)
            if not len(bd):   # planilha recém-criada, ainda vazia: não troca o mês por nada
                log(f"   [EVOLUCAO] {MESES[mes - 1]} {uf}: planilha vazia, mantido o que já havia")
                continue
            novos.append(resumos(bd, ano, mes, uf, fonte))
        except Exception as e:
            log(f"   [EVOLUCAO] [AVISO] {MESES[mes - 1]} {uf}: nao consegui ler ({e})")
    # mes atual: resumos ja calculados pelo robo (atuais) ou lidos dos BD_<UF> da raiz
    if atuais:
        novos.extend(atuais)
    else:
        grupos = {}
        for f in _filhos(svc, pasta_sla, f"and mimeType = '{PLANILHA_MIME}'"):
            u = re.fullmatch(r"BD_([A-Z]{2})(_2)?", f["name"].strip())
            if u:
                grupos.setdefault(u.group(1), []).append(f["id"])
        for uf, ids in grupos.items():
            novos.append(resumos(ler_varias(sessao, "+".join(ids)), hoje.year, hoje.month, uf, "atual"))
    try:
        novos.extend(perdas_novas(svc, sessao, cache, log))
    except Exception as e:
        log(f"   [EVOLUCAO] [AVISO] perdas: nao consegui ler ({e})")
    if not novos:
        log("   [EVOLUCAO] nada novo")
        return
    publicar(pasta_sla, enviar, cache, novos, log)
