# -*- coding: utf-8 -*-
"""
enxugar.py - deixa o BD de SLA dentro do limite do Google Sheets (10 milhões de células).

O export do SRM vem com 35 colunas. Em setembro/26, GO (322 mil linhas = 11,3 mi de células)
e DF (406 mil linhas = 14,2 mi) passaram do limite: a conversão para Planilha Google falha e
o dashboard/Matriz continuam lendo a base antiga.

Aqui ficam só as colunas que o Código.gs e o Dashboard usam. Nome, endereço, telefone e CEP
do destinatário saem (não são usados e são dado pessoal). As datas viram data de verdade.
"""
import unicodedata

import pandas as pd

LIMITE_CELULAS = 10_000_000
FOLGA = 0.90   # usa no máximo 90% do limite: o mês ainda cresce até o último dia

# Todas as colunas que os scripts usam, na ordem do export.
ORDEM = [
    "Número do Waybill",
    "Horário em que deve ser entregue",   # SLA ANJUN
    "Horário de entrega solicitado",      # SLA BASE
    "Status do Pacote",
    "Nome do Cliente",                    # embarcador
    "Nome do Cliente Merchant",           # embarcador (SHEIN cross-border vem aqui)
    "Último data de rastreio",
    "Conteúdo da Última Rota",
    "Estado do Ponto",
    "HUB de trânsito",
    "Ponto Responsável",
    "Entregador",
    "Valor Declarado",
    "Tempo de Liberação do Veículo",
    "Tempo de entrada no ponto",
    "Tempo de Entrega no Ponto",
    "Tempo de Assinatura",
    "Tempo de Registro de Ocorrência",
    "Registrante da Ocorrência",
    "Motivo da Ocorrência",
    "Total de Tentativas de Entrega",
    "Tentativas Restantes",
    "Cidade do destinatário",
]

# Saem primeiro quando a base é grande demais (só alimentam colunas das listas ou são redundantes).
OPCIONAIS = {
    "Último data de rastreio",
    "Estado do Ponto",
    "Registrante da Ocorrência",
    "Total de Tentativas de Entrega",
    "Tentativas Restantes",
}

DATAS = {
    "Horário em que deve ser entregue", "Horário de entrega solicitado", "Último data de rastreio",
    "Tempo de Liberação do Veículo", "Tempo de entrada no ponto", "Tempo de Entrega no Ponto",
    "Tempo de Assinatura", "Tempo de Registro de Ocorrência",
}
NUMEROS = {"Valor Declarado", "Total de Tentativas de Entrega", "Tentativas Restantes"}


def _norm(txt):
    """Sem acento, sem espaço, minúsculo: 'Tempo de entrada  no ponto' == 'Tempo de entrada no ponto'."""
    txt = unicodedata.normalize("NFD", str(txt or ""))
    return "".join(c for c in txt if unicodedata.category(c) != "Mn" and not c.isspace()).lower()


def _para_data(s):
    conv = pd.to_datetime(s, format="%Y-%m-%d %H:%M:%S", errors="coerce")
    return conv.astype(object).where(conv.notna(), s)   # o que não converter fica como veio


def _para_numero(s):
    conv = pd.to_numeric(s, errors="coerce")
    return conv.astype(object).where(conv.notna(), s)


DIA_CORTE = 16   # 2ª planilha: prazo do dia 16 em diante


def dividir_bd(df, limite=LIMITE_CELULAS * FOLGA):
    """
    17/12: o DF passa de 10 milhões de células no meio do mês (484 mil linhas no dia 17, +15 mil/dia).
    Se o BD (já enxuto) não cabe numa planilha, divide pelo PRAZO ("Horário em que deve ser entregue"):
      parte 1 = prazo até o dia 15 do mês (e o que for de outro mês / sem prazo)
      parte 2 = prazo do dia 16 em diante
    Cada pacote fica em UMA planilha só (a dash soma as duas sem contar duas vezes).
    Devolve [df] (cabe) ou [parte1, parte2].
    """
    if (len(df) + 1) * max(len(df.columns), 1) <= limite:
        return [df]
    col = next((c for c in df.columns if _norm(c) == _norm("Horário em que deve ser entregue")), None)
    if col is None:
        return [df]
    prazo = pd.to_datetime(df[col], errors="coerce")
    ym = (prazo.dt.year * 100 + prazo.dt.month).dropna()
    if ym.empty:
        return [df]
    alvo = int(ym.mode()[0])   # o mês do BD (o mais comum)
    p2 = ((prazo.dt.year * 100 + prazo.dt.month) == alvo) & (prazo.dt.day >= DIA_CORTE)
    return [df[~p2].reset_index(drop=True), df[p2].reset_index(drop=True)]


def enxugar_bd(df):
    """
    Devolve (df_enxuto, resumo). Mantém o nome original de cada coluna.
    Se não reconhecer nenhuma coluna (layout do export mudou), devolve o df como veio.
    """
    pos = {_norm(c): c for c in df.columns}
    linhas = len(df) + 1
    cabe_tudo = linhas * len(ORDEM) <= LIMITE_CELULAS * FOLGA
    escolhidas = [n for n in ORDEM if cabe_tudo or n not in OPCIONAIS]

    originais = [pos[_norm(n)] for n in escolhidas if _norm(n) in pos]
    faltando = [n for n in escolhidas if _norm(n) not in pos]
    if not originais:
        return df, "layout desconhecido - arquivo mantido sem alteração"

    out = df[originais].copy()
    for n in escolhidas:
        c = pos.get(_norm(n))
        if c is None:
            continue
        if n in DATAS:
            out[c] = _para_data(out[c])
        elif n in NUMEROS:
            out[c] = _para_numero(out[c])

    celulas = linhas * len(originais)
    resumo = (f"{len(df):,} linhas x {len(originais)} colunas (antes {df.shape[1]}) = "
              f"{celulas:,} células (antes {linhas * df.shape[1]:,}; limite {LIMITE_CELULAS:,})").replace(",", ".")
    if not cabe_tudo:
        resumo += " | base grande: sem " + ", ".join(sorted(OPCIONAIS))
    if faltando:
        resumo += " | não vieram no export: " + ", ".join(faltando)
    if celulas > LIMITE_CELULAS:
        resumo += " | ATENÇÃO: ainda passa do limite do Google Sheets"
    return out, resumo
