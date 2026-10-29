# -*- coding: utf-8 -*-
"""
run_cloud.py - o que a nuvem (GitHub Actions) executa a cada rodada agendada.

Tudo pela API do SRM (sem navegador) e gravando DIRETO nas Planilhas Google:
1. Confere se a sessao do SRM (SRM.json) ainda vale. Se caiu: avisa e para.
2. Por estado: SLA (mes atual, enxuto) -> planilha BD_<UF> da pasta de SLA
              BACKLOG (mes passado + mes atual ate ontem) -> planilha BD_<UF> da pasta de Backlog
3. Rodada completa (todos os estados): refaz o BD_GERAL do Backlog.
4. Sai com 0 (ok), 1 (alguma falha) ou 2 (sessao caiu) -> o GitHub manda e-mail quando falha.

Variaveis de ambiente:
  ESTADOS        "AC MS MT TO RO GO DF"
  SRM_SESSAO     caminho do SRM.json
  DRIVE_TOKEN    caminho do token_drive.json
  PASTA_SLA      id da pasta "Bases Consolidadas" do SLA      (padrao abaixo)
  PASTA_BACKLOG  id da pasta "Bases Consolidadas" do Backlog  (padrao abaixo)
  ALERTA_REMETENTE, ALERTA_SENHA, ALERTA_PARA   (opcional - e-mail Gmail com senha de app)
"""
import os
import smtplib
import ssl
import sys
import tempfile
import time
import warnings
import datetime as dt
from email.message import EmailMessage
from pathlib import Path

import pandas as pd

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

from API.srm_api import (SRM, SessaoExpirada, ErroSRM, TEMPO_ESTIMADO_ENTREGA, TEMPO_ENTRADA_PONTO,
                         STATUS_BACKLOG, exportar_periodo)
from FUNCTIONS.enxugar import enxugar_bd
from drive_api import atualizar_planilha

TODOS = ["AC", "MS", "MT", "TO", "RO", "GO", "DF"]
ESTADOS = os.environ.get("ESTADOS", " ".join(TODOS)).split()
TIPOS = os.environ.get("TIPOS", "SLA BACKLOG").upper().split()   # "BACKLOG" = rodada curta (so backlog)
PASTA_SLA = os.environ.get("PASTA_SLA", "1TbyGzripz0UWUOeLjuy0qbyVToOt3uyi")          # 1. SLA.../3. BD_GO/Bases Consolidadas
PASTA_BACKLOG = os.environ.get("PASTA_BACKLOG", "1e4QlZxBpgg-Oh4nd6-jKnBJDbwMn4Xry")  # 2 . BACKLOG.../Bases Consolidadas
TEMP = Path(os.environ.get("PASTA_DOWNLOADS") or tempfile.mkdtemp(prefix="srm_"))


def log(msg):
    print(f"[{dt.datetime.now():%Y-%m-%d %H:%M:%S}] {msg}", flush=True)


def alerta(assunto, corpo):
    rem, senha, para = (os.environ.get(k, "").strip()
                        for k in ("ALERTA_REMETENTE", "ALERTA_SENHA", "ALERTA_PARA"))
    if not (rem and senha and para):
        log(f"(alerta por e-mail nao configurado) {assunto}")
        return
    try:
        m = EmailMessage()
        m["From"], m["To"], m["Subject"] = rem, para, assunto
        m.set_content(corpo)
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=ssl.create_default_context()) as s:
            s.login(rem, senha)
            s.send_message(m)
        log(f"alerta enviado para {para}")
    except Exception as e:
        log(f"falha ao enviar alerta: {e}")


def mes_atual():
    hoje = dt.date.today()
    inicio = hoje.replace(day=1)
    prox = (inicio + dt.timedelta(days=32)).replace(day=1)
    return inicio.isoformat(), (prox - dt.timedelta(days=1)).isoformat()


def periodos_backlog():
    """Mes passado completo + mes atual ate ontem (nunca mistura meses)."""
    hoje = dt.date.today()
    ini_mes = hoje.replace(day=1)
    fim_ant = ini_mes - dt.timedelta(days=1)
    saida = [(fim_ant.replace(day=1).isoformat(), fim_ant.isoformat())]
    ontem = hoje - dt.timedelta(days=1)
    if ontem >= ini_mes:
        saida.append((ini_mes.isoformat(), ontem.isoformat()))
    return saida


def ler(arquivos):
    return pd.concat([pd.read_excel(a) for a in arquivos], ignore_index=True)


def gravar(df, pasta, nome):
    """DataFrame -> .xlsx temporario -> Planilha Google 'nome' (mesmo ID se ja existir)."""
    tmp = TEMP / f"{nome}.xlsx"
    df.to_excel(tmp, index=False)
    atualizar_planilha(tmp, pasta, nome)
    tmp.unlink(missing_ok=True)


def limpar_temp(prefixo):
    for f in TEMP.glob(f"{prefixo}_*.xlsx"):
        f.unlink(missing_ok=True)


def sla(srm, uf):
    t0 = time.time()
    limpar_temp(f"SLA_{uf}")
    ini, fim = mes_atual()
    arquivos = exportar_periodo(srm, uf, ini, fim, TEMPO_ESTIMADO_ENTREGA, TEMP, "SLA")
    if not arquivos:
        log(f"SLA {uf}: sem dados no periodo - planilha mantida como estava")
        return
    df, resumo = enxugar_bd(ler(arquivos))
    log(f"SLA {uf}: {resumo}")
    gravar(df, PASTA_SLA, f"BD_{uf}")
    limpar_temp(f"SLA_{uf}")
    log(f"OK SLA {uf}: {len(df):,} linhas em {time.time() - t0:.0f}s".replace(",", "."))


def backlog(srm, uf):
    t0 = time.time()
    limpar_temp(f"BACKLOG_{uf}")
    arquivos = []
    for ini, fim in periodos_backlog():
        arquivos += exportar_periodo(srm, uf, ini, fim, TEMPO_ENTRADA_PONTO, TEMP, "BACKLOG", STATUS_BACKLOG)
    if not arquivos:
        log(f"BACKLOG {uf}: sem dados - planilha mantida como estava")
        return None
    df = ler(arquivos)
    gravar(df, PASTA_BACKLOG, f"BD_{uf}")
    limpar_temp(f"BACKLOG_{uf}")
    log(f"OK BACKLOG {uf}: {len(df):,} linhas em {time.time() - t0:.0f}s".replace(",", "."))
    return df


def main():
    log(f"RODADA NUVEM (API) - {' + '.join(TIPOS)} - estados: {' '.join(ESTADOS)}")
    try:
        srm = SRM(log=log)
        if not srm.sessao_ok():
            raise SessaoExpirada("o SRM recusou o token salvo")
    except SessaoExpirada as e:
        log(f"Sessao SRM: CAIU ({e})")
        alerta("SRM Anjun: a sessao caiu - precisa logar de novo",
               f"{dt.datetime.now():%d/%m %H:%M} - o robo na nuvem encontrou o SRM deslogado.\n"
               f"Detalhe: {e}\n\n"
               "No notebook, de dois cliques em C:\\GISELE\\CODIGOS\\NUVEM\\github\\atualizar_sessao.bat,\n"
               "resolva o reCAPTCHA e aperte ENTER. A proxima rodada ja usa a sessao nova.")
        sys.exit(2)
    except ErroSRM as e:
        log(f"SRM fora do ar: {e}")
        alerta("SRM Anjun: o site nao respondeu",
               f"{dt.datetime.now():%d/%m %H:%M} - {e}\nNada foi alterado nas planilhas. "
               "A proxima rodada agendada tenta de novo.")
        sys.exit(1)
    log("Sessao SRM: ativa")

    falhas, backlogs = [], {}
    try:
        for uf in ESTADOS:
            for nome, fn in (("SLA", sla), ("BACKLOG", backlog)):
                if nome not in TIPOS:
                    continue
                try:
                    r = fn(srm, uf)
                    if nome == "BACKLOG" and r is not None:
                        backlogs[uf] = r
                except SessaoExpirada:
                    raise
                except Exception as e:
                    log(f"[ERRO] {nome} {uf}: {e}")
                    falhas.append(f"{nome}/{uf}")
    except SessaoExpirada as e:
        log(f"Sessao caiu no meio da rodada: {e}")
        alerta("SRM Anjun: a sessao caiu no meio da rodada",
               f"Detalhe: {e}\n\nRode atualizar_sessao.bat no notebook.")
        sys.exit(2)

    # BD_GERAL so com a rodada completa (senao ficaria faltando estado)
    if "BACKLOG" in TIPOS and set(TODOS) <= set(ESTADOS) and not any(f.startswith("BACKLOG/") for f in falhas):
        try:
            geral = pd.concat([backlogs[u] for u in TODOS if u in backlogs], ignore_index=True)
            gravar(geral, PASTA_BACKLOG, "BD_GERAL")
            log(f"OK BD_GERAL: {len(geral):,} linhas".replace(",", "."))
        except Exception as e:
            log(f"[ERRO] BD_GERAL: {e}")
            falhas.append("BD_GERAL")

    if falhas:
        log("FIM COM FALHAS: " + ", ".join(falhas))
        alerta("SRM Anjun: rodada na nuvem terminou com falhas",
               "Falharam: " + ", ".join(falhas) +
               "\n\nVeja os detalhes no GitHub: repositorio robo-anjun > aba Actions.")
        sys.exit(1)
    log("FIM - tudo ok.")


if __name__ == "__main__":
    main()
