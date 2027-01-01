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
from API.express_api import Express, SessaoExpirada as SessaoExpiradaExpress
from FUNCTIONS.enxugar import dividir_bd, enxugar_bd
from drive_api import atualizar_planilha, planilha_existe
import evolucao_mensal
try:   # matriz única SLA + Backlog (se faltar algo, o robô segue igual, só sem a matriz)
    import matriz_nuvem
except Exception as _e:
    matriz_nuvem = None
    print(f"(matriz desligada: {_e})", flush=True)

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


# Rodada: 04h17 (manhã, tira a foto do dia e monta o boletim) · 14h18 / 19h11 / 23h23 (evolução do dia).
# O "agora" fica fixo no início da rodada (AGORA_FIXO): a das 23h23 termina depois da meia-noite.
RODADA = os.environ.get("RODADA", "").strip()
os.environ.setdefault("AGORA_FIXO", dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
# Despertador antigo (sem o nome da rodada): a rodada da madrugada é a da manhã
if not RODADA and os.environ.get("GITHUB_ACTIONS") and 3 <= int(os.environ["AGORA_FIXO"][11:13]) < 7:
    RODADA = "04h17"


def hoje_rodada():
    return dt.datetime.strptime(os.environ["AGORA_FIXO"], "%Y-%m-%d %H:%M").date()


def mes_atual():
    hoje = hoje_rodada()
    inicio = hoje.replace(day=1)
    prox = (inicio + dt.timedelta(days=32)).replace(day=1)
    return inicio.isoformat(), (prox - dt.timedelta(days=1)).isoformat()


PASTA_PERDAS = evolucao_mensal.PASTA_PERDAS   # "3. Controle de Perdas"
DIAS_FECHAR_MES_PERDAS = 5   # até o dia 5 o mês anterior ainda é regravado


def pasta_das_perdas(ano, mes):
    """(pasta, nome) da planilha de perdas daquele mês e ano, ou (None, None). O nome não tem o ano: janeiro/2027 não pode apagar janeiro/2026."""
    import drive_api
    for f in evolucao_mensal.planilhas_perdas(drive_api._svc()):
        if (f["ano"], f["mes"]) == (ano, mes):
            return f["pasta"], f["name"]
    return None, None


def salvar_perdas_mes(srm):
    """Exporta o Controle de Perdas do SRM e grava "N. Perdas_Mês" na pasta de perdas (nunca derruba a rodada)."""
    hoje = hoje_rodada()
    ini_atual = hoje.replace(day=1)
    meses = [ini_atual]
    if hoje.day <= DIAS_FECHAR_MES_PERDAS:
        meses.insert(0, (ini_atual - dt.timedelta(days=1)).replace(day=1))
    for ini in meses:
        fim = (ini.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
        nome = f"{ini.month}. Perdas_{evolucao_mensal.MESES[ini.month - 1]}"
        arq = Path(TEMP) / f"PERDAS_{ini:%Y_%m}.xlsx"
        try:
            pasta, na_pasta = pasta_das_perdas(ini.year, ini.month)
            if not pasta:
                log(f"[AVISO] {nome}: não há planilha de {ini.year} na pasta de perdas - crie uma vazia com esse nome para eu gravar")
                continue
            if srm.exportar_perdas(ini.isoformat(), fim.isoformat(), arq) is True:
                atualizar_planilha(arq, pasta, na_pasta)
                log(f"OK {nome}: gravado na pasta de Controle de Perdas")
            else:
                log(f"   {nome}: SRM sem perdas no período")
        except SessaoExpirada:
            raise
        except Exception as e:
            log(f"[AVISO] {nome}: não gravado ({e})")
        finally:
            try:
                arq.unlink()
            except OSError:
                pass


def janela_perdas():
    """Mes passado inteiro + mes atual ate o fim (o Controle de Perdas, diferente do Backlog, pode olhar
    pacotes que ainda nao fecharam o mes)."""
    ini_atual, fim_atual = mes_atual()
    ini_passado = (dt.date.fromisoformat(ini_atual) - dt.timedelta(days=1)).replace(day=1)
    return ini_passado.isoformat(), fim_atual


# Tratamento de Acareação: vencimento (abortTime) pode estar bem no futuro - olha ate o fim do ano para nao
# perder nenhum caso aberto. Atualizar a data a cada virada de ano.
FIM_ACAREACAO = (dt.date.today() + dt.timedelta(days=90)).isoformat()   # 21/12: móvel (não precisa trocar na virada do ano)


def periodos_backlog():
    """Mes passado + mes atual ate ontem, sem misturar meses.
    28/12: de tarde o SRM trava ao exportar o mes inteiro (20 min de espera e nada). Em pedacos de ate 7 dias sai em ~1 min cada.
    Mes que acabou ha mais de 14 dias ja tem pouco backlog: vai inteiro."""
    hoje = hoje_rodada()
    ini_mes, ontem = hoje.replace(day=1), hoje - dt.timedelta(days=1)
    fim_ant = ini_mes - dt.timedelta(days=1)
    saida = []
    for ini, fim in [(fim_ant.replace(day=1), fim_ant), (ini_mes, ontem)]:
        passo = 40 if (hoje - fim).days > 14 else 7
        while ini <= fim:
            ate = min(fim, ini + dt.timedelta(days=passo - 1))
            saida.append((ini.isoformat(), ate.isoformat()))
            ini = ate + dt.timedelta(days=1)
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


# Varios estados numa exportacao so (cada exportacao tem ~40-50s fixos de fila no SRM).
# GO e DF ficam sozinhos no SLA: tem 300-400 mil linhas cada e juntos dariam timeout.
GRUPOS_SLA = [["AC", "MS", "MT", "TO", "RO"], ["GO"], ["DF"]]
RESUMOS_MES = []   # evolucao do mes atual (mensal, diario, cidades, ocorrencias), um por estado


def fmt(n):
    return f"{n:,}".replace(",", ".")


def separar_por_uf(df, ufs):
    """Divide o export pela coluna 'Estado do Ponto' (ou pelo prefixo do 'Ponto Responsavel')."""
    norm = {c: "".join(ch for ch in str(c).lower() if ch.isalnum()) for c in df.columns}
    col_uf = next((c for c, n in norm.items() if n == "estadodoponto"), None)
    col_base = next((c for c, n in norm.items() if n == "pontoresponsavel"), None)
    uf = df[col_uf].astype(str).str.strip().str.upper() if col_uf is not None else None
    if col_base is not None:
        pelo_ponto = df[col_base].astype(str).str.strip().str.upper().str[:2]
        uf = pelo_ponto if uf is None else uf.where(uf.isin(ufs), pelo_ponto)
    if uf is None:
        raise ValueError("export sem as colunas 'Estado do Ponto' e 'Ponto Responsavel'")
    partes = {u: df[uf == u].reset_index(drop=True) for u in ufs}
    sobra = len(df) - sum(len(p) for p in partes.values())
    if sobra:
        raise ValueError(f"{sobra} linha(s) sem estado reconhecido - nada gravado")
    return partes


DIA_MES_SEGUINTE = 10   # do dia 10 em diante já há pacote na base com prazo Anjun no mês que vem


def prazo_mes_seguinte(srm, grupo):
    """29/12 (Gisele): pacote que JÁ ENTROU na base com prazo Anjun no mês seguinte também tem que aparecer (a vencer, SLA Base
    e saída no dia seguinte). Só os que têm entrada na base. Se o SRM falhar aqui, a rodada segue sem eles."""
    hoje = hoje_rodada()
    if hoje.day < DIA_MES_SEGUINTE:
        return pd.DataFrame()
    ini = (hoje.replace(day=1) + dt.timedelta(days=32)).replace(day=1)
    fim = (ini + dt.timedelta(days=32)).replace(day=1) - dt.timedelta(days=1)
    try:
        arq = exportar_periodo(srm, grupo, ini.isoformat(), fim.isoformat(), TEMPO_ESTIMADO_ENTREGA, TEMP, "SLA_SEG")
        if not arq:
            return pd.DataFrame()
        d = ler(arq)
        d = d[evolucao_mensal._data(evolucao_mensal._col(d, "tempodeentradanoponto", "tempodeentrada")).notna()]
        log(f"SLA {'+'.join(grupo)}: {fmt(len(d))} pacotes já na base com prazo em {ini:%m/%Y}")
        return d
    except SessaoExpirada:
        raise
    except Exception as e:
        log(f"   [AVISO] SLA {'+'.join(grupo)}: prazos do mês seguinte não baixados ({e}); a rodada segue sem eles")
        return pd.DataFrame()


# ---- virada do mês (01/01/2027, Gisele): no dia 1 a dash mostra só o ÚLTIMO DIA do mês que fechou + o mês novo; o mês fechado inteiro
# vai para a pasta dele ("12. Dezembro"). Do dia 2 em diante o mês passado não aparece mais na dash.
def _prazo(df):
    return evolucao_mensal._data(evolucao_mensal._col(df, "horarioemquedeveserentregue"))


def pasta_do_mes(ano, mes):
    import drive_api
    return next((i for a, m, i in evolucao_mensal.pastas_dos_meses(drive_api._svc(), PASTA_SLA) if (a, m) == (ano, mes)), None)


def guardar_mes_fechado(uf, df, fim):
    """Grava o mês fechado nos BD_<UF> da pasta do mês (o Despertador deixa as planilhas criadas). Falhar aqui não derruba a rodada."""
    try:
        p = _prazo(df)
        mes = df[(p.dt.year == fim.year) & (p.dt.month == fim.month)].reset_index(drop=True)
        pasta = pasta_do_mes(fim.year, fim.month)
        if mes.empty or not pasta or not planilha_existe(pasta, f"BD_{uf}"):
            log(f"   [AVISO] {uf}: {fim:%m/%Y} não guardado (sem dados ou sem BD_{uf} na pasta do mês)")
            return
        enx, _ = enxugar_bd(mes)
        partes = dividir_bd(enx)
        tem2 = planilha_existe(pasta, f"BD_{uf}_2")
        if len(partes) == 2 and not tem2:
            log(f"   [AVISO] {uf}: {fim:%m/%Y} não cabe numa planilha e falta BD_{uf}_2 na pasta do mês - não guardado")
            return
        gravar(partes[0], pasta, f"BD_{uf}")
        if tem2:
            gravar(partes[1] if len(partes) == 2 else enx.head(0), pasta, f"BD_{uf}_2")
        log(f"OK {uf}: {fim:%m/%Y} guardado na pasta do mês ({fmt(len(mes))} linhas)")
    except SessaoExpirada:
        raise
    except Exception as e:
        log(f"   [AVISO] {uf}: {fim:%m/%Y} não guardado na pasta do mês ({e})")


def mes_fechado(uf, fim):
    """O mês fechado, lido da pasta dele: nas rodadas da tarde do dia 1 os totais do "mês" ainda são os dele."""
    try:
        import drive_api
        from google.auth.transport.requests import AuthorizedSession
        svc = drive_api._svc()
        ids = next((i for a, m, u, i, _ in evolucao_mensal.fontes_mensais(svc, PASTA_SLA) if (a, m, u) == (fim.year, fim.month, uf)), None)
        return evolucao_mensal.ler_varias(AuthorizedSession(svc._http.credentials), ids) if ids else pd.DataFrame()
    except Exception as e:
        log(f"   [AVISO] {uf}: {fim:%m/%Y} não lido da pasta do mês ({e})")
        return pd.DataFrame()


def sla(srm, grupo):
    """Uma exportacao para o grupo de estados -> uma planilha BD_<UF> por estado."""
    t0 = time.time()
    rotulo = "+".join(grupo)
    limpar_temp("SLA")
    ini, fim = mes_atual()
    arquivos = []
    # dia 1: de madrugada traz o mês que fechou inteiro; de dia (SRM lento, 01/12) só o último dia dele
    dia1, fim_ant = hoje_rodada().day == 1, dt.date.fromisoformat(ini) - dt.timedelta(days=1)
    cheio = dia1 and RODADA == "04h17"
    if dia1:
        arquivos += exportar_periodo(srm, grupo, (fim_ant.replace(day=1) if cheio else fim_ant).isoformat(), fim_ant.isoformat(),
                                     TEMPO_ESTIMADO_ENTREGA, TEMP, "SLA_ANT")
    arquivos += exportar_periodo(srm, grupo, ini, fim, TEMPO_ESTIMADO_ENTREGA, TEMP, "SLA")
    if not arquivos:
        log(f"SLA {rotulo}: sem dados no periodo - planilhas mantidas como estavam")
        return
    partes = separar_por_uf(pd.concat([ler(arquivos), prazo_mes_seguinte(srm, grupo)], ignore_index=True), grupo)
    limpar_temp("SLA")
    hoje = hoje_rodada()
    for uf, bruto in partes.items():
        if bruto.empty:
            log(f"SLA {uf}: sem dados no periodo - planilha mantida como estava")
            continue
        try:   # evolucao mensal do mes atual (com embarcador): calculada aqui, publicada no fim
            RESUMOS_MES.append(evolucao_mensal.resumos(bruto, hoje.year, hoje.month, uf, "atual"))
        except Exception as e:
            log(f"   [EVOLUCAO] {uf}: {e}")
        if matriz_nuvem:
            completo = bruto
            if dia1 and not cheio:   # o "mês" das mensagens de hoje é o que fechou: junta os outros dias dele
                ant = mes_fechado(uf, fim_ant)
                if len(ant):
                    completo = pd.concat([ant[_prazo(ant) < pd.Timestamp(fim_ant)], bruto], ignore_index=True)
            matriz_nuvem.coletar("SLA", uf, completo, log)
        if dia1:
            if cheio:
                guardar_mes_fechado(uf, bruto, fim_ant)
            pz = _prazo(bruto)
            bruto = bruto[~(pz < pd.Timestamp(fim_ant))].reset_index(drop=True)
        df, resumo = enxugar_bd(bruto)
        log(f"SLA {uf}: {resumo}")
        partes_bd = dividir_bd(df)
        if len(partes_bd) == 2 and not planilha_existe(PASTA_SLA, f"BD_{uf}_2"):
            # a dash de SLA cria o BD_<UF>_2 (DF e GO) na próxima atualização dela; até lá, uma planilha só
            log(f"   [AVISO] SLA {uf}: precisava dividir, mas BD_{uf}_2 ainda não existe na pasta - gravando numa só")
            partes_bd = [df]
        if len(partes_bd) == 1:
            gravar(df, PASTA_SLA, f"BD_{uf}")
            log(f"OK SLA {uf}: {fmt(len(df))} linhas")
            # se o mês passado tinha 2ª planilha, ela fica só com o cabeçalho (a dash ignora planilha vazia)
            if planilha_existe(PASTA_SLA, f"BD_{uf}_2"):
                gravar(df.head(0), PASTA_SLA, f"BD_{uf}_2")
        else:
            p1, p2 = partes_bd
            gravar(p1, PASTA_SLA, f"BD_{uf}")
            gravar(p2, PASTA_SLA, f"BD_{uf}_2")   # precisa existir: a conta de serviço não cria arquivo
            log(f"OK SLA {uf}: {fmt(len(df))} linhas em 2 planilhas · BD_{uf} (prazo até dia 15) {fmt(len(p1))}"
                f" · BD_{uf}_2 (dia 16 em diante) {fmt(len(p2))}")
    log(f"SLA {rotulo}: {time.time() - t0:.0f}s")


def backlog(srm, ufs):
    """Uma exportacao por mes com todos os estados -> BD_<UF> por estado. Devolve o df inteiro."""
    t0 = time.time()
    limpar_temp("BACKLOG")
    arquivos = []
    for ini, fim in periodos_backlog():   # o SRM nao aceita os dois meses no mesmo periodo
        arquivos += exportar_periodo(srm, ufs, ini, fim, TEMPO_ENTRADA_PONTO, TEMP, "BACKLOG", STATUS_BACKLOG)
    if not arquivos:
        log("BACKLOG: sem dados - planilhas mantidas como estavam")
        return None
    tudo = ler(arquivos)
    partes = separar_por_uf(tudo, ufs)
    limpar_temp("BACKLOG")
    for uf, df in partes.items():
        if df.empty:
            log(f"BACKLOG {uf}: sem dados - planilha mantida como estava")
            continue
        gravar(df, PASTA_BACKLOG, f"BD_{uf}")
        log(f"OK BACKLOG {uf}: {fmt(len(df))} linhas")
        if matriz_nuvem:
            matriz_nuvem.coletar("BACKLOG", uf, df, log)
    log(f"BACKLOG {'+'.join(ufs)}: {time.time() - t0:.0f}s")
    return tudo


def main():
    log(f"RODADA NUVEM (API) - {' + '.join(TIPOS)} - estados: {' '.join(ESTADOS)}"
        + (f" - rodada {RODADA}" if RODADA else "") + f" - agora fixo {os.environ['AGORA_FIXO']}")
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
    try:   # aviso ANTES de cair: o token do SRM vale 5 dias
        import vigia_srm
        h = vigia_srm.validade_horas()
        if h is not None:
            log(f"Sessao SRM: vence em {vigia_srm.validade():%d/%m %H:%M} ({h:.0f}h)")
            if h <= vigia_srm.HORAS_AVISO:
                alerta(f"⏰ SRM: a sessao vence {vigia_srm.validade():%d/%m as %H:%M} - renove antes",
                       f"Faltam {h:.0f} horas. Depois disso o robo para e o WhatsApp nao sai.\n\n" + vigia_srm.COMO_RENOVAR)
    except Exception as e:
        log(f"(nao consegui ler a validade da sessao: {e})")

    express = None   # Express: so pros telefones do backlog (ver API/express_api.py) - nao fatal
    try:
        express = Express(log=log)
        log("Sessao Express: ativa")
    except SessaoExpiradaExpress as e:
        log(f"Sessao Express: nao configurada ou caida ({e}) - contatos ficam so pelo SRM (mais lento)")
    except Exception as e:
        log(f"Sessao Express: erro ao abrir ({e}) - contatos ficam so pelo SRM (mais lento)")

    if matriz_nuvem and "BACKLOG" in TIPOS:
        try:
            ini_p, fim_p = janela_perdas()
            matriz_nuvem.definir_perdas_reais(srm, ini_p, fim_p, log)
            matriz_nuvem.definir_acareacoes(srm, ini_p, FIM_ACAREACAO, log)
        except Exception as e:
            log(f"   [MATRIZ] Perdas/Acareação (SRM) não lidas ({e})")

    # 02/12: o arquivo do mês na pasta "3. Controle de Perdas" ("12. Perdas_Dezembro"...) agora é o robô que grava,
    # com a exportação do Controle de Perdas do SRM. Mês atual em toda rodada; o mês que fechou só até o dia 5
    # (determinações que caem nos primeiros dias); depois disso ele não muda mais. A evolução lê esses arquivos.
    if set(TODOS) <= set(ESTADOS):
        salvar_perdas_mes(srm)

    falhas, geral = [], None
    ufs = [u for u in TODOS if u in ESTADOS] + [u for u in ESTADOS if u not in TODOS]
    try:
        if "SLA" in TIPOS:
            for grupo in GRUPOS_SLA + [[u for u in ufs if u not in sum(GRUPOS_SLA, [])]]:
                grupo = [u for u in grupo if u in ufs]
                if not grupo:
                    continue
                try:
                    sla(srm, grupo)
                except SessaoExpirada:
                    raise
                except Exception as e:
                    log(f"[ERRO] SLA {'+'.join(grupo)}: {e}")
                    falhas.append(f"SLA/{'+'.join(grupo)}")
        if "BACKLOG" in TIPOS:
            try:
                geral = backlog(srm, ufs)
            except SessaoExpirada:
                raise
            except Exception as e:
                log(f"[ERRO] BACKLOG: {e}")
                falhas.append("BACKLOG")
    except SessaoExpirada as e:
        log(f"Sessao caiu no meio da rodada: {e}")
        alerta("SRM Anjun: a sessao caiu no meio da rodada",
               f"Detalhe: {e}\n\nRode atualizar_sessao.bat no notebook.")
        sys.exit(2)

    # BD_GERAL so com todos os estados (senao ficaria faltando estado)
    if geral is not None and set(TODOS) <= set(ESTADOS):
        try:
            gravar(geral, PASTA_BACKLOG, "BD_GERAL")
            log(f"OK BD_GERAL: {fmt(len(geral))} linhas")
        except Exception as e:
            log(f"[ERRO] BD_GERAL: {e}")
            falhas.append("BD_GERAL")

    # evolucao mensal: so quando a rodada tem todos os estados (senao o mes ficaria incompleto)
    if RESUMOS_MES and set(TODOS) <= set(ESTADOS):
        try:
            import drive_api
            from google.auth.transport.requests import AuthorizedSession
            svc = drive_api._svc()
            evolucao_mensal.atualizar(svc, AuthorizedSession(svc._http.credentials), PASTA_SLA,
                                      atualizar_planilha, atuais=RESUMOS_MES, log=log)
        except Exception as e:
            log(f"[ERRO] EVOLUCAO MENSAL: {e}")
            falhas.append("EVOLUCAO")

    # matriz única SLA + Backlog: só com todos os estados (rodada só de Backlog usa o SLA guardado das 04h)
    if matriz_nuvem and set(TODOS) <= set(ESTADOS) and not falhas:
        try:
            import drive_api
            from google.auth.transport.requests import AuthorizedSession
            svc = drive_api._svc()
            matriz_nuvem.publicar(svc, AuthorizedSession(svc._http.credentials), PASTA_SLA, atualizar_planilha,
                                  completo=("SLA" in TIPOS and "BACKLOG" in TIPOS), log=log, srm=srm, express=express,
                                  rodada=RODADA)
        except Exception as e:
            log(f"[ERRO] MATRIZ: {e}")
            falhas.append("MATRIZ")

    if falhas:
        log("FIM COM FALHAS: " + ", ".join(falhas))
        alerta("SRM Anjun: rodada na nuvem terminou com falhas",
               "Falharam: " + ", ".join(falhas) +
               "\n\nVeja os detalhes no GitHub: repositorio robo-anjun > aba Actions.")
        sys.exit(1)
    log("FIM - tudo ok.")


if __name__ == "__main__":
    main()
