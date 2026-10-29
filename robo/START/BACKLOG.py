# -*- coding: utf-8 -*-
# VERSAO NUVEM (Cloud Run) - gerada a partir de START/BACKLOG.py.
# Diferencas: caminhos por variavel de ambiente, navegador invisivel (headless),
# e envio para o Google Drive pela API (drive_api.py) em vez de copiar para a pasta do Drive no Windows.
import os
import re
import time
import datetime as dt
import sys
import pandas as pd
import warnings
import shutil
from pathlib import Path
from playwright.sync_api import Playwright, sync_playwright, expect

# Suprimir avisos de estilo do openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Configurações de caminhos
BASE_DIR = Path(__file__).resolve().parent.parent
SESSION_FILE = Path(os.environ.get("SRM_SESSAO", str(BASE_DIR / "CONTA" / "SRM.json")))
OUTPUT_DIR = Path(os.environ.get("SAIDA_BACKLOG", r"C:\GISELE\DADOS\BACKLOG"))
TEMP_DIR = Path(os.environ.get("PASTA_DOWNLOADS", r"C:\GISELE\DOWNLOADS"))
HEADLESS = os.environ.get("HEADLESS", "1") != "0"
USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36")

# Adicionar o diretório base ao sys.path para permitir importações das pastas irmãs
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from FUNCTIONS.download import realizar_download
from drive_api import enviar_para_drive

# Configurações de Extração
ESTADOS = ["AC", "MS", "MT", "TO", "RO", "GO", "DF"]
NIVEIS_DIVISAO = [1, 2, 6, 10, 15, 31] # Divisão por nível se der Gateway Timeout

def get_backlog_ranges():
    """
    Retorna os intervalos de data para o Backlog:
    1. Mês passado completo.
    2. Mês atual até ontem (D-1).
    Importante: Nunca mistura meses diferentes no mesmo intervalo.
    """
    today = dt.date.today()
    
    # 1. Mês Passado
    first_this_month = today.replace(day=1)
    last_day_prev = first_this_month - dt.timedelta(days=1)
    start_prev = last_day_prev.replace(day=1)
    end_prev = last_day_prev
    
    # 2. Mês Atual até ontem
    start_curr = first_this_month
    end_curr = today - dt.timedelta(days=1)
    
    ranges = []
    ranges.append((start_prev.strftime("%Y-%m-%d"), end_prev.strftime("%Y-%m-%d")))
    
    # Se hoje for dia 1, o intervalo do mês atual até ontem seria inválido/vazio
    if end_curr >= start_curr:
        ranges.append((start_curr.strftime("%Y-%m-%d"), end_curr.strftime("%Y-%m-%d")))
        
    return ranges

def split_date_range(start_str, end_str, num_parts):
    """Divide um intervalo de datas em N partes."""
    start = dt.date.fromisoformat(start_str)
    end = dt.date.fromisoformat(end_str)
    total_days = (end - start).days + 1
    
    if num_parts >= total_days:
        return [( (start + dt.timedelta(days=i)).isoformat(), (start + dt.timedelta(days=i)).isoformat() ) for i in range(total_days)]
    
    parts = []
    chunk_size = total_days // num_parts
    for i in range(num_parts):
        p_start = start + dt.timedelta(days=i * chunk_size)
        if i == num_parts - 1:
            p_end = end
        else:
            p_end = start + dt.timedelta(days=(i + 1) * chunk_size - 1)
        parts.append((p_start.isoformat(), p_end.isoformat()))
    return parts

def monitor_gateway_error(page, timeout_ms=5000):
    """Monitora se a mensagem de erro de gateway aparece na tela."""
    try:
        error = page.get_by_text("网关超时！")
        if error.is_visible(timeout=timeout_ms):
            return True
    except:
        pass
    return False

def wait_for_loading(page, timeout_ms=120000):
    """Aguarda o elemento de 'Loading' com monitoramento de erro de Gateway."""
    loading = page.locator("div").filter(has_text="Loading").first
    start_time = time.time()
    try:
        if loading.is_visible(timeout=2000):
            while loading.is_visible(timeout=500):
                if monitor_gateway_error(page, timeout_ms=500): return True
                if (time.time() - start_time) * 1000 > timeout_ms: break
                time.sleep(0.5)
    except: pass
    if monitor_gateway_error(page, timeout_ms=2000): return True
    return False

def close_popups(page):
    """Fecha popups de aviso e clica em 'Não exibir mais' se aparecer e define zoom de 67%."""
    try:
        page.evaluate("document.body.style.zoom = '67%'")
        print("   [INFO] Zoom definido para 67%.")
    except Exception as e:
        print(f"   [AVISO] Falha ao definir zoom de 67%: {e}")

    try:
        nao_exibir = page.get_by_text(re.compile(r"Não exibir mais", re.I))
        if nao_exibir.is_visible(timeout=2000):
            print("   [INFO] Elemento 'Não exibir mais' detectado. Clicando...")
            nao_exibir.click()
            time.sleep(1)
    except Exception as e:
        print(f"   [AVISO] Falha ao tentar clicar em 'Não exibir mais': {e}")

    try:
        popup = page.get_by_text(re.compile(r"Lembrete de Vencimento", re.I))
        if popup.is_visible(timeout=2000):
            page.get_by_role("button", name="Fecha").click()
    except: pass

def fechar_avisos(page):
    """Versao nuvem: fecha QUALQUER aviso com botao 'Fecha' (ex.: 'Alerta de vencimento das acareacoes')."""
    for _ in range(5):
        try:
            botao = page.get_by_role("button", name=re.compile(r"^\s*Fecha(r)?\s*$", re.I))
            if botao.count() == 0 or not botao.first.is_visible(timeout=1000):
                return
            botao.first.click()
            print("   [INFO] Aviso fechado (botao 'Fecha').")
            time.sleep(1)
        except Exception:
            return


def extrair_periodo(page, state, start_date, end_date, level_idx=0):
    """Extrai um período, com lógica de subdivisão se houver erro."""
    print(f"   [INFO] Tentando extrair {state}: {start_date} ate {end_date} (Nivel {level_idx})")
    
    # 1. Reset da página
    page.goto("https://newsupplier.anjunexpress.com/#/views/packageCenter/packageQuery")
    page.reload()
    wait_for_loading(page, timeout_ms=30000)
    close_popups(page)
    fechar_avisos(page)
    time.sleep(1)

    # 2. Preencher Filtros específicos do BACKLOG
    print(f"      [DEBUG] Preenchendo filtros de BACKLOG para {state}...")
    
    # Tipo de tempo (Diferente do SLA)
    page.get_by_role("button", name="Tempo de Criação").click()
    page.get_by_role("menuitem", name="Tempo de entrada no ponto").click()
    
    # Status do Pacote (Múltipla Seleção)
    page.get_by_role("combobox", name="Status do Pacote").click()
    # De acordo com o solicitado: Aguardando entrega, Em rota, Anormal, Pocote armazenado, Aguardando entrada
    # Nota: Usamos regex para ser flexível com typos como 'Pocote'
    status_options = ["Aguardando entrega", "Em rota", "Anormal", "armazenado", "Aguardando entrada"]
    for status in status_options:
        try:
            page.get_by_role("option", name=re.compile(status, re.I)).click()
        except:
            pass
    # Clica fora ou pressiona Esc se necessário para fechar o combo, mas geralmente clicar no próximo campo resolve
    
    # Estado do Ponto
    page.get_by_role("combobox", name="Estado do Ponto").click()
    page.get_by_role("option", name=state, exact=True).click()
    
    # Datas
    page.get_by_role("combobox", name="Horário de início").click()
    page.get_by_role("textbox", name="Data inicial").fill(start_date)
    page.get_by_role("textbox", name="Data final").fill(end_date)
    page.get_by_role("button", name="Confirmar").click()

    # 3. Buscar
    page.get_by_role("button", name="Buscar").click()
    detectou_erro = wait_for_loading(page)

    # 4. Tratamento de Erro
    if detectou_erro:
        print(f"      [AVISO] Gateway Timeout! Subdividindo periodo...")
        if level_idx + 1 < len(NIVEIS_DIVISAO):
            num_partes = NIVEIS_DIVISAO[level_idx + 1]
            sub_ranges = split_date_range(start_date, end_date, num_partes)
            arquivos_parciais = []
            for s_start, s_end in sub_ranges:
                res = extrair_periodo(page, state, s_start, s_end, level_idx + 1)
                if isinstance(res, list): arquivos_parciais.extend(res)
                elif res: arquivos_parciais.append(res)
            return arquivos_parciais
        else:
            print(f"      [ERRO] Nivel maximo de divisao atingido.")
            return None

    # 5. Download
    temp_path = TEMP_DIR / f"BACKLOG_{state}_{start_date}_{end_date}.xlsx"
    res_dl = realizar_download(page, temp_path, wait_for_loading)
    
    if res_dl == "SEM_DADOS":
        return "SEM_DADOS"
    if res_dl:
        return temp_path
    return None

def concatenar_arquivos(lista_arquivos, destino):
    """Junta arquivos Excel parciais."""
    if not lista_arquivos: return False
    print(f"   [INFO] Concatenando {len(lista_arquivos)} partes para {destino.name}...")
    try:
        lista_dfs = [pd.read_excel(arq) for arq in lista_arquivos if Path(arq).exists()]
        if lista_dfs:
            pd.concat(lista_dfs, ignore_index=True).to_excel(destino, index=False)
            return True
    except Exception as e:
        print(f"   [ERRO CONCAT] {e}")
    return False

import argparse

def run(playwright: Playwright, state_override: str = None) -> None:
    browser = playwright.chromium.launch(
        headless=HEADLESS,
        args=["--window-size=800,600"]
    )
    
    if not SESSION_FILE.exists():
        print(f"[ERRO] Sessao nao encontrada em {SESSION_FILE}.")
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    TEMP_DIR.mkdir(parents=True, exist_ok=True)

    context = browser.new_context(
        storage_state=str(SESSION_FILE),
        viewport={"width": 800, "height": 600},
        # mesmo "navegador" do LOGIN.py, para o SRM nao estranhar o modo invisivel
        user_agent=USER_AGENT,
        locale="pt-BR",
        timezone_id="America/Sao_Paulo",
        accept_downloads=True,
    )
    page = context.new_page()
    
    # Obtém os intervalos (Mês passado e Mês atual até D-1)
    periodos = get_backlog_ranges()

    # Define a lista de estados a processar
    estados_trabalho = [state_override] if state_override else ESTADOS

    try:
        for state in estados_trabalho:
            print(f"\n[BACKLOG] Processando estado: {state}")
            
            # Limpar temporários do estado
            for f in TEMP_DIR.glob(f"BACKLOG_{state}_*.xlsx"): f.unlink()

            # Garantir que o arquivo final antigo deste estado seja removido antes de tentar o novo
            target_file = OUTPUT_DIR / f"BD_{state}.xlsx"
            if target_file.exists(): target_file.unlink()

            todos_arquivos_estado = []
            for m_start, m_end in periodos:
                resultado = extrair_periodo(page, state, m_start, m_end, level_idx=0)
                if resultado == "SEM_DADOS":
                    continue
                if resultado:
                    if isinstance(resultado, list): 
                        # Filtrar "SEM_DADOS" se vier de subdivisões
                        resultado = [r for r in resultado if r != "SEM_DADOS"]
                        todos_arquivos_estado.extend(resultado)
                    else: 
                        todos_arquivos_estado.append(resultado)
            
            if todos_arquivos_estado:
                target_file = OUTPUT_DIR / f"BD_{state}.xlsx"
                if concatenar_arquivos(todos_arquivos_estado, target_file):
                    print(f"   [SUCESSO] Backlog de {state} gerado: {target_file.name}")
                    
                    # --- CÓPIA PARA GOOGLE DRIVE ---
                    try:
                        # Caminho de Backlog (Bases Consolidadas)
                        drive_path = os.environ.get("DRIVE_PASTA_BACKLOG",
                            "2 . BACKLOG_AC_DF_GO_MS_MT_RO_TO/Bases Consolidadas")
                        enviar_para_drive(target_file, drive_path)
                        print(f"   [DRIVE] Enviado para: Meu Drive/{drive_path}")
                    except Exception as e:
                        print(f"   [AVISO DRIVE] Nao foi possivel copiar para o Google Drive: {e}")
                else:
                    print(f"   [ERRO] Falha ao concatenar Backlog de {state}.")
            else:
                print(f"   [AVISO] Nenhuma extração concluída para {state}.")

        # --- NOVA ETAPA: Consolidar BD_GERAL ---
        print(f"\n[BACKLOG] Iniciando consolidacao BD_GERAL...")
        lista_geral = list(OUTPUT_DIR.glob("BD_*.xlsx"))
        # Remove o arquivo BD_GERAL da lista se ele já existir para não concatenar ele mesmo
        lista_geral = [f for f in lista_geral if f.name != "BD_GERAL.xlsx"]
        
        if lista_geral:
            geral_file = OUTPUT_DIR / "BD_GERAL.xlsx"
            if concatenar_arquivos(lista_geral, geral_file):
                print(f"[SUCESSO] BD_GERAL gerado com sucesso em: {geral_file}")
                
                # --- CÓPIA DO BD_GERAL PARA GOOGLE DRIVE ---
                try:
                    drive_path = os.environ.get("DRIVE_PASTA_BACKLOG",
                        "2 . BACKLOG_AC_DF_GO_MS_MT_RO_TO/Bases Consolidadas")
                    enviar_para_drive(geral_file, drive_path)
                    print(f"   [DRIVE] BD_GERAL enviado para: Meu Drive/{drive_path}")
                except Exception as e:
                    print(f"   [AVISO DRIVE] Nao foi possivel copiar o BD_GERAL para o Google Drive: {e}")
            else:
                print(f"[ERRO] Falha ao gerar BD_GERAL.")
        else:
            print(f"[AVISO] Nenhum arquivo BD_* encontrado para consolidar.")

    except Exception as e:
        print(f"\n[ERRO GERAL] {e}")
    finally:
        context.close()
        browser.close()

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--state", type=str, help="Estado especifico para extrair")
    args = parser.parse_args()

    with sync_playwright() as playwright:
        run(playwright, state_override=args.state)
