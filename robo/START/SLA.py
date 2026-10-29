# -*- coding: utf-8 -*-
# VERSAO NUVEM (Cloud Run) - gerada a partir de START/SLA.py.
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

# Suprimir avisos de estilo do openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
from playwright.sync_api import Playwright, sync_playwright, expect

# Configurações de caminhos
BASE_DIR = Path(__file__).resolve().parent.parent
SESSION_FILE = Path(os.environ.get("SRM_SESSAO", str(BASE_DIR / "CONTA" / "SRM.json")))
OUTPUT_DIR = Path(os.environ.get("SAIDA_SLA", r"C:\GISELE\DADOS\SLA"))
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
NIVEIS_DIVISAO = [1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 2, 6, 10, 15, 31] # Quantidade de partes para dividir o mês

def get_current_month_range():
    """Retorna o primeiro e o último dia do mês atual no formato YYYY-MM-DD."""
    today = dt.date.today()
    start_date = today.replace(day=1)
    if today.month == 12:
        end_date = dt.date(today.year, 12, 31)
    else:
        end_date = dt.date(today.year, today.month + 1, 1) - dt.timedelta(days=1)
    return start_date.strftime("%Y-%m-%d"), end_date.strftime("%Y-%m-%d")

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
    """
    Aguarda o elemento de 'Loading' sumir da tela, 
    monitorando simultaneamente se ocorre erro de Gateway.
    Retorna True se detectar erro de Gateway, False caso contrário.
    """
    loading = page.locator("div").filter(has_text="Loading").first
    start_time = time.time()
    
    # Espera inicial para o loading aparecer (opcional)
    try:
        if loading.is_visible(timeout=2000):
            print("   [INFO] Aguardando carregamento (Loading)...")
            
            while loading.is_visible(timeout=500):
                # Se o erro de gateway aparecer DURANTE o loading, interrompe
                if monitor_gateway_error(page, timeout_ms=500):
                    return True
                
                if (time.time() - start_time) * 1000 > timeout_ms:
                    break
                time.sleep(0.5)
    except:
        pass
    
    # Verificação final logo após o loading sumir
    if monitor_gateway_error(page, timeout_ms=2000):
        return True
        
    return False

def close_popups(page):
    """Fecha popups de aviso como o Lembrete de Vencimento, clica em 'Não exibir mais' se aparecer e define zoom de 67%."""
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
    except:
        pass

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
    """
    Tenta extrair um período específico. Se der erro de Gateway, divide o período,
    re-acessa o link inicial e tenta novamente para cada sub-período.
    """
    print(f"   [INFO] Tentando extrair {state}: {start_date} ate {end_date} (Nivel {level_idx})")
    
    # 1. ACESSAR LINK INICIAL (Reset completo)
    # Em SPAs, o goto para o mesmo hash pode não resetar o estado, por isso o reload é importante
    page.goto("https://newsupplier.anjunexpress.com/#/views/packageCenter/packageQuery")
    page.reload() 
    
    # Aguarda o loading inicial e garante que a página carregou
    wait_for_loading(page, timeout_ms=30000)
    close_popups(page)
    fechar_avisos(page)
    time.sleep(1) # Pequena pausa para estabilidade do DOM

    # 2. PREENCHER TUDO NOVAMENTE
    print(f"      [DEBUG] Preenchendo filtros para {state} ({start_date} - {end_date})...")
    page.get_by_role("button", name="Tempo de Criação").click()
    page.get_by_role("menuitem", name="Tempo Estimado de Entrega").click()
    page.get_by_role("combobox", name="Estado do Ponto").click()
    page.get_by_role("option", name=state, exact=True).click()
    
    # Horário
    page.get_by_role("combobox", name="Horário de início").click()
    page.get_by_role("textbox", name="Data inicial").fill(start_date)
    page.get_by_role("textbox", name="Data final").fill(end_date)
    page.get_by_role("button", name="Confirmar").click()

    # 3. BUSCAR
    page.get_by_role("button", name="Buscar").click()
    
    # Aguarda o loading monitorando se o erro de Gateway aparece
    detectou_erro = wait_for_loading(page)

    # 4. TRATAMENTO DE ERRO (RECURSÃO)
    if detectou_erro:
        print(f"      [AVISO] Gateway Timeout detectado! Reiniciando processo com subdivisao...")
        if level_idx + 1 < len(NIVEIS_DIVISAO):
            num_partes = NIVEIS_DIVISAO[level_idx + 1]
            sub_ranges = split_date_range(start_date, end_date, num_partes)
            
            arquivos_parciais = []
            for s_start, s_end in sub_ranges:
                # A cada sub-período, a função extrair_periodo será chamada, 
                # garantindo que o link inicial seja acessado e tudo preenchido de novo.
                res = extrair_periodo(page, state, s_start, s_end, level_idx + 1)
                if isinstance(res, list):
                    arquivos_parciais.extend(res)
                elif res:
                    arquivos_parciais.append(res)
            return arquivos_parciais
        else:
            print(f"      [ERRO] Nivel maximo de divisao atingido.")
            return None

    # Se não deu erro, prossegue com o download
    temp_path = TEMP_DIR / f"PART_{state}_{start_date}_{end_date}.xlsx"
    res_dl = realizar_download(page, temp_path, wait_for_loading)
    
    if res_dl == "SEM_DADOS":
        return "SEM_DADOS"
    if res_dl:
        return temp_path
    return None

def concatenar_arquivos(lista_arquivos, destino):
    """Junta vários arquivos Excel em um único arquivo final."""
    if not lista_arquivos:
        return False
    
    print(f"   [INFO] Concatenando {len(lista_arquivos)} arquivos para {destino.name}...")
    try:
        lista_dfs = []
        for arq in lista_arquivos:
            if Path(arq).exists():
                lista_dfs.append(pd.read_excel(arq))
                # Opcional: remover o arquivo parcial após ler
                # Path(arq).unlink()
        
        if lista_dfs:
            df_final = pd.concat(lista_dfs, ignore_index=True)
            df_final.to_excel(destino, index=False)
            return True
    except Exception as e:
        print(f"   [ERRO CONCAT] Falha ao juntar arquivos: {e}")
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
    
    m_start, m_end = get_current_month_range()
    
    # Define a lista de estados a processar
    estados_trabalho = [state_override] if state_override else ESTADOS
    
    print(f"[INICIO] SLA - Periodo: {m_start} a {m_end}")

    try:
        for state in estados_trabalho:
            print(f"\n[SLA] Processando estado: {state}")
            
            # Limpar pasta temporária para o novo estado
            for f in TEMP_DIR.glob("*.xlsx"): f.unlink()

            # Garantir que o arquivo final antigo deste estado seja removido antes de tentar o novo
            target_file = OUTPUT_DIR / f"BD_{state}.xlsx"
            if target_file.exists(): target_file.unlink()

            resultado = extrair_periodo(page, state, m_start, m_end, level_idx=0)
            
            if resultado == "SEM_DADOS":
                print(f"   [AVISO] Nao ha dados para o estado {state} no periodo solicitado.")
                continue

            if resultado:
                lista_arquivos = resultado if isinstance(resultado, list) else [resultado]
                # Filtrar eventuais strings "SEM_DADOS" de dentro da lista (se houver subdivisões vazias)
                lista_arquivos = [f for f in lista_arquivos if f != "SEM_DADOS"]
                
                if not lista_arquivos:
                    print(f"   [AVISO] Todas as subdivisões de {state} retornaram sem dados.")
                    continue

                target_file = OUTPUT_DIR / f"BD_{state}.xlsx"
                
                if concatenar_arquivos(lista_arquivos, target_file):
                    print(f"   [SUCESSO] Arquivo final gerado: {target_file.name}")
                    
                    # --- CÓPIA PARA GOOGLE DRIVE ---
                    try:
                        # Caminho 1: Específico de SLA (Fixo: 3. BD_GO)
                        drive_path_1 = os.environ.get("DRIVE_PASTA_SLA",
                            "1. SLA_AC_DF_GO_MS_MT_RO_TO/3. BD_GO/Bases Consolidadas")
                        enviar_para_drive(target_file, drive_path_1)
                        print(f"   [DRIVE] Enviado para: Meu Drive/{drive_path_1}")
                    except Exception as e:
                        print(f"   [AVISO DRIVE] Nao foi possivel copiar para o Google Drive: {e}")
                else:
                    print(f"   [ERRO] Nao foi possivel gerar o arquivo final para {state}.")
            else:
                print(f"   [ERRO] Nenhuma extração concluída para o estado {state}.")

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
