import time
from pathlib import Path

def realizar_download(page, target_path, wait_for_loading_func=None):
    """
    Executa a rotina de exportação e download do arquivo no portal SRM.
    
    Args:
        page: Instância da página do Playwright.
        target_path: Caminho completo onde o arquivo .xlsx deve ser salvo.
        wait_for_loading_func: Função opcional para aguardar o 'Loading'.
    """
    try:
        # 1. Iniciar Exportação
        print(f"   [INFO] Solicitando exportacao...")
        page.get_by_role("button", name="Exportar Tudo").click()
        
        # Clica em "Ir agora" para abrir a fila de exportação
        page.get_by_role("button", name="Ir agora").click()
        
        if wait_for_loading_func:
            wait_for_loading_func(page)

        # 2. Aguardar o processamento do arquivo
        print(f"   [INFO] Aguardando o botao 'Download' na primeira linha (timeout 5 min)...")
        
        # Localizamos a primeira linha da tabela de downloads (sempre a mais recente)
        primeira_linha = page.locator("table.el-table__body tbody tr").first
        
        # 3. Baixar o arquivo ou identificar erro de 'Sem Dados'
        print(f"   [INFO] Aguardando processamento da primeira linha...")
        
        # Loop de monitoramento para capturar ou o botão de Download ou a Falha por falta de dados
        start_wait = time.time()
        timeout_wait = 1200000 # 15 minutos
        
        while (time.time() - start_wait) * 1000 < timeout_wait:
            # Verifica se o botão de Download já está disponível
            botao_download = primeira_linha.get_by_role("button", name="Download")
            if botao_download.is_visible():
                print(f"   [INFO] Botao disponivel. Iniciando download...")
                with page.expect_download() as download_info:
                    botao_download.click()
                download = download_info.value
                
                # Garantir que o diretório de destino existe
                Path(target_path).parent.mkdir(parents=True, exist_ok=True)
                if Path(target_path).exists(): Path(target_path).unlink()
                
                download.save_as(str(target_path))
                return True
            
            # Verifica se deu erro de "Falham" com "Não há dados para exportar"
            status_falha = primeira_linha.locator("span").filter(has_text="Falham")
            if status_falha.is_visible():
                descricao_erro = primeira_linha.locator("div.cell").filter(has_text="Não há dados para exportar")
                if descricao_erro.is_visible():
                    print(f"   [AVISO] SRM informa: Nao ha dados para exportar neste periodo.")
                    return "SEM_DADOS"
            
            # Pequena pausa antes de verificar novamente
            time.sleep(2)
            
        print(f"   [ERRO] Tempo limite de 5 min atingido aguardando o arquivo.")
        return False

    except Exception as e:
        print(f"   [ERRO DOWNLOAD] Falha ao exportar/baixar: {e}")
        return False
