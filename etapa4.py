import cv2
import numpy as np
import pyautogui
import time
import os
import win32com.client
from erros import verificar_e_processar_erro

def localizar_imagem_cv2(image_path, confidence=0.8, timeout=10):
    template = cv2.imread(image_path, cv2.IMREAD_GRAYSCALE)
    if template is None:
        return None
    inicio = time.time()
    while time.time() - inicio < timeout:
        screenshot = pyautogui.screenshot()
        screenshot = cv2.cvtColor(np.array(screenshot), cv2.COLOR_RGB2GRAY)
        resultado = cv2.matchTemplate(screenshot, template, cv2.TM_CCOEFF_NORMED)
        _, max_val, _, max_loc = cv2.minMaxLoc(resultado)
        if max_val >= confidence:
            return max_loc
        time.sleep(0.5)
    return None

def obter_codigo_produto(caminho_arquivo, linha_pedido):
    excel = None
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = excel.Workbooks.Open(caminho_arquivo)
        
        sheet_found = False
        for sheet in workbook.Sheets:
            if sheet.Name == "GECEX":
                sheet_found = True
                worksheet = sheet
                break
        
        if not sheet_found:
            workbook.Close(False)
            return None
        
        valor_celula = worksheet.Range(f"B{linha_pedido}").Value
        workbook.Close(False)
        
        if valor_celula is None:
            return None
        
        if isinstance(valor_celula, float) and valor_celula == int(valor_celula):
            return str(int(valor_celula))
        return str(valor_celula)
        
    except Exception as e:
        print(f"[ERRO] Falha ao extrair cÃ³digo do produto: {e}")
        return None
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except:
                pass

def executar_codigo_produto(directory, linha_pedido):
    try:
        print(f"[LOG] Iniciando etapa 4 para linha {linha_pedido}")
        
        arquivos_excel = [f for f in os.listdir(directory) if f.endswith('.xlsm')]
        if not arquivos_excel:
            print("[ERRO] Nenhum arquivo Excel encontrado.")
            return None, None
            
        arquivo_mais_recente = max([os.path.join(directory, f) for f in arquivos_excel], key=os.path.getmtime)

        # ObtÃ©m o cÃ³digo do produto da coluna B
        codigo_produto = obter_codigo_produto(arquivo_mais_recente, linha_pedido)
        if not codigo_produto:
            print("[ERRO] Falha ao obter cÃ³digo do produto.")
            return None, None
            
        print(f"[LOG] CÃ³digo do produto obtido: {codigo_produto}")

        # Localiza o campo de cÃ³digo do produto na tela
        posicao = localizar_imagem_cv2("img\\codigo_produto.PNG")
        if posicao is None:
            print("[ERRO] NÃ£o foi possÃ­vel localizar a imagem 'img\\codigo_produto.PNG' na tela.")
            return None, None

        # Calcula a coordenada x com deslocamento
        posicao_x = posicao[0] + 10
        posicao_y = posicao[1] + 10

        # Move o cursor para a posiÃ§Ã£o encontrada e clica
        pyautogui.moveTo(posicao_x, posicao_y, duration=0.2)
        pyautogui.click()
        time.sleep(0.2)

        # Digita o cÃ³digo do produto
        pyautogui.write(codigo_produto, interval=0.1)
        pyautogui.press('tab')
        time.sleep(0.2)

        # Verifica se hÃ¡ erro apÃ³s a digitaÃ§Ã£o
        from erros import verificar_e_processar_erro
        if not verificar_e_processar_erro("B", directory, linha_pedido):
            print("[ERRO] Erro detectado apÃ³s preenchimento da coluna B")
            return None, None

        print(f"[LOG] Etapa 4 concluÃ­da com sucesso")
        return linha_pedido, posicao_x

    except Exception as e:
        print(f"[ERRO] Falha na execuÃ§Ã£o da Etapa 4: {e}")
        return None, None