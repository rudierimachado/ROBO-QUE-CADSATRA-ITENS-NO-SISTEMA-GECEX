import cv2
import numpy as np
import pyautogui
import time
import os
import win32com.client
import pyperclip
from erros import verificar_e_processar_erro

def comparar_imagens_cv(image_path, confidence=0.8, timeout=10):
    template = cv2.imread(image_path, cv2.IMREAD_GRAYSCALE)
    if template is None:
        print(f"Erro: não foi possível carregar o template: {image_path}")
        return False

    inicio = time.time()
    while time.time() - inicio < timeout:
        screenshot = pyautogui.screenshot()
        screenshot = cv2.cvtColor(np.array(screenshot), cv2.COLOR_RGB2GRAY)

        resultado = cv2.matchTemplate(screenshot, template, cv2.TM_CCOEFF_NORMED)
        _, max_val, _, _ = cv2.minMaxLoc(resultado)

        if max_val >= confidence:
            return True

        time.sleep(0.5)

    return False

def localizar_imagem_cv2(image_path, confidence=0.8, timeout=10):
    template = cv2.imread(image_path, cv2.IMREAD_GRAYSCALE)
    if template is None:
        print(f"Erro: não foi possível carregar o template: {image_path}")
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

def obter_valor_coluna(caminho_arquivo, linha_pedido, coluna):
    excel = None
    try:
        print(f"Extraindo valor da linha {linha_pedido}, coluna {coluna}...")
        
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
            print("[ERRO] Aba 'GECEX' não encontrada na planilha.")
            workbook.Close(False)
            excel.Quit()
            return None
            
        worksheet.Activate()
        
        colunas = {1: "A", 2: "B", 3: "C", 4: "D", 5: "E", 6: "F", 7: "G", 8: "H"}
        letra_coluna = colunas.get(coluna)
        
        if not letra_coluna:
            print(f"[ERRO] Mapeamento de coluna inválido: {coluna}")
            workbook.Close(False)
            return None
            
        valor_celula = worksheet.Range(f"{letra_coluna}{linha_pedido}").Value
        
        workbook.Close(False)
        
        if valor_celula is None:
            print(f"[ERRO] Célula {letra_coluna}{linha_pedido} está vazia.")
            return None
        
        valor_formatado = valor_celula
        if isinstance(valor_celula, (int, float)):
            if valor_celula == int(valor_celula):
                valor_formatado = str(int(valor_celula))
            else:
                valor_formatado = str(valor_celula)
        else:
            valor_formatado = str(valor_celula)
            
        print(f"Valor extraído com sucesso: {valor_formatado}")
        return valor_formatado
        
    except Exception as e:
        print(f"[ERRO] Falha ao extrair valor da coluna: {e}")
        return None
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except:
                pass

def executar_etapa6(directory, linha_pedido):
    try:
        print(f"[ETAPA 6] Iniciando processamento da etapa 6 para a linha {linha_pedido}")
        
        arquivos_excel = [f for f in os.listdir(directory) if f.endswith('.xlsm')]
        if not arquivos_excel:
            print("[ERRO] Nenhum arquivo Excel (.xlsm) encontrado no diretório.")
            return False
        arquivo_mais_recente = max([os.path.join(directory, f) for f in arquivos_excel], key=os.path.getmtime)
        print(f"Arquivo mais recente: {arquivo_mais_recente}")
        
        valor_coluna_f = obter_valor_coluna(arquivo_mais_recente, linha_pedido, 6)
        if not valor_coluna_f:
            print("[ERRO] Falha ao obter valor da coluna F.")
            return False
        print(f"Valor coluna F: {valor_coluna_f}")
        
        valor_coluna_g = obter_valor_coluna(arquivo_mais_recente, linha_pedido, 7)
        if not valor_coluna_g:
            print("[ERRO] Falha ao obter valor da coluna G.")
            return False
        print(f"Valor coluna G: {valor_coluna_g}")
        
        print("Localizando aba 'DESCRI_ABA.PNG'...")
        aba_loc = localizar_imagem_cv2(r"img\DESCRI_ABA.PNG", confidence=0.8, timeout=10)
        if not aba_loc:
            print("[ERRO] Aba 'DESCRI_ABA.PNG' não encontrada.")
            return False
        
        x, y = aba_loc
        print(f"Aba encontrada em ({x}, {y}). Clicando...")
        pyautogui.click(x + 10, y + 10)
        time.sleep(1)
        
        print("Pressionando Ctrl+Del 8 vezes para limpar o campo...")
        for i in range(8):
            pyautogui.hotkey('ctrl', 'delete')
            time.sleep(0.2)
        
        print(f"Copiando valor da coluna F para o clipboard: '{valor_coluna_f}'")
        pyperclip.copy(valor_coluna_f)
        time.sleep(0.2)
        
        print("Colando valor da coluna F...")
        pyautogui.hotkey('ctrl', 'v')
        time.sleep(0.5)
        
        # Verifica erro após digitação da coluna F
        if not verificar_e_processar_erro("F", directory, linha_pedido):
            return False
        
        print("Pressionando page down...")
        pyautogui.press('pagedown')
        time.sleep(0.5)
        print("Pressionando backspace para apagar conteúdo existente...")
        pyautogui.press('backspace')
        time.sleep(0.3)
        
        print(f"Copiando valor da coluna G para o clipboard: '{valor_coluna_g}'")
        pyperclip.copy(valor_coluna_g)
        time.sleep(0.2)
        
        print("Colando valor da coluna G...")
        pyautogui.hotkey('ctrl', 'v')
        time.sleep(0.5)

        # Verifica erro após digitação da coluna G
        if not verificar_e_processar_erro("G", directory, linha_pedido):
            return False

        print("Pressionando Ctrl+G para confirmar...")
        pyautogui.hotkey('ctrl', 'g')
        time.sleep(1.5)
        
        print("[SUCESSO] Etapa 6 concluída com sucesso!")
        return True
        
    except Exception as e:
        print(f"[ERRO] Falha na execução da etapa 6: {e}")
        return False

if __name__ == "__main__":
    directory = r"\\192.168.1.250\Dados-G\Vendas\Clientes\ROBO COMERCIAL\Robo Cadastro de Itens\Itens para Cadastrar\Processar\Proximo\GECEX"
    linha_teste = 8
    executar_etapa6(directory, linha_teste)