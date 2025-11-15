# etapa5.py - VERSÃO FINAL: ESTÁVEL, SEM TRAVAMENTOS
import cv2
import numpy as np
import pyautogui
import time
import os
import win32com.client
from erros import verificar_e_processar_erro


def comparar_imagens_cv(image_path, confidence=0.8, timeout=10):
    template = cv2.imread(image_path, cv2.IMREAD_GRAYSCALE)
    if template is None:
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


def localizar_imagem_cv2(image_path, confidence=0.8, timeout=15):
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


def obter_valor_coluna(caminho_arquivo, linha_pedido, coluna):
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
        
        colunas = {1: "A", 2: "B", 3: "C", 4: "D", 5: "E", 6: "F", 7: "G", 8: "H"}
        letra_coluna = colunas.get(coluna)
        if not letra_coluna:
            workbook.Close(False)
            return None
            
        valor_celula = worksheet.Range(f"{letra_coluna}{linha_pedido}").Value
        workbook.Close(False)
        
        if valor_celula is None:
            return None
        
        if isinstance(valor_celula, float) and valor_celula == int(valor_celula):
            return str(int(valor_celula))
        return str(valor_celula)
        
    except Exception as e:
        print(f"[ERRO] Falha ao extrair valor da coluna: {e}")
        return None
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except:
                pass


def executar_preenchimento_campos(directory, linha_pedido, posicao_x_codigo_produto):
    try:
        print(f"[LOG] Iniciando etapa 5 para linha {linha_pedido}")
        
        arquivos_excel = [f for f in os.listdir(directory) if f.endswith('.xlsm')]
        if not arquivos_excel:
            print("[ERRO] Nenhum arquivo Excel encontrado.")
            return False
            
        arquivo_mais_recente = max([os.path.join(directory, f) for f in arquivos_excel], key=os.path.getmtime)

        valor_c = obter_valor_coluna(arquivo_mais_recente, linha_pedido, 3)  # NCM
        valor_d = obter_valor_coluna(arquivo_mais_recente, linha_pedido, 4)  # Código Catálogo
        valor_e = obter_valor_coluna(arquivo_mais_recente, linha_pedido, 5)  # Descrição Geral
        
        if not valor_c or not valor_d or not valor_e:
            print("[ERRO] Falha ao obter valores das colunas C, D ou E.")
            return False
        
        print(f"[LOG] Valores obtidos - C: {valor_c}, D: {valor_d}, E: {valor_e}")

        # ===== CAMPOS NCM (1, 2, 3) =====
        print(f"[LOG] Campo NCM 1/3: {valor_c}")
        pyautogui.press('tab')
        time.sleep(1.0)
        
        for i in range(10):
            pyautogui.press('delete')
            time.sleep(0.1)
        
        pyautogui.write(valor_c, interval=0.2)
        time.sleep(0.5)
        
        pyautogui.press('tab')
        time.sleep(1.0)
        
        if comparar_imagens_cv("img\\mensagem.PNG", confidence=0.8, timeout=2):
            print(f"[LOG] Mensagem detectada - Enter")
            pyautogui.press('enter')
            time.sleep(1.0)
        else:
            print(f"[LOG] Sem mensagem - prosseguindo")

        print(f"[LOG] Campo NCM 2/3: {valor_c}")
        pyautogui.write(valor_c, interval=0.2)
        time.sleep(0.5)
        
        pyautogui.press('tab')
        time.sleep(1.0)
        
        if comparar_imagens_cv("img\\mensagem.PNG", confidence=0.8, timeout=2):
            pyautogui.press('enter')
            time.sleep(1.0)

        print(f"[LOG] Campo NCM 3/3: {valor_c}")
        pyautogui.write(valor_c, interval=0.2)
        time.sleep(0.5)
        
        pyautogui.press('tab')
        time.sleep(1.0)
        
        print(f"[LOG] Todos os campos NCM preenchidos")

        # ===== NAVEGAÇÃO PARA COLUNA D (Código Catálogo) =====
        print(f"[LOG] Navegando para Coluna D (6x TAB)")
        for i in range(6):
            pyautogui.press('tab')
            time.sleep(0.3)
        time.sleep(0.5)
        
        print(f"[LOG] Digitando Código Catálogo: {valor_d}")
        pyautogui.write(valor_d, interval=0.2)
        time.sleep(0.5)
        
        # ===== NAVEGAÇÃO PARA COLUNA E (Descrição) =====
        print(f"[LOG] Navegando para Coluna E (9x TAB)")
        for i in range(9):
            pyautogui.press('tab')
            time.sleep(0.3)
        time.sleep(0.5)
        
        print(f"[LOG] Limpando campo descrição (6x Delete)")
        for i in range(6):
            pyautogui.press('delete')
            time.sleep(0.1)
        time.sleep(0.5)
        
        print(f"[LOG] Digitando Descrição: {valor_e}")
        pyautogui.write(valor_e, interval=0.2)
        time.sleep(0.2)
        pyautogui.press('tab')

        # ===== ABA SISTEMA EXTERNO (CORRIGIDO E ESTÁVEL) =====
        valor_a = obter_valor_coluna(arquivo_mais_recente, linha_pedido, 1)
        if not valor_a:
            print("[ERRO] Falha ao obter valor da coluna A.")
            return False
        print(f"[LOG] Valor coluna A: {valor_a}")
        
        print(f"[LOG] Localizando aba sistema_externo.PNG")
        posicao_aba = localizar_imagem_cv2("img\\sistema_externo.PNG", confidence=0.75, timeout=15)
        if posicao_aba is None:
            print("[ERRO] Aba 'sistema_externo.PNG' não encontrada.")
            return False
        
        pyautogui.click(posicao_aba[0] + 10, posicao_aba[1] + 10)
        time.sleep(1.5)
        print(f"[LOG] Aba sistema_externo clicada")

        print(f"[LOG] Excluindo registro atual (Ctrl+E)")
        pyautogui.hotkey('ctrl', 'e')
        time.sleep(1.2)

        print(f"[LOG] Incluindo novo registro (Ctrl+I)")
        pyautogui.hotkey('ctrl', 'i')
        time.sleep(2.5)  # ESPERA CRÍTICA: GECEX precisa de tempo

        print(f"[LOG] Digitando HDS")
        pyautogui.write("HDS", interval=0.1)
        time.sleep(0.6)
        pyautogui.press('tab')
        time.sleep(0.6)

        # Regra baseada na coluna A
        if valor_a == "100":
            valor_final = valor_d
            print(f"[LOG] Coluna A = 100 → usando apenas D: {valor_final}")
        elif valor_a in ["200", "300"]:
            valor_final = valor_a + valor_d
            print(f"[LOG] Coluna A = {valor_a} → A+D: {valor_final}")
        else:
            valor_final = valor_d
            print(f"[LOG] Coluna A = {valor_a} → fallback D: {valor_final}")

        print(f"[LOG] Digitando valor final: {valor_final}")
        pyautogui.write(valor_final, interval=0.1)
        time.sleep(0.8)

        print(f"[LOG] Gravando com Ctrl+G")
        pyautogui.hotkey('ctrl', 'g')
        time.sleep(2.0)  # Espera gravação

        print(f"[LOG] Etapa 5 concluída com sucesso - sistema externo configurado")
        return True

    except Exception as e:
        print(f"[ERRO] Falha na execução da Etapa 5: {e}")
        return False