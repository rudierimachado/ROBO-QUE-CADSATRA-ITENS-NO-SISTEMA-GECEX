import cv2
import numpy as np
import pyautogui
import time
import os
import shutil
import openpyxl
from datetime import datetime

# Importa configurações
from config import config

def verificar_erro_na_tela(pasta_erros="erros", timeout=3):
    """
    Verifica se alguma imagem de erro da pasta apareceu na tela.
    """
    if not os.path.exists(pasta_erros):
        print(f"[AVISO] Pasta de erros não encontrada: {pasta_erros}")
        return False
    
    imagens_erro = [f for f in os.listdir(pasta_erros) if f.lower().endswith(('.png', '.jpg', '.jpeg'))]
    
    if not imagens_erro:
        print("[AVISO] Nenhuma imagem de erro encontrada na pasta.")
        return False
    
    print(f"[INFO] Verificando {len(imagens_erro)} imagens de erro...")
    
    inicio = time.time()
    while time.time() - inicio < timeout:
        try:
            screenshot = pyautogui.screenshot()
            frame = np.array(screenshot)
            frame_gray = cv2.cvtColor(frame, cv2.COLOR_RGB2GRAY)
            
            for img_erro in imagens_erro:
                caminho_erro = os.path.join(pasta_erros, img_erro)
                template = cv2.imread(caminho_erro, cv2.IMREAD_GRAYSCALE)
                
                if template is not None:
                    result = cv2.matchTemplate(frame_gray, template, cv2.TM_CCOEFF_NORMED)
                    _, max_val, _, _ = cv2.minMaxLoc(result)
                    
                    if max_val >= config.ERROR_CONFIDENCE:
                        print(f"[ERRO] Detectado erro na tela: {img_erro}")
                        return True
            
            time.sleep(0.5)
        except Exception as e:
            print(f"[ERRO] Falha na verificação de erro: {e}")
    
    return False

def salvar_print_erro(pasta_destino):
    """
    Tira um print da tela e salva na pasta de erros.
    """
    try:
        if not os.path.exists(pasta_destino):
            os.makedirs(pasta_destino)
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nome_arquivo = f"erro_{timestamp}.png"
        caminho_completo = os.path.join(pasta_destino, nome_arquivo)
        
        screenshot = pyautogui.screenshot()
        screenshot.save(caminho_completo)
        
        print(f"[INFO] Print do erro salvo: {caminho_completo}")
        return caminho_completo
        
    except Exception as e:
        print(f"[ERRO] Falha ao salvar print: {e}")
        return None

def marcar_erro_planilha(directory, linha):
    """
    Marca 'erro' na coluna H da planilha.
    """
    try:
        arquivos = [f for f in os.listdir(directory) if f.lower().endswith('.xlsm')]
        if not arquivos:
            return False
        
        arquivo = max((os.path.join(directory, f) for f in arquivos), key=os.path.getmtime)
        wb = openpyxl.load_workbook(arquivo, keep_vba=True)
        ws = wb['GECEX'] if 'GECEX' in wb.sheetnames else wb.active
        ws.cell(row=linha, column=8).value = 'erro'
        wb.save(arquivo)
        wb.close()
        
        print(f"[INFO] Marcado erro na linha {linha}")
        return True
        
    except Exception as e:
        print(f"[ERRO] Falha ao marcar erro: {e}")
        return False

def mover_arquivo_processado(directory):
    """
    Move o arquivo Excel para a pasta de processados com data de hoje.
    """
    try:
        arquivos = [f for f in os.listdir(directory) if f.lower().endswith('.xlsm')]
        if not arquivos:
            print("[AVISO] Nenhum arquivo Excel para mover.")
            return False
        
        arquivo_origem = max((os.path.join(directory, f) for f in arquivos), key=os.path.getmtime)
        nome_arquivo = os.path.basename(arquivo_origem)
        
        data_hoje = datetime.now().strftime("%Y-%m-%d")
        pasta_destino = os.path.join(config.PROCESSADOS_DIR, data_hoje)
        
        if not os.path.exists(pasta_destino):
            os.makedirs(pasta_destino)
        
        arquivo_destino = os.path.join(pasta_destino, nome_arquivo)
        shutil.move(arquivo_origem, arquivo_destino)
        
        print(f"[INFO] Arquivo movido para: {arquivo_destino}")
        return True
        
    except Exception as e:
        print(f"[ERRO] Falha ao mover arquivo: {e}")
        return False

def verificar_e_processar_erro(coluna, directory, linha, pasta_prints_erro=None):
    """
    Função principal que verifica erro após digitação e processa se necessário.
    """
    print(f"[INFO] Verificando erros após digitação da coluna {coluna}...")
    
    # Usa configuração padrão se não foi fornecida
    if pasta_prints_erro is None:
        pasta_prints_erro = config.ERROS_PRINTS_DIR
    
    if verificar_erro_na_tela():
        print(f"[ERRO] Erro detectado na coluna {coluna}, linha {linha}")
        
        salvar_print_erro(pasta_prints_erro)
        marcar_erro_planilha(directory, linha)
        
        # Fecha janela de erro se houver
        pyautogui.press('enter')
        time.sleep(1)
        
        return False
    
    print(f"[INFO] Coluna {coluna} processada sem erros.")
    return True