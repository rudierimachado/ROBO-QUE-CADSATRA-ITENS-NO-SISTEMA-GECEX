import os
import subprocess
import cv2
import numpy as np
import pyautogui
import time
import win32api

# Importa configurações
from config import config

pyautogui.FAILSAFE = False

def ensure_caps_lock_off():
    """
    Garante que o Caps Lock esteja desligado.
    """
    if win32api.GetKeyState(0x14) & 1:
        pyautogui.press('capslock')
        time.sleep(0.5)

def abrir_programa(caminho_programa):
    """Abre o programa sem tentar focar ou minimizar janelas."""
    try:
        subprocess.Popen(caminho_programa, shell=True)
        time.sleep(5)
        return True
    except Exception as e:
        print(f"[ERRO] Erro ao iniciar o programa: {e}")
        return False

def verificar_imagem_existe(caminho_imagem):
    """Verifica se o arquivo de imagem existe."""
    if not os.path.exists(caminho_imagem):
        print(f"[ERRO] Arquivo de imagem não encontrado: {caminho_imagem}")
        return False
    return True

def encontrar_e_clicar(caminho_imagem, timeout=10, confidence_levels=[0.65, 0.6], max_tentativas=5):
    """
    Função para encontrar uma imagem na tela e clicar no centro.
    Versão com logs detalhados para diagnóstico.
    """
    print(f"\n{'='*60}")
    print(f"[DIAGNÓSTICO] Tentando encontrar imagem: {caminho_imagem}")
    print(f"{'='*60}")
    
    # Verifica se o arquivo existe
    if not os.path.exists(caminho_imagem):
        print(f"[ERRO CRÍTICO] Arquivo de imagem NÃO EXISTE: {caminho_imagem}")
        print(f"[DICA] Verifique o caminho da pasta de imagens e se o arquivo foi criado corretamente.")
        return False
    else:
        print(f"[✓] Arquivo de imagem existe: {caminho_imagem}")

    # Carrega o template
    template = cv2.imread(caminho_imagem, cv2.IMREAD_GRAYSCALE)
    if template is None:
        print(f"[ERRO CRÍTICO] Não foi possível carregar a imagem: {caminho_imagem}")
        print(f"[DICA] A imagem pode estar corrompida. Tente criar uma nova captura de tela.")
        return False
    else:
        template_h, template_w = template.shape
        print(f"[✓] Imagem carregada com sucesso. Dimensões: {template_w}x{template_h} pixels")

    # Tenta encontrar a imagem com diferentes níveis de confiança
    for i, confidence in enumerate(confidence_levels):
        print(f"\n[INFO] Tentando com nível de confiança: {confidence}")
        
        for tentativa in range(1, max_tentativas + 1):
            print(f"[INFO] Tentativa {tentativa}/{max_tentativas}...")
            
            inicio = time.time()
            max_correspondencia = 0  # Para registrar a melhor correspondência
            
            while time.time() - inicio < timeout:
                try:
                    # Captura a tela
                    print(f"[DEBUG] Capturando screenshot...")
                    screenshot = pyautogui.screenshot()
                    frame = np.array(screenshot)
                    frame_gray = cv2.cvtColor(frame, cv2.COLOR_RGB2GRAY)
                    
                    # Procura a imagem na tela
                    result = cv2.matchTemplate(frame_gray, template, cv2.TM_CCOEFF_NORMED)
                    min_val, max_val, min_loc, max_loc = cv2.minMaxLoc(result)
                    
                    # Atualiza a melhor correspondência
                    if max_val > max_correspondencia:
                        max_correspondencia = max_val
                    
                    print(f"[DEBUG] Valor de correspondência: {max_val:.4f} (mínimo necessário: {confidence:.4f})")
                    
                    if max_val >= confidence:
                        x, y = max_loc
                        center_x, center_y = x + template_w // 2, y + template_h // 2
                        
                        print(f"[SUCESSO] Imagem encontrada! Posição: ({x}, {y}), Centro: ({center_x}, {center_y})")
                        print(f"[INFO] Clicando na posição ({center_x}, {center_y})...")
                        
                        # Salva um screenshot para debug antes de clicar (se habilitado)
                        if config.ENABLE_DEBUG_SCREENSHOTS:
                            debug_path = f"{config.LOGS_DIR}/debug_clique_{os.path.basename(caminho_imagem)}_{time.strftime('%Y%m%d_%H%M%S')}.png"
                            os.makedirs(os.path.dirname(debug_path), exist_ok=True)
                            screenshot.save(debug_path)
                            print(f"[DEBUG] Screenshot salvo em: {debug_path}")
                        
                        # Tenta clicar duas vezes
                        pyautogui.click(center_x, center_y)
                        pyautogui.click(center_x, center_y)
                        time.sleep(config.SCREENSHOT_DELAY)
                        return True
                    
                    time.sleep(0.5)
                    
                except Exception as e:
                    print(f"[ERRO] Falha ao processar imagem {caminho_imagem}: {e}")
                
                time.sleep(0.5)
            
            print(f"[INFO] Melhor correspondência na tentativa {tentativa}: {max_correspondencia:.4f}")
        
        print(f"[INFO] Todas as tentativas com confiança {confidence} falharam")
    
    # Salva um screenshot de diagnóstico (se habilitado)
    if config.ENABLE_DEBUG_SCREENSHOTS:
        try:
            debug_path = f"{config.LOGS_DIR}/falha_{os.path.basename(caminho_imagem)}_{time.strftime('%Y%m%d_%H%M%S')}.png"
            os.makedirs(os.path.dirname(debug_path), exist_ok=True)
            pyautogui.screenshot().save(debug_path)
            print(f"[DEBUG] Screenshot da falha salvo em: {debug_path}")
        except Exception as e:
            print(f"[ERRO] Não foi possível salvar screenshot de diagnóstico: {e}")
    
    print(f"[ERRO] Imagem {caminho_imagem} não encontrada após todas as tentativas.")
    print(f"[DICA] 1. Verifique se a interface mudou")
    print(f"[DICA] 2. Capture uma nova imagem de referência")
    print(f"[DICA] 3. Reduza o nível de confiança (atualmente mínimo: {min(confidence_levels)})")
    return False

def realizar_login():
    """Realiza o login no programa."""
    ensure_caps_lock_off()
    time.sleep(1)
    pyautogui.write(config.GECEX_USERNAME, interval=config.TYPING_INTERVAL)
    time.sleep(1)
    pyautogui.press('tab')
    time.sleep(config.ACTION_DELAY)
    pyautogui.write(config.GECEX_PASSWORD, interval=config.TYPING_INTERVAL)
    time.sleep(config.ACTION_DELAY)
    pyautogui.press('enter')
    time.sleep(2)
    pyautogui.press('enter')
    return True

def executar_login_gecex(
    caminho_programa=None,
    img_ok_inicio=r"img\ok_inicio.PNG",
    img_menu_botao=r"img\menu_botao.PNG"
):
    """
    Função principal que executa o processo de login no Gecex.
    """
    try:
        # Usa o caminho da configuração se não foi fornecido
        if caminho_programa is None:
            caminho_programa = config.GECEX_PROGRAM_PATH
            
        if not abrir_programa(caminho_programa):
            print("[ERRO] Falha ao abrir o programa Gecex.")
            return False

        if not encontrar_e_clicar(img_ok_inicio, timeout=config.DEFAULT_TIMEOUT, confidence_levels=[0.6, 0.55, 0.4], max_tentativas=5):
            print("[ERRO] Botão OK não encontrado.")
            return False

        if not encontrar_e_clicar(img_menu_botao, timeout=config.DEFAULT_TIMEOUT, confidence_levels=[0.65, 0.6 , 0.4], max_tentativas=5):
            print("[ERRO] Botão do menu não encontrado.")
            return False

        if not realizar_login():
            print("[ERRO] Falha ao realizar login.")
            return False

        print("[SUCESSO] Login no Gecex concluído com sucesso!")
        return True

    except Exception as e:
        print(f"[ERRO CRÍTICO] Falha no processo de login: {e}")
        return False

if __name__ == "__main__":
    img_ok_inicio = r"img\ok_inicio.PNG"
    img_menu_botao = r"img\menu_botao.PNG"
    
    resultado = executar_login_gecex(
        None,  # Usa configuração do .env
        img_ok_inicio,
        img_menu_botao
    )
    
    print(f"[INFO] Resultado do login: {'Sucesso' if resultado else 'Falha'}")