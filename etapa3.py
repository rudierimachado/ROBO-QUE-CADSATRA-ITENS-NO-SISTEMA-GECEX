import cv2
import numpy as np
import pyautogui
import time
import sys
import os

def comparar_imagens_cv(image_path, confidence=0.8, timeout=10):
    """
    Retorna True se o template for encontrado na tela com confiança >= confidence
    dentro do timeout (segundos). Caso contrário, retorna False.
    """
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
    """
    Retorna (x, y) do canto superior esquerdo do template quando encontrado com
    confiança >= confidence dentro do timeout. Caso contrário, retorna None.
    """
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


def funcao1():
    """
    Localiza (implicitamente) o campo EXP141, seleciona tudo, digita EXP141 e dá Enter.
    """
    time.sleep(5)
    pyautogui.hotkey('ctrl', 'a')
    time.sleep(1)
    pyautogui.write('EXP141', interval=0.1)
    print("Texto 'EXP141' digitado.")
    pyautogui.press('enter')
    time.sleep(1)
    return True


def funcao2(pedido_copia):
    """
    Insere o número do pedido: aperta Ctrl+Q, digita o pedido pausadamente, Enter,
    espera 3 segundos e aperta Ctrl+D.
    """
    time.sleep(5)
    pyautogui.hotkey('ctrl', 'q')
    time.sleep(1)
    pyautogui.write(str(pedido_copia), interval=0.1)
    print(f"Número do pedido '{pedido_copia}' digitado.")
    pyautogui.press('enter')
    time.sleep(3)
    pyautogui.hotkey('ctrl', 'd')
    print("Comando Ctrl+D enviado.")
    return True


def entrar_modulo141(pedido_copia, linha_pedido):
    """
    Entra no módulo 141, executando duas funções sequenciais:
    1) função1 para digitar EXP141
    2) função2 para inserir o pedido e finalizar
    """
    print(f"[ETAPA 3] entrando no modulo 141 para pedido {pedido_copia}, linha {linha_pedido}")
    try:
        # Função 1: EXP141
        print("Executando função1 (EXP141)…")
        if not funcao1():
            print("[ERRO] falha ao executar função1.")
            return False

        # Função 2: inserir número do pedido
        print("Executando função2 (inserir pedido)…")
        if not funcao2(pedido_copia):
            print("[ERRO] falha ao executar função2.")
            return False

        return True

    except Exception as e:
        print(f"[ERRO] erro ao entrar no modulo: {e}")
        return False
