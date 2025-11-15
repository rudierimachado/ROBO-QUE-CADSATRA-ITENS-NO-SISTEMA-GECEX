# main.py - VERSÃO CORRIGIDA: LOGIN 1X SÓ
# Autor: RUDIERI
import os
import sys
import time
import pyautogui
from datetime import datetime
import openpyxl
import subprocess

# Importa configurações
from config import config

current_dir = os.path.dirname(os.path.abspath(__file__))
if current_dir not in sys.path:
    sys.path.append(current_dir)

from gecex_login import executar_login_gecex
from erros import mover_arquivo_processado

try:
    from etapa2 import executar_extracao_pedido
    from etapa3 import entrar_modulo141
    from etapa4 import executar_codigo_produto
    from etapa5 import executar_preenchimento_campos
    from etapa6 import executar_etapa6
except ImportError as e:
    print(f"ERRO AO IMPORTAR: {e}")
    sys.exit(1)


# ==================== SISTEMA DE LOGS ====================

class LogDuplicado:
    def __init__(self, arquivo_log, terminal_original):
        self.terminal = terminal_original
        self.log = arquivo_log
    
    def write(self, mensagem):
        self.terminal.write(mensagem)
        self.terminal.flush()
        self.log.write(mensagem)
        self.log.flush()
    
    def flush(self):
        self.terminal.flush()
        self.log.flush()
    
    def isatty(self):
        return self.terminal.isatty()

def iniciar_sistema_logs():
    try:
        pasta_logs = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logs")
        if not os.path.exists(pasta_logs):
            os.makedirs(pasta_logs)
        
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        nome_arquivo = f"robo_gecex_{timestamp}.txt"
        caminho_log = os.path.join(pasta_logs, nome_arquivo)
        
        arquivo_log = open(caminho_log, 'w', encoding='utf-8', buffering=1)
        
        cabecalho = f"""
{'='*80}
ROBÔ GECEX - LOG DE EXECUÇÃO
{'='*80}
Data/Hora de Início: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}
Arquivo de Log: {nome_arquivo}
{'='*80}

"""
        arquivo_log.write(cabecalho)
        arquivo_log.flush()
        
        sys.stdout = LogDuplicado(arquivo_log, sys.__stdout__)
        sys.stderr = LogDuplicado(arquivo_log, sys.__stderr__)
        
        print(f"[INFO] Sistema de logs iniciado!")
        return caminho_log, arquivo_log
        
    except Exception as e:
        print(f"[ERRO] Falha ao iniciar logs: {e}")
        return None, None

def finalizar_sistema_logs(arquivo_log, itens_processados, itens_com_erro):
    try:
        if arquivo_log:
            rodape = f"""
{'='*80}
FIM DA EXECUÇÃO
{'='*80}
Data/Hora de Término: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}
Itens Processados com SUCESSO: {itens_processados}
Itens Processados com ERRO: {itens_com_erro}
Total: {itens_processados + itens_com_erro}
{'='*80}
"""
            arquivo_log.write(rodape)
            arquivo_log.close()
            sys.stdout = sys.__stdout__
            sys.stderr = sys.__stderr__
            print(f"[INFO] Log finalizado.")
    except Exception as e:
        print(f"[ERRO] Falha ao fechar log: {e}")


# ==================== VERIFICA DADOS PENDENTES ====================

def tem_dados_pendentes(directory):
    try:
        arquivos = [f for f in os.listdir(directory) if f.lower().endswith('.xlsm')]
        if not arquivos:
            return False
        
        arquivo = max((os.path.join(directory, f) for f in arquivos), key=os.path.getmtime)
        wb = openpyxl.load_workbook(arquivo, keep_vba=True)
        
        if 'GECEX' not in wb.sheetnames:
            wb.close()
            return False
        
        ws = wb['GECEX']
        linhas_vazias = 0
        for row in range(8, ws.max_row + 50):
            a = str(ws.cell(row=row, column=1).value or "").strip()
            b = str(ws.cell(row=row, column=2).value or "").strip()
            h = str(ws.cell(row=row, column=8).value or "").strip().lower()
            
            if (a or b) and h not in ["ok", "erro"]:
                wb.close()
                return True
            
            if not a and not b:
                linhas_vazias += 1
                if linhas_vazias >= 10:
                    wb.close()
                    return False
            else:
                linhas_vazias = 0
        wb.close()
        return False
    except Exception as e:
        print(f"[ERRO] Falha ao verificar dados: {e}")
        return False


# ==================== FUNÇÕES AUXILIARES ====================

def marcar_ok_na_planilha(directory, linha):
    try:
        arquivos = [f for f in os.listdir(directory) if f.lower().endswith('.xlsm')]
        if not arquivos:
            return False
        arquivo = max((os.path.join(directory, f) for f in arquivos), key=os.path.getmtime)
        wb = openpyxl.load_workbook(arquivo, keep_vba=True)
        ws = wb['GECEX']
        ws.cell(row=linha, column=8).value = 'ok'
        wb.save(arquivo)
        wb.close()
        print(f"[SUCESSO] Linha {linha} marcada como 'ok'")
        return True
    except Exception as e:
        print(f"[ERRO] Falha ao marcar OK: {e}")
        return False

def verificar_e_encerrar(directory, sucessos, erros):
    if not tem_dados_pendentes(directory):
        print("[FINALIZAÇÃO] Nenhum dado pendente. Encerrando...")
        finalizar_processamento(directory, sucessos, erros)
        return True
    return False

def finalizar_processamento(directory, sucessos, erros):
    try:
        print("[INFO] Movendo arquivo processado...")
        mover_arquivo_processado(directory)
        print("[INFO] Fechando GECEX...")
        subprocess.call("taskkill /F /IM gecex.exe", shell=True)
    except:
        pass


# ==================== FUNÇÃO PRINCIPAL ====================

def main():
    # Valida configurações antes de iniciar
    try:
        config.validate_config()
        config.print_config()
    except ValueError as e:
        print(f"[ERRO] {e}")
        print("[INFO] Verifique o arquivo .env e configure as variáveis necessárias.")
        sys.exit(1)
    
    directory = config.PLANILHAS_DIR
    
    caminho_log, arquivo_log = iniciar_sistema_logs()
    if not caminho_log:
        sys.exit(1)

    itens_processados = 0
    itens_com_erro = 0
    reiniciar_modulo = True

    print(f"\n{'='*70}")
    print("ROBÔ GECEX INICIADO")
    print(f"{'='*70}\n")

    try:
        # ========================================
        # 1. LOGIN UMA ÚNICA VEZ (FORA DO LOOP)
        # ========================================
        print("[LOGIN] Realizando login no GECEX...")
        if not executar_login_gecex():
            print("[ERRO] Falha crítica no login. Encerrando.")
            finalizar_sistema_logs(arquivo_log, 0, 0)
            sys.exit(1)
        print("[SUCESSO] Login realizado com sucesso! Iniciando processamento...")

        # ========================================
        # 2. LOOP DE PROCESSAMENTO (SEM LOGIN)
        # ========================================
        while True:
            # Verifica se tem dados
            if not tem_dados_pendentes(directory):
                if verificar_e_encerrar(directory, itens_processados, itens_com_erro):
                    break
                time.sleep(2)
                continue

            # Extrai pedido e linha
            pedido_copia, linha_pedido = executar_extracao_pedido(directory)
            if not pedido_copia or not linha_pedido:
                if verificar_e_encerrar(directory, itens_processados, itens_com_erro):
                    break
                time.sleep(2)
                continue

            print(f"\n[PROCESSANDO] Pedido: {pedido_copia} | Linha: {linha_pedido}")

            # ETAPA 3
            if reiniciar_modulo:
                if not entrar_modulo141(pedido_copia, linha_pedido):
                    itens_com_erro += 1
                    reiniciar_modulo = False
                    continue
                reiniciar_modulo = False
            else:
                print("[INFO] Continuando no módulo 141...")

            # ETAPA 4
            linha_processada, posicao_x = executar_codigo_produto(directory, linha_pedido)
            if linha_processada is None:
                itens_com_erro += 1
                reiniciar_modulo = False
                continue
            if linha_processada != linha_pedido:
                linha_pedido = linha_processada

            # ETAPA 5
            if not executar_preenchimento_campos(directory, linha_pedido, posicao_x):
                itens_com_erro += 1
                reiniciar_modulo = False
                continue

            # ETAPA 6
            if not executar_etapa6(directory, linha_pedido):
                itens_com_erro += 1
                reiniciar_modulo = False
                continue

            # MARCAR OK
            if marcar_ok_na_planilha(directory, linha_pedido):
                itens_processados += 1
                print(f"[SUCESSO] Item {linha_pedido} concluído! (Total: {itens_processados})")
                reiniciar_modulo = True
            else:
                reiniciar_modulo = False

            # Verifica fim
            if verificar_e_encerrar(directory, itens_processados, itens_com_erro):
                break

            time.sleep(1)

    except KeyboardInterrupt:
        print("\n[INTERROMPIDO] Parado pelo usuário.")
    except Exception as e:
        print(f"\n[ERRO CRÍTICO] {e}")
        import traceback
        traceback.print_exc()
    finally:
        finalizar_processamento(directory, itens_processados, itens_com_erro)
        finalizar_sistema_logs(arquivo_log, itens_processados, itens_com_erro)


if __name__ == "__main__":
    main()