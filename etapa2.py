import os
import glob
import win32com.client
import time

def encontrar_arquivo_planilha(directory):
    """
    Encontra o arquivo Excel mais recente no diretório especificado.
    """
    try:
        print(f"Buscando arquivos Excel em: {directory}")
        # Busca todos os arquivos Excel no diretório (tanto .xlsx quanto .xlsm)
        arquivos_excel = glob.glob(os.path.join(directory, "*.xlsm"))
        
        if not arquivos_excel:
            print("[ERRO] Nenhum arquivo Excel (.xlsm) encontrado no diretório.")
            return None
            
        # Seleciona o arquivo mais recente
        arquivo_mais_recente = max(arquivos_excel, key=os.path.getmtime)
        print(f"Arquivo Excel mais recente encontrado: {arquivo_mais_recente}")
        return arquivo_mais_recente
        
    except Exception as e:
        print(f"[ERRO] Falha ao buscar arquivo Excel: {e}")
        return None

def extrair_numero_pedido(caminho_arquivo):
    excel = None
    try:
        print(f"Extraindo número do pedido do arquivo: {caminho_arquivo}")
        
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = excel.Workbooks.Open(caminho_arquivo)
        
        # Verifica se a aba GECEX existe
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
            return None, None
        
        worksheet.Activate()
        valor_celula = worksheet.Range("E3").Value
        
        # MELHORIA: Verificação mais robusta para detectar fim dos dados
        linha_atual = 8
        linha_encontrada = None
        linhas_vazias_consecutivas = 0
        
        while linha_atual <= 1000:  # Limite máximo de segurança
            # Verifica se há conteúdo na coluna A (indicador de linha com dados)
            conteudo_a = worksheet.Range(f"A{linha_atual}").Value
            conteudo_b = worksheet.Range(f"B{linha_atual}").Value  # Código produto
            valor_h = worksheet.Range(f"H{linha_atual}").Value
            
            # Se não há dados nas colunas A e B, incrementa contador de linhas vazias
            if (conteudo_a is None or conteudo_a == "") and (conteudo_b is None or conteudo_b == ""):
                linhas_vazias_consecutivas += 1
                # Se encontrou 10 linhas vazias consecutivas, assume fim dos dados
                if linhas_vazias_consecutivas >= 1:
                    print("Fim dos dados detectado: 1 linhas vazias consecutivas encontradas.")
                    break
            else:
                # Reset contador se encontrou dados
                linhas_vazias_consecutivas = 0
                
                # Verifica se a linha tem dados e não está marcada como processada
                if (conteudo_a is not None and conteudo_a != "") or (conteudo_b is not None and conteudo_b != ""):
                    if valor_h is None or (isinstance(valor_h, str) and valor_h.lower() not in ["ok", "erro"]):
                        linha_encontrada = linha_atual
                        print(f"Próxima linha a ser processada: {linha_encontrada}")
                        break
            
            linha_atual += 1
        
        workbook.Close(False)
        
        if valor_celula is None or valor_celula == "":
            print("[ERRO] Célula E3 está vazia.")
            return None, linha_encontrada
            
        print(f"Número do pedido extraído com sucesso: {valor_celula}")
        return str(valor_celula), linha_encontrada
        
    except Exception as e:
        print(f"[ERRO] Falha ao extrair dados do pedido: {e}")
        return None, None
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except:
                pass

def executar_extracao_pedido(directory):
    """
    Função principal que executa a extração do número do pedido e da próxima linha a ser processada.
    
    Args:
        directory (str): Caminho do diretório onde está a planilha
        
    Returns:
        tuple: (numero_pedido, linha_pedido) - Retorna o número do pedido e o número da linha a ser processada
    """
    try:
        # Encontra o arquivo mais recente
        caminho_arquivo = encontrar_arquivo_planilha(directory)
        if not caminho_arquivo:
            return None, None
            
        # Extrai o número do pedido e a linha a ser processada
        numero_pedido, linha_pedido = extrair_numero_pedido(caminho_arquivo)
            
        return numero_pedido, linha_pedido
        
    except Exception as e:
        print(f"[ERRO] Ocorreu um erro durante a extração dos dados: {e}")
        return None, None
   