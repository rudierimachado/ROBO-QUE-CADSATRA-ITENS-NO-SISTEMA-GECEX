"""
Módulo de configuração para carregar variáveis de ambiente.
Este módulo centraliza todas as configurações do robô GECEX.

Autor: RUDIERI
"""

import os
from dotenv import load_dotenv

# Carrega as variáveis de ambiente do arquivo .env
load_dotenv()

class Config:
    """Classe para centralizar todas as configurações do sistema."""
    
    # CREDENCIAIS
    GECEX_USERNAME = os.getenv('GECEX_USERNAME', 'usuario_padrao')
    GECEX_PASSWORD = os.getenv('GECEX_PASSWORD', 'senha_padrao')
    
    # CAMINHOS DE REDE
    NETWORK_SERVER_IP = os.getenv('NETWORK_SERVER_IP', '192.168.1.250')
    GECEX_PROGRAM_PATH = os.getenv('GECEX_PROGRAM_PATH', r'\\192.168.1.250\Programas\Gecex_2.0\gecex.exe')
    
    # DIRETÓRIOS
    PLANILHAS_DIR = os.getenv('PLANILHAS_DIR', r'\\192.168.1.250\Dados-G\Vendas\Clientes\ROBO COMERCIAL\Robo Cadastro de Itens\Itens para Cadastrar\Processar\Proximo\GECEX')
    PROCESSADOS_DIR = os.getenv('PROCESSADOS_DIR', r'\\192.168.1.250\Dados-G\Vendas\Clientes\ROBO COMERCIAL\Robo Cadastro de Itens\Itens para Cadastrar\Processados\gecex')
    ERROS_PRINTS_DIR = os.getenv('ERROS_PRINTS_DIR', r'\\192.168.1.250\Dados-G\Vendas\Clientes\ROBO COMERCIAL\Robo Cadastro de Itens\Itens para Cadastrar\Processados\gecex\erros')
    
    # PLANILHA BASE
    PLANILHA_BASE = os.getenv('PLANILHA_BASE', r'\\192.168.1.250\Dados-G\Vendas\Clientes\ROBO COMERCIAL\Robo Cadastro de Itens\Itens para Cadastrar\Processar\Proximo\GECEX\Base - Cadastro de itens 14.04.xlsm')
    
    # CONFIGURAÇÕES DE TIMEOUT E CONFIANÇA
    DEFAULT_TIMEOUT = int(os.getenv('DEFAULT_TIMEOUT', '10'))
    DEFAULT_CONFIDENCE = float(os.getenv('DEFAULT_CONFIDENCE', '0.8'))
    ERROR_CONFIDENCE = float(os.getenv('ERROR_CONFIDENCE', '0.8'))
    ERROR_TIMEOUT = int(os.getenv('ERROR_TIMEOUT', '3'))
    
    # CONFIGURAÇÕES DE INTERVALO
    TYPING_INTERVAL = float(os.getenv('TYPING_INTERVAL', '0.1'))
    ACTION_DELAY = float(os.getenv('ACTION_DELAY', '0.5'))
    SCREENSHOT_DELAY = int(os.getenv('SCREENSHOT_DELAY', '5'))
    
    # CONFIGURAÇÕES DE LOGS
    LOGS_DIR = os.getenv('LOGS_DIR', 'logs')
    ENABLE_DEBUG_SCREENSHOTS = os.getenv('ENABLE_DEBUG_SCREENSHOTS', 'true').lower() == 'true'
    
    @classmethod
    def validate_config(cls):
        """Valida se todas as configurações necessárias estão presentes."""
        required_vars = [
            'GECEX_USERNAME',
            'GECEX_PASSWORD',
            'GECEX_PROGRAM_PATH',
            'PLANILHAS_DIR'
        ]
        
        missing_vars = []
        for var in required_vars:
            if not getattr(cls, var) or getattr(cls, var) in ['usuario_padrao', 'senha_padrao']:
                missing_vars.append(var)
        
        if missing_vars:
            raise ValueError(f"Variáveis de ambiente obrigatórias não configuradas: {', '.join(missing_vars)}")
        
        return True
    
    @classmethod
    def print_config(cls):
        """Imprime as configurações (sem dados sensíveis) para debug."""
        print("\n" + "="*50)
        print("CONFIGURAÇÕES DO ROBÔ GECEX")
        print("="*50)
        print(f"Usuário: {cls.GECEX_USERNAME}")
        print(f"Senha: {'*' * len(cls.GECEX_PASSWORD)}")
        print(f"Servidor: {cls.NETWORK_SERVER_IP}")
        print(f"Timeout padrão: {cls.DEFAULT_TIMEOUT}s")
        print(f"Confiança padrão: {cls.DEFAULT_CONFIDENCE}")
        print(f"Dir. Planilhas: {cls.PLANILHAS_DIR}")
        print(f"Dir. Logs: {cls.LOGS_DIR}")
        print("="*50 + "\n")

# Instância global da configuração
config = Config()
