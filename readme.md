# 🤖 Robô GECEX - Automação de Cadastro de Itens


## 📋 Visão Geral

Robô de automação para cadastro de itens no sistema GECEX, processando planilhas Excel e interagindo com interface gráfica via reconhecimento de imagem e automação de interface.

## 🚀 Instalação e Configuração

### 1. Pré-requisitos
- Python 3.8 ou superior
- Windows (devido às dependências do sistema)
- Acesso ao sistema GECEX
- Planilhas Excel no formato .xlsm

### 2. Instalação das Dependências
```bash
pip install -r requirements.txt
```

### 3. Configuração do Ambiente

Crie um arquivo `.env` na raiz do projeto com base no exemplo abaixo:

```env
# =============================================================================
# CONFIGURAÇÕES DO ROBÔ GECEX - EXEMPLO
# =============================================================================
# Copie este conteúdo para um arquivo .env e preencha com seus dados reais
# =============================================================================

# CREDENCIAIS DE LOGIN
GECEX_USERNAME=seu_usuario_aqui
GECEX_PASSWORD=sua_senha_aqui

# CAMINHOS DE REDE E SERVIDOR
NETWORK_SERVER_IP=192.168.1.XXX
GECEX_PROGRAM_PATH=\\seu_servidor\caminho\para\gecex.exe

# DIRETÓRIOS DE TRABALHO
PLANILHAS_DIR=\\seu_servidor\caminho\para\planilhas
PROCESSADOS_DIR=\\seu_servidor\caminho\para\processados
ERROS_PRINTS_DIR=\\seu_servidor\caminho\para\erros

# ARQUIVO DE CONFIGURAÇÃO DA PLANILHA
PLANILHA_BASE=\\seu_servidor\caminho\para\planilha_base.xlsm

# CONFIGURAÇÕES DE TIMEOUT E CONFIANÇA (valores padrão)
DEFAULT_TIMEOUT=10
DEFAULT_CONFIDENCE=0.8
ERROR_CONFIDENCE=0.8
ERROR_TIMEOUT=3

# CONFIGURAÇÕES DE INTERVALO (valores padrão)
TYPING_INTERVAL=0.1
ACTION_DELAY=0.5
SCREENSHOT_DELAY=5

# CONFIGURAÇÕES DE LOGS (valores padrão)
LOGS_DIR=logs
ENABLE_DEBUG_SCREENSHOTS=true
```

## 🏃‍♂️ Como Executar

### Execução Principal
```bash
python main.py
```

### Execução de Módulos Individuais
```bash
# Apenas login
python gecex_login.py

# Teste de configuração
python config.py
```

## 📊 Passo a Passo do Funcionamento

### 1. **Inicialização do Sistema**
- ✅ Carrega configurações do arquivo `.env`
- ✅ Valida todas as variáveis obrigatórias
- ✅ Inicia sistema de logs com timestamp
- ✅ Verifica se há dados pendentes na planilha

### 2. **Login Automático no GECEX**
- 🔐 Abre o programa GECEX via subprocess
- 🔐 Localiza botões de interface via reconhecimento de imagem
- 🔐 Insere credenciais automaticamente
- 🔐 Navega pelo menu inicial

### 3. **Loop Principal de Processamento**

Para cada item na planilha:

#### **ETAPA 2: Extração de Dados**
- 📄 Localiza planilha mais recente no diretório
- 📄 Extrai número do pedido da célula E3
- 📄 Identifica próxima linha para processamento
- 📄 Detecta fim dos dados por linhas vazias consecutivas

#### **ETAPA 3: Navegação no Módulo**
- 🎯 Acessa módulo EXP141 via automação de teclado
- 🎯 Executa sequência CTRL+Q para consulta de pedidos
- 🎯 Digita número do pedido com intervalos controlados
- 🎯 Finaliza com CTRL+D

#### **ETAPA 4: Código do Produto**
- 🔍 Localiza campo de código do produto via template matching
- 🔍 Extrai código da coluna B da planilha
- 🔍 Preenche campo com TAB para confirmação
- ⚠️ **Primeiro ponto de verificação de erro**

#### **ETAPA 5: Preenchimento de Campos**
- 📝 Preenche campos NCM (3 repetições)
- 📝 Preenche Código Catálogo (coluna D)
- 📝 Preenche Descrição Geral (coluna E)
- 📝 Navegação via TAB com pausas estratégicas
- 📝 Configura sistema externo baseado em regras da coluna A

#### **ETAPA 6: Descrições Detalhadas**
- 📋 Preenche aba de descrições
- 📋 Processa colunas F e G da planilha
- 📋 Utiliza clipboard para textos longos
- 📋 Navegação via PageDown e Backspace
- ⚠️ **Pontos de verificação de erro após F e G**

### 4. **Finalização**
- ✅ Marca item como "OK" na coluna H da planilha
- 📁 Move arquivo para pasta de processados com data
- 🔚 Encerra processo GECEX via taskkill
- 📊 Gera relatório final de execução

## 🛠️ Arquitetura do Sistema

### Módulos Principais

| Módulo | Responsabilidade |
|--------|------------------|
| **main.py** | Controlador principal e orquestração |
| **config.py** | Gerenciamento de configurações e .env |
| **gecex_login.py** | Autenticação e login automático |
| **etapa2.py** | Extração de dados da planilha |
| **etapa3.py** | Navegação no módulo 141 |
| **etapa4.py** | Preenchimento código do produto |
| **etapa5.py** | Preenchimento campos principais |
| **etapa6.py** | Preenchimento descrições detalhadas |
| **erros.py** | Sistema de tratamento de erros |

## 🔍 Sistema de Detecção de Erros

### Monitoramento Visual
- ⏱️ **Timeout**: 3 segundos por verificação
- 🎯 **Confiança**: 80% de matching (OpenCV)
- 📁 **Templates**: `./erros/` (imagens PNG/JPG)
- 🔧 **Ações**: Screenshot + marcação "erro" + ENTER para fechar

### Pontos de Verificação
- ✔️ Após código do produto (Etapa 4)
- ✔️ Após coluna F (Etapa 6)
- ✔️ Após coluna G (Etapa 6)

## 📋 Estrutura da Planilha

| Coluna | Conteúdo | Descrição |
|--------|----------|-----------|
| **E3** | Número do pedido | Identificador principal |
| **A** | Indicador de linha | 100/200/300 |
| **B** | Código produto | Código do item |
| **C** | NCM | Nomenclatura Comum do Mercosul |
| **D** | Código catálogo | Referência do catálogo |
| **E** | Descrição geral | Descrição básica |
| **F-G** | Descrições detalhadas | Informações complementares |
| **H** | Status | ok/erro/vazio |

## 📁 Estrutura de Diretórios

```
robo_gecex/
├── main.py                 # Arquivo principal
├── config.py              # Configurações
├── .env                   # Variáveis de ambiente (não versionado)
├── requirements.txt       # Dependências
├── README.md             # Esta documentação
├── img/                  # Imagens de referência
├── erros/               # Templates de erro
├── logs/                # Logs de execução
└── __pycache__/         # Cache Python
```

## ⚙️ Configurações Técnicas

### Parâmetros de Reconhecimento
- **Confidence Levels**: [0.8, 0.7, 0.65, 0.6] (fallback)
- **Timeouts**: 10 segundos padrão para imagens
- **Intervalos**: 0.1-0.5s entre ações

### Dependências Principais
- `pyautogui` - Automação de interface
- `opencv-python` - Reconhecimento visual
- `pywin32` - Interação com Excel
- `openpyxl` - Manipulação de planilhas
- `python-dotenv` - Carregamento de variáveis de ambiente

## 🚨 Solução de Problemas

### Problemas Comuns

1. **Erro de login**: Verifique credenciais no `.env`
2. **Imagem não encontrada**: Capture novas imagens de referência
3. **Planilha não encontrada**: Verifique caminho no `PLANILHAS_DIR`
4. **Erro de permissão**: Execute como administrador

### Logs e Debug

Os logs são salvos automaticamente em `logs/robo_gecex_TIMESTAMP.txt` com:
- Timestamp de cada ação
- Detalhes de erros
- Screenshots de debug (se habilitado)
- Relatório final de execução

## 🔒 Segurança

- ⚠️ **NUNCA** compartilhe o arquivo `.env` em repositórios públicos
- 🔐 Mantenha credenciais seguras e atualizadas
- 📝 Use senhas fortes e únicas
- 🛡️ Execute apenas em ambientes confiáveis

## 👨‍💻 Créditos

**Desenvolvido por: RUDIERI**



