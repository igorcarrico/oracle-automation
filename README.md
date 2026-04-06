# 🤖 Oracle Automation — Selenium + Python 

*Projeto desenvolvido com auxílio de Inteligência Artificial. A lógica, os requisitos e as decisões técnicas foram definidos por mim — utilizei IA como ferramenta para acelerar a escrita do código e iterar nas soluções*

Automação de processos no Oracle Cloud (ERP) utilizando Python e Selenium, desenvolvida para eliminar execução manual de tarefas repetitivas e permitir que o operador realize outras atividades enquanto o processo é executado em segundo plano.

---

## 📋 Sobre o Projeto

Este repositório contém duas automações independentes que interagem com o Oracle Cloud via navegador (Microsoft Edge), lendo dados de uma planilha Excel e preenchendo campos no sistema automaticamente.

| Arquivo | Descrição |
|---|---|
| `oracle_automation_clean.py` | Automação principal: lê chaves de acesso no Oracle, busca valores correspondentes no Excel e preenche campos linha a linha, incluindo validação de data e processamento de retenção fiscal. |
| `oracle_interface_clean.py` | Automação de interface: navega por telas do Oracle e preenche campos de origem, tipo e item com base em dados estruturados na planilha. |

---

## 🛠️ Tecnologias Utilizadas

- **Python 3.x**
- **Selenium WebDriver** — automação e controle do navegador
- **Pandas** — leitura e manipulação de dados da planilha Excel
- **OpenPyXL** — escrita de resultados de volta para o Excel
- **Microsoft Edge WebDriver**

---

## ⚙️ Como Funciona

```
Planilha Excel (input)
        │
        ▼
  Script Python
        │
        ├─ Abre o Oracle no Edge
        ├─ Aguarda login manual do operador
        ├─ Lê chave de acesso da nota no Oracle
        ├─ Busca valor correspondente no Excel
        ├─ Preenche campos automaticamente no Oracle
        ├─ Salva e valida o documento
        └─ Registra resultado na planilha (sucesso/erro)
```

O operador faz login uma única vez e, a partir daí, a automação processa todas as notas em sequência sem necessidade de intervenção manual.

---

## 📁 Estrutura do Repositório

```
oracle-automation/
│
├── oracle_automation_clean.py   # Automação principal (FDC)
├── oracle_interface_clean.py    # Automação de interface
└── README.md
```

---

## 🚀 Como Usar

### Pré-requisitos

```bash
pip install selenium pandas openpyxl
```

Baixe o [Microsoft Edge WebDriver](https://developer.microsoft.com/en-us/microsoft-edge/tools/webdriver/) compatível com a versão do seu Edge.

### Configuração

Antes de executar, edite as variáveis no bloco `CONFIGURAÇÕES` no início de cada script:

```python
DRIVER_PATH = r"C:\path\to\msedgedriver.exe"   # Caminho do Edge WebDriver
EXCEL_PATH  = r"C:\path\to\input_data.xlsx"    # Planilha com os dados de entrada
ORACLE_URL  = "https://your-oracle-instance.oraclecloud.com"  # URL do seu Oracle
```

### Execução

```bash
python oracle_automation_clean.py
```

O script abrirá o navegador e aguardará que você faça login e navegue até a página inicial. Após pressionar **ENTER**, a automação assume o controle.

---

## 📊 Funcionalidades

- ✅ Processamento em lote de múltiplos registros
- ✅ Verificação e atualização automática de datas
- ✅ Tratamento de erros com log por registro
- ✅ Salvamento automático de resultados no Excel a cada ciclo
- ✅ Controle de fluxo interativo (pausar, continuar ou encerrar)
- ✅ Delays configuráveis para adaptar à velocidade do ambiente Oracle

---

## ⚠️ Observações

- Os scripts foram desenvolvidos para um ambiente Oracle Cloud específico. IDs de componentes e seletores podem variar conforme a versão e configuração do Oracle utilizado.
- As credenciais e URLs do ambiente original foram removidas por questões de confidencialidade.
- O login no Oracle é sempre realizado manualmente pelo operador — nenhuma senha é armazenada no código.

---

## 👤 Autor

**Igor Costa Carriço**  
Consultor de Tecnologia & Dados | KPMG Brasil  
[LinkedIn](https://www.linkedin.com/in/igor-costa-carrico/)
