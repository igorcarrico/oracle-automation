from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.edge.service import Service
import pandas as pd
from openpyxl import load_workbook
import time
import os
from datetime import datetime

# ============================
# CONFIGURAÇÕES
# ============================
DRIVER_PATH = r"C:\path\to\msedgedriver.exe"  # Caminho para o driver do Edge
EXCEL_PATH = r"C:\path\to\input_data.xlsx"  # Caminho para a planilha de entrada
SHEET_NAME = "Planilha1"
PROFILE_PATH = r"C:\path\to\EdgeAutomationProfile"  # Caminho para o perfil do Edge

# URL do Oracle (substitua se necessário)
ORACLE_URL = "https://your-oracle-instance.oraclecloud.com"  # Substitua pela URL do seu ambiente Oracle

# ============================
# DELAYS (em segundos) - ajuste conforme necessário
# ============================
DELAY_APOS_CLICAR_LINHAS = 2.0    # Após clicar em "Linhas" para mudar de página
DELAY_APOS_CLIQUE_DUPLO = 1.0     # Após clique duplo na linha
DELAY_APOS_EXPANDIR = 1.0         # Após clicar na seta para expandir
DELAY_APOS_PREENCHER = 0.5        # Após preencher o campo
DELAY_APOS_RECOLHER = 1.0         # Após clicar na seta para recolher
DELAY_APOS_SCROLL = 0.5           # Após fazer scroll
DELAY_APOS_SALVAR = 3.0           # Após clicar em Salvar (Oracle demora)
DELAY_APOS_ACOES = 1.0            # Após clicar em Ações
DELAY_APOS_VALIDAR = 1.0          # Após clicar em Validar Documento Fiscal
TIMEOUT_BOTAO_OK = 120            # Timeout máximo para aguardar o botão Ok (em segundos)

# ID do container de scroll (pode precisar ajustar)
CONTAINER_ID = "YOUR_SCROLL_CONTAINER_ID"  # ID do container de scroll do Oracle (ajuste conforme o ambiente)

# ============================
# FUNÇÕES
# ============================

def abrir_edge():
    """Abre o Edge com perfil dedicado para automação (salva login)"""
    print("🚀 Abrindo Microsoft Edge...")
    
    options = webdriver.EdgeOptions()
    options.add_argument(f"--user-data-dir={PROFILE_PATH}")
    options.add_argument("--profile-directory=Default")
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option('useAutomationExtension', False)
    
    service = Service(DRIVER_PATH)
    driver = webdriver.Edge(service=service, options=options)
    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
    
    return driver


def carregar_excel():
    """Carrega os dados da planilha Excel"""
    print(f"📊 Carregando planilha: {EXCEL_PATH}")
    
    if not os.path.exists(EXCEL_PATH):
        raise FileNotFoundError(f"❌ Planilha não encontrada em: {EXCEL_PATH}")
    
    df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME)
    print(f"✅ Planilha carregada! Total de linhas: {len(df)}")
    return df


def aguardar_elemento(driver, by, value, timeout=20):
    """Aguarda um elemento estar presente e clicável na página"""
    try:
        elemento = WebDriverWait(driver, timeout).until(
            EC.element_to_be_clickable((by, value))
        )
        return elemento
    except Exception as e:
        print(f"⚠️ Timeout ao aguardar elemento: {value}")
        raise e


def aguardar_elemento_presente(driver, by, value, timeout=20):
    """Aguarda um elemento estar presente na página (não precisa ser clicável)"""
    try:
        elemento = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((by, value))
        )
        return elemento
    except Exception as e:
        print(f"⚠️ Timeout ao aguardar elemento: {value}")
        raise e


def verificar_e_atualizar_data(driver):
    """Verifica se a data confirmada é a data de hoje, se não for, atualiza"""
    print("\n📅 Verificando data confirmada...")
    
    try:
        # Obtém a data de hoje
        hoje = datetime.now()
        dia_hoje = hoje.day
        mes_hoje = hoje.month  # 1-12
        ano_hoje = hoje.year % 100  # Apenas os 2 últimos dígitos (ex: 26)
        data_hoje_formatada = f"{dia_hoje:02d}/{mes_hoje:02d}/{ano_hoje:02d}"
        
        # Mapeamento de mês número para nome em português
        meses_pt = {
            1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
            5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
            9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro"
        }
        
        # Busca o campo de data confirmada
        elemento_data = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.XPATH, "//input[contains(@aria-label, 'Data Confirmada')]"))
        )
        
        data_atual = elemento_data.get_attribute("value")
        print(f"   Data atual no sistema: {data_atual}")
        print(f"   Data de hoje: {data_hoje_formatada}")
        
        # Compara as datas
        if data_atual == data_hoje_formatada:
            print("   ✅ Data já está correta!")
            return True
        
        print("   ⚠️ Data diferente, atualizando para hoje...")
        
        # Clica no ícone do calendário
        print("   📅 Abrindo calendário...", end=" ", flush=True)
        icone_calendario = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//a[@title='Selecionar Data']"))
        )
        icone_calendario.click()
        print("✅")
        time.sleep(1.0)
        
        # Seleciona o mês correto
        print(f"   📅 Selecionando mês: {meses_pt[mes_hoje]}...", end=" ", flush=True)
        select_mes = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.XPATH, "//select[contains(@id, 'mSel::content')]"))
        )
        select_element = Select(select_mes)
        select_element.select_by_value(str(mes_hoje - 1))  # value é 0-11
        print("✅")
        time.sleep(0.5)
        
        # Clica no dia correto
        print(f"   📅 Selecionando dia: {dia_hoje}...", end=" ", flush=True)
        elemento_dia = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, f"//td[@role='gridcell' and @data-afr-adfday='cm' and text()='{dia_hoje}']"))
        )
        elemento_dia.click()
        print("✅")
        time.sleep(1.0)
        
        # Clica em Salvar
        print("   💾 Salvando...", end=" ", flush=True)
        elemento_salvar = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//span[@class='xrk' and text()='Salvar']/parent::a"))
        )
        driver.execute_script("arguments[0].click();", elemento_salvar)
        print("✅")
        time.sleep(3.0)  # Aguarda salvar
        
        print("   ✅ Data atualizada com sucesso!")
        return True
        
    except Exception as e:
        print(f"\n   ⚠️ Erro ao verificar/atualizar data: {e}")
        print("   Continuando mesmo assim...")
        return False


def obter_chave_acesso_oracle(driver):
    """Obtém a chave de acesso do Oracle"""
    print("\n🔍 Buscando chave de acesso no Oracle...")
    
    try:
        # Tenta primeiro buscar pelo input (modo edição)
        try:
            elemento_chave = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.XPATH, "//label[contains(text(), 'Chave de Acesso')]/ancestor::td/following-sibling::td//input"))
            )
            chave_acesso = elemento_chave.get_attribute("value")
            
            if chave_acesso and len(chave_acesso) == 44:
                print(f"✅ Chave de acesso encontrada: {chave_acesso}")
                return chave_acesso
        except:
            pass
        
        # Se não encontrou input, tenta span (modo visualização)
        try:
            elemento_chave = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.XPATH, "//label[contains(text(), 'Chave de Acesso')]/ancestor::td/following-sibling::td//span[@class='x25']"))
            )
            chave_acesso = elemento_chave.text.strip()
            
            if chave_acesso and len(chave_acesso) == 44:
                print(f"✅ Chave de acesso encontrada: {chave_acesso}")
                return chave_acesso
        except:
            pass
        
        # Última tentativa: busca pelo ID parcial
        try:
            elemento_chave = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.XPATH, "//span[contains(@id, 'it2::content') and string-length(text()) = 44]"))
            )
            chave_acesso = elemento_chave.text.strip()
            
            if chave_acesso and len(chave_acesso) == 44:
                print(f"✅ Chave de acesso encontrada: {chave_acesso}")
                return chave_acesso
        except:
            pass
        
        print(f"⚠️ Chave de acesso não encontrada ou tamanho inválido")
        raise Exception("Chave de acesso não encontrada")
            
    except Exception as e:
        print(f"\n❌ Não foi possível encontrar o campo 'Chave de Acesso'!")
        print(f"   Verifique se você está na página correta da NOTA.")
        raise e


def buscar_valor_no_excel(df, chave_acesso):
    """Busca a chave de acesso no Excel e retorna o valor da coluna I e o índice da linha"""
    print(f"\n🔍 Buscando chave no Excel...")
    
    try:
        # Procura na coluna "Chave de Acesso" (coluna C)
        # Encontra o índice da linha
        mask = df['Chave de Acesso'] == chave_acesso
        indices = df.index[mask].tolist()
        
        if not indices:
            raise ValueError(f"Chave '{chave_acesso}' não encontrada no Excel!")
        
        indice_linha = indices[0]
        linha_encontrada = df.loc[[indice_linha]]
        
        # Pega o valor da coluna I (índice 8, ou pelo nome da coluna)
        try:
            # Coluna I = índice 8 (0-indexed)
            valor_coluna_i = linha_encontrada.iloc[0, 8]
        except:
            # Se falhar, tenta pegar pelo nome das colunas disponíveis
            colunas = df.columns.tolist()
            print(f"   Colunas disponíveis: {colunas}")
            valor_coluna_i = linha_encontrada.iloc[0, 8]
        
        print(f"✅ Valor encontrado na coluna I: {valor_coluna_i}")
        print(f"   Linha no Excel: {indice_linha + 2}")  # +2 porque índice começa em 0 e tem cabeçalho
        return valor_coluna_i, indice_linha
        
    except Exception as e:
        print(f"❌ Erro ao buscar no Excel: {e}")
        raise e


def obter_proxima_chave_excel(df, indice_atual):
    """Obtém a chave de acesso da próxima linha do Excel"""
    proximo_indice = indice_atual + 1
    
    try:
        if proximo_indice >= len(df):
            print("⚠️ Não há mais linhas no Excel!")
            return None, None
        
        proxima_chave = df.iloc[proximo_indice]['Chave de Acesso']
        
        # Verifica se a chave é válida (não vazia)
        if pd.isna(proxima_chave) or str(proxima_chave).strip() == '':
            print("⚠️ Próxima linha do Excel está vazia!")
            return None, None
        
        proxima_chave = str(proxima_chave).strip()
        print(f"📋 Próxima chave de acesso (linha {proximo_indice + 2}): {proxima_chave}")
        return proxima_chave, proximo_indice
        
    except Exception as e:
        print(f"❌ Erro ao obter próxima chave: {e}")
        return None, None


# Variável global para armazenar resultados pendentes de escrita
resultados_pendentes = []


def registrar_resultado(indice_linha, sucesso, mensagem_erro=None):
    """Registra o resultado de uma nota para escrita posterior no Excel"""
    global resultados_pendentes
    
    linha_excel = indice_linha + 2  # +2 porque índice começa em 0 e tem cabeçalho
    
    if sucesso:
        resultado = "Sucesso"
    else:
        resultado = f"Erro: {mensagem_erro}" if mensagem_erro else "Erro: nota não processada"
    
    resultados_pendentes.append({
        'linha': linha_excel,
        'resultado': resultado
    })
    
    print(f"   📝 Resultado registrado para linha {linha_excel}: {resultado}")


def salvar_resultados_excel():
    """Salva os resultados pendentes no Excel (coluna U)"""
    global resultados_pendentes
    
    if not resultados_pendentes:
        return
    
    print(f"\n💾 Salvando {len(resultados_pendentes)} resultados no Excel...", end=" ", flush=True)
    
    try:
        # Abre o Excel com openpyxl
        wb = load_workbook(EXCEL_PATH)
        ws = wb[SHEET_NAME]
        
        # Escreve os resultados na coluna U (21)
        for item in resultados_pendentes:
            ws.cell(row=item['linha'], column=21, value=item['resultado'])
        
        # Salva o arquivo
        wb.save(EXCEL_PATH)
        wb.close()
        
        print(f"✅ ({len(resultados_pendentes)} linhas)")
        resultados_pendentes = []  # Limpa a lista
        
    except Exception as e:
        print(f"❌ Erro ao salvar: {e}")


def verificar_status_nota(driver):
    """Verifica se o status da nota é 'Novo'"""
    print("🔍 Verificando status da nota...", end=" ", flush=True)
    
    try:
        # Busca o span que contém o status (próximo ao label "Status")
        elemento_status = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.XPATH, "//label[text()='Status']/ancestor::td/following-sibling::td//span[@class='x2h']"))
        )
        
        status = elemento_status.text.strip()
        print(f"Status: {status}")
        
        return status == "Novo"
        
    except Exception as e:
        print(f"⚠️ Não foi possível verificar status: {e}")
        # Se não conseguir verificar, tenta processar mesmo assim
        return True


def clicar_mostrar_filtros(driver):
    """Clica no botão 'Mostrar Filtros'"""
    print("🔍 Clicando em 'Mostrar Filtros'...", end=" ", flush=True)
    
    try:
        # Aguarda a página carregar
        time.sleep(2.0)
        
        # Busca pelo link "Mostrar Filtros"
        elemento = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Mostrar Filtros')]"))
        )
        elemento.click()
        print("✅")
        time.sleep(1.5)  # Aguarda o painel abrir
        return True
        
    except Exception as e:
        # Pode ser que os filtros já estejam visíveis
        try:
            # Verifica se o campo de Chave de Acesso já está visível
            driver.find_element(By.XPATH, "//input[contains(@aria-label, 'Chave de Acesso')]")
            print("✅ (filtros já visíveis)")
            return True
        except:
            print(f"❌ Erro: {e}")
            return False


def preencher_chave_pesquisa(driver, chave_acesso):
    """Preenche o campo de Chave de Acesso na pesquisa"""
    print(f"📝 Preenchendo chave de acesso na pesquisa...", end=" ", flush=True)
    
    try:
        # Busca o campo de Chave de Acesso pelo aria-label
        elemento_input = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//input[contains(@aria-label, 'Chave de Acesso')]"))
        )
        
        # Limpa e preenche o campo
        elemento_input.clear()
        time.sleep(0.3)
        elemento_input.send_keys(str(chave_acesso))
        print("✅")
        time.sleep(0.5)
        
        # Pressiona Enter para pesquisar
        print("🔎 Pesquisando...", end=" ", flush=True)
        elemento_input.send_keys(Keys.RETURN)
        print("✅")
        time.sleep(3.0)  # Aguarda os resultados carregarem
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_resultado_pesquisa(driver):
    """Clica no resultado da pesquisa (a nota encontrada) se status for 'Novo'"""
    
    try:
        # Verifica se existe resultado
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.XPATH, "//a[@class='xmu xmx']"))
        )
        
        # Verifica o status da nota
        if not verificar_status_nota(driver):
            print("⚠️ Status não é 'Novo', pulando nota...")
            return "status_invalido"
        
        # Clica no resultado
        print("🖱️ Clicando no resultado da pesquisa...", end=" ", flush=True)
        elemento = driver.find_element(By.XPATH, "//a[@class='xmu xmx']")
        elemento.click()
        print("✅")
        time.sleep(3.0)  # Aguarda a página da nota carregar
        return True
        
    except Exception as e:
        print(f"❌ Nota não encontrada ou erro: {e}")
        return False


def pesquisar_proxima_nota(driver, df, indice_atual, clicar_mostrar_filtros_flag=True):
    """Pesquisa a próxima nota no Oracle. 
    clicar_mostrar_filtros_flag: True se precisa clicar em Mostrar Filtros (após Cancelar)
    """
    print("\n" + "="*60)
    print("🔄 PESQUISANDO PRÓXIMA NOTA")
    print("="*60)
    
    # Obtém a próxima chave de acesso do Excel
    proxima_chave, proximo_indice = obter_proxima_chave_excel(df, indice_atual)
    
    if proxima_chave is None:
        return None, None, False
    
    # Clica em Mostrar Filtros apenas se necessário (após Cancelar)
    if clicar_mostrar_filtros_flag:
        if not clicar_mostrar_filtros(driver):
            return None, None, False
    
    # Preenche a chave de acesso e pesquisa
    if not preencher_chave_pesquisa(driver, proxima_chave):
        return None, None, False
    
    # Clica no resultado (verifica status internamente)
    resultado = clicar_resultado_pesquisa(driver)
    
    if resultado == "status_invalido":
        # Status não é 'Novo', registra e tenta próxima (sem clicar em Mostrar Filtros)
        registrar_resultado(proximo_indice, False, "Status não é 'Novo'")
        return pesquisar_proxima_nota(driver, df, proximo_indice, clicar_mostrar_filtros_flag=False)
    
    if resultado == False:
        print("⚠️ Nota não encontrada, tentando próxima...")
        registrar_resultado(proximo_indice, False, "Nota não encontrada no Oracle")
        # Nota não encontrada, também não precisa clicar em Mostrar Filtros
        return pesquisar_proxima_nota(driver, df, proximo_indice, clicar_mostrar_filtros_flag=False)
    
    return proxima_chave, proximo_indice, False


def clicar_botao_linhas(driver):
    """Clica no botão 'Linhas' para navegar para a página de linhas"""
    print("\n🖱️ Clicando no botão 'Linhas'...")
    
    try:
        # Busca pelo link que contém "Linhas" no título ou pelo ID parcial
        elemento_linhas = aguardar_elemento(
            driver, 
            By.XPATH, 
            "//a[contains(@id, 'ITPdc2j_id_1:ITsel')]",
            timeout=10
        )
        elemento_linhas.click()
        print("✅ Clicou em 'Linhas'!")
        
        # Aguarda a página carregar
        print(f"⏳ Aguardando {DELAY_APOS_CLICAR_LINHAS}s para a página carregar...")
        time.sleep(DELAY_APOS_CLICAR_LINHAS)
        return True
        
    except Exception as e:
        print(f"❌ Erro ao clicar em 'Linhas': {e}")
        
        # Tentativa alternativa: clicar na imagem
        print("🔄 Tentando clicar na imagem...")
        try:
            elemento_img = driver.find_element(By.XPATH, "//img[contains(@id, 'ITPdc2j_id_1:ITsel::icon')]")
            elemento_img.click()
            print("✅ Clicou na imagem 'Linhas'!")
            time.sleep(DELAY_APOS_CLICAR_LINHAS)
            return True
        except Exception as e2:
            print(f"❌ Método alternativo também falhou: {e2}")
            return False


def clicar_duplo_linha(driver, numero_linha=1):
    """Faz clique duplo na linha especificada (índice começa em 0)"""
    
    indice = numero_linha - 1  # Linha 1 = índice 0
    
    print(f"🖱️ Clique duplo na linha {numero_linha}...", end=" ", flush=True)
    
    try:
        # Busca pelo ID parcial que não muda
        elemento = aguardar_elemento(
            driver, 
            By.XPATH, 
            f"//span[contains(@id, 'ATt1:{indice}:it3::content')]",
            timeout=10
        )
        
        # Faz scroll para garantir que a linha esteja visível (com offset para cima)
        driver.execute_script("""
            arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
            window.scrollBy(0, -100);
        """, elemento)
        time.sleep(0.4)
        
        # Faz clique duplo usando ActionChains
        actions = ActionChains(driver)
        actions.double_click(elemento).perform()
        
        print(f"✅")
        time.sleep(DELAY_APOS_CLIQUE_DUPLO)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        
        # Tentativa alternativa: buscar pelo texto com a classe específica
        print("🔄 Tentando método alternativo...", end=" ", flush=True)
        try:
            elemento_alt = driver.find_element(
                By.XPATH, 
                f"//span[@class='x25' and text()='{numero_linha}']"
            )
            driver.execute_script("""
                arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
                window.scrollBy(0, -100);
            """, elemento_alt)
            time.sleep(0.4)
            actions = ActionChains(driver)
            actions.double_click(elemento_alt).perform()
            print(f"✅")
            time.sleep(DELAY_APOS_CLIQUE_DUPLO)
            return True
        except Exception as e2:
            print(f"❌ Falhou: {e2}")
            return False


def clicar_seta_expandir(driver, numero_linha=1):
    """Clica na seta para expandir/recolher a linha"""
    
    indice = numero_linha - 1  # Linha 1 = índice 0
    
    print(f"🔽 Clicando na seta para expandir/recolher...", end=" ", flush=True)
    
    try:
        # Busca pelo ID parcial que não muda
        elemento_seta = aguardar_elemento(
            driver, 
            By.XPATH, 
            f"//a[contains(@id, 'ATt1:{indice}::di')]",
            timeout=10
        )
        
        # Faz scroll para garantir que a seta esteja visível (com offset para cima)
        driver.execute_script("""
            arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
            window.scrollBy(0, -100);
        """, elemento_seta)
        time.sleep(0.4)
        
        elemento_seta.click()
        print(f"✅")
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        
        # Tentativa alternativa: buscar pelo title "Expandir" ou "Recolher"
        print("🔄 Tentando método alternativo...", end=" ", flush=True)
        try:
            elemento_alt = driver.find_element(
                By.XPATH, 
                f"//a[(@title='Expandir' or @title='Recolher') and contains(@id, 'ATt1:{indice}::di')]"
            )
            driver.execute_script("""
                arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
                window.scrollBy(0, -100);
            """, elemento_alt)
            time.sleep(0.4)
            elemento_alt.click()
            print(f"✅")
            return True
        except Exception as e2:
            print(f"❌ Falhou: {e2}")
            return False


def preencher_conta_distribuicao(driver, numero_linha, valor):
    """Preenche o campo 'Conta de Distribuição' com o valor do Excel"""
    
    indice = numero_linha - 1  # Linha 1 = índice 0
    
    print(f"📝 Preenchendo 'Conta de Distribuição': {valor}...", end=" ", flush=True)
    
    try:
        # PASSO 1: Encontra o elemento no DOM (mesmo que não esteja visível na tela)
        # Usa presence_of_element_located em vez de element_to_be_clickable
        # pois na última linha o campo pode estar abaixo da área visível
        elemento_input = aguardar_elemento_presente(
            driver, 
            By.XPATH, 
            f"//input[contains(@id, 'ATt1:{indice}:kf1CS::content')]",
            timeout=10
        )
        
        # PASSO 2: Scroll para trazer o campo à área visível
        driver.execute_script("""
            arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
        """, elemento_input)
        time.sleep(0.5)
        
        # PASSO 3: Aguarda o elemento ficar clicável após o scroll
        elemento_input = WebDriverWait(driver, 5).until(
            EC.element_to_be_clickable((By.XPATH, f"//input[contains(@id, 'ATt1:{indice}:kf1CS::content')]"))
        )
        
        # Limpa o campo e preenche com o valor
        elemento_input.clear()
        elemento_input.send_keys(str(valor))
        
        print(f"✅")
        time.sleep(DELAY_APOS_PREENCHER)
        return True
        
    except Exception as e:
        print(f"⚠️ Falhou!")
        print(f"   🔄 Tentando scroll agressivo para revelar o campo...", end=" ", flush=True)
        
        try:
            # Scroll agressivo da página (múltiplos scrolls para última linha)
            for i in range(3):
                driver.execute_script("window.scrollBy(0, 400);")
                time.sleep(1.5)
                
                # Verifica se o campo apareceu
                try:
                    elemento_input = driver.find_element(
                        By.XPATH, 
                        f"//input[contains(@id, 'ATt1:{indice}:kf1CS::content')]"
                    )
                    if elemento_input.is_displayed():
                        break
                    # Está no DOM mas não visível - tenta scrollar até ele
                    driver.execute_script("""
                        arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
                    """, elemento_input)
                    time.sleep(1.0)
                    break
                except:
                    pass
            
            # Verifica se a linha ainda está expandida
            estado = verificar_linha_expandida(driver, numero_linha)
            if estado != "expandida":
                print(f"\n   ⚠️ Linha {numero_linha} não está expandida (estado: {estado})")
                return False
            
            # Tenta encontrar no DOM
            elemento_input = aguardar_elemento_presente(
                driver, 
                By.XPATH, 
                f"//input[contains(@id, 'ATt1:{indice}:kf1CS::content')]",
                timeout=10
            )
            
            # Scroll para trazer o campo ao centro da tela
            driver.execute_script("""
                arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
            """, elemento_input)
            time.sleep(1.0)
            
            # Aguarda ficar clicável
            elemento_input = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, f"//input[contains(@id, 'ATt1:{indice}:kf1CS::content')]"))
            )
            
            # Limpa o campo e preenche com o valor
            elemento_input.clear()
            elemento_input.send_keys(str(valor))
            
            print(f"✅ (após scroll agressivo)")
            time.sleep(DELAY_APOS_PREENCHER)
            return True
            
        except Exception as e2:
            print(f"❌ Falhou novamente: {e2}")
            return False


def scroll_para_linha(driver, numero_linha):
    """Faz scroll para garantir que a linha esteja visível"""
    try:
        # Primeiro tenta encontrar o container de scroll
        try:
            container = driver.find_element(By.XPATH, "//div[contains(@id, 'ATt1::scroller')]")
            ALTURA_LINHA = 32
            
            if numero_linha <= 3:
                driver.execute_script("arguments[0].scrollTop = 0;", container)
            else:
                posicao_scroll = (numero_linha - 3) * ALTURA_LINHA
                driver.execute_script(f"arguments[0].scrollTop = {posicao_scroll};", container)
            
            time.sleep(DELAY_APOS_SCROLL)
            return True
        except:
            pass
        
        # Se não encontrar o container, tenta scroll alternativo
        try:
            # Tenta encontrar o elemento da linha e fazer scroll até ele
            indice = numero_linha - 1
            elemento = driver.find_element(By.XPATH, f"//span[contains(@id, 'ATt1:{indice}:it3::content')]")
            driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});", elemento)
            time.sleep(DELAY_APOS_SCROLL)
            return True
        except:
            pass
        
        # Último recurso: scroll na página
        driver.execute_script(f"window.scrollTo(0, {numero_linha * 40});")
        time.sleep(DELAY_APOS_SCROLL)
        return True
        
    except Exception as e:
        print(f"⚠️ Erro no scroll: {e}")
        return False


def scroll_incremental_ate_linha(driver, numero_linha):
    """Faz scroll incremental no container até a linha ficar visível no DOM.
    O Oracle usa lazy loading - as linhas só existem no DOM quando estão
    próximas da área visível. Este método faz scroll gradual (de 5 em 5 linhas)
    até a linha alvo aparecer, em vez de pular direto pro final.
    """
    indice = numero_linha - 1
    
    # Se a linha já está no DOM, só centraliza
    try:
        driver.find_element(By.XPATH, f"//span[contains(@id, 'ATt1:{indice}:it3::content')]")
        scroll_para_linha(driver, numero_linha)
        return True
    except:
        pass
    
    # Tenta encontrar o container
    try:
        container = driver.find_element(By.XPATH, "//div[contains(@id, 'ATt1::scroller')]")
    except:
        return scroll_para_linha(driver, numero_linha)
    
    ALTURA_LINHA = 32
    posicao_alvo = max(0, (numero_linha - 4) * ALTURA_LINHA)
    max_tentativas = 25
    
    for tentativa in range(max_tentativas):
        # Verifica se a linha apareceu no DOM
        try:
            driver.find_element(By.XPATH, f"//span[contains(@id, 'ATt1:{indice}:it3::content')]")
            # Encontrou! Centraliza
            time.sleep(0.3)
            scroll_para_linha(driver, numero_linha)
            return True
        except:
            pass
        
        # Faz scroll incremental em direção à linha
        posicao_atual = driver.execute_script("return arguments[0].scrollTop;", container)
        passo = ALTURA_LINHA * 5  # Avança 5 linhas por vez
        
        if posicao_alvo > posicao_atual:
            nova_posicao = min(posicao_alvo, posicao_atual + passo)
        else:
            nova_posicao = max(posicao_alvo, posicao_atual - passo)
        
        driver.execute_script(f"arguments[0].scrollTop = {nova_posicao};", container)
        time.sleep(0.4)
        
        # Se já chegou na posição alvo, espera mais um pouco
        if abs(nova_posicao - posicao_alvo) < ALTURA_LINHA:
            time.sleep(0.5)
    
    # Última tentativa: vai direto para a posição
    driver.execute_script(f"arguments[0].scrollTop = {posicao_alvo};", container)
    time.sleep(0.8)
    
    try:
        driver.find_element(By.XPATH, f"//span[contains(@id, 'ATt1:{indice}:it3::content')]")
        return True
    except:
        print(f"⚠️ Linha {numero_linha} não apareceu no DOM mesmo após scroll incremental")
        return False


def verificar_linha_existe(driver, numero_linha):
    """Verifica se a linha existe na tabela"""
    indice = numero_linha - 1
    
    try:
        # Busca pelo ID parcial que não muda
        driver.find_element(By.XPATH, f"//span[contains(@id, 'ATt1:{indice}:it3::content')]")
        return True
    except:
        # Tenta método alternativo
        try:
            driver.find_element(By.XPATH, f"//span[@class='x25' and text()='{numero_linha}']")
            return True
        except:
            return False


def verificar_linha_expandida(driver, numero_linha):
    """Verifica se a linha já está expandida (campo de input visível).
    Retorna: 'expandida', 'recolhida', ou 'nao_encontrada'
    """
    indice = numero_linha - 1
    
    # Verifica se o campo de input de Conta de Distribuição existe e está visível
    try:
        elemento_input = driver.find_element(
            By.XPATH, 
            f"//input[contains(@id, 'ATt1:{indice}:kf1CS::content')]"
        )
        if elemento_input.is_displayed():
            return "expandida"
        else:
            return "recolhida"
    except:
        pass
    
    # Verifica pelo title da seta (Expandir = recolhida, Recolher = expandida)
    try:
        seta = driver.find_element(By.XPATH, f"//a[contains(@id, 'ATt1:{indice}::di')]")
        title = seta.get_attribute("title")
        if title and "Recolher" in title:
            return "expandida"
        elif title and "Expandir" in title:
            return "recolhida"
    except:
        pass
    
    return "nao_encontrada"


def recolher_linha_se_expandida(driver, numero_linha):
    """Se a linha está expandida, recolhe ela (para limpar estado antes de retry)"""
    estado = verificar_linha_expandida(driver, numero_linha)
    
    if estado == "expandida":
        print(f"   🔼 Linha {numero_linha} está expandida, recolhendo antes do retry...", end=" ", flush=True)
        indice = numero_linha - 1
        try:
            seta = driver.find_element(By.XPATH, f"//a[contains(@id, 'ATt1:{indice}::di')]")
            driver.execute_script("""
                arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
                window.scrollBy(0, -100);
            """, seta)
            time.sleep(0.3)
            seta.click()
            print("✅")
            time.sleep(DELAY_APOS_RECOLHER)
            return True
        except Exception as e:
            print(f"⚠️ Erro ao recolher: {e}")
            return False
    
    return True  # Não estava expandida, tudo ok


def centralizar_linha(driver, numero_linha):
    """Centraliza a linha na tela para garantir visibilidade"""
    indice = numero_linha - 1
    
    try:
        # Busca pelo ID parcial que não muda
        elemento = driver.find_element(By.XPATH, f"//span[contains(@id, 'ATt1:{indice}:it3::content')]")
        
        # Centraliza o elemento na tela
        driver.execute_script("""
            arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
        """, elemento)
        time.sleep(0.3)
        return True
    except:
        # Tenta método alternativo
        try:
            elemento = driver.find_element(By.XPATH, f"//span[@class='x25' and text()='{numero_linha}']")
            driver.execute_script("""
                arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
            """, elemento)
            time.sleep(0.3)
            return True
        except:
            return False


def eh_ultima_linha(driver, numero_linha):
    """Verifica se é a última linha da tabela (próxima linha não existe)"""
    return not verificar_linha_existe(driver, numero_linha + 1)


def scroll_agressivo_revelar_campo(driver, numero_linha):
    """Faz scroll agressivo para revelar o campo 'Conta de Distribuição'.
    Para a última linha, o Oracle puxa o scroll de volta automaticamente.
    O conteúdo está dentro de containers internos do Oracle (não é a página do browser),
    então precisamos encontrar e scrollar os containers corretos.
    Para linhas normais, faz um scroll simples.
    """
    indice = numero_linha - 1
    
    if eh_ultima_linha(driver, numero_linha):
        print(f"   📜 Última linha detectada! Scroll agressivo...", end=" ", flush=True)
        
        for i in range(5):
            # Estratégia: scrollar TODOS os containers scrolláveis da página até o fundo
            # O Oracle ADF usa divs aninhados com overflow - precisamos achar o certo
            driver.execute_script("""
                // Scroll da janela principal
                window.scrollTo(0, document.body.scrollHeight);
                
                // Encontra todos os divs que têm scroll e scrolla cada um até o fundo
                var allDivs = document.querySelectorAll('div');
                for (var j = 0; j < allDivs.length; j++) {
                    var div = allDivs[j];
                    if (div.scrollHeight > div.clientHeight + 10) {
                        div.scrollTop = div.scrollHeight;
                    }
                }
            """)
            time.sleep(2.0)
            
            # Verifica se o campo apareceu e está visível
            try:
                campo = driver.find_element(
                    By.XPATH, 
                    f"//input[contains(@id, 'ATt1:{indice}:kf1CS::content')]"
                )
                
                # Tenta scrollar diretamente até o campo
                driver.execute_script("""
                    arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
                """, campo)
                time.sleep(0.5)
                
                # Tenta dar focus (força o browser a mostrar)
                driver.execute_script("arguments[0].focus();", campo)
                time.sleep(0.5)
                
                if campo.is_displayed():
                    print(f"✅ (campo visível no scroll {i+1})")
                    return True
            except:
                pass
            
            # Estratégia extra: tenta scrollar o container pai do campo expandido
            try:
                driver.execute_script("""
                    // Busca pelo campo e scrolla todos os pais dele
                    var el = arguments[0];
                    var parent = el.parentElement;
                    while (parent) {
                        if (parent.scrollHeight > parent.clientHeight + 10) {
                            parent.scrollTop = parent.scrollHeight;
                        }
                        parent = parent.parentElement;
                    }
                """, driver.find_element(By.XPATH, f"//a[contains(@id, 'ATt1:{indice}::di')]"))
                time.sleep(1.5)
            except:
                pass
            
            # A partir da 3ª tentativa, tenta Tab para navegar até o campo
            if i >= 2:
                try:
                    seta = driver.find_element(By.XPATH, f"//a[contains(@id, 'ATt1:{indice}::di')]")
                    seta.send_keys(Keys.TAB)
                    time.sleep(1.0)
                except:
                    pass
        
        print(f"⚠️ (campo pode não estar visível)")
        return False
    else:
        # Linha normal - scroll simples
        driver.execute_script("window.scrollBy(0, 350);")
        time.sleep(1.0)
        return True


def processar_linha(driver, numero_linha, valor):
    """Processa uma linha completa: clique duplo → expandir → preencher → recolher.
    Verifica o estado da linha antes de agir (pode já estar expandida de um retry anterior).
    """
    
    print(f"\n{'='*50}")
    print(f"📌 LINHA {numero_linha}")
    print(f"{'='*50}")
    
    # Centraliza a linha antes de começar
    centralizar_linha(driver, numero_linha)
    
    # Verifica o estado atual da linha
    estado = verificar_linha_expandida(driver, numero_linha)
    
    if estado == "expandida":
        # Linha já está expandida (ex: retry anterior expandiu mas falhou no preenchimento)
        # Tenta preencher direto sem precisar clicar duplo + expandir novamente
        print(f"   ℹ️ Linha {numero_linha} já está expandida, fazendo scroll e tentando preencher...")
        
        # Scroll agressivo para revelar o campo (especialmente para última linha)
        scroll_agressivo_revelar_campo(driver, numero_linha)
        
        if preencher_conta_distribuicao(driver, numero_linha, valor):
            # Deu certo! Recolhe e finaliza
            centralizar_linha(driver, numero_linha)
            clicar_seta_expandir(driver, numero_linha)
            time.sleep(DELAY_APOS_RECOLHER)
            centralizar_linha(driver, numero_linha + 1)
            print(f"✅ Linha {numero_linha} concluída!")
            return True
        else:
            # Não deu certo mesmo expandida - recolhe e tenta fluxo completo
            print(f"   ⚠️ Falhou mesmo expandida, recolhendo e tentando fluxo completo...")
            recolher_linha_se_expandida(driver, numero_linha)
            centralizar_linha(driver, numero_linha)
            time.sleep(0.5)
    
    # Fluxo completo: clique duplo → expandir → preencher → recolher
    
    # 1. Clique duplo na linha (já faz scroll internamente)
    if not clicar_duplo_linha(driver, numero_linha):
        return False
    
    # Centraliza novamente antes de expandir
    centralizar_linha(driver, numero_linha)
    
    # 2. Clicar na seta para expandir (já faz scroll internamente)
    if not clicar_seta_expandir(driver, numero_linha):
        return False
    time.sleep(DELAY_APOS_EXPANDIR)
    
    # Após expandir, scroll para revelar o campo de input
    # Para última linha: scroll agressivo (Oracle puxa de volta)
    # Para linhas normais: scroll simples
    scroll_agressivo_revelar_campo(driver, numero_linha)
    
    # Verifica se realmente expandiu
    estado_pos = verificar_linha_expandida(driver, numero_linha)
    if estado_pos != "expandida":
        print(f"   ⚠️ Linha não expandiu (estado: {estado_pos}). Tentando expandir novamente...")
        centralizar_linha(driver, numero_linha)
        time.sleep(0.3)
        if not clicar_seta_expandir(driver, numero_linha):
            return False
        time.sleep(DELAY_APOS_EXPANDIR)
        
        # Scroll para revelar campo após re-expandir
        scroll_agressivo_revelar_campo(driver, numero_linha)
        
        # Verifica de novo
        estado_pos2 = verificar_linha_expandida(driver, numero_linha)
        if estado_pos2 != "expandida":
            print(f"   ❌ Linha {numero_linha} não expandiu após 2 tentativas (estado: {estado_pos2})")
            return False
    
    # 3. Preencher "Conta de Distribuição" (já faz scroll internamente)
    if not preencher_conta_distribuicao(driver, numero_linha, valor):
        return False
    
    # Centraliza antes de recolher
    centralizar_linha(driver, numero_linha)
    
    # 4. Clicar na seta para recolher (já faz scroll internamente)
    clicar_seta_expandir(driver, numero_linha)
    time.sleep(DELAY_APOS_RECOLHER)
    
    # Centraliza novamente após recolher para garantir que a próxima linha esteja visível
    centralizar_linha(driver, numero_linha + 1)
    
    print(f"✅ Linha {numero_linha} concluída!")
    return True


def preparar_linha_para_retry(driver, numero_linha):
    """Prepara uma linha para retry: garante visibilidade, recolhe se necessário.
    Chamada antes de cada tentativa de retry.
    """
    # 1. Se a linha não está no DOM, faz scroll incremental até ela
    if not verificar_linha_existe(driver, numero_linha):
        print(f"   📜 Linha {numero_linha} não está no DOM, fazendo scroll incremental...")
        if not scroll_incremental_ate_linha(driver, numero_linha):
            return False
    
    # 2. Centraliza a linha
    centralizar_linha(driver, numero_linha)
    scroll_para_linha(driver, numero_linha)
    
    # 3. Verifica se a linha ficou visível
    if not verificar_linha_existe(driver, numero_linha):
        print(f"   ⚠️ Linha {numero_linha} ainda não está visível após scroll")
        return False
    
    # 4. Recolhe a linha se estiver expandida (limpa estado de tentativa anterior)
    recolher_linha_se_expandida(driver, numero_linha)
    time.sleep(0.3)
    
    return True


def processar_todas_linhas(driver, valor_coluna_i):
    """Processa todas as linhas da tabela"""
    
    print("\n" + "="*60)
    print("🚀 INICIANDO PREENCHIMENTO DE TODAS AS LINHAS")
    print(f"   Valor a preencher: {valor_coluna_i}")
    print("="*60)
    
    numero_linha = 1
    linhas_sucesso = 0
    linhas_com_falha = []  # Guarda as linhas que falharam para rodada final
    max_falhas_consecutivas = 3
    falhas_consecutivas = 0
    max_retries_imediato = 1  # 1 retry imediato na primeira rodada
    
    # PRIMEIRA RODADA: Processa todas as linhas com 1 retry imediato
    while falhas_consecutivas < max_falhas_consecutivas:
        # Centraliza e faz scroll para tentar visualizar a linha
        centralizar_linha(driver, numero_linha)
        scroll_para_linha(driver, numero_linha)
        
        # Verifica se a linha existe (pode precisar scroll incremental)
        if not verificar_linha_existe(driver, numero_linha):
            # Tenta scroll incremental antes de desistir
            if not scroll_incremental_ate_linha(driver, numero_linha):
                print(f"\n✅ Linha {numero_linha} não encontrada - fim das linhas!")
                break
        
        # Processa a linha com retry imediato
        linha_processada = False
        for tentativa in range(max_retries_imediato + 1):  # 1 tentativa + 1 retry = 2
            try:
                if processar_linha(driver, numero_linha, valor_coluna_i):
                    linhas_sucesso += 1
                    falhas_consecutivas = 0
                    linha_processada = True
                    break
                else:
                    if tentativa < max_retries_imediato:
                        print(f"   🔄 Retry imediato para linha {numero_linha}...")
                        time.sleep(1.0)
                        # Prepara a linha antes do retry
                        preparar_linha_para_retry(driver, numero_linha)
                    else:
                        print(f"   ⏭️ Linha {numero_linha} falhou, será tentada na rodada final")
                        linhas_com_falha.append(numero_linha)
                        falhas_consecutivas += 1
            except Exception as e:
                if tentativa < max_retries_imediato:
                    print(f"   🔄 Retry imediato para linha {numero_linha} (erro: {e})...")
                    time.sleep(1.0)
                    preparar_linha_para_retry(driver, numero_linha)
                else:
                    print(f"   ⏭️ Linha {numero_linha} falhou (erro: {e}), será tentada na rodada final")
                    linhas_com_falha.append(numero_linha)
                    falhas_consecutivas += 1
        
        numero_linha += 1
    
    # RODADA FINAL: Tenta novamente as linhas que falharam (com mais tentativas)
    if linhas_com_falha:
        print("\n" + "="*60)
        print(f"🔄 RODADA FINAL: Tentando {len(linhas_com_falha)} linha(s) que falharam")
        print(f"   Linhas: {linhas_com_falha}")
        print("="*60)
        
        linhas_ainda_com_falha = []
        max_retries_rodada_final = 2  # Até 3 tentativas na rodada final
        
        for linha in linhas_com_falha:
            print(f"\n🔄 Rodada final - Linha {linha}...")
            
            linha_ok = False
            for tentativa in range(max_retries_rodada_final + 1):
                try:
                    # Prepara a linha (scroll, visibilidade, recolher)
                    if not preparar_linha_para_retry(driver, linha):
                        print(f"   ⚠️ Não conseguiu preparar linha {linha} (tentativa {tentativa + 1})")
                        time.sleep(1.0)
                        continue
                    
                    time.sleep(0.5)
                    
                    # Tenta processar
                    if processar_linha(driver, linha, valor_coluna_i):
                        print(f"   ✅ Linha {linha} preenchida com sucesso na rodada final!")
                        linhas_sucesso += 1
                        linha_ok = True
                        break
                    else:
                        if tentativa < max_retries_rodada_final:
                            print(f"   🔄 Retry {tentativa + 1}/{max_retries_rodada_final} na rodada final...")
                            time.sleep(1.0)
                except Exception as e:
                    if tentativa < max_retries_rodada_final:
                        print(f"   🔄 Retry {tentativa + 1}/{max_retries_rodada_final} na rodada final (erro: {e})...")
                        time.sleep(1.0)
            
            if not linha_ok:
                print(f"   ❌ Linha {linha} falhou definitivamente")
                linhas_ainda_com_falha.append(linha)
        
        linhas_com_falha = linhas_ainda_com_falha
    
    # Resumo final
    linhas_falha = len(linhas_com_falha)
    total = linhas_sucesso + linhas_falha
    print("\n" + "="*60)
    print("📊 RESUMO FINAL:")
    print(f"   ✅ Linhas preenchidas com sucesso: {linhas_sucesso}")
    if linhas_falha > 0:
        print(f"   ❌ Linhas com falha: {linhas_falha} (linhas: {linhas_com_falha})")
    print(f"   📝 Total processado: {total}")
    print("="*60)
    
    return linhas_sucesso, linhas_falha


def clicar_salvar(driver):
    """Clica no botão Salvar"""
    print("\n🔄 Atualizando a página antes de salvar...", end=" ", flush=True)
    
    try:
        driver.refresh()
        print("✅")
        print("   ⏳ Aguardando página carregar...", end=" ", flush=True)
        time.sleep(3.0)  # Aguarda a página recarregar
        
        # Espera o botão Salvar aparecer (indica que a página carregou)
        WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.XPATH, "//span[@class='xrk' and text()='Salvar']"))
        )
        print("✅")
        
    except Exception as e:
        print(f"⚠️ Erro ao atualizar: {e}")
    
    print("💾 Clicando em 'Salvar'...", end=" ", flush=True)
    
    try:
        # Busca pelo texto "Salvar"
        elemento_salvar = aguardar_elemento(
            driver, 
            By.XPATH, 
            "//span[@class='xrk' and text()='Salvar']/parent::a",
            timeout=15
        )
        elemento_salvar.click()
        print("✅")
        
        # Aguarda o Oracle processar
        print(f"   ⏳ Aguardando {DELAY_APOS_SALVAR}s para o Oracle salvar...")
        time.sleep(DELAY_APOS_SALVAR)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_acoes(driver):
    """Clica no botão Ações"""
    print("⚙️ Clicando em 'Ações'...", end=" ", flush=True)
    
    # Tenta algumas vezes (a página pode demorar a carregar)
    for tentativa in range(3):
        try:
            # Busca pelo título "Ações" (mais resistente a mudanças de ID)
            elemento_acoes = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//a[@title='Ações']"))
            )
            elemento_acoes.click()
            print("✅")
            time.sleep(DELAY_APOS_ACOES)
            return True
            
        except Exception as e:
            if tentativa < 2:
                time.sleep(2.0)  # Aguarda antes de tentar novamente
            else:
                print(f"❌ Erro: {e}")
                return False
    
    return False


def clicar_validar_documento_fiscal(driver):
    """Clica na opção 'Validar Documento Fiscal'"""
    print("📋 Clicando em 'Validar Documento Fiscal'...", end=" ", flush=True)
    
    try:
        elemento_validar = aguardar_elemento(
            driver, 
            By.XPATH, 
            "//td[text()='Validar Documento Fiscal']",
            timeout=10
        )
        elemento_validar.click()
        print("✅")
        time.sleep(DELAY_APOS_VALIDAR)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_ok(driver):
    """Aguarda e clica no botão Ok (timeout dinâmico)"""
    print(f"⏳ Aguardando botão 'Ok' ficar disponível (até {TIMEOUT_BOTAO_OK}s)...", end=" ", flush=True)
    
    tempo_inicio = time.time()
    
    while (time.time() - tempo_inicio) < TIMEOUT_BOTAO_OK:
        try:
            # Busca pelo botão cujo ID termina com "cb6" (padrão do botão OK)
            elemento_ok = driver.find_element(By.XPATH, "//button[contains(@id, 'cb6')]")
            
            # Verifica se está visível e clicável
            if elemento_ok.is_displayed() and elemento_ok.is_enabled():
                driver.execute_script("arguments[0].click();", elemento_ok)
                print("✅")
                return True
                
        except Exception as e:
            # Ignora erros e tenta novamente
            pass
        
        # Pequena pausa antes de tentar novamente
        time.sleep(0.5)
    
    print(f"❌ Timeout após {TIMEOUT_BOTAO_OK}s")
    return False


def salvar_e_validar(driver):
    """Executa o fluxo: Salvar → Ações → Validar Documento Fiscal → Ok"""
    print("\n" + "="*60)
    print("🚀 SALVANDO E VALIDANDO DOCUMENTO")
    print("="*60)
    
    # PASSO 1: Salvar
    if not clicar_salvar(driver):
        print("❌ Falha ao salvar!")
        return False
    
    # PASSO 2: Ações
    if not clicar_acoes(driver):
        print("❌ Falha ao clicar em Ações!")
        return False
    
    # PASSO 3: Validar Documento Fiscal
    if not clicar_validar_documento_fiscal(driver):
        print("❌ Falha ao clicar em Validar Documento Fiscal!")
        return False
    
    # PASSO 4: Ok
    if not clicar_ok(driver):
        print("❌ Falha ao clicar em Ok!")
        return False
    
    print("\n✅ Documento salvo e validado com sucesso!")
    return True


def verificar_numero_retencao(driver):
    """Verifica o número de retenções ativas (retorna o número ou None se erro)"""
    print("\n🔍 Verificando número de retenções ativas...", end=" ", flush=True)
    
    try:
        # Busca pelo td cujo ID contém a parte final que não muda
        elemento_td = aguardar_elemento_presente(
            driver, 
            By.XPATH, 
            "//td[contains(@id, 'ITPdc2j_id_4:ITPsh4:0:cf1')]",
            timeout=10
        )
        
        # Busca o span dentro do td
        elemento_span = elemento_td.find_element(By.TAG_NAME, "span")
        numero_texto = elemento_span.text.strip()
        
        print(f"Número encontrado: {numero_texto}")
        return numero_texto
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return None


def clicar_seta_retencao(driver):
    """Clica na seta para ir à página de retenções"""
    print("➡️ Clicando na seta para ir à página de retenções...", end=" ", flush=True)
    
    # Aguarda um pouco para a página estabilizar após o Ok
    time.sleep(1.5)
    
    try:
        # Busca pelo ID que contém a parte final que não muda
        elemento_seta = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//a[contains(@id, 'ITPdc2j_id_4:ITsel')]"))
        )
        elemento_seta.click()
        print("✅")
        time.sleep(1.5)  # Aguarda a página carregar
        return True
        
    except Exception as e:
        print(f"⚠️ Tentando pela imagem...", end=" ", flush=True)
        try:
            # Tenta clicar na imagem
            elemento_img = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//img[contains(@id, 'ITPdc2j_id_4:ITsel::icon')]"))
            )
            elemento_img.click()
            print("✅")
            time.sleep(1.5)
            return True
        except Exception as e2:
            print(f"❌ Erro: {e2}")
            return False


def clicar_linha_retencao(driver):
    """Clica na linha para selecionar a retenção"""
    print("📌 Clicando na linha para selecionar...", end=" ", flush=True)
    
    try:
        # Busca pela linha com a classe específica
        elemento_linha = aguardar_elemento(
            driver, 
            By.XPATH, 
            "//td[@class='xen' and @style='width:150px;']",
            timeout=10
        )
        elemento_linha.click()
        print("✅")
        time.sleep(1.5)  # Aumentado para dar tempo da página atualizar
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_liberar_retencao(driver):
    """Clica no botão 'Liberar Retenção'"""
    print("🔓 Clicando em 'Liberar Retenção'...", end=" ", flush=True)
    
    # Aguarda a página estabilizar após clicar na linha
    time.sleep(1.5)
    
    try:
        # Busca pelo botão com título "Liberar retenções por decisão do usuário"
        elemento_botao = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//button[@title='Liberar retenções por decisão do usuário']"))
        )
        elemento_botao.click()
        print("✅")
        time.sleep(2.0)  # Aguarda a janela abrir
        return True
        
    except Exception as e:
        print(f"⚠️ Primeira tentativa falhou, tentando novamente...", end=" ", flush=True)
        try:
            # Segunda tentativa - aguarda mais um pouco e tenta de novo
            time.sleep(2.0)
            elemento_botao = WebDriverWait(driver, 15).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Liberar Retenção')]"))
            )
            elemento_botao.click()
            print("✅")
            time.sleep(2.0)
            return True
        except Exception as e2:
            print(f"❌ Erro: {e2}")
            return False


def selecionar_motivo_liberacao(driver):
    """Seleciona o motivo 'Liberar retenção de validação eletrônica' na lista suspensa"""
    print("📋 Selecionando motivo 'Liberar retenção de validação eletrônica'...", end=" ", flush=True)
    
    try:
        # Aguarda um pouco para a janela carregar
        time.sleep(1.0)
        
        # Busca pelo select que contém a opção específica
        elemento_select = WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.XPATH, "//select[contains(@id, 'ORACLE_COMPONENT_ID') and contains(@id, 'soc1::content')]"))
        )
        select = Select(elemento_select)
        select.select_by_value("5")  # Opção 5 = Liberar retenção de validação eletrônica
        print("✅")
        time.sleep(1.0)
        return True
        
    except Exception as e:
        print(f"⚠️ Tentando método alternativo...", end=" ", flush=True)
        try:
            # Tenta buscar pelo select com a classe x2h dentro de um contexto de dialog
            elemento_select = driver.find_element(By.XPATH, "//div[contains(@class, 'xkz')]//select[@class='x2h']")
            select = Select(elemento_select)
            select.select_by_value("5")
            print("✅")
            time.sleep(1.0)
            return True
        except Exception as e2:
            print(f"❌ Erro: {e2}")
            return False


def clicar_salvar_liberacao(driver):
    """Clica no botão 'Salvar' da janela de liberação"""
    print("💾 Clicando em 'Salvar' na janela de liberação...", end=" ", flush=True)
    
    try:
        # Aguarda o botão estar habilitado (não ter a classe p_AFDisabled)
        elemento_salvar = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//button[contains(@id, 'FAsc8') and not(contains(@class, 'p_AFDisabled'))]"))
        )
        elemento_salvar.click()
        print("✅")
        time.sleep(3.0)  # Aguarda a janela fechar e a página carregar
        return True
        
    except Exception as e:
        # Tenta buscar pelo texto "Salvar" dentro do dialog
        try:
            elemento_salvar = driver.find_element(By.XPATH, "//div[contains(@class, 'xkz')]//button[text()='Salvar' and not(@disabled)]")
            elemento_salvar.click()
            print("✅")
            time.sleep(3.0)
            return True
        except Exception as e2:
            print(f"❌ Erro: {e2}")
            return False


def processar_retencao(driver):
    """Verifica e processa a liberação de retenção se necessário"""
    print("\n" + "="*60)
    print("🔒 VERIFICANDO RETENÇÕES")
    print("="*60)
    
    # Aguarda a página estabilizar após o Ok
    time.sleep(2.0)
    
    # Verifica o número de retenções
    numero = verificar_numero_retencao(driver)
    
    if numero is None:
        print("⚠️ Não foi possível verificar o número de retenções.")
        return False, "Não foi possível verificar retenções"
    
    if numero == "1":
        print("\n📋 Retenção ativa encontrada! Iniciando liberação...")
        
        # Clica na seta para ir à página
        if not clicar_seta_retencao(driver):
            return False, "Falha ao clicar na seta de retenção"
        
        # Clica na linha para selecionar
        if not clicar_linha_retencao(driver):
            return False, "Falha ao clicar na linha de retenção"
        
        # Clica no botão Liberar Retenção
        if not clicar_liberar_retencao(driver):
            return False, "Falha ao clicar em Liberar Retenção"
        
        # Seleciona o motivo na lista suspensa
        if not selecionar_motivo_liberacao(driver):
            return False, "Falha ao selecionar motivo"
        
        # Clica em Salvar na janela de liberação
        if not clicar_salvar_liberacao(driver):
            return False, "Falha ao salvar liberação"
        
        print("\n✅ Retenção liberada! Seguindo para confirmar entregas...")
        
        # Confirma entregas do item direto (não precisa validar documento novamente)
        if not confirmar_entregas_item(driver):
            return False, "Falha ao confirmar entregas"
        
        return True, None
        
    else:
        print(f"\n⚠️ Número de retenções: {numero} - Diferente de 1, não pode processar.")
        return False, f"Número de retenções é {numero} (esperado: 1)"


def clicar_confirmar_entregas_item(driver):
    """Clica em Ações e depois em 'Confirmar Entregas do Item'"""
    print("\n📦 Clicando em 'Confirmar Entregas do Item'...")
    
    # Primeiro clica em Ações
    if not clicar_acoes(driver):
        return False
    
    print("   Selecionando 'Confirmar Entregas do Item'...", end=" ", flush=True)
    
    try:
        elemento = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//td[text()='Confirmar Entregas do Item']"))
        )
        elemento.click()
        print("✅")
        time.sleep(2.5)  # Aguarda a janela abrir
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_acoes_janela(driver):
    """Clica no botão 'Ações' dentro da janela de entregas"""
    print("⚙️ Clicando em 'Ações' na janela...", end=" ", flush=True)
    
    try:
        # Busca pelo link "Ações" dentro da janela (usa o ID parcial)
        elemento = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//div[contains(@id, 'r2:0:pt1:AP1:m1')]//a[text()='Ações']"))
        )
        elemento.click()
        print("✅")
        time.sleep(1.0)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        # Tentativa alternativa
        try:
            elemento = driver.find_element(By.XPATH, "//div[@class='x1jp']//a[text()='Ações']")
            elemento.click()
            print("✅ (alternativo)")
            time.sleep(1.0)
            return True
        except:
            return False


def clicar_registrar_entregas_automaticas(driver):
    """Clica em 'Registrar Entregas Automáticas'"""
    print("📋 Clicando em 'Registrar Entregas Automáticas'...", end=" ", flush=True)
    
    try:
        elemento = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//td[text()='Registrar Entregas Automáticas']"))
        )
        elemento.click()
        print("✅")
        time.sleep(2.0)  # Aguarda processar
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_validar_entregas(driver):
    """Clica em 'Validar Entregas'"""
    print("📋 Clicando em 'Validar Entregas'...", end=" ", flush=True)
    
    try:
        elemento = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//td[text()='Validar Entregas']"))
        )
        elemento.click()
        print("✅")
        time.sleep(1.0)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_ok_confirmar_validacao(driver):
    """Clica no Ok para confirmar a validação de entregas"""
    print("⏳ Clicando em 'Ok' para confirmar...", end=" ", flush=True)
    
    try:
        # Busca pelo botão cujo ID contém "commandButton2"
        elemento = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable((By.XPATH, "//button[contains(@id, 'commandButton2')]"))
        )
        elemento.click()
        print("✅")
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_ok_processo_concluido(driver):
    """Aguarda e clica no Ok quando o processo for concluído"""
    print(f"⏳ Aguardando processo concluir (até {TIMEOUT_BOTAO_OK}s)...", end=" ", flush=True)
    
    tempo_inicio = time.time()
    
    while (time.time() - tempo_inicio) < TIMEOUT_BOTAO_OK:
        try:
            # Busca pelo botão cujo ID contém "commandButon2" (note: sem o 't' - é assim no Oracle)
            elemento = driver.find_element(By.XPATH, "//button[contains(@id, 'commandButon2')]")
            
            if elemento.is_displayed() and elemento.is_enabled():
                driver.execute_script("arguments[0].click();", elemento)
                print("✅")
                time.sleep(3.0)
                return True
                
        except Exception as e:
            pass
        
        time.sleep(0.5)
    
    print(f"❌ Timeout após {TIMEOUT_BOTAO_OK}s")
    return False


def clicar_cancelar(driver, descricao=""):
    """Clica no botão 'Cancelar' usando JavaScript direto"""
    print(f"🔙 Clicando em 'Cancelar'{descricao}...", end=" ", flush=True)
    
    try:
        # Aguarda breve para página estabilizar
        time.sleep(1.5)
        
        # Tenta várias formas de encontrar o botão Cancelar
        xpaths_cancelar = [
            "//a[@accesskey='C' and @class='xrg']",  # Cancelar principal
            "//button[@accesskey='C']",  # Botão Cancelar em modais
            "//a[contains(text(), 'Cancelar')]",  # Link com texto Cancelar
            "//button[contains(text(), 'Cancelar')]",  # Botão com texto Cancelar
            "//span[text()='Cancelar']/parent::a",  # Span dentro de link
            "//span[text()='Cancelar']/parent::button",  # Span dentro de botão
        ]
        
        for xpath in xpaths_cancelar:
            try:
                elemento = driver.find_element(By.XPATH, xpath)
                if elemento.is_displayed():
                    driver.execute_script("arguments[0].click();", elemento)
                    print("✅")
                    time.sleep(3.0)  # Delay para a janela fechar
                    return True
            except:
                continue
        
        # Se nenhum funcionou, tenta com WebDriverWait no primeiro xpath
        elemento = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.XPATH, xpaths_cancelar[0]))
        )
        driver.execute_script("arguments[0].click();", elemento)
        print("✅")
        time.sleep(3.0)
        return True
        
    except Exception as e:
        # Se não encontrou o elemento, pode ser que a janela já fechou
        print("✅ (já na página de pesquisa)")
        time.sleep(1.0)
        return True


def confirmar_entregas_item(driver):
    """Executa o fluxo completo de confirmar entregas do item"""
    print("\n" + "="*60)
    print("📦 CONFIRMANDO ENTREGAS DO ITEM")
    print("="*60)
    
    # Aguarda página estabilizar
    time.sleep(2.0)
    
    # PASSO 1: Clica em Ações → Confirmar Entregas do Item
    if not clicar_confirmar_entregas_item(driver):
        return False
    
    # PASSO 2: Clica em Ações (da janela)
    if not clicar_acoes_janela(driver):
        return False
    
    # PASSO 3: Clica em Registrar Entregas Automáticas
    if not clicar_registrar_entregas_automaticas(driver):
        return False
    
    # PASSO 4: Clica em Ações (da janela) novamente
    if not clicar_acoes_janela(driver):
        return False
    
    # PASSO 5: Clica em Validar Entregas
    if not clicar_validar_entregas(driver):
        return False
    
    # PASSO 6: Clica em Ok para confirmar
    if not clicar_ok_confirmar_validacao(driver):
        return False
    
    # PASSO 7: Aguarda e clica em Ok quando processo concluir
    if not clicar_ok_processo_concluido(driver):
        return False
    
    # PASSO 8: Clica em Cancelar para fechar as janelas
    if not clicar_cancelar(driver, ""):
        return False
    
    print("\n✅ Entregas confirmadas e validadas com sucesso!")
    return True


def main():
    driver = None
    
    try:
        # Carrega o Excel primeiro
        df = carregar_excel()
        
        # Abre o navegador
        driver = abrir_edge()
        
        print(f"🌐 Acessando Oracle...")
        driver.get(ORACLE_URL)
        
        # Aguarda login manual
        print("\n" + "="*60)
        print("⏸️  AGUARDANDO LOGIN")
        print("="*60)
        print("👉 Faça login no Oracle")
        print("👉 Navegue até a página da NOTA (onde aparece a Chave de Acesso)")
        print("👉 Pressione ENTER quando estiver pronto...")
        print("="*60 + "\n")
        
        input("Pressione ENTER para continuar...")
        
        # Variável para controlar o índice da linha no Excel
        indice_linha_excel = None
        notas_processadas = 0
        notas_processadas_no_ciclo = 0
        notas_para_salvar = 0
        NOTAS_POR_CICLO = 50  # Perguntar a cada 5 notas
        NOTAS_PARA_SALVAR_EXCEL = 10  # Salvar Excel a cada 10 notas
        
        # Loop principal - processa várias notas
        while True:
            nota_sucesso = False
            mensagem_erro = None
            
            try:
                # PASSO 1: Obter chave de acesso do Oracle
                chave_acesso = obter_chave_acesso_oracle(driver)
                
                # PASSO 2: Buscar valor correspondente no Excel (coluna I)
                valor_coluna_i, indice_linha_excel = buscar_valor_no_excel(df, chave_acesso)
                
                # PASSO 3: Verificar e atualizar data confirmada para hoje
                verificar_e_atualizar_data(driver)
                
                # PASSO 4: Clicar no botão "Linhas" para ir à próxima página
                clicar_botao_linhas(driver)
                
                # PASSO 5: Processar TODAS as linhas
                linhas_sucesso, linhas_falha = processar_todas_linhas(driver, valor_coluna_i)
                
                # PASSO 6: Se preencheu pelo menos uma linha, salvar
                if linhas_sucesso > 0:
                    if salvar_e_validar(driver):
                        # PASSO 7: Se TODAS as linhas foram preenchidas, verificar retenção
                        if linhas_falha == 0:
                            resultado_retencao, msg_retencao = processar_retencao(driver)
                            if resultado_retencao:
                                nota_sucesso = True
                            else:
                                mensagem_erro = msg_retencao if msg_retencao else "Falha no processamento de retenção"
                        else:
                            # Salvou mas teve linhas com falha - não processa retenção
                            mensagem_erro = f"Salvo com {linhas_falha} linha(s) não preenchida(s)"
                            print(f"\n⚠️ Nota salva, mas {linhas_falha} linha(s) não foram preenchidas.")
                    else:
                        mensagem_erro = "Falha ao salvar/validar"
                else:
                    mensagem_erro = "Nenhuma linha foi preenchida"
                    print("\n⚠️ Nenhuma linha foi preenchida. Salvar não executado.")
                
                # Registra resultado no Excel
                registrar_resultado(indice_linha_excel, nota_sucesso, mensagem_erro)
                notas_para_salvar += 1
                
                # Se a nota falhou, precisa clicar em Cancelar para voltar à página de pesquisa
                if not nota_sucesso:
                    print("\n⚠️ Nota não processada. Voltando para página de pesquisa...")
                    clicar_cancelar(driver, " para voltar")
                
                # Resumo
                print("\n" + "="*60)
                print("📋 RESUMO GERAL:")
                print(f"   Chave de Acesso: {chave_acesso}")
                print(f"   Valor da Coluna I: {valor_coluna_i}")
                print(f"   ✅ Linhas preenchidas: {linhas_sucesso}")
                if linhas_falha > 0:
                    print(f"   ❌ Linhas com falha: {linhas_falha}")
                print(f"   📝 Resultado: {'Sucesso' if nota_sucesso else 'Erro'}")
                print("="*60)
                
                notas_processadas += 1
                notas_processadas_no_ciclo += 1
                
                # Salva Excel a cada 10 notas
                if notas_para_salvar >= NOTAS_PARA_SALVAR_EXCEL:
                    salvar_resultados_excel()
                    notas_para_salvar = 0
                
                # Verifica se deve perguntar se quer continuar
                if notas_processadas_no_ciclo >= NOTAS_POR_CICLO:
                    # Salva resultados pendentes antes de perguntar
                    salvar_resultados_excel()
                    notas_para_salvar = 0
                    
                    print("\n" + "="*60)
                    print(f"🔄 {notas_processadas} NOTAS PROCESSADAS")
                    print("   ENTER = continuar com as próximas notas")
                    print("   'sair' = encerrar programa")
                    print("="*60)
                    
                    resposta = input("\nEscolha: ").strip().lower()
                    
                    if resposta in ['sair', 'exit', 'quit', 'q', 's']:
                        print("\n👋 Encerrando programa...")
                        break
                    
                    notas_processadas_no_ciclo = 0
                
                # PASSO 7: Pesquisar automaticamente a próxima nota
                print("\n🔄 Buscando próxima nota automaticamente...")
                proxima_chave, proximo_indice, _ = pesquisar_proxima_nota(driver, df, indice_linha_excel)
                
                if proxima_chave is None:
                    print("\n⚠️ Não há mais notas para processar!")
                    break
                
                # Atualiza o índice para a próxima iteração
                indice_linha_excel = proximo_indice
                
                print("\n🚀 Iniciando processamento da próxima nota...")
                time.sleep(2.0)  # Aguarda a página carregar
                
            except Exception as e:
                print("\n" + "="*60)
                print("⚠️ ERRO AO PROCESSAR NOTA")
                print("="*60)
                print(f"   Erro: {e}")
                print(f"   Possíveis causas:")
                print(f"   - Página não carregou completamente")
                print(f"   - Você não está na página correta (onde aparece a Chave de Acesso)")
                print(f"   - A chave de acesso não foi encontrada no Excel")
                print("="*60)
                
                # Registra erro se temos o índice
                if indice_linha_excel is not None:
                    registrar_resultado(indice_linha_excel, False, str(e)[:50])
                    notas_para_salvar += 1
                
                # Pergunta se quer continuar
                print("\n" + "="*60)
                print("🔄 O QUE DESEJA FAZER?")
                print("   ENTER = tentar novamente / ir para próxima nota manualmente")
                print("   'sair' = encerrar programa")
                print("="*60)
                
                resposta = input("\nEscolha: ").strip().lower()
                
                if resposta in ['sair', 'exit', 'quit', 'q', 's']:
                    print("\n👋 Encerrando programa...")
                    break
                else:
                    print("\n👉 Navegue até a NOTA correta e aguarde carregar...")
                    input("Pressione ENTER quando estiver pronto...")
        
        # Salva resultados pendentes no final
        salvar_resultados_excel()
        
        print("\n" + "="*60)
        print(f"📊 TOTAL DE NOTAS PROCESSADAS: {notas_processadas}")
        print("="*60)
        
    except Exception as e:
        print(f"\n❌ Erro crítico: {e}")
        import traceback
        traceback.print_exc()
        
        # Tenta salvar resultados pendentes mesmo em caso de erro crítico
        salvar_resultados_excel()
    
    finally:
        if driver:
            print("\n🔒 Fechando navegador...")
            driver.quit()
            print("✅ Navegador fechado!")


if __name__ == "__main__":
    main()