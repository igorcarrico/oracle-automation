from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
from selenium.webdriver.edge.service import Service
import pandas as pd
import time
import os
from openpyxl import load_workbook

# ============================
# CONFIGURAÇÕES
# ============================
DRIVER_PATH = r"C:\path\to\msedgedriver.exe"  # Caminho para o driver do Edge
EXCEL_PATH = r"C:\path\to\input_data.xlsx"  # Caminho para a planilha de entrada
SHEET_NAME = "Planilha1"
ORACLE_URL = "https://your-oracle-instance.oraclecloud.com"  # Substitua pela URL do seu ambiente Oracle

PROFILE_PATH = r"C:\path\to\EdgeAutomationProfile"  # Caminho para o perfil do Edge
CONTAINER_ID = "YOUR_SCROLL_CONTAINER_ID"  # ID do container de scroll do Oracle

# Quantidade de notas antes de perguntar se continua
NOTAS_POR_LOTE = 150

# ============================
# ⏱️ DELAYS CONFIGURÁVEIS (em segundos)
# ============================
DELAY_APOS_SCROLL = 0.3
DELAY_APOS_CLICAR_LINHA = 0.6
DELAY_APOS_DROPDOWN_1 = 0.7
DELAY_APOS_DROPDOWN_2 = 0.6
DELAY_APOS_INPUT = 0.4
DELAY_SCROLL_ELEMENTO = 0.2
DELAY_VERIFICACAO_FINAL = 0.5
DELAY_APOS_SALVAR = 2.5
DELAY_APOS_IMPORTAR = 1.8
DELAY_APOS_FECHAR = 2.7
DELAY_APOS_MOSTRAR_FILTROS = 1.7
DELAY_APOS_PESQUISAR = 2.0
DELAY_APOS_CLICAR_NOTA = 3.0

# Configuração de retry
MAX_RETRY_IMEDIATO = 4
MAX_RETRY_FINAL = 3

# ============================
# FUNÇÕES AUXILIARES
# ============================

def abrir_edge():
    """Abre o Edge com perfil dedicado para automação"""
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


def escrever_erro_excel(linha_excel, mensagem):
    """Escreve mensagem de erro na coluna U do Excel"""
    try:
        wb = load_workbook(EXCEL_PATH)
        ws = wb[SHEET_NAME]
        
        # Adiciona cabeçalho na coluna U se não existir
        if ws['U1'].value is None:
            ws['U1'] = 'Status'
        
        # Escreve a mensagem na linha correspondente (linha_excel + 2 porque Excel começa em 1 e tem cabeçalho)
        ws[f'U{linha_excel + 2}'] = mensagem
        
        wb.save(EXCEL_PATH)
        print(f"   📝 Erro registrado no Excel (linha {linha_excel + 2})")
        return True
    except Exception as e:
        print(f"   ⚠️ Não foi possível escrever no Excel: {e}")
        return False


def escrever_sucesso_excel(linha_excel):
    """Escreve mensagem de sucesso na coluna U do Excel"""
    try:
        wb = load_workbook(EXCEL_PATH)
        ws = wb[SHEET_NAME]
        
        if ws['U1'].value is None:
            ws['U1'] = 'Status'
        
        ws[f'U{linha_excel + 2}'] = 'Importado com sucesso'
        
        wb.save(EXCEL_PATH)
        return True
    except Exception as e:
        print(f"   ⚠️ Não foi possível escrever no Excel: {e}")
        return False


def salvar_excel_periodico():
    """Salva o Excel (para garantir que as alterações não se percam)"""
    try:
        wb = load_workbook(EXCEL_PATH)
        wb.save(EXCEL_PATH)
        print("💾 Excel salvo!")
        return True
    except Exception as e:
        print(f"⚠️ Erro ao salvar Excel: {e}")
        return False


def aguardar_elemento(driver, by, value, timeout=20):
    """Aguarda um elemento estar presente na página"""
    try:
        elemento = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((by, value))
        )
        return elemento
    except Exception as e:
        print(f"⚠️ Timeout ao aguardar elemento: {value}")
        raise e


def scroll_container_para_linha(driver, numero_linha):
    """Faz scroll no container do Oracle para renderizar a linha"""
    try:
        container = driver.find_element(By.ID, CONTAINER_ID)
        ALTURA_LINHA = 32
        
        if numero_linha <= 3:
            driver.execute_script("arguments[0].scrollTop = 0;", container)
        else:
            posicao_scroll = (numero_linha - 3) * ALTURA_LINHA
            driver.execute_script(f"arguments[0].scrollTop = {posicao_scroll};", container)
        
        time.sleep(DELAY_APOS_SCROLL)
        return True
    except:
        return False


def scroll_para_elemento(driver, elemento):
    """Faz scroll para garantir que o elemento esteja visível"""
    try:
        driver.execute_script("""
            arguments[0].scrollIntoView({block: 'center', behavior: 'instant'});
        """, elemento)
        time.sleep(DELAY_SCROLL_ELEMENTO)
    except:
        pass


def verificar_dropdown(driver, elemento_id, valor_esperado):
    """Verifica se o dropdown tem o valor correto"""
    try:
        select = driver.find_element(By.ID, elemento_id)
        valor = Select(select).first_selected_option.text
        return valor_esperado in valor
    except:
        return False


def verificar_input(driver, elemento_id, valor_esperado):
    """Verifica se o input tem o valor correto"""
    try:
        input_el = driver.find_element(By.ID, elemento_id)
        valor = input_el.get_attribute('value')
        return str(valor_esperado) in str(valor)
    except:
        return False


def verificacao_final_linha(driver, indice, valor_item):
    """VERIFICAÇÃO FINAL: re-verifica TODOS os campos da linha."""
    campos = {'origem': False, 'tipo': False, 'item': False}
    
    time.sleep(DELAY_VERIFICACAO_FINAL)
    
    id_origem = f"YOUR_ORACLE_COMPONENT_PREFIX:{indice}:sourceDocumentTypeId::content"
    campos['origem'] = verificar_dropdown(driver, id_origem, "Nenhuma origem")
    
    id_tipo = f"YOUR_ORACLE_COMPONENT_PREFIX:{indice}:lineTypeId::content"
    campos['tipo'] = verificar_dropdown(driver, id_tipo, "Mercadorias")
    
    id_item = f"YOUR_ORACLE_COMPONENT_PREFIX:{indice}:itemCodeId::content"
    campos['item'] = verificar_input(driver, id_item, valor_item)
    
    return campos


# ============================
# FUNÇÕES DE NAVEGAÇÃO
# ============================

def clicar_botao_salvar(driver):
    """Clica no botão Salvar"""
    print("\n💾 Clicando em SALVAR...", end=" ", flush=True)
    try:
        botao = None
        
        try:
            botao = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(@id, 'savebutton')]"))
            )
        except:
            pass
        
        if not botao:
            try:
                botao = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, "//button[text()='Salvar']"))
                )
            except:
                pass
        
        if not botao:
            raise Exception("Botão Salvar não encontrado")
        
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", botao)
        time.sleep(0.3)
        botao.click()
        print("✅")
        time.sleep(DELAY_APOS_SALVAR)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_botao_importar(driver):
    """Clica no botão Importar (com retry para stale element)"""
    print("📥 Clicando em IMPORTAR...", end=" ", flush=True)
    
    max_tentativas = 3
    
    for tentativa in range(max_tentativas):
        try:
            # Pequena espera para garantir que a página estabilizou após Salvar
            time.sleep(0.5)
            
            botao = None
            
            try:
                botao = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, "//button[contains(@id, 'resubmit')]"))
                )
            except:
                pass
            
            if not botao:
                try:
                    botao = WebDriverWait(driver, 5).until(
                        EC.element_to_be_clickable((By.XPATH, "//button[text()='Importar']"))
                    )
                except:
                    pass
            
            if not botao:
                raise Exception("Botão Importar não encontrado")
            
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", botao)
            time.sleep(0.3)
            botao.click()
            print("✅")
            time.sleep(DELAY_APOS_IMPORTAR)
            return True
            
        except Exception as e:
            if "stale element" in str(e).lower() and tentativa < max_tentativas - 1:
                print(f"↻ ", end="", flush=True)
                time.sleep(1)  # Espera a página estabilizar
                continue
            else:
                print(f"❌ Erro: {e}")
                return False
    
    return False


def clicar_botao_fechar(driver):
    """Clica no botão Fechar (após importar)"""
    print("🚪 Clicando em FECHAR...", end=" ", flush=True)
    try:
        botao = None
        
        try:
            botao = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(@id, 'submitImport')]"))
            )
        except:
            pass
        
        if not botao:
            try:
                botao = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, "//button[text()='Fechar']"))
                )
            except:
                pass
        
        if not botao:
            raise Exception("Botão Fechar não encontrado")
        
        botao.click()
        print("✅")
        time.sleep(DELAY_APOS_FECHAR)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_botao_cancelar(driver):
    """Clica no botão Cancelar (quando nota não foi preenchida corretamente)"""
    print("❌ Clicando em CANCELAR...", end=" ", flush=True)
    try:
        botao = None
        
        try:
            botao = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(@id, 'cancelbutton')]"))
            )
        except:
            pass
        
        if not botao:
            try:
                botao = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'ancelar')]"))
                )
            except:
                pass
        
        if not botao:
            raise Exception("Botão Cancelar não encontrado")
        
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", botao)
        time.sleep(0.3)
        botao.click()
        print("✅")
        time.sleep(DELAY_APOS_FECHAR)  # Usa mesmo delay do fechar
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_mostrar_filtros(driver):
    """Clica em Mostrar Filtros na página de pesquisa"""
    print("🔍 Clicando em MOSTRAR FILTROS...", end=" ", flush=True)
    try:
        link = None
        
        try:
            link = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//a[contains(@id, '_LSSFB')]"))
            )
        except:
            pass
        
        if not link:
            try:
                link = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Mostrar Filtros')]"))
                )
            except:
                pass
        
        if not link:
            raise Exception("Link Mostrar Filtros não encontrado")
        
        link.click()
        print("✅")
        time.sleep(DELAY_APOS_MOSTRAR_FILTROS)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def pesquisar_chave_acesso(driver, chave_acesso):
    """Digita a chave de acesso no campo de pesquisa e pressiona Enter"""
    print(f"🔎 Pesquisando chave: {chave_acesso}...", end=" ", flush=True)
    try:
        campo = None
        
        try:
            campo = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.XPATH, "//input[contains(@id, 'value30')]"))
            )
        except:
            pass
        
        if not campo:
            try:
                campo = WebDriverWait(driver, 5).until(
                    EC.presence_of_element_located((By.XPATH, "//input[@aria-label=' Chave de Acesso']"))
                )
            except:
                pass
        
        if not campo:
            raise Exception("Campo de chave de acesso não encontrado")
        
        campo.clear()
        campo.send_keys(str(chave_acesso))
        campo.send_keys(Keys.ENTER)
        print("✅")
        time.sleep(DELAY_APOS_PESQUISAR)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


def clicar_na_nota(driver):
    """Clica no link da nota que aparece após a pesquisa. Retorna: 'sucesso', 'nao_encontrada', ou 'erro'"""
    print("📄 Abrindo a nota...", end=" ", flush=True)
    try:
        link = None
        
        # Tenta encontrar o link da nota (é um link com números)
        try:
            link = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//a[contains(@id, 'AT1:_ATp:ATt1') and contains(@id, ':cl1')]"))
            )
        except:
            pass
        
        if not link:
            try:
                # Tenta por link que contém apenas números no texto
                link = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, "//a[@class='xmx' and string-length(text()) > 0]"))
                )
            except:
                pass
        
        if not link:
            # Verifica se apareceu mensagem de "nenhum resultado"
            try:
                driver.find_element(By.XPATH, "//*[contains(text(), 'Nenhum resultado') or contains(text(), 'nenhum resultado') or contains(text(), 'Não foram encontrados')]")
                print("⚠️ Nota não encontrada no Oracle")
                return 'nao_encontrada'
            except:
                pass
            
            print("❌ Link da nota não encontrado")
            return 'erro'
        
        link.click()
        print("✅")
        time.sleep(DELAY_APOS_CLICAR_NOTA)
        return 'sucesso'
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return 'erro'


def pesquisar_chave_direto(driver, chave_acesso):
    """Pesquisa chave diretamente (quando já está na tela de pesquisa, sem precisar mostrar filtros)"""
    print(f"🔎 Pesquisando chave: {chave_acesso}...", end=" ", flush=True)
    try:
        campo = None
        
        try:
            campo = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.XPATH, "//input[contains(@id, 'value30')]"))
            )
        except:
            pass
        
        if not campo:
            try:
                campo = WebDriverWait(driver, 5).until(
                    EC.presence_of_element_located((By.XPATH, "//input[@aria-label=' Chave de Acesso']"))
                )
            except:
                pass
        
        if not campo:
            raise Exception("Campo de chave de acesso não encontrado")
        
        campo.clear()
        campo.send_keys(str(chave_acesso))
        campo.send_keys(Keys.ENTER)
        print("✅")
        time.sleep(DELAY_APOS_PESQUISAR)
        return True
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return False


# ============================
# FUNÇÕES DE PREENCHIMENTO
# ============================

def preencher_linha_especifica(driver, numero_linha, valor_item, is_retry=False):
    """Preenche uma linha específica com as 3 informações."""
    
    prefixo = "🔄 RETRY " if is_retry else "📝 "
    print(f"\n{prefixo}Linha {numero_linha}: ", end="", flush=True)
    
    indice = numero_linha - 1
    campos = {'linha': False, 'origem': False, 'tipo': False, 'item': False}
    
    scroll_container_para_linha(driver, numero_linha)
    
    # PASSO 1: Clicar na linha
    try:
        linha = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.XPATH, f"//span[@class='x2ey' and text()='{numero_linha}']"))
        )
        scroll_para_elemento(driver, linha)
        linha.click()
        print("✓linha ", end="", flush=True)
        campos['linha'] = True
        time.sleep(DELAY_APOS_CLICAR_LINHA)
    except Exception as e:
        print(f"❌ Linha não encontrada!")
        return False, campos
    
    # PASSO 2: Selecionar "Nenhuma origem"
    try:
        id_origem = f"YOUR_ORACLE_COMPONENT_PREFIX:{indice}:sourceDocumentTypeId::content"
        select_origem = aguardar_elemento(driver, By.ID, id_origem, timeout=5)
        Select(select_origem).select_by_visible_text("Nenhuma origem")
        print("✓origem ", end="", flush=True)
        time.sleep(DELAY_APOS_DROPDOWN_1)
    except Exception as e:
        print(f"⚠️origem ", end="", flush=True)
    
    # PASSO 3: Selecionar "Mercadorias"
    try:
        id_tipo = f"YOUR_ORACLE_COMPONENT_PREFIX:{indice}:lineTypeId::content"
        select_tipo = aguardar_elemento(driver, By.ID, id_tipo, timeout=5)
        Select(select_tipo).select_by_visible_text("Mercadorias")
        print("✓tipo ", end="", flush=True)
        time.sleep(DELAY_APOS_DROPDOWN_2)
    except Exception as e:
        print(f"⚠️tipo ", end="", flush=True)
    
    # PASSO 4: Preencher campo ITEM
    try:
        id_item = f"YOUR_ORACLE_COMPONENT_PREFIX:{indice}:itemCodeId::content"
        input_item = aguardar_elemento(driver, By.ID, id_item, timeout=5)
        input_item.clear()
        input_item.send_keys(str(valor_item))
        print(f"✓item={valor_item}", end="", flush=True)
        time.sleep(DELAY_APOS_INPUT)
    except Exception as e:
        print(f"⚠️item ", end="", flush=True)
    
    # PASSO 5: VERIFICAÇÃO FINAL
    print(" [verificando...", end="", flush=True)
    campos_final = verificacao_final_linha(driver, indice, valor_item)
    
    campos['origem'] = campos_final['origem']
    campos['tipo'] = campos_final['tipo']
    campos['item'] = campos_final['item']
    
    for campo in ['origem', 'tipo', 'item']:
        if not campos_final[campo]:
            print(f"❌{campo} ", end="", flush=True)
    
    print("]", end="", flush=True)
    
    sucesso = all(campos.values())
    if sucesso:
        print(" ✅")
    else:
        campos_faltando = [k for k, v in campos.items() if not v]
        print(f" ⚠️ Faltou: {campos_faltando}")
    
    return sucesso, campos


def buscar_chave_acesso_oracle(driver):
    """Busca a chave de acesso na página atual do Oracle"""
    try:
        chave_acesso = None
        
        try:
            tds = driver.find_elements(By.XPATH, "//td[@class='x18w xk7']")
            for td in tds:
                texto = td.text.strip()
                if len(texto) == 44 and texto.isdigit():
                    chave_acesso = texto
                    break
        except:
            pass
        
        if not chave_acesso:
            try:
                td_chave = driver.find_element(By.XPATH, "//td[string-length(normalize-space(text()))=44]")
                texto = td_chave.text.strip()
                if texto.isdigit():
                    chave_acesso = texto
            except:
                pass
        
        return chave_acesso
        
    except:
        return None


def processar_nota(driver, df, linha_excel):
    """
    Processa uma nota completa: preenche linhas, salva, importa (se sucesso).
    Retorna: (sucesso: bool, deve_continuar: bool)
    """
    
    chave_acesso = df.iloc[linha_excel]['Chave de Acesso']
    valor_item = df.iloc[linha_excel]['ITEM']
    
    print(f"\n{'='*60}")
    print(f"📋 PROCESSANDO NOTA (Excel linha {linha_excel + 2})")
    print(f"   Chave: {chave_acesso}")
    print(f"   ITEM: {valor_item}")
    print(f"{'='*60}")
    
    # Verifica se a chave na tela é a mesma do Excel
    chave_na_tela = buscar_chave_acesso_oracle(driver)
    if chave_na_tela != str(chave_acesso):
        print(f"⚠️ Chave na tela ({chave_na_tela}) diferente do Excel ({chave_acesso})")
        print(f"   Pulando para próxima nota...")
        escrever_erro_excel(linha_excel, "Chave de acesso não corresponde")
        clicar_botao_cancelar(driver)
        return False, True, 'cancelado'
    
    # Resetar scroll para o topo
    try:
        container = driver.find_element(By.ID, CONTAINER_ID)
        driver.execute_script("arguments[0].scrollTop = 0;", container)
        time.sleep(0.5)
    except:
        pass
    
    # Preencher linhas
    print(f"\n🚀 PREENCHENDO LINHAS")
    print("="*60)
    
    linhas_com_falha = []
    total_linhas = 0
    numero_linha = 1
    tentativas_falha_consecutivas = 0
    max_falhas_consecutivas = 3
    
    while tentativas_falha_consecutivas < max_falhas_consecutivas:
        try:
            scroll_container_para_linha(driver, numero_linha)
            
            try:
                driver.find_element(By.XPATH, f"//span[@class='x2ey' and text()='{numero_linha}']")
            except:
                try:
                    container = driver.find_element(By.ID, CONTAINER_ID)
                    driver.execute_script("arguments[0].scrollTop += 150;", container)
                    time.sleep(0.4)
                    driver.find_element(By.XPATH, f"//span[@class='x2ey' and text()='{numero_linha}']")
                except:
                    print(f"\n✅ Linha {numero_linha} não encontrada - fim das linhas!")
                    break
            
            # RETRY IMEDIATO
            linha_ok = False
            for tentativa in range(1, MAX_RETRY_IMEDIATO + 2):
                is_retry = tentativa > 1
                sucesso, campos = preencher_linha_especifica(driver, numero_linha, valor_item, is_retry=is_retry)
                
                if sucesso:
                    linha_ok = True
                    break
                elif tentativa <= MAX_RETRY_IMEDIATO:
                    print(f"   ↪ Retry imediato {tentativa}/{MAX_RETRY_IMEDIATO}...", end="")
                    time.sleep(0.3)
            
            total_linhas = numero_linha
            
            if not linha_ok:
                linhas_com_falha.append(numero_linha)
            
            tentativas_falha_consecutivas = 0
            numero_linha += 1
            
        except Exception as e:
            print(f"\n⚠️ Erro na linha {numero_linha}: {e}")
            linhas_com_falha.append(numero_linha)
            tentativas_falha_consecutivas += 1
            numero_linha += 1
    
    # RETRY FINAL
    if linhas_com_falha and MAX_RETRY_FINAL > 0:
        print(f"\n{'='*60}")
        print(f"🔄 RETRY FINAL - {len(linhas_com_falha)} linhas ainda com falha")
        print(f"   Linhas: {linhas_com_falha}")
        print(f"{'='*60}")
        
        try:
            container = driver.find_element(By.ID, CONTAINER_ID)
            driver.execute_script("arguments[0].scrollTop = 0;", container)
            time.sleep(0.5)
        except:
            pass
        
        linhas_ainda_com_falha = []
        
        for linha_retry in linhas_com_falha:
            linha_ok = False
            for tentativa in range(MAX_RETRY_FINAL):
                sucesso, campos = preencher_linha_especifica(driver, linha_retry, valor_item, is_retry=True)
                
                if sucesso:
                    linha_ok = True
                    break
                elif tentativa < MAX_RETRY_FINAL - 1:
                    time.sleep(0.3)
            
            if not linha_ok:
                linhas_ainda_com_falha.append(linha_retry)
        
        linhas_com_falha = linhas_ainda_com_falha
    
    # Resumo
    linhas_sucesso = total_linhas - len(linhas_com_falha)
    todas_ok = len(linhas_com_falha) == 0
    
    print(f"\n{'='*60}")
    print(f"📊 RESUMO: {linhas_sucesso}/{total_linhas} linhas OK")
    
    if linhas_com_falha:
        print(f"   ❌ Linhas com falha: {linhas_com_falha}")
    
    # SALVAR (sempre)
    salvou = clicar_botao_salvar(driver)
    
    if todas_ok and salvou:
        # IMPORTAR (só se 100% OK)
        print(f"\n🎉 TODAS AS LINHAS OK - Importando nota...")
        
        importou = clicar_botao_importar(driver)
        
        if importou:
            clicar_botao_fechar(driver)
            escrever_sucesso_excel(linha_excel)
            return True, True, 'importado'
        else:
            escrever_erro_excel(linha_excel, "Erro ao clicar em Importar")
            clicar_botao_cancelar(driver)
            return False, True, 'erro_importar'  # Status diferente para forçar mostrar filtros
    else:
        # Não importa - registra erro e CANCELA
        if not salvou:
            escrever_erro_excel(linha_excel, "Erro ao salvar a nota")
        else:
            escrever_erro_excel(linha_excel, f"Nota não importada - linhas com erro: {linhas_com_falha}")
        
        print(f"\n⚠️ Nota NÃO foi importada (linhas com problema)")
        clicar_botao_cancelar(driver)  # Cancela para voltar à pesquisa
        return False, True, 'cancelado'


def navegar_para_proxima_nota(driver, chave_acesso, precisa_mostrar_filtros=True):
    """
    Navega para a próxima nota usando a chave de acesso.
    Retorna: 'sucesso', 'nao_encontrada', ou 'erro'
    """
    print(f"\n{'='*60}")
    print(f"🔄 NAVEGANDO PARA PRÓXIMA NOTA")
    print(f"{'='*60}")
    
    # Mostrar filtros (só se precisar)
    if precisa_mostrar_filtros:
        if not clicar_mostrar_filtros(driver):
            return 'erro'
    
    # Pesquisar chave
    if not pesquisar_chave_acesso(driver, chave_acesso):
        # Se não encontrou o campo, tenta mostrar filtros primeiro
        print("   ↪ Tentando mostrar filtros...")
        if clicar_mostrar_filtros(driver):
            if not pesquisar_chave_acesso(driver, chave_acesso):
                return 'erro'
        else:
            return 'erro'
    
    # Clicar na nota
    resultado = clicar_na_nota(driver)
    
    if resultado == 'sucesso':
        print("✅ Navegação concluída!")
        return 'sucesso'
    elif resultado == 'nao_encontrada':
        return 'nao_encontrada'
    else:
        return 'erro'


# ============================
# PROGRAMA PRINCIPAL
# ============================

def main():
    driver = None
    
    print("\n" + "="*60)
    print("⏱️ CONFIGURAÇÃO:")
    print(f"   Notas por lote: {NOTAS_POR_LOTE}")
    print(f"   Retry imediato: {MAX_RETRY_IMEDIATO}x | Retry final: {MAX_RETRY_FINAL}x")
    print(f"   Verificação final: {DELAY_VERIFICACAO_FINAL}s")
    print("="*60 + "\n")
    
    try:
        # Carrega Excel primeiro
        df = carregar_excel()
        total_notas_excel = len(df)
        
        driver = abrir_edge()
        
        print(f"🌐 Acessando Oracle...")
        driver.get(ORACLE_URL)
        
        print("\n" + "="*60)
        print("⏸️  AGUARDANDO LOGIN")
        print("="*60)
        print("👉 Faça login no Oracle")
        print("👉 Navegue até a PRIMEIRA NOTA")
        print("👉 Pressione ENTER quando estiver pronto...")
        print("="*60 + "\n")
        
        input("Pressione ENTER para continuar...")
        
        # Busca qual linha do Excel corresponde à nota atual
        chave_na_tela = buscar_chave_acesso_oracle(driver)
        
        if not chave_na_tela:
            print("❌ Não foi possível encontrar a chave de acesso na tela!")
            return
        
        print(f"🔍 Chave na tela: {chave_na_tela}")
        
        # Encontra a linha no Excel
        linha_excel = None
        for i, row in df.iterrows():
            if str(row['Chave de Acesso']) == chave_na_tela:
                linha_excel = i
                break
        
        if linha_excel is None:
            print(f"❌ Chave '{chave_na_tela}' não encontrada no Excel!")
            return
        
        print(f"✅ Encontrada na linha {linha_excel + 2} do Excel")
        
        # Loop principal
        notas_processadas_lote = 0
        notas_sucesso = 0
        notas_erro = 0
        continuar = True
        precisa_mostrar_filtros = True  # Controla se precisa mostrar filtros
        
        # Listas para rastrear linhas do Excel
        linhas_excel_sucesso = []
        linhas_excel_erro = []
        
        while continuar and linha_excel < total_notas_excel:
            # Processa a nota atual
            sucesso, deve_continuar, status = processar_nota(driver, df, linha_excel)
            
            if sucesso:
                notas_sucesso += 1
                linhas_excel_sucesso.append(linha_excel + 2)  # +2 porque Excel começa em 1 e tem cabeçalho
                precisa_mostrar_filtros = True  # Após importar, precisa mostrar filtros
            else:
                notas_erro += 1
                linhas_excel_erro.append(linha_excel + 2)
                # Se foi erro no importar, forçar mostrar filtros (estado indefinido)
                if status == 'erro_importar':
                    precisa_mostrar_filtros = True
                else:
                    precisa_mostrar_filtros = False  # Após cancelar normal, já está na tela de pesquisa
            
            notas_processadas_lote += 1
            linha_excel += 1
            
            # Salva Excel a cada 5 notas
            if notas_processadas_lote % 5 == 0:
                salvar_excel_periodico()
            
            # Verifica se acabaram as notas
            if linha_excel >= total_notas_excel:
                print(f"\n{'='*60}")
                print(f"🏁 FIM - Todas as notas do Excel foram processadas!")
                print(f"   ✅ Sucesso: {notas_sucesso}")
                print(f"   ❌ Erro: {notas_erro}")
                if linhas_excel_erro:
                    print(f"\n   📋 LINHAS DO EXCEL COM ERRO:")
                    print(f"      {linhas_excel_erro}")
                print(f"{'='*60}")
                salvar_excel_periodico()  # Salva no final
                break
            
            # Navega para a próxima nota
            proxima_chave = df.iloc[linha_excel]['Chave de Acesso']
            
            resultado_nav = navegar_para_proxima_nota(driver, proxima_chave, precisa_mostrar_filtros)
            
            if resultado_nav == 'sucesso':
                precisa_mostrar_filtros = True  # Reset para próxima iteração
            
            elif resultado_nav == 'nao_encontrada':
                # Nota não encontrada no Oracle - registra e vai pra próxima
                print(f"⚠️ Nota não encontrada no Oracle. Registrando erro e pulando...")
                escrever_erro_excel(linha_excel, "Nota não encontrada no Oracle")
                notas_erro += 1
                linhas_excel_erro.append(linha_excel + 2)
                notas_processadas_lote += 1
                linha_excel += 1
                precisa_mostrar_filtros = False  # Já está na tela de pesquisa
                
                # Tenta a próxima nota diretamente (sem mostrar filtros)
                while linha_excel < total_notas_excel:
                    proxima_chave = df.iloc[linha_excel]['Chave de Acesso']
                    
                    # Pesquisa direto (sem mostrar filtros)
                    if not pesquisar_chave_direto(driver, proxima_chave):
                        escrever_erro_excel(linha_excel, "Erro ao pesquisar nota")
                        notas_erro += 1
                        linhas_excel_erro.append(linha_excel + 2)
                        linha_excel += 1
                        notas_processadas_lote += 1
                        continue
                    
                    resultado_click = clicar_na_nota(driver)
                    
                    if resultado_click == 'sucesso':
                        precisa_mostrar_filtros = True
                        break
                    elif resultado_click == 'nao_encontrada':
                        escrever_erro_excel(linha_excel, "Nota não encontrada no Oracle")
                        notas_erro += 1
                        linhas_excel_erro.append(linha_excel + 2)
                        linha_excel += 1
                        notas_processadas_lote += 1
                        continue
                    else:
                        escrever_erro_excel(linha_excel, "Erro ao abrir nota")
                        notas_erro += 1
                        linhas_excel_erro.append(linha_excel + 2)
                        linha_excel += 1
                        notas_processadas_lote += 1
                        continue
            
            else:  # erro
                print(f"⚠️ Erro ao navegar para próxima nota. Pulando...")
                escrever_erro_excel(linha_excel, "Erro ao navegar para esta nota")
                notas_erro += 1
                linhas_excel_erro.append(linha_excel + 2)
                linha_excel += 1
                notas_processadas_lote += 1
                precisa_mostrar_filtros = False
            
            # A cada NOTAS_POR_LOTE, pergunta se continua
            if notas_processadas_lote >= NOTAS_POR_LOTE:
                salvar_excel_periodico()  # Salva antes de perguntar
                
                print(f"\n{'='*60}")
                print(f"📊 LOTE CONCLUÍDO: {notas_processadas_lote} notas processadas")
                print(f"   ✅ Sucesso: {notas_sucesso}")
                print(f"   ❌ Erro: {notas_erro}")
                if linhas_excel_erro:
                    print(f"   📋 Linhas do Excel com erro: {linhas_excel_erro}")
                print(f"   📋 Restantes no Excel: {total_notas_excel - linha_excel}")
                print(f"{'='*60}")
                print("   ENTER = continuar | 'sair' = encerrar")
                
                resposta = input("Escolha: ").strip().lower()
                
                if resposta in ['sair', 'esc', 'n', 'nao', 'não']:
                    continuar = False
                else:
                    notas_processadas_lote = 0  # Reset do contador do lote
        
        # Resumo final
        print(f"\n{'='*60}")
        print(f"🏁 AUTOMAÇÃO ENCERRADA")
        print(f"   Total processadas: {notas_sucesso + notas_erro}")
        print(f"   ✅ Sucesso: {notas_sucesso}")
        print(f"   ❌ Erro: {notas_erro}")
        if linhas_excel_erro:
            print(f"\n   📋 LINHAS DO EXCEL COM ERRO (verifique manualmente):")
            print(f"      {linhas_excel_erro}")
        print(f"{'='*60}")
        
    except Exception as e:
        print(f"\n❌ Erro crítico: {e}")
        import traceback
        traceback.print_exc()
    
    finally:
        if driver:
            print("\n⏳ Fechando navegador...")
            time.sleep(2)
            driver.quit()
            print("✅ Navegador fechado!")


if __name__ == "__main__":
    main()