from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
import time 
import os
from dotenv import load_dotenv

# Imports para ações avançadas e esperas inteligentes
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
from selenium.common.exceptions import TimeoutException, NoSuchElementException, StaleElementReferenceException
from selenium.webdriver.common.keys import Keys
import traceback
import datetime

# excel
import openpyxl

load_dotenv()

# Cria a pasta 'logs' se não existir
if not os.path.exists('logs'):
    os.makedirs('logs')

timestamp = datetime.datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
log_file_name = os.path.join('logs', f"rpa_log_creditos_{timestamp}.txt")

global_log_list = [f"--- Log de Execução do Robô SIGAA (APENAS CRÉDITOS) - {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ---\n\n"]


# --- FUNÇÃO HELPER  ---
def set_value_with_events(driver, el, value):
    """
    Usa JavaScript para definir o valor de um campo e disparar os eventos
    'input' e 'change' para acionar validações do lado do cliente.
    """
    driver.execute_script("""
        const el = arguments[0], val = arguments[1];
        el.value = val;
        el.dispatchEvent(new Event('input', {bubbles:true}));
        el.dispatchEvent(new Event('change', {bubbles:true}));
    """, el, str(value))

# --- FUNÇÃO DE NAVEGAÇÃO  ---
def navegar_para_aproveitamento_credito(wait, navegador):
    print("... Navegando para 'Aproveitamento de Crédito' ...")
    
    try:
        menu_aluno = wait.until(EC.presence_of_element_located((By.XPATH, "//span[text()='Aluno']")))
        menu_aproveitamentos = wait.until(EC.presence_of_element_located((By.XPATH, "//td[text()='Aproveitamentos']")))
        submenu_aprov_credito = wait.until(EC.presence_of_element_located((By.XPATH, "//td[text()='Aproveitamento de Crédito']")))
        
        actions = ActionChains(navegador)
        actions.move_to_element(menu_aluno).pause(0.5).move_to_element(menu_aproveitamentos).pause(0.5).click(submenu_aprov_credito).perform()
        
        wait.until(EC.visibility_of_element_located((By.ID, "formulario:buscar")))
        print("... Chegou à página 'Buscar Discente' (Crédito).")
    except Exception as e:
        print(f"Erro ao navegar pelo menu: {e}. Tentando acesso direto ou recuperação.")
        raise e

# --- FUNÇÃO DE RECUPERAÇÃO (ROBUSTA PARA REDE REAL) ---
def voltar_ao_portal_coordenador(wait, navegador, etapa, URL_PORTAL_COORDENADOR):
    """
    Função robusta para voltar ao portal principal em caso de erro.
    Prioriza o clique no link da interface em vez da URL direta.
    """
    print(f"      ... Recuperando ({etapa}): Voltando para o Portal do Coordenador ...")
    
   
    try:
        ActionChains(navegador).send_keys(Keys.ESCAPE).perform()
    except:
        pass

    try:
        
        link_portal = wait.until(EC.element_to_be_clickable((By.PARTIAL_LINK_TEXT, "Portal do Coordenador Stricto")))
        navegador.execute_script("arguments[0].click();", link_portal)
        
        wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
        print("      ... Recuperação (Plano A - Clique JS) BEM SUCEDIDA. Portal carregado.")
        return True
    except Exception:
        print(f"      ... Falha no Plano A. Tentando Plano B (URL Direta) ...")
        try:
            
            navegador.get(URL_PORTAL_COORDENADOR)
            wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
            print("      ... Recuperação (Plano B) BEM SUCEDIDA. Portal carregado.")
            return True
        except TimeoutException:
            #  A PÁGINA DE ERRO!
            print(f"      ... Falha no Plano B. Verificando se é a 'Página não encontrada' ...")
            try:
                erro_titulo = navegador.find_element(By.XPATH, "//p[contains(text(), 'Desculpe, página não encontrada!')]")
                if erro_titulo.is_displayed():
                    print("      ... 'Página não encontrada' detectada. Clicando em 'Voltar'.")
                    global_log_list.append(f"\nAVISO: 'Página não encontrada' detectada e tratada durante ({etapa}).\n")
                    
                    voltar_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//div[contains(@class, 'btn volta')]//span[text()='Voltar']")))
                    voltar_button.click()
                    
                    print("      ... 'Voltar' clicado. Aguardando o portal carregar...")
                    wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
                    print("      ... Recuperação (Plano C) BEM SUCEDIDA. Portal carregado.")
                    return True
            except Exception as e_plano_c:
                print(f"      ... FALHA IRRECUPERÁVEL. Não é a pág. do portal nem a pág. de erro. ({e_plano_c})")
                return False
        except Exception as e_nav:
            print(f"      ... FALHA IRRECUPERÁVEL. Não foi possível voltar ao portal: {e_nav}")
            return False

# --- FUNÇÃO DE BUSCA REUTILIZÁVEL  ---
def buscar_e_selecionar_discente(wait, navegador, aluno_id, log_list, tipo_processo):
    """
    Busca o discente usando o campo de Nome (aluno_id).
    """
    print(f"Passo ({tipo_processo}): Buscando discente por nome '{aluno_id}'...")
    try:
       
        campo_discente = wait.until(EC.element_to_be_clickable((By.ID, "formulario:nomeDiscente")))
        campo_discente.clear()
        campo_discente.send_keys(str(aluno_id)) 
        navegador.find_element(By.ID, "formulario:buscar").click()
        
        try:
            # Loop de retentativa 
            for i in range(3):
                try:
                    seta_selecionar = wait.until(EC.element_to_be_clickable((By.ID, "form:selecionarDiscente")))
                    seta_selecionar.click()
                    print(f"Passo ({tipo_processo}): Discente selecionado.")
                    return True
                except StaleElementReferenceException:
                    time.sleep(1)
                    continue
            return False
            
        except TimeoutException:
            try:
                #  Se falhar, procura a mensagem de erro padrão
                erro_aluno_nao_encontrado = navegador.find_element(By.XPATH, "//*[contains(text(), 'Não foram encontrados discentes com status')]")
                if erro_aluno_nao_encontrado.is_displayed():
                    print(f"      ERRO: Aluno com nome '{aluno_id}' não encontrado para {tipo_processo}.")
                    log_list.append(f"\n{tipo_processo}: ERRO (Aluno com nome '{aluno_id}' não encontrado).\n")
                    return False
            except NoSuchElementException:
                print(f"      ERRO CRÍTICO: Falha na busca. Nem a seta de sucesso nem a mensagem de erro foram encontradas.")
                log_list.append(f"\n{tipo_processo}: ERRO CRÍTICO (Falha de busca desconhecida).\n")
                return False

    except Exception as e_busca:
        print(f"      ERRO CRÍTICO ao buscar/selecionar discente por nome para {tipo_processo}: {e_busca}")
        log_list.append(f"\n{tipo_processo}: ERRO CRÍTICO (Falha ao buscar/selecionar por nome: {e_busca}).\n")
        return False

# --- BUSCAR CREDENCIAIS ---
print(" Buscando credenciais do arquivo .env local...")
usuario = os.getenv("SIGAA_USUARIO")
senha = os.getenv("SIGAA_SENHA")
URL_BASE = os.getenv("URL_BASE")
URL_PORTAL_COORDENADOR = os.getenv("URL_PORTAL_COORDENADOR")

if not usuario or not senha:
    raise ValueError("ERRO: SIGAA_USUARIO ou SIGAA_SENHA não encontrados no arquivo .env.")
if not URL_BASE or not URL_PORTAL_COORDENADOR:
    print(f"ERRO: URL_BASE ou URL_PORTAL_COORDENADOR não encontrados no arquivo .env.")
    print(f"Verifique se o .env está com a sintaxe correta: KEY=${URL_BASE}/...")
    raise ValueError("ERRO: URLs não carregadas do .env. Verifique a formatação.")
print("Credenciais locais carregadas com sucesso!")


# ---  INICIAR O NAVEGADOR E LOGIN ---
print(" Iniciando o navegador e realizando o login...")
service = Service(ChromeDriverManager().install())
navegador = webdriver.Chrome(service=service)

try:
    url_de_login = f"{URL_BASE}/sigaa/verTelaLogin.do"
    navegador.get(url_de_login)
    navegador.maximize_window()
    wait = WebDriverWait(navegador, 15) # Aumentar depois se necessario
    
    campo_usuario = wait.until(EC.visibility_of_element_located((By.NAME, "user.login")))
    campo_usuario.send_keys(usuario)
    navegador.find_element(By.NAME, "user.senha").send_keys(senha)
    navegador.find_element(By.CSS_SELECTOR, "input[type='submit']").click()
    wait.until(EC.visibility_of_element_located((By.XPATH, "//*[contains(text(), 'Vínculos Encontrados')]")))
    print("SUCESSO! Login realizado e página de vínculos carregada.")

    #  SELECIONAR VÍNCULO ---
    print(" Selecionando o Vínculo de Coordenação...")
    vinculo_coordenacao = wait.until(EC.element_to_be_clickable((By.PARTIAL_LINK_TEXT, "COORDENAÇÃO DO PROGRAMA DE PÓS-GRADUAÇÃO")))
    vinculo_coordenacao.click()

    #  ACESSAR O PORTAL ---
    print(" Acessando o Portal do Coordenador...")
    portal_coordenador = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "a[href*='verMenuStricto.do?portal=programa']")))
    portal_coordenador.click()
    
    wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
    print("... Portal do Coordenador carregado (menu 'Aluno' visível).")

    #  LISTAR ARQUIVOS ---
    print(" Listando planilhas na pasta 'planilhas'...")
    pasta_planilhas = "planilhas"
    arquivos_excel = sorted([f for f in os.listdir(pasta_planilhas) if f.endswith('.xlsx') and not f.startswith('~$')])
    qtd = len(arquivos_excel)
    print(f"Encontradas {qtd} planilha(s) para processar.")
    if qtd == 0:
        raise FileNotFoundError("Nenhuma planilha .xlsx válida encontrada na pasta.")

    # --- LOOP PRINCIPAL DE PROCESSAMENTO ---
    for idx, nome_arquivo in enumerate(arquivos_excel, start=1):
        print("\n" + "="*60)
        print(f"[{idx}/{qtd}] Iniciando processamento do arquivo: {nome_arquivo}")
        
        workbook = None
        try:
            print(" Lendo dados da planilha atual...")
            caminho_planilha = os.path.join(pasta_planilhas, nome_arquivo)
            workbook = openpyxl.load_workbook(caminho_planilha, data_only=True)

            sheet_dados_pessoais = workbook["Dados Pessoais"]
            
            # Lê o nome para os logs e para a busca
            nome_do_aluno = sheet_dados_pessoais['A2'].value 

            raw_matricula = sheet_dados_pessoais['B2'].value 
            if not raw_matricula:
                print(f"Matrícula do aluno vazia na célula 'B2' de '{nome_arquivo}'. Pulando arquivo.")
                global_log_list.append(f"\nERRO: Matrícula do aluno não encontrada (B2) na planilha ({nome_arquivo}).\n\n")
                continue
            
            matricula_do_aluno = str(int(float(str(raw_matricula).strip())))
           

            print(f"Aluno: {nome_do_aluno} | Matrícula: {matricula_do_aluno}")
            global_log_list.append("\n" + "-"*30 + "\n")
            global_log_list.append(f"Aluno: {nome_do_aluno} (Matrícula: {matricula_do_aluno}) (Arquivo: {nome_arquivo})\n")


            # --- APROVEITAMENTO DE CRÉDITO (COM RETRY) 
            max_tentativas_fluxo = 2
            tentativa_credito = 0
            credito_sucesso = False
            
            spinner_xpath = "//div[contains(@class, 'ui-ajax-status-block-document') or contains(@class, 'ajax-loading')]"

            while not credito_sucesso and tentativa_credito < max_tentativas_fluxo:
                tentativa_credito += 1
                try:
                    print(f"\n Iniciando 'Aproveitamento de Crédito' (Tentativa {tentativa_credito}/{max_tentativas_fluxo})...")
                    
                    try:
                        wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
                    except TimeoutException:
                        print("      ... Não estava no portal. Forçando recarga ...")
                        if not voltar_ao_portal_coordenador(wait, navegador, f"Recuperação Pré-Crédito {tentativa_credito}", URL_PORTAL_COORDENADOR):
                            raise Exception("Falha IRRECUPERÁVEL, não foi possível navegar para Créditos.")

                    navegar_para_aproveitamento_credito(wait, navegador)
                    
                    #  Busca por NOME do aluno
                    if not buscar_e_selecionar_discente(wait, navegador, nome_do_aluno, global_log_list, "Aproveitamento de Crédito"):
                        
                        print("      AVISO: Aluno não encontrado. Retornando ao Portal para limpar estado.")
                        voltar_ao_portal_coordenador(wait, navegador, "Aluno Nao Encontrado", URL_PORTAL_COORDENADOR)
                        credito_sucesso = True 
                    
                    print(" (Crédito): Preenchendo dados de crédito...")
                    try:
                        
                        print("      ... Validando página de créditos ...")
                        wait.until(EC.any_of(
                            EC.visibility_of_element_located((By.XPATH, "//*[contains(.,'Aproveitamento de Crédito')]")),
                            EC.visibility_of_element_located((By.XPATH, "//td[contains(.,'Crédit')]/following::input[1]"))
                        ))

                        sheet_creds = workbook["AproveitamentoCREDS"]
                        descricao = sheet_creds['A2'].value
                        
                        raw_cred = sheet_creds['C2'].value
                        if not raw_cred or not descricao:
                             raise ValueError("Dados de crédito incompletos, vazios ou zero na planilha")
                        creditos = int(float(str(raw_cred).strip()))
                        if creditos <= 0:
                            raise ValueError("Dados de crédito incompletos, vazios ou zero na planilha")

                        print("      ... Usando seletores tolerantes ...")
                        creditos_input = wait.until(EC.element_to_be_clickable((
                            By.XPATH,
                            "//input[contains(@id,'qtdCred') or contains(@name,'qtdCred') or " +
                            "(../preceding-sibling::th[contains(.,'Crédit')][1])]"
                        )))
                        obs_textarea = wait.until(EC.element_to_be_clickable((
                            By.XPATH,
                            "//textarea[contains(@id,'observa') or contains(@name,'observa') or " +
                            "(../preceding-sibling::th[contains(.,'Observa')][1])]"
                        )))

                        print("      ... Preenchendo com eventos JS ...")
                        creditos_input.send_keys(Keys.CONTROL, "a", Keys.DELETE)
                        set_value_with_events(navegador, creditos_input, creditos)

                        obs_textarea.send_keys(Keys.CONTROL, "a", Keys.DELETE)
                        set_value_with_events(navegador, obs_textarea, descricao)

                        senha_input = wait.until(EC.element_to_be_clickable((By.ID, "form:senha")))
                        senha_input.send_keys(senha)

                        try:
                            btn_confirm = wait.until(EC.element_to_be_clickable((By.ID, "form:confirm")))
                        except TimeoutException:
                            btn_confirm = wait.until(EC.element_to_be_clickable((
                                By.XPATH, "//input[@type='submit' and (contains(@value,'Confirm') or contains(@value,'Cadastrar'))]"
                            )))
                        
                        # ---  INÍCIO DA ESPERA AJAX  ---
                        btn_confirm.click()
                        print("      ... Clicou em Confirmar. Aguardando processamento AJAX...")
                        try:
                           
                            spinner_wait = WebDriverWait(navegador, 5) 
                            spinner_wait.until(EC.visibility_of_element_located((By.XPATH, spinner_xpath)))
                            print("      ... Spinner apareceu. Agora, esperando desaparecer (max 30s)...")

                            
                            wait.until(EC.invisibility_of_element_located((By.XPATH, spinner_xpath)))
                            print("      ... Processamento AJAX concluído.")
                        
                        except TimeoutException:
                            
                            print("      ... AVISO: Spinner não foi detectado ou travou. Continuando para verificação de resultado.")
                        

                        print("      ... Verificando resultado ...")
                        sucesso_xpath = (
                            "//*[contains(.,'Aproveitamento') and contains(.,'Sucesso')]"
                            " | //*[contains(.,'cadastrado') and contains(.,'sucesso')]"
                            " | //div[contains(@class,'ui-messages') or contains(@class,'ui-growl')]//*[contains(.,'sucesso') or contains(.,'Sucesso')]"
                        )
                        erros_xpaths = [
                            "//*[contains(.,'Informe a quantidade de crédito')]",
                            "//*[contains(.,'quantidade de crédito') and contains(.,'inválid')]",
                            "//*[contains(.,'Campo obrigatório')]",
                        ]

                        try:
                            
                            WebDriverWait(navegador, 3).until(EC.visibility_of_element_located((By.XPATH, sucesso_xpath)))
                            print("      SUCESSO: Créditos aproveitados.")
                            global_log_list.append(f"\nAproveitamento de Crédito: SUCESSO ({creditos} créditos)\n")
                            credito_sucesso = True
                        except TimeoutException:
                            erro_encontrado = False
                            for xp in erros_xpaths:
                                try:
                                    if navegador.find_element(By.XPATH, xp).is_displayed():
                                        print("      ERRO: Erro de validação encontrado na tela.")
                                        global_log_list.append("\nAproveitamento de Crédito: ERRO (Validação na tela)\n")
                                        if not voltar_ao_portal_coordenador(wait, navegador, "Erro Validação Créditos", URL_PORTAL_COORDENADOR):
                                            raise Exception("Falha IRRECUPERÁVEL ao tentar voltar ao portal.")
                                        credito_sucesso = True  
                                        erro_encontrado = True
                                        break
                                except NoSuchElementException:
                                    pass 
                            if not erro_encontrado:
                                raise Exception("Não foi possível confirmar sucesso ou erro após submeter créditos.")
                        
                    except Exception as e_preenche_cred:
                        print(f"      Falha ao processar créditos: {e_preenche_cred}")
                        global_log_list.append(f"\nAproveitamento de Crédito: IGNORADO ({e_preenche_cred})\n")
                        
                        try:
                            global_log_list.append(f"\nDEBUG URL: {navegador.current_url}\n")
                        except:
                            pass 

                        if not voltar_ao_portal_coordenador(wait, navegador, "Falha Créditos", URL_PORTAL_COORDENADOR):
                            raise Exception("Falha IRRECUPERÁVEL ao tentar voltar ao portal após erro de créditos.")
                        if "Dados de crédito incompletos" in str(e_preenche_cred):
                            credito_sucesso = True 
                
                except Exception as e_nav_cred:
                    print(f"Erro grave no fluxo 'Aproveitamento de Crédito' (Tentativa {tentativa_credito}): {e_nav_cred}")
                    global_log_list.append(f"\nAproveitamento de Crédito: ERRO GRAVE NA NAVEGAÇÃO ({e_nav_cred})\n")
                    if not voltar_ao_portal_coordenador(wait, navegador, f"Falha Grave Créditos {tentativa_credito}", URL_PORTAL_COORDENADOR):
                        raise Exception("Falha IRRECUPERÁVEL, saindo do loop do aluno.")
            
            if not credito_sucesso:
                print(f"      ERRO FLUXO 1: Falha no 'Aproveitamento de Crédito' após {max_tentativas_fluxo} tentativas.")
                global_log_list.append(f"\nAproveitamento de Crédito: FALHA (Excedeu {max_tentativas_fluxo} tentativas).\n")
            # --- FIM DO FLUXO 1 ---

            if idx < qtd:
                print(f"\n Preparando para o próximo aluno (Arquivo: {arquivos_excel[idx]})...")
            else:
                print("\n Todos os alunos foram processados.")

        except Exception as e_loop:
            print(f"Erro CRÍTICO ao processar o arquivo '{nome_arquivo}': {e_loop}")
            traceback.print_exc()
            global_log_list.append(f"\nERRO CRÍTICO NO PROCESSAMENTO DO ALUNO: {e_loop}\n\n")
            try:
                if idx < qtd:
                    print("... Tentando se recuperar para o próximo aluno (via URL) ...")
                    navegador.get(URL_PORTAL_COORDENADOR)
                    wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
            except Exception as e_nav:
                print(f"Falha na recuperação. Interrompendo o processo. {e_nav}")
                global_log_list.append(f"\nFALHA IRRECUPERÁVEL: {e_nav}\n")
                break
            continue
        finally:
            if workbook:
                workbook.close()

    print("\n" + "="*60)
    print("TODAS AS PLANILHAS FORAM PROCESSADAS COM SUCESSO!")

except Exception as e:
    print(f"\nOcorreu um erro GERAL durante a automação: {e}")
    traceback.print_exc()
    global_log_list.append(f"\nERRO GERAL NA EXECUÇÃO: {e}\n")
finally:
    # SALVA O LOG GLOBAL ÚNICO NO FINAL
    print(f"\n...Fim do processo. Salvando log em {log_file_name}...")
    if global_log_list: 
        with open(log_file_name, 'w', encoding='utf-8') as f:
            f.writelines(global_log_list)
        print(f"Log salvo com sucesso em {os.path.abspath(log_file_name)}")
    else:
        print("Nenhuma operação de log foi registrada.")
    
    print("\nProcesso finalizado. Pressione Enter para sair...")
    input()
    try:
        navegador.quit()
    except Exception:
        pass