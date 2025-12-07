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
from selenium.common.exceptions import TimeoutException, NoSuchElementException, StaleElementReferenceException, ElementClickInterceptedException
from selenium.webdriver.common.keys import Keys
import traceback
import datetime

# excel
import openpyxl

load_dotenv()

# --- CONSTANTES GLOBAIS ---
STATUS_VALIDOS_PARA_IMPLANTAR = [
    "APROVADO", "CUMPRIU", "DISPENSADO", "TRANSFERIDO", "TRANCADO",
    "REPROVADO POR FALTA", "REPROVADO POR MÉDIA E POR FALTAS", "REPROVADO"
]

REGRAS_ESPECIAIS_PERIODO = {
    "PPGCCDA046": 2, # WORKSHOP DE DOUTORADO I: 1º ano, 2º semestre
    "PPGCCDA047": 4, # WORKSHOP DE DOUTORADO II: 2º ano, 2º semestre
    "PPGCCDA048": 6, # WORKSHOP DE DOUTORADO III: 3º ano, 2º semestre
    "PPGCCDA037": 1, # ESTÁGIO DOCÊNCIA I: 1º ano, 1º semestre
    "PPGCCDA038": 2, # ESTÁGIO DOCÊNCIA II: 1º ano, 2º semestre
    "PPGCCDA049": 1, # PROFICIÊNCIA EM LINGUA ESTRANGEIRA: 1ºano 1º semestre
    "PPGCCDA002": 1, # PROJETO E ANÁLISE DE ALGORITMOS: 1ºano 1º semestre
    "PPGCCDA001": 1, # REDES DE COMPUTADORES: 1ºano 1º semestre
    "PPGCCDA003": 1, # ENGENHARIA DE SOFTWARE: 1° ano 1° semestre
    "PPGCCDA030": 4, # EXAME DE QUALIFICAÇÃO: 2º ano, 2º semestre
    "PPGCCDA028": 2, # ANÁLISE E PROCESSAMENTO DE IMAGENS: 1º ano, 2º semestre
    "PPGCCDA011": 2, # SISTEMAS DE VISÃO COMPUTACIONAL: 1º ano, 2º semestre
    "PPGCCDA036": 2, # ENGENHARIA DE SOFTWARE EXPERIMENTAL I: 1º ano, 2º semestre
}

# --- Cria pasta se não extir e log ---
if not os.path.exists('logs'):
    os.makedirs('logs')

timestamp = datetime.datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
log_file_name = os.path.join('logs', f"rpa_log_historico_{timestamp}.txt")

global_log_list = [f"--- Log de Execução do Robô SIGAA (IMPLANTAR HISTÓRICO) - {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ---\n\n"]


# --- FUNÇÃO DE CÁLCULO DE TERMO ---
def calcular_termo_aluno(ano_ingresso, periodo_ingresso, termo_desejado):
    if not ano_ingresso or not periodo_ingresso: return None, None 
    ano_ingresso = int(ano_ingresso)
    periodo_ingresso = int(periodo_ingresso)
    semestres_a_avancar = termo_desejado - 1
    anos_a_adicionar = semestres_a_avancar // 2
    ano_calculado = ano_ingresso + anos_a_adicionar
    periodo_calculado = periodo_ingresso + (semestres_a_avancar % 2)
    if periodo_calculado > 2:
        ano_calculado += 1
        periodo_calculado = 1
    return str(ano_calculado), str(periodo_calculado)

# --- NOVA FUNÇÃO: LIMPEZA JS ---
def limpar_campo_js(navegador, elemento_id):
    """Limpa o valor de um campo via JS """
    try:
        navegador.execute_script(f"if(document.getElementById('{elemento_id}')) document.getElementById('{elemento_id}').value = '';")
    except Exception:
        pass

# --- FUNÇÃO DE NAVEGAÇÃO 1 ---
def navegar_para_implantar_historico(wait, navegador):
    print("... Navegando para 'Implantar Histórico' ...")
    menu_aluno = wait.until(EC.presence_of_element_located((By.XPATH, "//span[text()='Aluno']")))
    menu_cadastro = wait.until(EC.presence_of_element_located((By.XPATH, "//td[text()='Cadastro']")))
    submenu_implantar_historico = wait.until(EC.presence_of_element_located((By.XPATH, "//td[text()='Implantar Histórico']")))
    actions = ActionChains(navegador)
    actions.move_to_element(menu_aluno).pause(0.2).move_to_element(menu_cadastro).pause(0.2).click(submenu_implantar_historico).perform()
    wait.until(EC.visibility_of_element_located((By.ID, "formulario:buscar")))
    print("... Chegou à página 'Buscar Discente' (Histórico).")

# --- FUNÇÃO DE RECUPERAÇÃO ---
def voltar_ao_portal_coordenador(wait, navegador, etapa, URL_PORTAL_COORDENADOR):
    print(f"      ... Recuperando ({etapa}): Voltando para o Portal do Coordenador ...")
    try:
        link_portal = navegador.find_element(By.PARTIAL_LINK_TEXT, "Portal do Coordenador Stricto")
        link_portal.click()
        wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
        print("      ... Recuperação (Plano A) BEM SUCEDIDA. Portal carregado.")
        return True
    except Exception:
        print(f"      ... Falha no Plano A. Tentando Plano B (URL Direta) ...")
        try:
            navegador.get(URL_PORTAL_COORDENADOR)
            wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
            print("      ... Recuperação (Plano B) BEM SUCEDIDA. Portal carregado.")
            return True
        except TimeoutException:
            print(f"      ... Falha no Plano B. Verificando se é a 'Página não encontrada' ...")
            try:
                erro_titulo = navegador.find_element(By.XPATH, "//p[contains(text(), 'Desculpe, página não encontrada!')]")
                if erro_titulo.is_displayed():
                    print("      ... 'Página não encontrada' detectada. Clicando em 'Voltar'.")
                    global_log_list.append(f"\nAVISO: 'Página não encontrada' detectada e tratada durante ({etapa}).\n")
                    voltar_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//div[contains(@class, 'btn volta')]//span[text()='Voltar']")))
                    voltar_button.click()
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
            wait_busca = WebDriverWait(navegador, 15)
            seta_selecionar = wait_busca.until(EC.element_to_be_clickable((By.ID, "form:selecionarDiscente")))
            seta_selecionar.click()
            print(f"Passo ({tipo_processo}): Discente selecionado.")
            return True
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

# --- FUNÇÃO HELPER: LER TABELA ---
def get_codigos_da_tabela(navegador):
    codigos_encontrados = set()
    try:
        tabela = navegador.find_element(By.ID, "tableMatriculas")
        linhas_tabela = tabela.find_elements(By.XPATH, ".//tr[td]") 
        if not linhas_tabela: return codigos_encontrados
        for linha in linhas_tabela:
            colunas = linha.find_elements(By.TAG_NAME, "td")
            if len(colunas) > 2:
                codigo_na_tabela = colunas[2].text.split(' - ')[0].strip()
                if codigo_na_tabela: codigos_encontrados.add(codigo_na_tabela)
    except NoSuchElementException:
        print("      ... AVISO: Tabela 'tableMatriculas' não encontrada durante a leitura.")
        pass 
    return codigos_encontrados


# --- 1: BUSCAR CREDENCIAIS ---
print(" Buscando credenciais do arquivo .env local...")
usuario = os.getenv("SIGAA_USUARIO")
senha = os.getenv("SIGAA_SENHA")
URL_BASE = os.getenv("URL_BASE")
URL_PORTAL_COORDENADOR = os.getenv("URL_PORTAL_COORDENADOR")

if not usuario or not senha:
    raise ValueError("ERRO: SIGAA_USUARIO ou SIGAA_SENHA não encontrados no arquivo .env.")
if not URL_BASE or not URL_PORTAL_COORDENADOR:
    raise ValueError("ERRO: URL_BASE ou URL_PORTAL_COORDENADOR não encontrados no arquivo .env.")
print("Credenciais locais carregadas com sucesso!")


# --- 2: INICIAR O NAVEGADOR E LOGIN ---
print(" Iniciando o navegador e realizando o login...")
service = Service(ChromeDriverManager().install())
navegador = webdriver.Chrome(service=service)

try:
    url_de_login = f"{URL_BASE}/sigaa/verTelaLogin.do"
    navegador.get(url_de_login)
    navegador.maximize_window()
    wait = WebDriverWait(navegador, 10)
    long_wait = WebDriverWait(navegador, 30)
    
    campo_usuario = wait.until(EC.visibility_of_element_located((By.NAME, "user.login")))
    campo_usuario.send_keys(usuario)
    navegador.find_element(By.NAME, "user.senha").send_keys(senha)
    navegador.find_element(By.CSS_SELECTOR, "input[type='submit']").click()
    wait.until(EC.visibility_of_element_located((By.XPATH, "//*[contains(text(), 'Vínculos Encontrados')]")))
    print("SUCESSO! Login realizado e página de vínculos carregada.")

    # --- 3: SELECIONAR VÍNCULO ---
    print(" Selecionando o Vínculo de Coordenação...")
    vinculo_coordenacao = wait.until(EC.element_to_be_clickable((By.PARTIAL_LINK_TEXT, "COORDENAÇÃO DO PROGRAMA DE PÓS-GRADUAÇÃO")))
    vinculo_coordenacao.click()

    # --- 4: ACESSAR O PORTAL ---
    print(" Acessando o Portal do Coordenador...")
    portal_coordenador = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "a[href*='verMenuStricto.do?portal=programa']")))
    portal_coordenador.click()
    
    wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
    print("... Portal do Coordenador carregado (menu 'Aluno' visível).")

    # --- 5: LISTAR ARQUIVOS ---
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
            
            
            nome_do_aluno = sheet_dados_pessoais['A2'].value      
           
            raw_matricula = sheet_dados_pessoais['B2'].value 
            
            if not raw_matricula:
                print(f"Matrícula do aluno vazia (B2) em '{nome_arquivo}'. Pulando arquivo.")
                global_log_list.append(f"\nERRO: Matrícula do aluno não encontrada (B2) na planilha ({nome_arquivo}).\n\n")
                continue
            
            matricula_do_aluno = str(int(float(str(raw_matricula).strip())))

            print(f"Aluno: {nome_do_aluno} | Matrícula: {matricula_do_aluno}")
            global_log_list.append("\n" + "-"*30 + "\n")
            global_log_list.append(f"Aluno: {nome_do_aluno} (Matrícula: {matricula_do_aluno}) (Arquivo: {nome_arquivo})\n")

            # --- 6: ACHAR ANO/PERÍODO DE INGRESSO ---
            print(" Lendo planilha para encontrar data de ingresso...")
            ano_ingresso = None
            periodo_ingresso = None
            sheet_historico = workbook["Historico"]
            for linha in sheet_historico.iter_rows(min_row=2, values_only=True):
                ano_periodo_raw = linha[3]
                if ano_periodo_raw and str(ano_periodo_raw).strip() != '--':
                    if isinstance(ano_periodo_raw, datetime.datetime):
                        ano_ingresso, mes = str(ano_periodo_raw.year), ano_periodo_raw.month
                        periodo_ingresso = '1' if mes == 1 else '2' if mes == 2 else None
                    else:
                        partes = str(ano_periodo_raw).split('.')
                        ano_ingresso = partes[0]
                        if len(partes) > 1 and partes[1] in ['1', '2']: periodo_ingresso = partes[1]
                    if ano_ingresso and periodo_ingresso:
                        print(f"      -> Data de ingresso encontrada: {ano_ingresso}.{periodo_ingresso}")
                        global_log_list.append(f"\nData de Ingresso detectada: {ano_ingresso}.{periodo_ingresso}\n")
                        break 
            if not ano_ingresso or not periodo_ingresso:
                print(f"      AVISO: Não foi possível determinar o ano/período de ingresso.")
                global_log_list.append("\nAVISO: Data de ingresso não determinada.\n")


            # --- INÍCIO DO FLUXO 2: IMPLANTAR HISTÓRICO ---
            try:
                print(f"\n Iniciando 'Implantação de Histórico'...")
                
                try:
                    wait.until(EC.visibility_of_element_located((By.XPATH, "//span[text()='Aluno']")))
                except TimeoutException:
                    print("      ... Não estava no portal. Forçando recarga ...")
                    if not voltar_ao_portal_coordenador(wait, navegador, "Recuperação Pré-Histórico", URL_PORTAL_COORDENADOR):
                        raise Exception("Falha IRRECUPERÁVEL, não foi possível iniciar Implantação de Histórico.")

                navegar_para_implantar_historico(wait, navegador) 

                # Busca por NOME do aluno
                if not buscar_e_selecionar_discente(wait, navegador, nome_do_aluno, global_log_list, "Implantação de Histórico"):
                    global_log_list.append("\nStatus Final: ERRO (Aluno não encontrado para implantação de histórico).\n\n")
                    continue 
                
                # --- [V20] INÍCIO DA NOVA LÓGICA DE LOTE ---
                
                print(" Lendo aba 'Historico' para coletar disciplinas...")
                lista_disciplinas_planilha = []
                
                for linha_num, linha in enumerate(sheet_historico.iter_rows(min_row=2, values_only=True), start=2):
                    codigo_ufpi, ano_periodo, frequencia, nota, situacao = linha[2:7]
                    
                    if not situacao or str(situacao).strip().upper() not in STATUS_VALIDOS_PARA_IMPLANTAR:
                        continue
                    if codigo_ufpi == "PPGCCDA050":
                        global_log_list.append(f"\n  - {codigo_ufpi}: IGNORADA (Regra de exclusão)\n")
                        continue
                    
                    disciplina_data = {
                        'linha': linha_num,
                        'codigo': codigo_ufpi,
                        'ano_periodo': ano_periodo,
                        'frequencia': frequencia,
                        'nota': nota,
                        'situacao': situacao
                    }
                    lista_disciplinas_planilha.append(disciplina_data)

                print(f"      ... {len(lista_disciplinas_planilha)} disciplinas para processar.")
                
                lista_falhas_passo_1 = []
                disciplinas_adicionadas_passo_1 = set()
                spinner_xpath = "//div[contains(@class, 'ui-ajax-status-block-document') or contains(@class, 'ajax-loading')]"
                
                # Tenta Adicionar Todas (Passo 1)
                print(" Iniciando Passo 1 (Tentativa Rápida)...")
                global_log_list.append("\n--- Início Tentativa 1 ---\n")
                
                instabilidade_detectada = False
                
                for i, disciplina in enumerate(lista_disciplinas_planilha):
                    codigo_ufpi = disciplina['codigo']
                    print(f"   -> (Passo 1) Tentando: {codigo_ufpi} (Linha {disciplina['linha']})")
                    
                    try:          
                        # CÁLCULO DE DATA E PREPARAÇÃO
                        ano_valor, periodo_valor, mes_inicio, mes_final = None, None, None, None
                        situacao_original = str(disciplina['situacao']).strip().upper()
                        situacao_para_implantar = situacao_original
                        ano_periodo = disciplina['ano_periodo']
                        nota = disciplina['nota']
                        frequencia = disciplina['frequencia']

                        is_special_rule = codigo_ufpi in REGRAS_ESPECIAIS_PERIODO
                        
                        # --- REGRA PASSO 1: CUMPRIU/DISPENSADO FORA DAS REGRAS ESPECIAIS ---
                        if situacao_original in ["CUMPRIU", "DISPENSADO"] and not is_special_rule:
                            # Força Ano 1 / Período 1 (Data de Ingresso)
                            ano_valor = str(ano_ingresso)
                            periodo_valor = str(periodo_ingresso)
                            mes_inicio, mes_final = ("Março", "Junho") if periodo_valor == '1' else ("Agosto", "Dezembro") if periodo_valor == '2' else (None, None)
                            
                            # Se for Dispensado, já garante 10/100
                            if situacao_original == "DISPENSADO":
                                situacao_para_implantar = "CUMPRIU"
                                nota = 10.0
                                frequencia = 100
                        else:
                            # Lógica padrão (Planilha ou Regra Especial)
                            if situacao_original == "DISPENSADO":
                                situacao_para_implantar = "CUMPRIU"
                                nota = 10.0
                                frequencia = 100

                            if ano_periodo and str(ano_periodo).strip() != '--':
                                if isinstance(ano_periodo, datetime.datetime):
                                    ano_valor, mes = str(ano_periodo.year), ano_periodo.month
                                    periodo_valor = '1' if mes == 1 else '2' if mes == 2 else None
                                else:
                                    partes = str(ano_periodo).split('.')
                                    ano_valor = partes[0]
                                    if len(partes) > 1 and partes[1] in ['1', '2']: periodo_valor = partes[1]
                            else:
                                if is_special_rule:
                                    termo = REGRAS_ESPECIAIS_PERIODO[codigo_ufpi]
                                    ano_valor, periodo_valor = calcular_termo_aluno(ano_ingresso, periodo_ingresso, termo)
                            
                            mes_inicio, mes_final = ("Março", "Junho") if periodo_valor == '1' else ("Agosto", "Dezembro") if periodo_valor == '2' else (None, None)

                        # ---  TRAVA DE SEGURANÇA DE DATA ---
                        if not ano_valor or not periodo_valor:
                            print(f"      AVISO: {codigo_ufpi} ABORTADA (Sem Ano/Período definido). Evitando sujeira de formulário.")
                            global_log_list.append(f"  - {codigo_ufpi}: IGNORADO (Sem Ano/Período definido)\n")
                            lista_falhas_passo_1.append(disciplina) # Adiciona à lista de falhas para o Passo 2
                            continue
                        
                        wait.until(EC.element_to_be_clickable((By.ID, "form:nomeDisciplina"))).send_keys(Keys.CONTROL, "a", Keys.DELETE)

                        campo_disc = wait.until(EC.element_to_be_clickable((By.ID, "form:nomeDisciplina")))
                        campo_disc.send_keys(codigo_ufpi)
                        try:
                            seletor_sugestao = "//div[@id='ajaxAuto_form:nomeDisciplina']//li[@class='selected']"
                            sugestao_wait = WebDriverWait(navegador, 2)
                            sugestao_wait.until(EC.element_to_be_clickable((By.XPATH, seletor_sugestao))).click()
                        except TimeoutException:
                            print(f"      ERRO: Código '{codigo_ufpi}' não encontrado ou sem sugestão.")
                            global_log_list.append(f"  - {codigo_ufpi}: ERRO (Código não encontrado/sem sugestão)\n")
                            ActionChains(navegador).send_keys(Keys.ESCAPE).perform()
                            lista_falhas_passo_1.append(disciplina)
                            continue
                        
                        if periodo_valor:
                            campo_periodo = wait.until(EC.presence_of_element_located((By.ID, "form:txtPeriodo")))
                            navegador.execute_script(f"arguments[0].value='{periodo_valor}'; arguments[0].dispatchEvent(new Event('change'));", campo_periodo)
                        if ano_valor and mes_inicio and mes_final:
                            Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectAnoInicio")))).select_by_visible_text(ano_valor)
                            Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectMesInicio")))).select_by_visible_text(mes_inicio)
                            Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectAnoFinal")))).select_by_visible_text(ano_valor)
                            Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectMesFinal")))).select_by_visible_text(mes_final)

                        Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectSituacao")))).select_by_visible_text(situacao_para_implantar)
                        
                        # --- LIMPEZA  DOS CAMPOS ---
                        try:
                            limpar_campo_js(navegador, "form:media") # Limpa com JS
                            if nota is not None:
                                campo_nota = navegador.find_element(By.ID, "form:media")
                                campo_nota.send_keys(Keys.CONTROL, "a", Keys.DELETE)
                                navegador.execute_script(f"arguments[0].value='{str(nota).replace('.', ',')}';", campo_nota)
                        except NoSuchElementException: pass
                        
                        try:
                            limpar_campo_js(navegador, "form:freqAluno") # Limpa com JS
                            if frequencia is not None:
                                campo_frequencia = navegador.find_element(By.ID, "form:freqAluno")
                                campo_frequencia.send_keys(Keys.CONTROL, "a", Keys.DELETE)
                                navegador.execute_script(f"arguments[0].value='{str(int(float(str(frequencia))))}';", campo_frequencia)
                        except NoSuchElementException: pass
                       

                        #  Clica em Adicionar
                        navegador.find_element(By.ID, "form:adicionar").click()
                        
                        try:
                            WebDriverWait(navegador, 3).until(EC.visibility_of_element_located((By.XPATH, spinner_xpath)))
                            long_wait.until(EC.invisibility_of_element_located((By.XPATH, spinner_xpath)))
                            time.sleep(1) # Estabilização
                        except TimeoutException:
                            pass

                        #  VERIFICAÇÃO SIMPLES
                        try:
                            painel_erros = navegador.find_element(By.ID, "painel-erros")
                            texto_erro = painel_erros.text
                            if "já pagou ou está matriculado" in texto_erro:
                                print(f"      AVISO: {codigo_ufpi} já cadastrada/matriculado.")
                                global_log_list.append(f"  - {codigo_ufpi}: ERRO (Já cadastrada/matriculado)\n")
                            else:
                                print(f"      ERRO: Painel de erro detectado para {codigo_ufpi}.")
                                global_log_list.append(f"  - {codigo_ufpi}: FALHA (Passo 1)\n")
                                lista_falhas_passo_1.append(disciplina)
                        except NoSuchElementException:
                            print(f"      SUCESSO: {codigo_ufpi} adicionado (Passo 1).")
                            global_log_list.append(f"  - {codigo_ufpi}: SUCESSO (Passo 1)\n")
                            disciplinas_adicionadas_passo_1.add(codigo_ufpi)
                            pass 
                    
                    except (StaleElementReferenceException, ElementClickInterceptedException, TimeoutException) as e_instabilidade:
                        print(f"      AVISO: Instabilidade detectada ({e_instabilidade.__class__.__name__}) ao processar {codigo_ufpi}.")
                        global_log_list.append(f"  - {codigo_ufpi}: ERRO (Instabilidade no Passo 1)\n")
                        instabilidade_detectada = True
                        lista_falhas_passo_1.extend(lista_disciplinas_planilha[i:])
                        print(f"      ... Abortando Passo 1. {len(lista_falhas_passo_1)} disciplinas movidas para o Passo 2.")
                        break 
                    
                    except Exception as e_disciplina:
                        print(f"      ERRO INESPERADO: Falha no processamento da disciplina {codigo_ufpi}: {e_disciplina}")
                        global_log_list.append(f"  - {codigo_ufpi}: FALHA (Inesperada no Passo 1)\n")
                        lista_falhas_passo_1.append(disciplina)
                
                global_log_list.append("--- Fim Tentativa 1 ---\n")
                
                # Retentativa (Passo 2)
                print(f" Iniciando Passo 2 (Retentativa) para {len(lista_falhas_passo_1)} disciplinas...")
                global_log_list.append("\n--- Início Tentativa 2 ---\n")

                if not lista_falhas_passo_1:
                    print("      ... Nenhuma falha no Passo 1. Pulando retentativa.")
                else:
                    if instabilidade_detectada:
                        print("      ... Instabilidade detectada. Recarregando a página antes do Passo 2...")
                        navegador.refresh()
                        wait.until(EC.element_to_be_clickable((By.ID, "form:nomeDisciplina")))
                        print("      ... Página recarregada.")
                    
                    for disciplina in lista_falhas_passo_1:
                        codigo_ufpi = disciplina['codigo']
                        print(f"   -> (Passo 2) Tentando: {codigo_ufpi} (Linha {disciplina['linha']})")
                        
                        try:
                            # REPETE O MESMO CÁLCULO
                            ano_valor, periodo_valor, mes_inicio, mes_final = None, None, None, None
                            situacao_original = str(disciplina['situacao']).strip().upper()
                            situacao_para_implantar = situacao_original
                            ano_periodo = disciplina['ano_periodo']
                            nota = disciplina['nota']
                            frequencia = disciplina['frequencia']

                            is_special_rule = codigo_ufpi in REGRAS_ESPECIAIS_PERIODO

                            # --- REGRA PASSO 2: CUMPRIU/DISPENSADO FORA DAS REGRAS ---
                            if situacao_original in ["CUMPRIU", "DISPENSADO"] and not is_special_rule:
                                
                                ano_valor = str(ano_ingresso)
                                periodo_valor = str(periodo_ingresso)
                                mes_inicio, mes_final = ("Março", "Junho") if periodo_valor == '1' else ("Agosto", "Dezembro") if periodo_valor == '2' else (None, None)
                                
                               
                                nota = 10.0
                                frequencia = 100
                                situacao_para_implantar = "CUMPRIU"
                            else:
                                
                                if situacao_original == "DISPENSADO":
                                    situacao_para_implantar = "CUMPRIU"
                                    nota = 10.0
                                    frequencia = 100
                                
                                # --- REGRA CUMPRIU QUE ESTÁ NAS REGRAS ESPECIAIS (OU COMUM) ---
                                
                                if situacao_original == "CUMPRIU":
                                    if not disciplina['ano_periodo'] or str(disciplina['ano_periodo']).strip() == '--' or str(disciplina['ano_periodo']).strip() == 'None':
                                        if is_special_rule:
                                            
                                            termo = REGRAS_ESPECIAIS_PERIODO[codigo_ufpi]
                                            ano_valor, periodo_valor = calcular_termo_aluno(ano_ingresso, periodo_ingresso, termo)
                                        else:
                                            
                                            ano_valor = str(ano_ingresso)
                                            periodo_valor = str(periodo_ingresso)
                                        mes_inicio, mes_final = ("Março", "Junho") if periodo_valor == '1' else ("Agosto", "Dezembro") if periodo_valor == '2' else (None, None)
                                    else:
                                       
                                        if isinstance(disciplina['ano_periodo'], datetime.datetime):
                                            ano_valor, mes = str(disciplina['ano_periodo'].year), disciplina['ano_periodo'].month
                                            periodo_valor = '1' if mes == 1 else '2' if mes == 2 else None
                                        else:
                                            partes = str(disciplina['ano_periodo']).split('.')
                                            ano_valor = partes[0]
                                            if len(partes) > 1 and partes[1] in ['1', '2']: periodo_valor = partes[1]
                                        mes_inicio, mes_final = ("Março", "Junho") if periodo_valor == '1' else ("Agosto", "Dezembro") if periodo_valor == '2' else (None, None)
                                else:
                                    
                                    if ano_periodo and str(ano_periodo).strip() != '--':
                                        if isinstance(ano_periodo, datetime.datetime):
                                            ano_valor, mes = str(ano_periodo.year), ano_periodo.month
                                            periodo_valor = '1' if mes == 1 else '2' if mes == 2 else None
                                        else:
                                            partes = str(ano_periodo).split('.')
                                            ano_valor = partes[0]
                                            if len(partes) > 1 and partes[1] in ['1', '2']: periodo_valor = partes[1]
                                    else:
                                        if is_special_rule:
                                            termo = REGRAS_ESPECIAIS_PERIODO[codigo_ufpi]
                                            ano_valor, periodo_valor = calcular_termo_aluno(ano_ingresso, periodo_ingresso, termo)
                                    mes_inicio, mes_final = ("Março", "Junho") if periodo_valor == '1' else ("Agosto", "Dezembro") if periodo_valor == '2' else (None, None)


                            # --- TRAVA ---
                            if not ano_valor or not periodo_valor:
                                print(f"      AVISO: Ignorando {codigo_ufpi} (Passo 2) pois ainda não possui Ano/Período.")
                                global_log_list.append(f"  - {codigo_ufpi}: IGNORADO (Sem Ano/Período definido - Passo 2)\n")
                                continue
                        

                            wait.until(EC.element_to_be_clickable((By.ID, "form:nomeDisciplina"))).send_keys(Keys.CONTROL, "a", Keys.DELETE)

                            campo_disc = wait.until(EC.element_to_be_clickable((By.ID, "form:nomeDisciplina")))
                            campo_disc.send_keys(codigo_ufpi)
                            try:
                                seletor_sugestao = "//div[@id='ajaxAuto_form:nomeDisciplina']//li[@class='selected']"
                                sugestao_wait = WebDriverWait(navegador, 2)
                                sugestao_wait.until(EC.element_to_be_clickable((By.XPATH, seletor_sugestao))).click()
                            except TimeoutException:
                                print(f"      ERRO: Código '{codigo_ufpi}' não encontrado ou sem sugestão (Passo 2).")
                                global_log_list.append(f"  - {codigo_ufpi}: ERRO (Código não encontrado/sem sugestão)\n")
                                ActionChains(navegador).send_keys(Keys.ESCAPE).perform()
                                continue
                            
                            if periodo_valor:
                                campo_periodo = wait.until(EC.presence_of_element_located((By.ID, "form:txtPeriodo")))
                                navegador.execute_script(f"arguments[0].value='{periodo_valor}'; arguments[0].dispatchEvent(new Event('change'));", campo_periodo)
                            if ano_valor and mes_inicio and mes_final:
                                Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectAnoInicio")))).select_by_visible_text(ano_valor)
                                Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectMesInicio")))).select_by_visible_text(mes_inicio)
                                Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectAnoFinal")))).select_by_visible_text(ano_valor)
                                Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectMesFinal")))).select_by_visible_text(mes_final)

                            Select(wait.until(EC.element_to_be_clickable((By.ID, "form:selectSituacao")))).select_by_visible_text(situacao_para_implantar)
                            
                            # --- LIMPEZA E PREENCHIMENTO ---
                            try:
                                limpar_campo_js(navegador, "form:media")
                                if nota is not None:
                                    campo_nota = navegador.find_element(By.ID, "form:media")
                                    campo_nota.send_keys(Keys.CONTROL, "a", Keys.DELETE)
                                    navegador.execute_script(f"arguments[0].value='{str(nota).replace('.', ',')}';", campo_nota)
                            except NoSuchElementException: pass
                            
                            try:
                                limpar_campo_js(navegador, "form:freqAluno")
                                if frequencia is not None:
                                    campo_frequencia = navegador.find_element(By.ID, "form:freqAluno")
                                    campo_frequencia.send_keys(Keys.CONTROL, "a", Keys.DELETE)
                                    navegador.execute_script(f"arguments[0].value='{str(int(float(str(frequencia))))}';", campo_frequencia)
                            except NoSuchElementException: pass
                            
                            # 4. Clica em Adicionar
                            navegador.find_element(By.ID, "form:adicionar").click()
                            
                            try:
                                WebDriverWait(navegador, 3).until(EC.visibility_of_element_located((By.XPATH, spinner_xpath)))
                                long_wait.until(EC.invisibility_of_element_located((By.XPATH, spinner_xpath)))
                                time.sleep(1) # Estabilização
                            except TimeoutException:
                                pass

                            try:
                                painel_erros = navegador.find_element(By.ID, "painel-erros")
                                texto_erro = painel_erros.text
                                if "já pagou ou está matriculado" in texto_erro:
                                    print(f"      AVISO: {codigo_ufpi} já cadastrada/matriculado.")
                                    global_log_list.append(f"  - {codigo_ufpi}: ERRO (Já cadastrada/matriculado)\n")
                                else:
                                    print(f"      ERRO: Painel de erro detectado para {codigo_ufpi} (Passo 2).")
                                    global_log_list.append(f"  - {codigo_ufpi}: FALHA (Passo 2)\n")
                            except NoSuchElementException:
                                print(f"      SUCESSO: {codigo_ufpi} adicionado (Passo 2).")
                                global_log_list.append(f"  - {codigo_ufpi}: SUCESSO (Passo 2)\n")
                                pass 
                        
                        except (StaleElementReferenceException, ElementClickInterceptedException, TimeoutException) as e_instabilidade:
                            print(f"      AVISO: Instabilidade detectada ({e_instabilidade.__class__.__name__}) ao processar {codigo_ufpi} (Passo 2).")
                            global_log_list.append(f"  - {codigo_ufpi}: ERRO (Instabilidade no Passo 2)\n")
                            ActionChains(navegador).send_keys(Keys.ESCAPE).perform() # Limpa pop-ups
                            continue 
                        
                        except Exception as e_disciplina:
                            print(f"      ERRO INESPERADO: Falha no processamento da disciplina {codigo_ufpi} (Passo 2): {e_disciplina}")
                            global_log_list.append(f"  - {codigo_ufpi}: FALHA (Inesperada no Passo 2)\n")
                            continue
                
                global_log_list.append("--- Fim Tentativa 2 ---\n")
                
                #  Clicar em Avançar
                print(" Todas as disciplinas foram processadas. Clicando em 'Avançar'.")
                
                disciplinas_implantadas_count = len(get_codigos_da_tabela(navegador))
                print(f"      ... Total de {disciplinas_implantadas_count} matrículas na lista para submeter.")
                
                wait.until(EC.element_to_be_clickable((By.ID, "submeterDados"))).click()
                
                if disciplinas_implantadas_count == 0:
                    try:
                        erro_nenhuma_matricula = wait.until(EC.visibility_of_element_located(
                            (By.XPATH, "//*[contains(text(), 'É necessário adicionar pelo menos uma matrícula')]")
                        ))
                        if erro_nenhuma_matricula.is_displayed():
                            print("      AVISO: Nenhuma disciplina foi adicionada. Voltando ao portal.")
                            global_log_list.append("\nStatus Final: ERRO (Nenhuma disciplina foi implantada).\n\n")
                            if not voltar_ao_portal_coordenador(wait, navegador, "Nenhuma Disciplina", URL_PORTAL_COORDENADOR):
                                raise Exception("Falha IRRECUPERÁVEL ao tentar voltar ao portal.")
                            continue # Pula para o próximo aluno
                    except TimeoutException:
                        print("      ... AVISO: Contagem de disciplinas falhou (deu 0), mas não houve erro 'nenhuma matrícula'. Prosseguindo...")
                        pass
                
                print(" Confirmando a operação com a senha...")
                campo_confirmar_senha = wait.until(EC.element_to_be_clickable((By.XPATH, "//input[@type='password']")))
                campo_confirmar_senha.send_keys(senha)
                navegador.find_element(By.XPATH, "//input[@value='Cadastrar']").click()

                wait.until(EC.visibility_of_element_located((By.XPATH, "//*[contains(text(), 'realizada com sucesso')]")))
                print(f"SUCESSO! Histórico do aluno '{nome_do_aluno}' implantado.")
                global_log_list.append("\nStatus Final: IMPLANTAÇÃO REALIZADA COM SUCESSO.\n\n")

            except Exception as e_nav_hist:
                print(f"Erro grave no fluxo 'Implantação de Histórico': {e_nav_hist}")
                global_log_list.append(f"\nImplantação de Histórico: ERRO GRAVE NA NAVEGAÇÃO ({e_nav_hist})\n")
                if not voltar_ao_portal_coordenador(wait, navegador, "Falha Grave Histórico", URL_PORTAL_COORDENADOR):
                    raise Exception("Falha IRRECUPERÁVEL, saindo do loop do aluno.")

            # --- FIM DO FLUXO 2 ---

            if idx < qtd:
                print(f" Preparando para o próximo aluno (Arquivo: {arquivos_excel[idx]})...")
            else:
                print(" Todos os alunos foram processados.")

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