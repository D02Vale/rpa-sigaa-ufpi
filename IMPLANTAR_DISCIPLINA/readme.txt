# Integração de Sistemas Legados via RPA (Caso SIGAA/UFPI)

Este repositório contém o código-fonte desenvolvido para o Trabalho de Conclusão de Curso:
**"Integração de Sistemas Legados através de Automação de Interface: Um Estudo de Caso no SIGAA"**.

O projeto consiste em uma arquitetura de integração que utiliza **n8n** para extração de dados de PDFs e **Python/Selenium** para automação da inserção desses dados no sistema acadêmico (SIGAA).

## 📂 Estrutura do Projeto

- `IMPLANTAR_DISCIPLINA.py`: Robô responsável pela matrícula de alunos (Lógica de cálculo de semestres).
- `APROVEITAMENTO_CREDITO.py`: Robô responsável pela inserção de créditos (Lógica de injeção de JavaScript).
- `fluxo_n8n.json`: Arquivo de exportação do workflow de ETL do n8n.
- `planilhas/`: Diretório para os arquivos `.xlsx` gerados pelo n8n (input dos robôs).
- `logs/`: Diretório onde os registros de execução serão salvos.

## 🛠 Pré-requisitos

- Python 3.12+
- Google Chrome instalado
- Acesso à internet (para baixar o ChromeDriver automaticamente)

## 🚀 Instalação e Configuração

Siga os passos abaixo para configurar o ambiente de desenvolvimento:


#Passo1
cd /caminho/completo/para/sua/pasta/


#Passo 2: Crie o Ambiente Virtual
Isso criará uma nova pasta chamada `.venv` dentro do seu diretório atual.

python3 -m venv .venv


#Passo 3: Ative o Ambiente Virtual
Você verá o nome `(.venv)` aparecer no início do seu prompt do terminal, indicando que ele está ativo.

source .venv/bin/activate


#Passo 4: Instale todas as dependências
Com o ambiente ativo, execute este único comando para instalar tudo o que o robô precisa:

pip install selenium webdriver-manager python-dotenv openpyxl
```

#Passo 5: Teste a execução
(Opcional) Rode o robô para confirmar que tudo foi instalado.


#Passo 6: Desative o ambiente (quando terminar)
Quando quiser sair do `venv`, basta digitar:


deactivate

