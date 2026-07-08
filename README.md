#Excel_Access_Importer

>>> Visão Geral

Aplicação desenvolvida em Python para automatizar a importação e sincronização de registros entre planilhas Microsoft Excel e um banco de dados Microsoft Access.
O sistema foi desenvolvido para reduzir tarefas manuais de conferência, identificando automaticamente registros já existentes, atualizando informações conforme regras de negócio e inserindo novos registros quando necessário.
________________________________________
Principais Funcionalidades
•	Interface gráfica desenvolvida em Tkinter 
•	Seleção dinâmica do banco Access 
•	Seleção de arquivos Excel 
•	Leitura de múltiplas abas 
•	Geração automática de chaves de identificação 
•	Verificação da existência de registros 
•	Atualização automática de registros conforme regras de negócio 
•	Inclusão de novos registros 
•	Atualização da planilha com o resultado da análise 
•	Sistema de logs em tempo real 
•	Tratamento de datas 
•	Tratamento de erros 
________________________________________
Tecnologias
•	Python 3 
•	Pandas 
•	OpenPyXL 
•	Tkinter 
•	PyWin32 
•	Microsoft Access 
________________________________________
Como funciona
O sistema realiza o seguinte processo:
1.	O usuário seleciona um banco Microsoft Access. 
2.	Seleciona uma planilha Excel. 
3.	Escolhe a aba que será analisada. 
4.	O programa cria uma chave única para cada registro. 
5.	Consulta o banco Access. 
6.	Identifica registros existentes. 
7.	Marca registros que necessitam acompanhamento. 
8.	Atualiza o banco conforme confirmação do usuário. 
9.	Insere registros inexistentes. 
10.	Atualiza a planilha Excel com os resultados. 
________________________________________
Estrutura do Projeto
src/
    Código-fonte da aplicação

examples/
    Banco Access e planilha de exemplo

________________________________________
Possíveis Melhorias Futuras
•	Exportação de logs para arquivo 
•	Configuração via arquivo JSON 
•	Banco de dados SQL Server 
•	Barra de progresso 
•	Interface mais moderna (CustomTkinter) 
•	Geração automática de relatórios 
•	Executável (.exe)


## Requisitos

- Windows 10 ou superior
- Microsoft Access instalado (ou Access Database Engine)
- Python 3.11 ou superior

Bibliotecas Python:

- pandas
- openpyxl
- pywin32
