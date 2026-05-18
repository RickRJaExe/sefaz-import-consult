# Sistema Consulta DAI / DI / DUIMP – SEFAZ/AM

Aplicação desktop desenvolvida em Python para automação de consultas de documentos de importação integradas à API da SEFAZ/AM utilizando autenticação via certificado digital ICP-Brasil.

---

# Funcionalidades

- Consulta DAI
- Consulta DI
- Consulta DUIMP
- Consulta em massa
- Exportação Excel
- Integração com certificados digitais Windows
- Autenticação mTLS
- Interface gráfica desktop moderna
- Geração automática de relatórios

---

# Tecnologias Utilizadas

- Python
- CustomTkinter
- Pandas
- OpenPyXL
- Requests
- WinHTTP
- Windows Certificate Store
- PyInstaller

---

# Integração API

O sistema realiza integração com a API oficial da SEFAZ/AM para consulta de documentos de importação.

## Swagger Oficial

https://sistemas.sefaz.am.gov.br/dfe-api/swagger-ui/index.html?urls.primaryName=GDDI%20-%20Importa%C3%A7%C3%A3o%20de%20Documentos#/documentoimportacao/consultarDocumentoImportacaoUsingPOST

---

# Autenticação

A autenticação é realizada utilizando:

- Certificado Digital ICP-Brasil
- Windows Certificate Store
- mTLS (Mutual TLS)

Sem necessidade de utilização de arquivos `.pfx`.

---

# Estrutura dos Documentos

## DAI / DI

Exemplo:

25/2715899-3

A DAI utiliza a mesma numeração base da DI.

---

## DUIMP

Formato correto:

26BR0000621376-7

---

# Funcionalidades da Interface

- Seleção automática de certificados instalados
- Consulta unitária
- Consulta em lote
- Tabela dinâmica
- Atualização visual em tempo real
- Exportação Excel automatizada

---

# Segurança

- Autenticação via certificado ICP-Brasil
- Não armazena senhas
- Não exporta certificados
- Integração segura TLS

---

# Requisitos

- Windows 10 ou superior
- Certificado ICP-Brasil válido instalado
- Python 3.11+

---

# Desenvolvido por

Ricardo Junior Azevedo da Silva  
TI – Braxcom

Em conjunto com:

Marcios Campos  
Diretor de Operações – Braxcom

---

# Participação no Desenvolvimento

## Ricardo Junior Azevedo da Silva

- Desenvolvimento da aplicação
- Arquitetura do sistema
- Interface gráfica
- Integração Windows
- Exportação Excel
- Empacotamento do executável
- Integração API

## Marcios Campos

- Idealização operacional
- Estrutura funcional
- Definição do fluxo operacional
- Análise da API
- Validação funcional
- Direcionamento estratégico da solução

---

# Observação

Versão pública destinada apenas para fins educacionais e de portfólio.

Informações sensíveis e dados internos foram removidos.