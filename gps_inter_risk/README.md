# GPS - Gerador de Propostas de Seguros

Sistema web interno para automação de processos de uma corretora de seguros, desenvolvido em Flask. O GPS centraliza a geração de propostas, envio automatizado de e-mails para seguradoras, criação de apresentações e gestão de notas de débito.

## Funcionalidades

- **Gerador de Propostas**: cria documentos `.docx` de propostas de seguro a partir de templates, preenchendo automaticamente dados do segurado, coberturas, prêmios e condições
- **Envio Automatizado de E-mails**: dispara e-mails via Outlook (COM/Win32) para listas segmentadas de seguradoras, organizadas por ramo (Financial Lines, Aviation, Marine, Portos, Ramos Elementares, NPS)
- **Criador de Apresentações**: gera slides `.pptx` profissionais para apresentação de propostas a clientes
- **Notas de Débito**: processa e envia notas de débito para produtores e parceiros
- **Dashboard Power BI**: integração com painel de resseguros

## Tecnologias Utilizadas

| Tecnologia | Uso |
|---|---|
| **Python 3.10+** | Linguagem principal |
| **Flask** | Framework web |
| **python-docx** | Geração de documentos Word |
| **python-pptx** | Geração de apresentações PowerPoint |
| **pandas / openpyxl / xlrd** | Leitura e manipulação de planilhas Excel |
| **pywin32** | Integração com Microsoft Outlook via COM |
| **Jinja2** | Templates HTML |
| **python-dotenv** | Gerenciamento de variáveis de ambiente |
| **lxml** | Parsing XML para manipulação avançada de documentos |

## Instalacao e Execucao

### Pre-requisitos

- Python 3.10 ou superior
- Microsoft Outlook instalado e configurado (para funcionalidades de e-mail)
- Sistema operacional Windows (necessario para integracao COM com Outlook)

### Passo a passo

1. Clone o repositorio:

```bash
git clone https://github.com/seu-usuario/gps-gerador-propostas.git
cd gps-gerador-propostas
```

2. Crie e ative o ambiente virtual:

```bash
python -m venv .venv
.venv\Scripts\activate
```

3. Instale as dependencias:

```bash
pip install -r requirements.txt
```

4. Configure as variaveis de ambiente:

```bash
cp .env.example .env
# Edite o arquivo .env com seus valores reais
```

5. Inicie o servidor:

```bash
python main.py
```

6. Acesse no navegador:

```
http://127.0.0.1:5001
```

## Estrutura do Projeto

```
gps-gerador-propostas/
├── main.py                          # Ponto de entrada da aplicação
├── requirements.txt                 # Dependências Python
├── .env.example                     # Template de variáveis de ambiente
├── .gitignore                       # Arquivos ignorados pelo Git
├── iniciar_servidor.bat             # Script para iniciar no Windows
│
├── gps_inter_risk/                  # Pacote principal da aplicação
│   ├── __init__.py                  # Factory do app Flask + registro de blueprints
│   ├── config.py                    # Configurações (carrega do .env)
│   ├── funcoes_auxiliares.py        # Utilitários (formatação, Outlook, parsing de docs)
│   │
│   ├── blueprints/                  # Rotas organizadas por funcionalidade
│   │   ├── main.py                  # Página inicial
│   │   ├── gerador_proposta.py      # Geração de propostas .docx
│   │   ├── criador_ppt.py           # Geração de apresentações .pptx
│   │   ├── notas_debito.py          # Notas de débito
│   │   ├── power_bi.py              # Dashboard Power BI
│   │   ├── email_financial.py       # E-mails Financial Lines (D&O, E&O, Cyber, Garantia)
│   │   ├── email_aviation_retail.py # E-mails Aviation Retail
│   │   ├── email_aviation_resseguros.py # E-mails Aviation Resseguros
│   │   ├── email_ramos.py           # E-mails Ramos Elementares (RC, Property)
│   │   ├── email_marine.py          # E-mails Marine
│   │   ├── email_portos.py          # E-mails Portos
│   │   ├── email_nps.py             # E-mails NPS (Pesquisa de Satisfação)
│   │   └── email_financeiro.py      # E-mails Financeiro (produtores)
│   │
│   ├── data/                        # Dados de contatos das seguradoras
│   │   ├── *_exemplo.json           # Datasets fictícios para demonstração
│   │   └── *.json                   # Dados reais (não versionados - ver .gitignore)
│   │
│   ├── modelos/                     # Templates de documentos Word (.docx)
│   ├── templates/                   # Templates HTML (Jinja2)
│   └── static/                      # Arquivos estáticos (CSS, imagens)
│
├── tests/                           # Testes automatizados
└── migrations/                      # Migrações de banco de dados
```

## Sobre os Dados

Este projeto foi desenvolvido com dados reais de uma corretora de seguros brasileira. Por questoes de confidencialidade e conformidade com a LGPD, **todos os dados foram anonimizados** antes da publicacao neste repositorio.

Os arquivos de dados reais (contatos de seguradoras, listas de produtores, etc.) **nao estao incluidos** no repositorio e sao carregados via arquivos JSON locais.

Para fins de demonstracao, datasets de exemplo com dados 100% ficticios estao disponiveis na pasta `gps_inter_risk/data/` (arquivos com sufixo `_exemplo.json`). Esses arquivos mantem a mesma estrutura dos dados reais e podem ser usados para entender o funcionamento do sistema.

### Arquivos de exemplo disponíveis

| Arquivo | Descricao |
|---|---|
| `financial_exemplo.json` | Contatos de seguradoras para D&O, E&O, Cyber e Garantia |
| `aviation_resseguros_exemplo.json` | Contatos de resseguradoras de aviacao |
| `aviation_retail_exemplo.json` | Contatos de seguradoras de aviacao (varejo) |
| `marine_exemplo.json` | Contatos de seguradoras maritimas |
| `portos_exemplo.json` | Contatos de seguradoras para operadores portuarios |
| `nps_exemplo.json` | Contatos para pesquisa de satisfacao (NPS) |
| `ramos_elementares_exemplo.json` | Contatos para RC e Property |
| `produtores_financeiro_exemplo.json` | Lista de produtores/parceiros |

## Configuracao do Ambiente

Todas as configuracoes sensiveis sao gerenciadas via variaveis de ambiente (`.env`). Consulte o arquivo `.env.example` para ver quais variaveis precisam ser configuradas.

Variaveis principais:

| Variavel | Descricao |
|---|---|
| `DIR_FINANCEIRO` | Caminho da pasta com arquivos financeiros |
| `CC_PADRAO_PPT` | E-mail de CC padrao no criador de apresentacoes |
| `AZURE_CLIENT_ID` | Client ID do Azure AD (opcional - Graph API) |
| `CC_PADRAO_NPS` | E-mail de CC para pesquisas NPS |
| `CC_PADRAO_FINANCEIRO` | E-mail de CC para e-mails financeiros |

## Licenca

Projeto de uso interno. Codigo-fonte disponibilizado para fins de portfolio e demonstracao.
