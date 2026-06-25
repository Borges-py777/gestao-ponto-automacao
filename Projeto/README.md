# 📊 Gestão de Ponto — Automação de Relatórios

> Sistema Python para automação de apuração de ponto, geração e envio de relatórios
> semanais de divergências e faltas por e-mail, com dashboard interativo de acompanhamento.

<p align="left">
  <img src="https://img.shields.io/badge/Python-3.11+-3776AB?style=for-the-badge&logo=python&logoColor=white"/>
  <img src="https://img.shields.io/badge/SQLite-003B57?style=for-the-badge&logo=sqlite&logoColor=white"/>
  <img src="https://img.shields.io/badge/Streamlit-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white"/>
  <img src="https://img.shields.io/badge/Status-Em%20Desenvolvimento-yellow?style=for-the-badge"/>
</p>

---

## 🎯 Objetivo

Automatizar o processo de apuração e comunicação de ponto de colaboradores em múltiplas
filiais, eliminando o trabalho manual de geração e envio de relatórios semanais.
O sistema identifica divergências e ausências, gera relatórios HTML formatados e os
envia automaticamente por e-mail aos gestores responsáveis de cada unidade.

---

## ✨ Funcionalidades

- 📧 **Envio automático de e-mails** com relatórios formatados em HTML responsivo
- 📊 **Relatório de Divergências** — identifica e consolida inconsistências de registro por filial
- 🗓️ **Relatório de Faltas** — apura e comunica ausências por filial e período
- 🗄️ **Banco de dados SQLite** como fonte única de verdade (substituiu JSON)
- 🖥️ **Dashboard interativo** com Streamlit — KPIs, filtros por filial e período, abas por módulo
- 📁 **Exportação para Power BI** via script dedicado
- 🔄 **Backup automático** diário do banco de dados
- ⚡ **Modo headless** para agendamento via Task Scheduler / cron (`--auto-semanal`, `--auto-faltas`)
- 📦 **Empacotamento em `.exe`** via PyInstaller para distribuição sem Python instalado

---

## 🛠️ Tecnologias Utilizadas

| Tecnologia | Versão | Uso |
|---|---|---|
| Python | 3.11+ | Linguagem principal |
| SQLite | — | Banco de dados local |
| Streamlit | latest | Dashboard interativo |
| smtplib / email | stdlib | Envio de e-mails SMTP |
| python-dotenv | latest | Gestão de variáveis de ambiente |
| openpyxl / pandas | latest | Manipulação de planilhas |
| PyInstaller | latest | Empacotamento do executável |

---

## 📁 Estrutura do Projeto

```
gestao-ponto-automacao/
│
├── Assets/                        # Recursos estáticos (logo, imagens)
│   └── logo.png
│
├── Dashboards/                    # Dashboard interativo
│   └── dashboard_semanal.py       # Streamlit — KPIs, filtros, abas
│
├── Data/                          # Camada de dados (não versionada)
│   ├── .gitkeep                   # Mantém a pasta no repositório
│   ├── exportar_powerbi.py        # Script de exportação para Power BI
│   └── sample/                    # Dados fictícios para demonstração
│       └── gestao_ponto_sample.db
│
├── Envio/                         # Módulos de geração e envio de relatórios
│   ├── envio_faltas.py            # Relatório e envio de faltas
│   └── envio_semanal.py           # Relatório e envio de divergências semanais
│
├── Projeto/                       # Ponto de entrada do sistema
│   └── envio_menu.py              # Menu principal + modo headless (CLI)
│
├── Utils/                         # Utilitários compartilhados
│   ├── db_manager.py              # CRUD e queries no banco SQLite
│   └── utils.py                   # Funções auxiliares (datas, formatação)
│
├── scripts/                       # Scripts de suporte ao desenvolvimento
│   └── gerar_dados_ficticios.py   # Popula o banco de demo com dados fake
│
├── .env.example                   # Modelo de configuração (sem valores reais)
├── .gitignore                     # Proteção de arquivos sensíveis
├── requirements.txt               # Dependências do projeto
└── README.md                      # Este arquivo
```

---

## 🚀 Como Instalar

### Pré-requisitos

- Python 3.11 ou superior
- Git

### Passo a passo

```bash
# 1. Clone o repositório
git clone https://github.com/seu-usuario/gestao-ponto-automacao.git
cd gestao-ponto-automacao

# 2. Crie e ative o ambiente virtual
python -m venv venv

# Windows
venv\Scripts\activate

# Linux / macOS
source venv/bin/activate

# 3. Instale as dependências
pip install -r requirements.txt

# 4. Configure as variáveis de ambiente
cp .env.example .env
# Edite o arquivo .env com suas credenciais reais

# 5. Gere o banco de dados de demonstração
python scripts/gerar_dados_ficticios.py
```

---

## ▶️ Como Executar

### Menu interativo (uso normal)

```bash
python Projeto/envio_menu.py
```

### Modo headless — agendável via Task Scheduler ou cron

```bash
# Envio semanal de divergências
python Projeto/envio_menu.py --auto-semanal

# Envio de relatório de faltas
python Projeto/envio_menu.py --auto-faltas

# Simulação sem envio real (dry run)
python Projeto/envio_menu.py --dry-run-semanal
```

### Dashboard interativo

```bash
streamlit run Dashboards/dashboard_semanal.py
```

---

## ⚙️ Configuração do `.env`

Copie `.env.example` para `.env` e preencha:

```dotenv
SMTP_REMETENTE=seuemail@dominio.com.br
SMTP_SENHA=xxxx xxxx xxxx xxxx   # Senha de App do Gmail
SMTP_HOST=smtp.gmail.com
SMTP_PORT=465
NOME_EMPRESA=Nome da Empresa
DIAS_LIMITE_REENVIO=3
MAX_TENTATIVAS=2
```

> **Como gerar a Senha de App do Gmail:**
> Conta Google → Segurança → Verificação em 2 etapas → Senhas de app

---

## 🔮 Melhorias Futuras

- [ ] Agendamento nativo com `APScheduler` (sem dependência de Task Scheduler)
- [ ] Autenticação no dashboard com `streamlit-authenticator`
- [ ] Exportação de relatórios em PDF
- [ ] Testes unitários com `pytest` (meta: cobertura > 80%)
- [ ] CI/CD com GitHub Actions (lint + testes automáticos no push)
- [ ] Containerização com Docker para facilitar deploy
- [ ] Integração com API de ponto eletrônico
- [ ] Notificações via WhatsApp (Twilio / Z-API)

---

## 👨‍💻 Autor

**Lucas** — *LuCa$*

[![GitHub](https://img.shields.io/badge/GitHub-seu--usuario-181717?style=flat&logo=github)](https://github.com/seu-usuario)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-seu--perfil-0A66C2?style=flat&logo=linkedin)](https://linkedin.com/in/seu-perfil)

---

## 📄 Licença

Este projeto está sob a licença MIT. Veja o arquivo [LICENSE](LICENSE) para detalhes.

> ⚠️ Os dados utilizados neste repositório são **fictícios**, gerados para fins de demonstração.
> Nenhum dado real de colaboradores ou da empresa está presente neste repositório.
