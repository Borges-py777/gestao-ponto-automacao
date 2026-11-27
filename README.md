# 📊 Gestão de Ponto — Automação de Relatórios

> Sistema Python em produção que apura divergências, faltas e banco de horas de uma rede de
> ~95 filiais a partir de exports do ERP Protheus/TOTVS, envia os relatórios por e-mail aos
> gestores de cada unidade e acompanha tudo em um dashboard Streamlit com login.

<p align="left">
  <img src="https://img.shields.io/badge/Python-3.11+-3776AB?style=for-the-badge&logo=python&logoColor=white"/>
  <img src="https://img.shields.io/badge/PostgreSQL-Supabase-3ECF8E?style=for-the-badge&logo=supabase&logoColor=white"/>
  <img src="https://img.shields.io/badge/Streamlit-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white"/>
  <img src="https://img.shields.io/badge/n8n-EA4B71?style=for-the-badge&logo=n8n&logoColor=white"/>
  <img src="https://img.shields.io/badge/GitHub%20Actions-2088FF?style=for-the-badge&logo=githubactions&logoColor=white"/>
  <img src="https://img.shields.io/badge/Status-Em%20produ%C3%A7%C3%A3o-brightgreen?style=for-the-badge"/>
  <a href="https://github.com/Borges-py777/gestao-ponto-automacao/actions/workflows/tests.yml"><img src="https://github.com/Borges-py777/gestao-ponto-automacao/actions/workflows/tests.yml/badge.svg" alt="Testes"/></a>
</p>

---

## 🎯 Problema e solução

**Antes:** apurar o ponto de dezenas de filiais, montar um relatório por unidade e enviar um
e-mail para cada gestor era um processo manual, repetitivo e difícil de auditar.

**Agora:** o export do ERP cai em uma pasta de rede, o n8n detecta o arquivo, um script Python
separa os dados por filial, grava o resultado no banco, envia os e-mails e avisa o resultado no
Telegram. O dashboard mostra o andamento do fechamento, o que já foi respondido e o que está
com prazo vencido.

---

## 🧭 Arquitetura

```mermaid
flowchart LR
    A[Export do Protheus<br/>Excel / pasta de rede] --> B[n8n<br/>gatilho de arquivo + filtro]
    B --> C[Scripts Python<br/>separar por filial · apurar]
    C --> D[(PostgreSQL<br/>Supabase)]
    C --> E[E-mail SMTP<br/>relatório HTML por filial]
    D --> F[Dashboard Streamlit<br/>com login]
    B -. falha .-> G[Telegram<br/>notificação de erro]
    C -. sucesso .-> G
    H[GitHub Actions<br/>keep-alive a cada 6h] -.-> D
    H -.-> F
```

---

## ✨ Funcionalidades

- 📧 **Envio automático** de relatórios em HTML responsivo, com dois modelos de e-mail
- 📊 **Divergências semanais** — consolida inconsistências de registro por filial
- 🗓️ **Faltas** — apura e comunica ausências por filial e período (modo individual ou arquivo geral)
- 🏦 **Banco de horas** — importa o extrato e agrega o saldo por filial
- ✉️ **Envio avulso** — disparo livre de e-mail, sem gravar histórico
- 🗺️ **Separação do relatório geral** do ERP em um arquivo por filial
- ✅ **Retornos** — marca a filial como "Respondido" a partir das linhas coloridas de uma planilha
- 🖥️ **Dashboard com 7 abas:** Divergências Semanais, Faltas, Banco de Horas, Visão Executiva,
  Tendências, Auditoria e Importar Retornos
- 🔐 **Login no dashboard** com senhas em hash SHA-256 (usuários via variável de ambiente)
- ⚡ **Modo headless** para n8n / Task Scheduler: imprime um resumo em JSON e encerra com
  código de saída 0/1, com opção `--dry-run` para simular sem enviar nada
- 🔄 **Backup automático** das tabelas do Postgres para arquivo local
- 🕒 **Fuso horário único** (`America/Sao_Paulo`), independente do fuso do servidor

---

## 🛠️ Tecnologias

| Tecnologia | Uso |
|---|---|
| Python 3.11+ | Linguagem principal |
| PostgreSQL (Supabase) + `psycopg2` | Banco de dados, com pool de conexões |
| Streamlit + Plotly | Dashboard interativo |
| `smtplib` / `email` | Envio de e-mails SMTP |
| pandas / openpyxl | Leitura e tratamento dos exports do ERP |
| n8n | Orquestração: gatilho por arquivo, execução dos scripts, avisos no Telegram |
| GitHub Actions | Keep-alive do app e do banco (plano gratuito) |
| python-dotenv | Variáveis de ambiente |

---

## 🧱 Decisões de projeto

- **Banco como fonte única de verdade.** O sistema evoluiu de JSON para SQLite e, depois, para
  PostgreSQL no Supabase (existe script de migração). O schema é criado e atualizado a cada
  inicialização de forma idempotente (`CREATE ... IF NOT EXISTS`).
- **Conexão direta ao Postgres**, via pooler do Supabase, com uma *role* de privilégio mínimo
  restrita às tabelas do app. A segurança vem da aplicação e das permissões da role, e não de RLS.
- **Segredos fora do código:** `.env` local (não versionado), *Secrets* do Streamlit Cloud e do
  GitHub Actions em produção. O repositório traz apenas o `.env.example`.
- **Uma única fonte para o mapa de filiais** (`Utils/filiais.py`) e para o relógio do sistema
  (`Utils/tempo_br.py`), evitando duplicação de regras.
- **Falha visível:** o keep-alive falha de verdade quando o app ou o banco não respondem, e o n8n
  avisa qualquer erro no Telegram.

---

## 📁 Estrutura do projeto

```
gestao-ponto-automacao/
│
├── Projeto/
│   └── envio_menu.py              # Ponto de entrada: menu interativo + modo headless
│
├── Envio/                         # Uma rotina por tipo de envio
│   ├── envio_semanal.py           # Divergências semanais
│   ├── envio_faltas.py            # Faltas
│   ├── envio_banco_horas.py       # Banco de horas
│   └── envio_avulso.py            # E-mail livre (não grava histórico)
│
├── Dashboards/
│   └── dashboard_semanal.py       # Streamlit — KPIs, filtros e 7 abas
│
├── Utils/
│   ├── database.py                # Pool de conexão com o Postgres
│   ├── db_manager.py              # Camada de dados (schema, queries, CRUD)
│   ├── auth.py                    # Login do dashboard
│   ├── filiais.py                 # Mapa sigla ↔ código de filial
│   ├── tempo_br.py                # Fuso America/Sao_Paulo
│   └── utils.py                   # Datas, formatação e envio SMTP
│
├── Scripts/                       # Suporte (fora do fluxo principal)
│   ├── separar_relatorio_geral.py # Quebra o relatório geral em um arquivo por filial
│   ├── importar_retornos_excel.py # Marca filiais como "Respondido"
│   ├── migrar_sqlite_para_supabase.py
│   ├── migrar_emails_para_db.py
│   └── gerar_hash_senha.py        # Gera o hash para o login do dashboard
│
├── tests/                         # Testes automatizados (pytest)
├── .github/workflows/             # keep-alive.yml e tests.yml
├── pytest.ini
├── .env.example                   # Modelo de configuração (sem valores reais)
└── requirements.txt
```

---

## 🚀 Como instalar

Pré-requisitos: Python 3.11+ e Git.

```bash
# 1. Clone o repositório
git clone https://github.com/Borges-py777/gestao-ponto-automacao.git
cd gestao-ponto-automacao

# 2. Crie e ative o ambiente virtual
python -m venv venv
venv\Scripts\activate          # Windows
# source venv/bin/activate     # Linux / macOS

# 3. Instale as dependências
pip install -r requirements.txt

# 4. Configure as variáveis de ambiente
cp .env.example .env           # depois preencha com seus valores
```

> O sistema usa PostgreSQL. Informe a `DATABASE_URL` no `.env` e teste a conexão com
> `python Utils/database.py`.

---

## ▶️ Como executar

### Menu interativo

```bash
python Projeto/envio_menu.py
```

### Modo headless (n8n, Task Scheduler ou cron)

```bash
# Divergências semanais
python Projeto/envio_menu.py --auto-semanal --pasta "<pasta>"

# Faltas, um arquivo por filial
python Envio/envio_faltas.py --auto --modo individual --pasta "<pasta>" --competencia 2026-08

# Banco de horas
python Envio/envio_banco_horas.py --auto --arquivo "<extrato.xlsx>" --competencia 2026-10

# Simulação, sem envio real
python Envio/envio_semanal.py --auto --pasta "<pasta>" --dry-run
```

### Dashboard

```bash
streamlit run Dashboards/dashboard_semanal.py
```

---

## ⚙️ Configuração do `.env`

Copie `.env.example` para `.env` e preencha. Principais variáveis:

| Variável | Para quê |
|---|---|
| `SMTP_REMETENTE`, `SMTP_SENHA`, `SMTP_HOST`, `SMTP_PORT` | Conta e servidor de e-mail (senha de app) |
| `DATABASE_URL` | Conexão com o Postgres/Supabase |
| `APP_USERS` | Usuários do dashboard no formato `usuario:hash_sha256` |
| `NOME_EMPRESA`, `RESPONSAVEL` | Textos exibidos nos e-mails e na auditoria |
| `DIAS_LIMITE_REENVIO`, `MAX_TENTATIVAS` | Prazo de resposta e tentativas de reenvio |

> **Nunca versione o `.env`.** Para gerar o hash de senha do dashboard, use
> `python Scripts/gerar_hash_senha.py`.

---

## 🧪 Testes

A suíte tem mais de 100 casos de teste (`pytest`) sobre as regras que mais pesam no
fechamento do ponto:

| Arquivo | O que verifica |
|---|---|
| `test_ciclo_fechamento.py` | Ciclo de ponto (dia 12 → dia 11), competência vigente, prazo de fechamento e ciclo trimestral do banco de horas |
| `test_separar_relatorio.py` | Roteamento de cada linha do relatório geral para a filial certa (TLV, CDPA) e geração de um arquivo por filial |
| `test_filiais.py` | Mapa de siglas e códigos, aliases de digitação e integridade do cadastro |
| `test_utils_arquivos.py` | Competência a partir do caminho, sigla no nome do arquivo e leitura do mapeamento de e-mails |
| `test_auth.py` | Regras de usuário e senha do dashboard |
| `test_tempo_br.py` | Horário de Brasília independente do fuso do servidor |

Os testes **não usam o banco, o e-mail nem o `.env`**: o `tests/conftest.py` troca o banco por
um falso que falha se alguém tentar conectar. Para rodar:

```bash
pip install pytest
python -m pytest
```

Os testes marcados como `xfail` registram defeitos conhecidos, ainda não corrigidos (por
exemplo, a competência `2026-13` é aceita). A suíte também roda no GitHub Actions a cada envio
para a `main` (`.github/workflows/tests.yml`).

---

## 🔮 Próximos passos

- [ ] Testes de interface do dashboard com Playwright (login e abas)
- [ ] Lint automático no CI
- [ ] Containerização com Docker
- [ ] Exportação de relatórios em PDF
- [ ] Integração direta com a API do sistema de ponto

---

## 👨‍💻 Autor

**Lucas Borges da Silva**

[![GitHub](https://img.shields.io/badge/GitHub-Borges--py777-181717?style=flat&logo=github)](https://github.com/Borges-py777)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-Lucas%20Borges-0A66C2?style=flat&logo=linkedin)](https://linkedin.com/in/lucas-borges-8433372b5)

---

## 📄 Licença

Este projeto está sob a licença MIT. Veja o arquivo [LICENSE](LICENSE) para detalhes.

> ⚠️ Nenhum dado real de colaboradores é versionado neste repositório: bancos, exports do ERP e
> credenciais ficam fora do Git (veja o `.gitignore`).
