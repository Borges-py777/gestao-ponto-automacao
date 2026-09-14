# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

- Responda sempre em português do Brasil (PT-BR) neste projeto, mesmo que o código, comentários ou nomes de arquivos estejam em português técnico ou inglês.

## O que é este projeto

Sistema Python (Castrillon Autopeças, ~95 filiais) que apura ponto/faltas a partir de exports Excel do Protheus (ERP), envia relatórios por e-mail aos gestores de cada filial e expõe um dashboard Streamlit para acompanhamento. Roda tanto interativamente (menu local) quanto headless, disparado por n8n/Task Scheduler.

## Comandos comuns

```bash
# Setup
python -m venv venv && venv\Scripts\activate        # Windows
pip install -r requirements.txt
cp .env.example .env                                  # depois preencher com credenciais reais

# Menu interativo (uso normal)
python Projeto/envio_menu.py

# Modo headless (agendado via n8n / Task Scheduler) — imprime um resumo em
# JSON entre marcadores e termina com exit code 0/1
python Projeto/envio_menu.py --auto-semanal
python Projeto/envio_menu.py --auto-faltas
python envio_semanal.py --auto --pasta "..." --mapeamento "..." --competencia "2026-08"
python envio_faltas.py --auto --modo individual --pasta "..." --mapeamento "..." --competencia "2026-08"

# Dashboard
streamlit run Dashboards/dashboard_semanal.py

# Gerar hash de senha para login do dashboard (ver Segurança abaixo)
python Scripts/gerar_hash_senha.py

# Testar conexão com o Postgres/Supabase
python Utils/database.py

# Migrar dados de um .db SQLite legado para o Supabase
python Scripts/migrar_sqlite_para_supabase.py --sqlite Data/gestao_ponto.db
```

Não há suite de testes automatizados nem linter configurado neste repositório (pytest e CI estão listados como melhorias futuras no README, ainda não implementados). `pyrightconfig.json` roda com `typeCheckingMode: off` — não há checagem de tipos estrita em vigor.

## Arquitetura

**Fluxo de dados:** exports Excel do Protheus → `Envio/*.py` (parseia, calcula divergências/faltas por filial via `Utils/filiais.py`) → grava no Postgres via `Utils/db_manager.py` → envia e-mail via `Utils/utils.py` (SMTP) → `Dashboards/dashboard_semanal.py` lê o mesmo banco para exibir KPIs.

- **`Projeto/envio_menu.py`** — ponto de entrada único. Modo interativo (menu no terminal) ou headless (`--auto-semanal` / `--auto-faltas`, chamado por n8n/Task Scheduler).
- **`Envio/`** — uma rotina por tipo de envio: `envio_semanal.py` (divergências), `envio_faltas.py` (faltas, lê export do Protheus), `envio_avulso.py` (envio livre, não grava histórico nem calcula nada — só dispara e-mail).
- **`Utils/db_manager.py`** — toda a camada de banco, exposta como namespace `DB.<método>` (ex: `DB.salvar_divergencias(...)`). Postgres é a fonte única de verdade (não mais SQLite/JSON, apesar de docstrings antigas mencionarem `historico_envios.json`). Cria/migra o próprio schema a cada boot (`criar_tabelas()`, idempotente via `CREATE TABLE/INDEX IF NOT EXISTS` e `ALTER TABLE ADD COLUMN IF NOT EXISTS`) — rodar em produção com uma role sem privilégio de DDL quebraria isso. Tabelas: `envios_divergencias`, `envios_faltas`, `resumo_mensal`, `fechamentos`, `historico_indicadores`, `historico_fechamentos_ponto`, `emails_filiais`.
- **`emails_filiais`** — mapeamento SIGLA → e-mail(s) da financeira, uma linha por filial (`emails` com múltiplos destinatários separados por `;`). Substitui o antigo `emails_financeiras.txt`. Lido por `utils.carregar_mapeamento_emails()` (sem argumento = banco; com um caminho = arquivo `.txt/.csv`, compatibilidade). Os 3 scripts de `Envio/` usam essa função; o argumento `--mapeamento` do modo `--auto` virou opcional (omitido = banco). Popular/atualizar com `Scripts/migrar_emails_para_db.py` ou `DB.upsert_email_filial(sigla, "a@x;b@y")`.
- **`Utils/database.py`** — pool de conexão psycopg2 direto no Postgres via `DATABASE_URL` (connection pooler do Supabase, porta 6543). **Não** usa `supabase-py`/REST/PostgREST — logo, RLS do Supabase não é a fronteira de segurança real aqui; o controle de acesso é 100% código da aplicação + privilégios da role do Postgres usada na `DATABASE_URL`.
- **`Utils/filiais.py`** — fonte única de verdade para o mapeamento sigla↔código de filial (`MAPA_SIGLA_CODIGO` / `MAPA_CODIGO_SIGLA`). Nunca duplicar esses dicionários em outro módulo.
- **`Utils/tempo_br.py`** — fonte única de "agora" (`agora_br()`) no fuso `America/Sao_Paulo`, independente do fuso do SO onde o script roda (servidor/n8n normalmente em UTC). Sem dependências internas — importável de qualquer módulo sem risco de import circular.
- **`Utils/auth.py`** — gate de login do dashboard Streamlit (usuário/senha com hash SHA-256, credenciais via env var `APP_USERS`). Chamado logo após `st.set_page_config()` em `dashboard_semanal.py`, antes de qualquer import do banco.
- **`Dashboards/dashboard_semanal.py`** — dashboard público (deploy no Streamlit Cloud), único ponto de entrada protegido por login.
- **`Scripts/`** — utilitários de suporte, não fazem parte do fluxo principal: `importar_retornos_excel.py` (lê linhas coloridas do Excel para marcar filial como "Respondido"), `separar_relatorio_geral.py` (quebra o relatório GERAL do Protheus em um arquivo por filial), `migrar_sqlite_para_supabase.py`, `migrar_emails_para_db.py` (popula `emails_filiais` a partir do `emails_financeiras.txt`; idempotente, tem `--dry-run`), `gerar_hash_senha.py`.

## Deploy e infraestrutura

- **Dois remotes git**: `origin` → `gestao-ponto-producao` (é o que o Streamlit Cloud faz deploy automático a cada push em `main` — cuidado ao dar `git push`) e `estudo` → `gestao-ponto-automacao`.
- **Segredos**: nunca em `.env` versionado — local em `.env` (gitignored) e em produção via **Secrets do Streamlit Cloud** + **Secrets do GitHub Actions** (usado por `.github/workflows/keep-alive.yml`, que faz ping no app e no Supabase a cada 6h para evitar o app dormir e o banco do plano free pausar por inatividade). Veja `.env.example` para a lista de variáveis esperadas (SMTP, `DATABASE_URL`, `APP_USERS`, etc.).
- **Banco**: a `DATABASE_URL` de produção deve apontar para a role `app_gestao_ponto` (dona só das 7 tabelas do app), não para a role `postgres` padrão do pooler, que tem acesso a todo o projeto Supabase.
- **Windows**: `zoneinfo` não vem com banco IANA de fusos horários no Windows — depende do pacote `tzdata` (`requirements.txt`) para `Utils/tempo_br.py` resolver `America/Sao_Paulo` corretamente.
