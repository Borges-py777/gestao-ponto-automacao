"""
db_manager.py
─────────────────────────────────────────────────────────────────────────────
Gerenciador do banco de dados — PostgreSQL (Supabase), via database.py.

Fonte de verdade em produção: Postgres (conexão lida de DATABASE_URL).
O sqlite3 ainda aparece neste arquivo só na seção de BACKUP AUTOMÁTICO, que
exporta as tabelas do Postgres para uma cópia local (Data/backups/*.db) —
não é o banco usado pelas funções de leitura/gravação abaixo, é só backup.

Tabelas:
  • envios_divergencias  — histórico mensal de divergências de ponto
  • envios_faltas        — histórico mensal de faltas
  • resumo_mensal        — consolidado automático por mês e tipo

Uso:
  from db_manager import DB

  # Salvar envios
  DB.salvar_divergencias(lista_de_envios)
  DB.salvar_faltas(lista_de_envios)

  # Consultar
  df = DB.consultar_divergencias(mes="2026-06")
  df = DB.consultar_faltas(mes="2026-06")
  df = DB.resumo_mensal(mes="2026-06")

  # Atualizar status de uma filial
  DB.atualizar_status_divergencia(sigla="MTZ", mes="2026-06",
                                   status_final="Concluído", respondeu=True)

By: LuCa$
─────────────────────────────────────────────────────────────────────────────
"""

import os
import re
import json
import sqlite3   # usado só pela seção de BACKUP AUTOMÁTICO (exporta Postgres → .db local)
import threading
from datetime import datetime, timedelta

from database import get_connection, SqlConnection
from tempo_br import agora_br

# Formato de competência aceito para cálculo de ciclo: 'AAAA-MM'
_COMPETENCIA_RE = re.compile(r"^\d{4}-\d{2}$")

# ── Localiza a pasta Data/ percorrendo a árvore até encontrá-la ──────────────
# (usado apenas pela cópia local legada de backup, não pelo banco em si)
_UTILS_DIR = os.path.dirname(os.path.abspath(__file__))

def _encontrar_root(inicio: str, marcador: str = "Data") -> str:
    atual = inicio
    for _ in range(6):
        if os.path.isdir(os.path.join(atual, marcador)):
            return atual
        pai = os.path.dirname(atual)
        if pai == atual:
            break
        atual = pai
    return inicio

_ROOT_DIR = _encontrar_root(_UTILS_DIR)
DB_PATH   = os.path.join(_ROOT_DIR, "Data", "gestao_ponto.db")

# Garante que Data/ existe
os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)

# Lock para operações thread-safe (Streamlit roda em threads paralelas)
_lock = threading.Lock()


# =============================================================================
# 🔌 CONEXÃO — Postgres (Supabase), via database.py
# =============================================================================

_conn = get_connection


# =============================================================================
# 🏗️  CRIAÇÃO DAS TABELAS
# =============================================================================

_tabelas_verificadas = False
_tabelas_lock = threading.Lock()


def criar_tabelas():
    """Cria/migra as tabelas se ainda não existirem.

    Chamado no início de quase toda função pública deste módulo — no SQLite
    isso era barato (arquivo local). No Postgres, cada chamada é uma bateria
    de CREATE TABLE/ALTER TABLE/CREATE INDEX via rede; por isso só roda de
    fato uma vez por processo (guarda em _tabelas_verificadas), e as chamadas
    seguintes viram no-op instantâneo.
    """
    global _tabelas_verificadas
    if _tabelas_verificadas:
        return
    with _tabelas_lock:
        if _tabelas_verificadas:
            return
        _criar_tabelas_impl()
        _tabelas_verificadas = True


def _criar_tabelas_impl():
    with _conn() as con:
        con.executescript("""
        -- ── Divergências de Ponto ──────────────────────────────────────────
        CREATE TABLE IF NOT EXISTS envios_divergencias (
            id                  SERIAL  PRIMARY KEY,
            mes_referencia      TEXT    NOT NULL,          -- '2026-06'
            ciclo_fechamento    TEXT,                      -- '12/07/2026 a 11/08/2026'
            sigla               TEXT    NOT NULL,          -- 'MTZ'
            email               TEXT,
            arquivo             TEXT,
            data_envio          TEXT,
            qtd_divergencias    INTEGER DEFAULT 0,
            por_tipo            TEXT,                      -- JSON serializado
            aba_lida            TEXT,
            status_envio        TEXT    DEFAULT 'Sucesso',
            status_final        TEXT    DEFAULT 'Aguardando Resposta',
            respondeu           INTEGER DEFAULT 0,         -- 0/1 (booleano)
            ajustado            INTEGER DEFAULT 0,
            data_resposta       TEXT,
            data_ajuste         TEXT,
            tentativas          INTEGER DEFAULT 1,
            erro                TEXT,
            observacoes         TEXT,
            gravado_em          TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')),
            UNIQUE(mes_referencia, sigla)                  -- 1 registro por filial/mês
        );

        -- ── Faltas ──────────────────────────────────────────────────────────
        CREATE TABLE IF NOT EXISTS envios_faltas (
            id                  SERIAL  PRIMARY KEY,
            mes_referencia      TEXT    NOT NULL,          -- '2026-06'
            sigla               TEXT    NOT NULL,          -- 'MTZ'
            email               TEXT,
            arquivo             TEXT,
            data_envio          TEXT,
            total_faltas        INTEGER DEFAULT 0,
            qtd_colaboradores   INTEGER DEFAULT 0,
            qtd_registros       INTEGER DEFAULT 0,
            status_envio        TEXT    DEFAULT 'Sucesso',
            status_final        TEXT    DEFAULT 'Aguardando Resposta',
            respondeu           INTEGER DEFAULT 0,
            data_resposta       TEXT,
            tentativas          INTEGER DEFAULT 1,
            erro                TEXT,
            observacoes         TEXT,
            gravado_em          TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')),
            UNIQUE(mes_referencia, sigla)                  -- 1 registro por filial/mês
        );

        -- ── Resumo Mensal ────────────────────────────────────────────────────
        CREATE TABLE IF NOT EXISTS resumo_mensal (
            id                  SERIAL  PRIMARY KEY,
            mes_referencia      TEXT    NOT NULL,
            tipo                TEXT    NOT NULL,          -- 'divergencias' ou 'faltas'
            total_filiais       INTEGER DEFAULT 0,
            total_ocorrencias   INTEGER DEFAULT 0,         -- divergências ou faltas
            filiais_responderam INTEGER DEFAULT 0,
            filiais_pendentes   INTEGER DEFAULT 0,
            filiais_concluidas  INTEGER DEFAULT 0,
            gerado_em           TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')),
            UNIQUE(mes_referencia, tipo)
        );

        -- ── Índices para performance ─────────────────────────────────────────
        CREATE INDEX IF NOT EXISTS idx_div_mes    ON envios_divergencias(mes_referencia);
        CREATE INDEX IF NOT EXISTS idx_div_sigla  ON envios_divergencias(sigla);
        CREATE INDEX IF NOT EXISTS idx_div_status ON envios_divergencias(status_final);
        CREATE INDEX IF NOT EXISTS idx_fal_mes    ON envios_faltas(mes_referencia);
        CREATE INDEX IF NOT EXISTS idx_fal_sigla  ON envios_faltas(sigla);
        CREATE INDEX IF NOT EXISTS idx_fal_status ON envios_faltas(status_final);

        -- ── Fechamentos (Painel de Governança) ──────────────────────────────
        CREATE TABLE IF NOT EXISTS fechamentos (
            id                  SERIAL  PRIMARY KEY,
            competencia         TEXT    NOT NULL,          -- '2026-06'
            tipo                TEXT    NOT NULL,          -- 'divergencias' | 'faltas'
            responsavel         TEXT,
            data_inicio         TEXT,
            data_conclusao      TEXT,
            duracao_minutos     INTEGER,
            prazo_previsto      TEXT,
            filiais_esperadas   INTEGER DEFAULT 0,
            filiais_processadas INTEGER DEFAULT 0,
            total_ocorrencias   INTEGER DEFAULT 0,
            observacoes         TEXT,
            gravado_em          TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI'))
        );

        -- ── Histórico de Indicadores (série temporal gerencial) ──────────────
        CREATE TABLE IF NOT EXISTS historico_indicadores (
            id                       SERIAL  PRIMARY KEY,
            competencia              TEXT    NOT NULL,     -- '2026-06'
            tipo                     TEXT    NOT NULL,     -- 'divergencias' | 'faltas'
            total_envios             INTEGER DEFAULT 0,
            total_ocorrencias        INTEGER DEFAULT 0,
            media_ocorrencias_filial REAL    DEFAULT 0,
            filiais_responderam      INTEGER DEFAULT 0,
            filiais_ajustadas        INTEGER DEFAULT 0,
            filiais_concluidas       INTEGER DEFAULT 0,
            taxa_resposta            REAL    DEFAULT 0,
            taxa_resolucao           REAL    DEFAULT 0,
            total_tentativas         INTEGER DEFAULT 0,
            filiais_retrabalho       INTEGER DEFAULT 0,
            prazo_previsto           TEXT,
            data_fechamento          TEXT,
            dias_atraso              INTEGER,              -- negativo = antecipado
            dentro_prazo             INTEGER,              -- 0/1
            gravado_em               TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')),
            UNIQUE(competencia, tipo)
        );

        CREATE INDEX IF NOT EXISTS idx_fech_comp ON fechamentos(competencia);
        CREATE INDEX IF NOT EXISTS idx_fech_tipo ON fechamentos(tipo);
        CREATE INDEX IF NOT EXISTS idx_hist_comp ON historico_indicadores(competencia);
        CREATE INDEX IF NOT EXISTS idx_hist_tipo ON historico_indicadores(tipo);

        -- ── Histórico de Fechamentos de Ponto (Auditoria) ───────────────────
        CREATE TABLE IF NOT EXISTS historico_fechamentos_ponto (
            id                       SERIAL  PRIMARY KEY,
            competencia              TEXT    NOT NULL UNIQUE,   -- '2026-06'
            data_inicio_tratamento   TEXT,                      -- dia 12 do mês
            data_fechamento          TEXT,                      -- quando concluiu (manual)
            dias_para_fechamento     INTEGER,                   -- data_fechamento - data_inicio
            prazo_previsto           TEXT,                      -- dia 24 do mesmo mês da competência
            total_divergencias       INTEGER DEFAULT 0,
            total_faltas             INTEGER DEFAULT 0,
            total_filiais            INTEGER DEFAULT 0,
            pendencias_remanescentes INTEGER DEFAULT 0,
            responsavel              TEXT,                      -- manual
            status                   TEXT    DEFAULT 'Aberto', -- Aberto|Em Tratamento|Concluído
            observacoes              TEXT,                      -- manual
            gravado_em               TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')),
            atualizado_em            TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI'))
        );

        CREATE INDEX IF NOT EXISTS idx_hfp_comp   ON historico_fechamentos_ponto(competencia);
        CREATE INDEX IF NOT EXISTS idx_hfp_status ON historico_fechamentos_ponto(status);

        -- ── E-mails da financeira por filial (mapeamento SIGLA → destinatários) ──
        -- Substitui o antigo emails_financeiras.txt. Uma linha por filial;
        -- múltiplos destinatários no mesmo campo, separados por ';' (mesma
        -- convenção do TXT). Lida por consultar_emails_filiais() /
        -- utils.carregar_mapeamento_emails().
        CREATE TABLE IF NOT EXISTS emails_filiais (
            sigla         TEXT    PRIMARY KEY,       -- sigla canônica (resolver_sigla)
            emails        TEXT    NOT NULL,          -- 'email1;email2'
            ativo         INTEGER DEFAULT 1,         -- 0/1 — desativar sem apagar
            observacao    TEXT,
            atualizado_em TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI'))
        );

        -- ── Banco de Horas — fechamento trimestral, agregado por filial ──────
        -- Só considera colaboradores cujo último lançamento do extrato está
        -- "Pendente" (ver envio_banco_horas.py) — quem já foi "Baixado" não
        -- entra nos totais nem no ranking, pois já foi resolvido.
        CREATE TABLE IF NOT EXISTS banco_horas_filiais (
            id                   SERIAL  PRIMARY KEY,
            competencia          TEXT    NOT NULL,      -- 'AAAA-MM' do mês final do ciclo trimestral
            ciclo_fechamento     TEXT,                   -- '12/07/2026 a 11/10/2026'
            sigla                TEXT    NOT NULL,
            qtd_colaboradores    INTEGER DEFAULT 0,      -- só os com saldo pendente considerado
            saldo_positivo_horas REAL    DEFAULT 0,      -- soma das horas a pagar (pendentes)
            saldo_negativo_horas REAL    DEFAULT 0,      -- soma das horas a descontar (pendentes, valor positivo)
            arquivo              TEXT,
            gravado_em           TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')),
            UNIQUE(competencia, sigla)
        );

        -- ── Banco de Horas — Top 10 extremos (positivo/negativo) do ciclo ────
        -- Só os extremos ficam gravados — não os ~2.500 colaboradores do
        -- extrato completo (decisão deliberada, ver plano de implementação).
        CREATE TABLE IF NOT EXISTS banco_horas_top_colaboradores (
            id               SERIAL  PRIMARY KEY,
            competencia      TEXT    NOT NULL,
            ciclo_fechamento TEXT,
            tipo             TEXT    NOT NULL,      -- 'positivo' | 'negativo'
            posicao          INTEGER NOT NULL,      -- 1..10
            matricula        TEXT,
            nome             TEXT,
            sigla            TEXT,
            saldo_horas      REAL,
            gravado_em       TEXT    DEFAULT (to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')),
            UNIQUE(competencia, tipo, posicao)
        );

        CREATE INDEX IF NOT EXISTS idx_bh_fil_comp ON banco_horas_filiais(competencia);
        CREATE INDEX IF NOT EXISTS idx_bh_fil_sigla ON banco_horas_filiais(sigla);
        CREATE INDEX IF NOT EXISTS idx_bh_top_comp  ON banco_horas_top_colaboradores(competencia);
        """)

    # Migração: adiciona colunas de validação ao ciclo de divergências
    # (ADD COLUMN IF NOT EXISTS é nativo do Postgres — dispensa o try/except
    # que o SQLite exigia, e evita abortar a transação numa reexecução)
    with _conn() as con:
        con.execute("ALTER TABLE envios_divergencias ADD COLUMN IF NOT EXISTS validado       INTEGER DEFAULT 0")
        con.execute("ALTER TABLE envios_divergencias ADD COLUMN IF NOT EXISTS data_validacao TEXT")

    # Migração: coluna ciclo_fechamento (texto legível '12/07/2026 a 11/08/2026')
    # + backfill retroativo a partir de mes_referencia para registros antigos
    with _conn() as con:
        con.execute("ALTER TABLE envios_divergencias ADD COLUMN IF NOT EXISTS ciclo_fechamento TEXT")

        pendentes = con.execute(
            "SELECT DISTINCT mes_referencia FROM envios_divergencias WHERE ciclo_fechamento IS NULL"
        ).fetchall()
        for _row in pendentes:
            _mes_ref = _row["mes_referencia"]
            if not _COMPETENCIA_RE.match(_mes_ref or ""):
                continue  # formato antigo/legado (ex: semana ISO) — não dá para derivar o ciclo
            _ciclo = calcular_ciclo_fechamento(_mes_ref)["ciclo_fechamento"]
            if _ciclo:
                con.execute(
                    "UPDATE envios_divergencias SET ciclo_fechamento = ? "
                    "WHERE mes_referencia = ? AND ciclo_fechamento IS NULL",
                    (_ciclo, _mes_ref)
                )

        # Índice criado só agora — garante que a coluna já existe (tabelas
        # antigas só ganham a coluna pelo ALTER TABLE acima).
        con.execute("CREATE INDEX IF NOT EXISTS idx_div_ciclo ON envios_divergencias(ciclo_fechamento)")

    # Migração: período do ciclo de ponto (12/mês anterior → 11/mês atual)
    with _conn() as con:
        con.execute("ALTER TABLE historico_fechamentos_ponto ADD COLUMN IF NOT EXISTS data_inicio_periodo TEXT")
        con.execute("ALTER TABLE historico_fechamentos_ponto ADD COLUMN IF NOT EXISTS data_fim_periodo    TEXT")
        # Pendências separadas por tipo (antes só havia o total somado em pendencias_remanescentes)
        con.execute("ALTER TABLE historico_fechamentos_ponto ADD COLUMN IF NOT EXISTS pendencias_divergencias INTEGER")
        con.execute("ALTER TABLE historico_fechamentos_ponto ADD COLUMN IF NOT EXISTS pendencias_faltas       INTEGER")
        # Retroativamente preenche registros existentes via SQL puro
        # PRINTF é específico do SQLite — vira LPAD no Postgres, e os
        # inteiros precisam de ::text explícito antes do ||
        con.execute("""
            UPDATE historico_fechamentos_ponto
            SET
                data_inicio_periodo = CASE
                    WHEN CAST(SUBSTR(competencia, 6, 2) AS INTEGER) = 1
                    THEN (CAST(SUBSTR(competencia, 1, 4) AS INTEGER) - 1)::text || '-12-12'
                    ELSE SUBSTR(competencia, 1, 4) || '-'
                         || LPAD((CAST(SUBSTR(competencia, 6, 2) AS INTEGER) - 1)::text, 2, '0')
                         || '-12'
                END,
                data_fim_periodo = competencia || '-11'
            WHERE data_inicio_periodo IS NULL
        """)


# =============================================================================
# 💾 SALVAR ENVIOS
# =============================================================================

def salvar_divergencias(envios: list[dict]) -> int:
    """
    Salva lista de envios de divergências no banco.

    Regra de negócio — sobrescrita por ciclo de fechamento:
    cada Excel enviado representa o ciclo de fechamento (ex.: 12/07 a 11/08,
    identificado pela competência 'periodo_referencia' em formato 'AAAA-MM').
    O ciclo_fechamento (texto '12/07/2026 a 11/08/2026') é sempre recalculado
    a partir dessa competência — nunca digitado à mão — para que o envio
    parcial do início do ciclo e o envio consolidado do fim do ciclo caiam
    exatamente na mesma chave.

    Antes de gravar, todos os registros antigos do(s) mesmo(s) ciclo(s)
    presentes em `envios` são apagados (DELETE por mes_referencia + ciclo_
    fechamento), e só então os novos dados são inseridos — tudo dentro de uma
    única transação (BEGIN/COMMIT): se o INSERT falhar, o rollback restaura
    os dados antigos do ciclo, sem afetar ciclos anteriores.

    Retorna quantidade de registros gravados.
    """
    if not envios:
        return 0

    criar_tabelas()
    fazer_backup()   # 1x por dia, silencioso
    gravados = 0

    # Pré-computa (mes_referencia, ciclo_fechamento) de cada envio a partir da
    # competência — garante que o rótulo do ciclo nunca seja digitado à mão.
    # Não muta os dicts de entrada: guarda em lista paralela a `envios`.
    def _chave_ciclo(e: dict) -> tuple[str, str | None]:
        mes = e.get("periodo_referencia") or _extrair_mes(e.get("data_envio", ""))
        ciclo = calcular_ciclo_fechamento(mes)["ciclo_fechamento"] or None
        return mes, ciclo

    chaves = [_chave_ciclo(e) for e in envios]

    # Ciclo(s) de fechamento presentes neste lote (normalmente só 1)
    ciclos = sorted(set(chaves))

    with _lock:
        with _conn() as con:
            con.execute("BEGIN")

            # Sobrescrita: remove os registros antigos do(s) ciclo(s) de
            # fechamento antes de inserir os novos dados lidos do Excel.
            # Filtra por mes_referencia E ciclo_fechamento — evita que dois
            # ciclos com o mesmo rótulo dd/mm em anos diferentes colidam.
            for mes_ref, ciclo_fech in ciclos:
                con.execute(
                    "DELETE FROM envios_divergencias "
                    "WHERE mes_referencia = ? AND (ciclo_fechamento = ? OR ? IS NULL)",
                    (mes_ref, ciclo_fech, ciclo_fech)
                )

            for e, (mes_ref, ciclo_fech) in zip(envios, chaves):
                por_tipo_json = json.dumps(e.get("por_tipo") or {}, ensure_ascii=False)

                con.execute("""
                    INSERT INTO envios_divergencias
                        (mes_referencia, ciclo_fechamento, sigla, email, arquivo, data_envio,
                         qtd_divergencias, por_tipo, aba_lida,
                         status_envio, status_final,
                         respondeu, ajustado, data_resposta, data_ajuste,
                         tentativas, erro, observacoes)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                    ON CONFLICT(mes_referencia, sigla) DO UPDATE SET
                        ciclo_fechamento = excluded.ciclo_fechamento,
                        email            = excluded.email,
                        arquivo          = excluded.arquivo,
                        data_envio       = excluded.data_envio,
                        qtd_divergencias = excluded.qtd_divergencias,
                        por_tipo         = excluded.por_tipo,
                        aba_lida         = excluded.aba_lida,
                        status_envio     = excluded.status_envio,
                        status_final     = excluded.status_final,
                        respondeu        = excluded.respondeu,
                        ajustado         = excluded.ajustado,
                        data_resposta    = excluded.data_resposta,
                        data_ajuste      = excluded.data_ajuste,
                        tentativas       = excluded.tentativas,
                        erro             = excluded.erro,
                        gravado_em       = to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')
                """, (
                    mes_ref,
                    ciclo_fech,
                    e.get("sigla", ""),
                    e.get("email", ""),
                    e.get("arquivo", ""),
                    e.get("data_envio", ""),
                    int(e.get("qtd_divergencias") or 0),
                    por_tipo_json,
                    e.get("aba_lida", ""),
                    e.get("status_envio", "Sucesso"),
                    e.get("status_final", "Aguardando Resposta"),
                    1 if e.get("respondeu") else 0,
                    1 if e.get("ajustado") else 0,
                    e.get("data_resposta"),
                    e.get("data_ajuste"),
                    int(e.get("tentativas") or 1),
                    e.get("erro", ""),
                    e.get("observacoes", ""),
                ))
                gravados += 1

            for mes_ref, _ in ciclos:
                _atualizar_resumo_mensal(con, mes_ref, "divergencias")

    return gravados


def registrar_divergencia_manual(
    sigla: str,
    mes: str,
    qtd_divergencias: int,
    email: str = "",
    por_tipo: dict | None = None,
    observacoes: str = "Registrado manualmente (envio fora do app)",
) -> None:
    """
    Registra 1 filial/mês em envios_divergencias já como Respondido/Ajustado,
    para casos de envio feito fora do app (ex.: e-mail manual).

    Diferente de `salvar_divergencias`, NÃO apaga os demais registros do
    ciclo — grava/atualiza só a linha desta sigla (UNIQUE mes_referencia+sigla).
    """
    criar_tabelas()
    ciclo = calcular_ciclo_fechamento(mes)["ciclo_fechamento"]
    agora = agora_br().strftime("%Y-%m-%d %H:%M")

    with _lock:
        with _conn() as con:
            con.execute("""
                INSERT INTO envios_divergencias
                    (mes_referencia, ciclo_fechamento, sigla, email, arquivo, data_envio,
                     qtd_divergencias, por_tipo, aba_lida, status_envio, status_final,
                     respondeu, ajustado, data_resposta, data_ajuste, tentativas, observacoes)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                ON CONFLICT(mes_referencia, sigla) DO UPDATE SET
                    ciclo_fechamento = excluded.ciclo_fechamento,
                    email            = excluded.email,
                    data_envio       = excluded.data_envio,
                    qtd_divergencias = excluded.qtd_divergencias,
                    por_tipo         = excluded.por_tipo,
                    status_envio     = excluded.status_envio,
                    status_final     = excluded.status_final,
                    respondeu        = excluded.respondeu,
                    ajustado         = excluded.ajustado,
                    data_resposta    = excluded.data_resposta,
                    data_ajuste      = excluded.data_ajuste,
                    observacoes      = excluded.observacoes,
                    gravado_em       = to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')
            """, (
                mes, ciclo, sigla, email, "", agora,
                int(qtd_divergencias), json.dumps(por_tipo or {}, ensure_ascii=False), "Manual",
                "Manual", "Respondido",
                1, 1, agora, agora, 1, observacoes,
            ))
            _atualizar_resumo_mensal(con, mes, "divergencias")


def salvar_faltas(envios: list[dict]) -> int:
    """
    Salva lista de envios de faltas no banco.
    Se a filial já existe no mês, atualiza.
    Retorna quantidade de registros gravados.
    """
    if not envios:
        return 0

    criar_tabelas()
    fazer_backup()   # 1x por dia, silencioso
    gravados = 0

    with _lock:
        with _conn() as con:
            for e in envios:
                mes = e.get("periodo_referencia") or _extrair_mes(e.get("data_envio", ""))

                con.execute("""
                    INSERT INTO envios_faltas
                        (mes_referencia, sigla, email, arquivo, data_envio,
                         total_faltas, qtd_colaboradores, qtd_registros,
                         status_envio, status_final,
                         respondeu, data_resposta,
                         tentativas, erro, observacoes)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                    ON CONFLICT(mes_referencia, sigla) DO UPDATE SET
                        email             = excluded.email,
                        arquivo           = excluded.arquivo,
                        data_envio        = excluded.data_envio,
                        total_faltas      = excluded.total_faltas,
                        qtd_colaboradores = excluded.qtd_colaboradores,
                        qtd_registros     = excluded.qtd_registros,
                        status_envio      = excluded.status_envio,
                        status_final      = excluded.status_final,
                        respondeu         = excluded.respondeu,
                        data_resposta     = excluded.data_resposta,
                        tentativas        = excluded.tentativas,
                        erro              = excluded.erro,
                        gravado_em        = to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')
                """, (
                    mes,
                    e.get("sigla", ""),
                    e.get("email", ""),
                    e.get("arquivo", ""),
                    e.get("data_envio", ""),
                    int(e.get("total_faltas") or 0),
                    int(e.get("qtd_colaboradores") or 0),
                    int(e.get("qtd_registros") or 0),
                    e.get("status_envio", "Sucesso"),
                    e.get("status_final", "Aguardando Resposta"),
                    1 if e.get("respondeu") else 0,
                    e.get("data_resposta"),
                    int(e.get("tentativas") or 1),
                    e.get("erro", ""),
                    e.get("observacoes", ""),
                ))
                gravados += 1

            _atualizar_resumo_mensal(con, mes, "faltas")

    return gravados


# =============================================================================
# 🔄 ATUALIZAR STATUS
# =============================================================================

def atualizar_status_divergencia(sigla: str, mes: str, **campos) -> bool:
    """
    Atualiza campos de status de uma filial no mês informado.

    Campos aceitos: status_final, respondeu, ajustado,
                    data_resposta, data_ajuste, observacoes

    Exemplo:
        DB.atualizar_status_divergencia(
            sigla="MTZ", mes="2026-06",
            status_final="Concluído", respondeu=True
        )
    """
    PERMITIDOS = {"status_final", "respondeu", "ajustado",
                  "data_resposta", "data_ajuste", "observacoes"}
    campos_validos = {k: v for k, v in campos.items() if k in PERMITIDOS}
    if not campos_validos:
        return False

    # Converte booleanos para inteiros
    for k in ("respondeu", "ajustado"):
        if k in campos_validos:
            campos_validos[k] = 1 if campos_validos[k] else 0

    set_clause = ", ".join(f"{k} = ?" for k in campos_validos)
    valores = list(campos_validos.values()) + [mes, sigla]

    with _lock:
        with _conn() as con:
            cur = con.execute(
                f"UPDATE envios_divergencias SET {set_clause} "
                f"WHERE mes_referencia = ? AND sigla = ?",
                valores
            )
            _atualizar_resumo_mensal(con, mes, "divergencias")
            return cur.rowcount > 0


def atualizar_status_falta(sigla: str, mes: str, **campos) -> bool:
    """
    Atualiza campos de status de faltas de uma filial no mês.
    Campos aceitos: status_final, respondeu, data_resposta, observacoes
    """
    PERMITIDOS = {"status_final", "respondeu", "data_resposta", "observacoes",
                  "total_faltas", "qtd_colaboradores", "qtd_registros"}
    campos_validos = {k: v for k, v in campos.items() if k in PERMITIDOS}
    if not campos_validos:
        return False

    if "respondeu" in campos_validos:
        campos_validos["respondeu"] = 1 if campos_validos["respondeu"] else 0
    for k in ("total_faltas", "qtd_colaboradores", "qtd_registros"):
        if k in campos_validos and campos_validos[k] is not None:
            campos_validos[k] = int(campos_validos[k])

    set_clause = ", ".join(f"{k} = ?" for k in campos_validos)
    valores = list(campos_validos.values()) + [mes, sigla]

    with _lock:
        with _conn() as con:
            cur = con.execute(
                f"UPDATE envios_faltas SET {set_clause} "
                f"WHERE mes_referencia = ? AND sigla = ?",
                valores
            )
            _atualizar_resumo_mensal(con, mes, "faltas")
            return cur.rowcount > 0


def marcar_faltas_respondidas(competencia: str, excecoes: list[str] | None = None,
                              data_resposta: str | None = None) -> dict:
    """
    Marca como 'Respondido' todas as faltas da competência que ainda estão
    'Aguardando Resposta', exceto as filiais (siglas) em `excecoes`, que
    continuam pendentes. Não mexe em filiais com outro status (Concluído,
    Aguardando Ajuste, Erro...). Só Faltas — Divergências não têm controle de resposta.

    `data_resposta` ('AAAA-MM-DD HH:MM'); omitido = agora (fuso de Brasília).
    Atualiza também as pendências da linha de fechamento da competência.
    Retorna {'marcadas': N, 'mantidas_pendentes': M}.
    """
    criar_tabelas()
    excecoes = [s.strip() for s in (excecoes or []) if s and s.strip()]
    data_resposta = data_resposta or agora_br().strftime("%Y-%m-%d %H:%M")

    filtro_exc = ""
    params: list = [data_resposta, competencia]
    if excecoes:
        filtro_exc = " AND sigla NOT IN (" + ",".join("?" * len(excecoes)) + ")"
        params += excecoes

    with _lock:
        with _conn() as con:
            cur = con.execute(
                "UPDATE envios_faltas SET status_final = 'Respondido', respondeu = 1, "
                "data_resposta = ? WHERE mes_referencia = ? "
                "AND status_final = 'Aguardando Resposta'" + filtro_exc,
                params,
            )
            marcadas = cur.rowcount
            restantes = con.execute(
                "SELECT COUNT(*) AS n FROM envios_faltas "
                "WHERE mes_referencia = ? AND status_final = 'Aguardando Resposta'",
                (competencia,),
            ).fetchone()
            _atualizar_resumo_mensal(con, competencia, "faltas")

    # Fora do lock acima (salvar_historico_fechamento tem o próprio): refaz só os
    # campos calculados da linha de fechamento, sem tocar em status/datas manuais.
    salvar_historico_fechamento(calcular_fechamento_competencia(competencia), apenas_sync=True)
    return {"marcadas": marcadas, "mantidas_pendentes": int(restantes["n"] if restantes else 0)}


# =============================================================================
# 🔍 CONSULTAS
# =============================================================================

def consultar_divergencias(mes: str | None = None,
                            sigla: str | None = None,
                            status: str | None = None) -> list[dict]:
    """
    Retorna lista de dicionários com os envios de divergências.
    Filtra por mes_referencia, sigla e/ou status_final se informados.
    """
    criar_tabelas()
    where, params = [], []
    if mes:
        where.append("mes_referencia = ?"); params.append(mes)
    if sigla:
        where.append("sigla = ?"); params.append(sigla)
    if status:
        where.append("status_final = ?"); params.append(status)

    sql = "SELECT * FROM envios_divergencias"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY mes_referencia DESC, data_envio ASC"

    with _conn() as con:
        rows = con.execute(sql, params).fetchall()

    resultado = []
    for r in rows:
        d = dict(r)
        # Desserializa por_tipo de JSON para dict
        try:
            d["por_tipo"] = json.loads(d["por_tipo"] or "{}")
        except Exception:
            d["por_tipo"] = {}
        # Converte inteiros de volta para booleanos
        d["respondeu"] = bool(d["respondeu"])
        d["ajustado"]  = bool(d["ajustado"])
        resultado.append(d)
    return resultado


def consultar_faltas(mes: str | None = None,
                     sigla: str | None = None,
                     status: str | None = None) -> list[dict]:
    """Retorna lista de dicionários com os envios de faltas."""
    criar_tabelas()
    where, params = [], []
    if mes:
        where.append("mes_referencia = ?"); params.append(mes)
    if sigla:
        where.append("sigla = ?"); params.append(sigla)
    if status:
        where.append("status_final = ?"); params.append(status)

    sql = "SELECT * FROM envios_faltas"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY mes_referencia DESC, data_envio ASC"

    with _conn() as con:
        rows = con.execute(sql, params).fetchall()

    resultado = []
    for r in rows:
        d = dict(r)
        d["respondeu"] = bool(d["respondeu"])
        resultado.append(d)
    return resultado


def meses_disponiveis(tipo: str = "divergencias") -> list[str]:
    """Retorna lista de meses com dados gravados, do mais recente ao mais antigo."""
    criar_tabelas()
    tabela = "envios_divergencias" if tipo == "divergencias" else "envios_faltas"
    with _conn() as con:
        rows = con.execute(
            f"SELECT DISTINCT mes_referencia FROM {tabela} ORDER BY mes_referencia DESC"
        ).fetchall()
    return [r["mes_referencia"] for r in rows]


def consultar_resumo_mensal(mes: str | None = None) -> list[dict]:
    """Retorna o resumo mensal consolidado (divergências + faltas)."""
    criar_tabelas()
    sql = "SELECT * FROM resumo_mensal"
    params = []
    if mes:
        sql += " WHERE mes_referencia = ?"
        params.append(mes)
    sql += " ORDER BY mes_referencia DESC, tipo ASC"

    with _conn() as con:
        rows = con.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


# =============================================================================
# 📋 GOVERNANÇA — FECHAMENTOS
# =============================================================================

def salvar_fechamento(dados: dict) -> int:
    """
    Registra um evento de fechamento no painel de governança.
    Cada execução gera um novo registro (histórico completo de execuções).
    Retorna o id do registro inserido.
    """
    criar_tabelas()
    with _lock:
        with _conn() as con:
            # psycopg2 não tem cur.lastrowid (isso é sqlite3/MySQL) —
            # no Postgres o id volta explicitamente via RETURNING
            cur = con.execute("""
                INSERT INTO fechamentos
                    (competencia, tipo, responsavel,
                     data_inicio, data_conclusao, duracao_minutos,
                     prazo_previsto, filiais_esperadas, filiais_processadas,
                     total_ocorrencias, observacoes)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)
                RETURNING id
            """, (
                dados.get("competencia", ""),
                dados.get("tipo", ""),
                dados.get("responsavel") or "",
                dados.get("data_inicio"),
                dados.get("data_conclusao"),
                dados.get("duracao_minutos"),
                dados.get("prazo_previsto"),
                int(dados.get("filiais_esperadas") or 0),
                int(dados.get("filiais_processadas") or 0),
                int(dados.get("total_ocorrencias") or 0),
                dados.get("observacoes") or "",
            ))
            row = cur.fetchone()
            return (row["id"] if row else 0)


def consultar_fechamentos(competencia: str | None = None,
                           tipo: str | None = None) -> list[dict]:
    """Retorna histórico de fechamentos, do mais recente ao mais antigo."""
    criar_tabelas()
    where, params = [], []
    if competencia:
        where.append("competencia = ?"); params.append(competencia)
    if tipo:
        where.append("tipo = ?"); params.append(tipo)
    sql = "SELECT * FROM fechamentos"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY gravado_em DESC"
    with _conn() as con:
        rows = con.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


# =============================================================================
# 📈 HISTÓRICO DE INDICADORES
# =============================================================================

def registrar_historico_indicadores(
    competencia: str,
    tipo: str,
    prazo_previsto: str | None = None,
    data_fechamento: str | None = None,
) -> bool:
    """
    Calcula automaticamente os indicadores da competência/tipo
    a partir dos dados já gravados e faz UPSERT em historico_indicadores.
    Pode ser chamado múltiplas vezes — sempre reflete o estado atual do banco.
    """
    criar_tabelas()
    with _lock:
        with _conn() as con:
            if tipo == "divergencias":
                row = con.execute("""
                    SELECT
                        COUNT(*)                                             AS total_envios,
                        COALESCE(SUM(qtd_divergencias), 0)                  AS total_ocorrencias,
                        COALESCE(AVG(CAST(qtd_divergencias AS REAL)), 0)    AS media_ocorrencias,
                        SUM(CASE WHEN respondeu  = 1 THEN 1 ELSE 0 END)     AS responderam,
                        SUM(CASE WHEN ajustado   = 1 THEN 1 ELSE 0 END)     AS ajustadas,
                        SUM(CASE WHEN status_final = 'Concluído' THEN 1 ELSE 0 END) AS concluidas,
                        COALESCE(SUM(tentativas), 0)                        AS total_tentativas,
                        SUM(CASE WHEN tentativas > 1 THEN 1 ELSE 0 END)     AS retrabalho
                    FROM envios_divergencias
                    WHERE mes_referencia = ?
                """, (competencia,)).fetchone()
            else:
                row = con.execute("""
                    SELECT
                        COUNT(*)                                             AS total_envios,
                        COALESCE(SUM(total_faltas), 0)                      AS total_ocorrencias,
                        COALESCE(AVG(CAST(total_faltas AS REAL)), 0)         AS media_ocorrencias,
                        SUM(CASE WHEN respondeu  = 1 THEN 1 ELSE 0 END)     AS responderam,
                        0                                                    AS ajustadas,
                        SUM(CASE WHEN status_final = 'Concluído' THEN 1 ELSE 0 END) AS concluidas,
                        COALESCE(SUM(tentativas), 0)                        AS total_tentativas,
                        SUM(CASE WHEN tentativas > 1 THEN 1 ELSE 0 END)     AS retrabalho
                    FROM envios_faltas
                    WHERE mes_referencia = ?
                """, (competencia,)).fetchone()

            if not row or not row["total_envios"]:
                return False

            total = row["total_envios"]
            taxa_resposta  = round(row["responderam"] / total * 100, 1) if total else 0.0
            taxa_resolucao = round(row["concluidas"]  / total * 100, 1) if total else 0.0

            dias_atraso  = None
            dentro_prazo = None
            if prazo_previsto and data_fechamento:
                try:
                    d_prazo = datetime.strptime(prazo_previsto[:10], "%Y-%m-%d")
                    d_fech  = datetime.strptime(data_fechamento[:10], "%Y-%m-%d")
                    dias_atraso  = (d_fech - d_prazo).days  # negativo = antecipado
                    dentro_prazo = 1 if dias_atraso <= 0 else 0
                except Exception:
                    pass

            con.execute("""
                INSERT INTO historico_indicadores
                    (competencia, tipo,
                     total_envios, total_ocorrencias, media_ocorrencias_filial,
                     filiais_responderam, filiais_ajustadas, filiais_concluidas,
                     taxa_resposta, taxa_resolucao,
                     total_tentativas, filiais_retrabalho,
                     prazo_previsto, data_fechamento, dias_atraso, dentro_prazo)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                ON CONFLICT(competencia, tipo) DO UPDATE SET
                    total_envios             = excluded.total_envios,
                    total_ocorrencias        = excluded.total_ocorrencias,
                    media_ocorrencias_filial = excluded.media_ocorrencias_filial,
                    filiais_responderam      = excluded.filiais_responderam,
                    filiais_ajustadas        = excluded.filiais_ajustadas,
                    filiais_concluidas       = excluded.filiais_concluidas,
                    taxa_resposta            = excluded.taxa_resposta,
                    taxa_resolucao           = excluded.taxa_resolucao,
                    total_tentativas         = excluded.total_tentativas,
                    filiais_retrabalho       = excluded.filiais_retrabalho,
                    prazo_previsto  = COALESCE(excluded.prazo_previsto,  historico_indicadores.prazo_previsto),
                    data_fechamento = COALESCE(excluded.data_fechamento, historico_indicadores.data_fechamento),
                    dias_atraso     = COALESCE(excluded.dias_atraso,     historico_indicadores.dias_atraso),
                    dentro_prazo    = COALESCE(excluded.dentro_prazo,    historico_indicadores.dentro_prazo),
                    gravado_em      = to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')
            """, (
                competencia, tipo,
                row["total_envios"],
                row["total_ocorrencias"],
                round(float(row["media_ocorrencias"] or 0), 1),
                row["responderam"],
                row["ajustadas"],
                row["concluidas"],
                taxa_resposta,
                taxa_resolucao,
                row["total_tentativas"],
                row["retrabalho"],
                prazo_previsto,
                data_fechamento,
                dias_atraso,
                dentro_prazo,
            ))
            return True


def consultar_historico_indicadores(competencia: str | None = None,
                                     tipo: str | None = None) -> list[dict]:
    """Retorna indicadores históricos, do mais recente ao mais antigo."""
    criar_tabelas()
    where, params = [], []
    if competencia:
        where.append("competencia = ?"); params.append(competencia)
    if tipo:
        where.append("tipo = ?"); params.append(tipo)
    sql = "SELECT * FROM historico_indicadores"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY competencia DESC, tipo ASC"
    with _conn() as con:
        rows = con.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


def recalcular_historico_todos() -> dict:
    """
    Reconstrói historico_indicadores para TODOS os períodos já existentes
    em envios_divergencias e envios_faltas.

    Útil para backfill quando as tabelas foram criadas após os primeiros envios.
    Retorna {'divergencias': N, 'faltas': N} com quantos períodos foram processados.
    """
    criar_tabelas()
    resultado = {"divergencias": 0, "faltas": 0}

    with _conn() as con:
        meses_div = [r["mes_referencia"] for r in con.execute(
            "SELECT DISTINCT mes_referencia FROM envios_divergencias ORDER BY mes_referencia"
        ).fetchall()]
        meses_fal = [r["mes_referencia"] for r in con.execute(
            "SELECT DISTINCT mes_referencia FROM envios_faltas ORDER BY mes_referencia"
        ).fetchall()]

    for mes in meses_div:
        try:
            registrar_historico_indicadores(mes, "divergencias")
            resultado["divergencias"] += 1
        except Exception:
            pass

    for mes in meses_fal:
        try:
            registrar_historico_indicadores(mes, "faltas")
            resultado["faltas"] += 1
        except Exception:
            pass

    return resultado


# =============================================================================
# 🏁 HISTÓRICO DE FECHAMENTOS DE PONTO
# =============================================================================

# Ciclo de fechamento: dia 12 do mês anterior → dia 11 do mês da competência.
# Tratamento (auditoria/fechamento) começa no dia seguinte ao fim do ciclo e
# tem como prazo formal o dia DIA_PRAZO_FECHAMENTO do mesmo mês da competência.
DIA_INICIO_TRATAMENTO = 12
DIA_PRAZO_FECHAMENTO = 24


def meta_dias_fechamento() -> int:
    """Meta de dias corridos para concluir o fechamento (início do tratamento → prazo formal).
    Única fonte de verdade para essa meta — usada tanto no cálculo do prazo_previsto
    quanto na exibição do gráfico "Tempo de Fechamento por Competência" no dashboard.
    """
    return DIA_PRAZO_FECHAMENTO - DIA_INICIO_TRATAMENTO


def _prazo_fechamento_competencia(competencia: str) -> str:
    """Retorna o prazo de fechamento: dia DIA_PRAZO_FECHAMENTO do mesmo mês da competência.
    Ciclo: 12 do mês anterior → 11 do mês atual. Tratamento: dia 12 → prazo dia 24 (mesmo mês).
    Ex.: competência Jun/2026 → ciclo 12/Mai–11/Jun → prazo 2026-06-24.
    """
    try:
        ano, mes = int(competencia[:4]), int(competencia[5:7])
        return f"{ano:04d}-{mes:02d}-{DIA_PRAZO_FECHAMENTO:02d}"
    except Exception:
        return ""


def _periodo_ciclo_competencia(competencia: str) -> tuple[str, str]:
    """Retorna (data_inicio_periodo, data_fim_periodo) do ciclo de ponto.
    O período vai do dia 12 do mês anterior ao dia 11 do mês da competência.
    Ex.: '2026-06' → ('2026-05-12', '2026-06-11')
    """
    try:
        ano, mes = int(competencia[:4]), int(competencia[5:7])
        if mes == 1:
            mes_ant, ano_ant = 12, ano - 1
        else:
            mes_ant, ano_ant = mes - 1, ano
        return f"{ano_ant:04d}-{mes_ant:02d}-12", f"{ano:04d}-{mes:02d}-11"
    except Exception:
        return "", ""


def _formatar_ciclo_fechamento(data_inicio: str, data_fim: str) -> str:
    """Formata datas ISO ('AAAA-MM-DD') como texto legível: '12/07/2026 a 11/08/2026'."""
    try:
        d_ini = datetime.strptime(data_inicio, "%Y-%m-%d").strftime("%d/%m/%Y")
        d_fim = datetime.strptime(data_fim, "%Y-%m-%d").strftime("%d/%m/%Y")
        return f"{d_ini} a {d_fim}"
    except Exception:
        return ""


def calcular_ciclo_fechamento(competencia: str) -> dict:
    """
    Calcula o ciclo de fechamento (dia 12 do mês anterior → dia 11 do mês da
    competência) a partir de uma competência 'AAAA-MM'.

    Retorna {'competencia', 'data_inicio', 'data_fim', 'ciclo_fechamento'},
    onde 'ciclo_fechamento' é o texto legível ('12/07/2026 a 11/08/2026').
    Todos os campos vêm vazios se a competência estiver em formato inválido.
    """
    if not _COMPETENCIA_RE.match(competencia or ""):
        return {"competencia": competencia, "data_inicio": "", "data_fim": "", "ciclo_fechamento": ""}

    data_inicio, data_fim = _periodo_ciclo_competencia(competencia)
    return {
        "competencia":      competencia,
        "data_inicio":      data_inicio,
        "data_fim":         data_fim,
        "ciclo_fechamento": _formatar_ciclo_fechamento(data_inicio, data_fim),
    }


def competencia_do_ciclo_atual(referencia: datetime | None = None) -> str:
    """
    Descobre a competência ('AAAA-MM') do ciclo de fechamento vigente numa
    data de referência (padrão: hoje).

    Ciclo: dia 12 do mês anterior → dia 11 do mês da competência.
    Ex.: hoje = 20/07 → ciclo 12/07–11/08 → competência '2026-08'.
         hoje = 05/07 → ciclo 12/06–11/07 → competência '2026-07'.

    Usado para sugerir automaticamente o ciclo do arquivo Excel sendo
    importado, tanto no envio parcial quanto no envio consolidado do
    mesmo ciclo (ambos caem na mesma competência).
    """
    ref = referencia or agora_br()
    if ref.day <= 11:
        ano, mes = ref.year, ref.month
    else:
        ano, mes = ref.year, ref.month + 1
        if mes > 12:
            mes = 1
            ano += 1
    return f"{ano:04d}-{mes:02d}"


def calcular_fechamento_competencia(competencia: str) -> dict:
    """
    Calcula dados brutos de fechamento de uma competência a partir do banco.
    Retorna dict pronto para salvar_historico_fechamento().
    Não inclui campos manuais (status, responsavel, data_fechamento, observacoes).
    """
    criar_tabelas()
    data_inicio = f"{competencia}-{DIA_INICIO_TRATAMENTO:02d}"
    prazo = _prazo_fechamento_competencia(competencia)
    periodo_ini, periodo_fim = _periodo_ciclo_competencia(competencia)

    with _conn() as con:
        r_div = con.execute("""
            SELECT
                COALESCE(SUM(qtd_divergencias), 0)                              AS total_div,
                SUM(CASE WHEN status_final = 'Aguardando Resposta' THEN 1 ELSE 0 END) AS pend_div
            FROM envios_divergencias WHERE mes_referencia = ?
        """, (competencia,)).fetchone()

        r_fal = con.execute("""
            SELECT
                COALESCE(SUM(total_faltas), 0)                                  AS total_fal,
                SUM(CASE WHEN status_final = 'Aguardando Resposta' THEN 1 ELSE 0 END) AS pend_fal
            FROM envios_faltas WHERE mes_referencia = ?
        """, (competencia,)).fetchone()

        r_fil = con.execute("""
            SELECT COUNT(*) AS total FROM (
                SELECT sigla FROM envios_divergencias WHERE mes_referencia = ?
                UNION
                SELECT sigla FROM envios_faltas       WHERE mes_referencia = ?
            )
        """, (competencia, competencia)).fetchone()

    total_div  = int((r_div["total_div"]  if r_div else None) or 0)
    total_fal  = int((r_fal["total_fal"]  if r_fal else None) or 0)
    total_fil  = int((r_fil["total"]      if r_fil else None) or 0)
    pend_div   = int((r_div["pend_div"]   if r_div else None) or 0)
    pend_fal   = int((r_fal["pend_fal"]   if r_fal else None) or 0)

    return {
        "competencia":              competencia,
        "data_inicio_periodo":      periodo_ini,
        "data_fim_periodo":         periodo_fim,
        "data_inicio_tratamento":   data_inicio,
        "prazo_previsto":           prazo,
        "total_divergencias":       total_div,
        "total_faltas":             total_fal,
        "total_filiais":            total_fil,
        "pendencias_remanescentes": pend_div + pend_fal,
        "pendencias_divergencias":  pend_div,
        "pendencias_faltas":        pend_fal,
    }


def salvar_historico_fechamento(dados: dict, apenas_sync: bool = False) -> bool:
    """
    UPSERT em historico_fechamentos_ponto.

    apenas_sync=True  → modo automático: atualiza só campos calculados (totais,
                         pendências, prazo). Nunca sobrescreve status, responsavel,
                         data_fechamento, observacoes ou dias_para_fechamento.
                         Novos registros recebem status='Aberto'.

    apenas_sync=False → modo manual (formulário): UPSERT completo. Campos manuais
                         com valor None preservam o existente via COALESCE.

    Retorna True se gravou com sucesso.
    """
    criar_tabelas()
    competencia = dados.get("competencia", "")
    if not competencia:
        return False

    with _lock:
        with _conn() as con:
            if apenas_sync:
                # Insere registro mínimo (status='Aberto') ou atualiza só campos calculados
                con.execute("""
                    INSERT INTO historico_fechamentos_ponto
                        (competencia, data_inicio_periodo, data_fim_periodo,
                         data_inicio_tratamento, prazo_previsto,
                         total_divergencias, total_faltas, total_filiais,
                         pendencias_remanescentes, pendencias_divergencias,
                         pendencias_faltas, status)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,'Aberto')
                    ON CONFLICT(competencia) DO UPDATE SET
                        data_inicio_periodo      = excluded.data_inicio_periodo,
                        data_fim_periodo         = excluded.data_fim_periodo,
                        data_inicio_tratamento   = excluded.data_inicio_tratamento,
                        prazo_previsto           = excluded.prazo_previsto,
                        total_divergencias       = excluded.total_divergencias,
                        total_faltas             = excluded.total_faltas,
                        total_filiais            = excluded.total_filiais,
                        pendencias_remanescentes = excluded.pendencias_remanescentes,
                        pendencias_divergencias  = excluded.pendencias_divergencias,
                        pendencias_faltas        = excluded.pendencias_faltas,
                        atualizado_em            = to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')
                """, (
                    competencia,
                    dados.get("data_inicio_periodo"),
                    dados.get("data_fim_periodo"),
                    dados.get("data_inicio_tratamento"),
                    dados.get("prazo_previsto"),
                    int(dados.get("total_divergencias") or 0),
                    int(dados.get("total_faltas") or 0),
                    int(dados.get("total_filiais") or 0),
                    int(dados.get("pendencias_remanescentes") or 0),
                    int(dados.get("pendencias_divergencias") or 0),
                    int(dados.get("pendencias_faltas") or 0),
                ))
            else:
                # Calcula dias_para_fechamento quando ambas as datas estiverem disponíveis
                dias = dados.get("dias_para_fechamento")
                if dias is None:
                    d_ini = dados.get("data_inicio_tratamento")
                    d_fec = dados.get("data_fechamento")
                    if d_ini and d_fec:
                        try:
                            dias = max(0, (
                                datetime.strptime(d_fec[:10], "%Y-%m-%d") -
                                datetime.strptime(d_ini[:10], "%Y-%m-%d")
                            ).days)
                        except Exception:
                            pass

                # UPSERT completo: campos manuais com None preservam valor existente via COALESCE
                con.execute("""
                    INSERT INTO historico_fechamentos_ponto
                        (competencia, data_inicio_periodo, data_fim_periodo,
                         data_inicio_tratamento, prazo_previsto,
                         total_divergencias, total_faltas, total_filiais,
                         pendencias_remanescentes, pendencias_divergencias,
                         pendencias_faltas, dias_para_fechamento,
                         responsavel, data_fechamento, status, observacoes)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                    ON CONFLICT(competencia) DO UPDATE SET
                        data_inicio_periodo      = excluded.data_inicio_periodo,
                        data_fim_periodo         = excluded.data_fim_periodo,
                        data_inicio_tratamento   = excluded.data_inicio_tratamento,
                        prazo_previsto           = excluded.prazo_previsto,
                        total_divergencias       = excluded.total_divergencias,
                        total_faltas             = excluded.total_faltas,
                        total_filiais            = excluded.total_filiais,
                        pendencias_remanescentes = excluded.pendencias_remanescentes,
                        pendencias_divergencias  = excluded.pendencias_divergencias,
                        pendencias_faltas        = excluded.pendencias_faltas,
                        dias_para_fechamento     = COALESCE(excluded.dias_para_fechamento,
                                                            historico_fechamentos_ponto.dias_para_fechamento),
                        responsavel     = COALESCE(excluded.responsavel,
                                                   historico_fechamentos_ponto.responsavel),
                        data_fechamento = COALESCE(excluded.data_fechamento,
                                                   historico_fechamentos_ponto.data_fechamento),
                        status          = COALESCE(excluded.status,
                                                   historico_fechamentos_ponto.status),
                        observacoes     = COALESCE(excluded.observacoes,
                                                   historico_fechamentos_ponto.observacoes),
                        atualizado_em   = to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')
                """, (
                    competencia,
                    dados.get("data_inicio_periodo"),
                    dados.get("data_fim_periodo"),
                    dados.get("data_inicio_tratamento"),
                    dados.get("prazo_previsto"),
                    int(dados.get("total_divergencias") or 0),
                    int(dados.get("total_faltas") or 0),
                    int(dados.get("total_filiais") or 0),
                    int(dados.get("pendencias_remanescentes") or 0),
                    int(dados.get("pendencias_divergencias") or 0),
                    int(dados.get("pendencias_faltas") or 0),
                    dias,
                    dados.get("responsavel") or None,
                    dados.get("data_fechamento") or None,
                    dados.get("status") or None,
                    dados.get("observacoes") or None,
                ))
        return True


def consultar_historico_fechamentos(competencia: str | None = None) -> list[dict]:
    """Retorna histórico de fechamentos por competência, do mais recente ao mais antigo."""
    criar_tabelas()
    sql = "SELECT * FROM historico_fechamentos_ponto"
    params = []
    if competencia:
        sql += " WHERE competencia = ?"
        params.append(competencia)
    sql += " ORDER BY competencia DESC"
    with _conn() as con:
        rows = con.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


def recalcular_todos_fechamentos() -> dict:
    """
    Reconstrói historico_fechamentos_ponto para todas as competências existentes.
    Preserva campos manuais (responsavel, data_fechamento, observacoes, status)
    via COALESCE no UPSERT — nunca sobrescreve com None.
    Retorna {'processados': N}.
    """
    criar_tabelas()

    with _conn() as con:
        meses_div = [r["mes_referencia"] for r in con.execute(
            "SELECT DISTINCT mes_referencia FROM envios_divergencias ORDER BY mes_referencia"
        ).fetchall()]
        meses_fal = [r["mes_referencia"] for r in con.execute(
            "SELECT DISTINCT mes_referencia FROM envios_faltas ORDER BY mes_referencia"
        ).fetchall()]

    competencias = sorted(set(meses_div) | set(meses_fal))
    processados = 0

    for comp in competencias:
        try:
            dados = calcular_fechamento_competencia(comp)
            salvar_historico_fechamento(dados, apenas_sync=True)
            processados += 1
        except Exception:
            pass

    return {"processados": processados}


# =============================================================================
# 📊 RESUMO MENSAL AUTOMÁTICO
# =============================================================================

def _atualizar_resumo_mensal(con: SqlConnection, mes: str, tipo: str):
    """
    Recalcula e grava o resumo_mensal para o mês/tipo informado.
    Chamado internamente após cada salvar/atualizar.
    """
    tabela = "envios_divergencias" if tipo == "divergencias" else "envios_faltas"
    col_oc = "qtd_divergencias"    if tipo == "divergencias" else "total_faltas"

    row = con.execute(f"""
        SELECT
            COUNT(*)                        AS total_filiais,
            COALESCE(SUM({col_oc}), 0)      AS total_ocorrencias,
            SUM(CASE WHEN respondeu = 1 THEN 1 ELSE 0 END) AS responderam,
            SUM(CASE WHEN status_final = 'Aguardando Resposta' THEN 1 ELSE 0 END) AS pendentes,
            SUM(CASE WHEN status_final IN ('Respondido', 'Concluído') THEN 1 ELSE 0 END) AS concluidas
        FROM {tabela}
        WHERE mes_referencia = ?
    """, (mes,)).fetchone()

    if not row:
        return

    con.execute("""
        INSERT INTO resumo_mensal
            (mes_referencia, tipo, total_filiais, total_ocorrencias,
             filiais_responderam, filiais_pendentes, filiais_concluidas, gerado_em)
        VALUES (?, ?, ?, ?, ?, ?, ?, to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI'))
        ON CONFLICT(mes_referencia, tipo) DO UPDATE SET
            total_filiais       = excluded.total_filiais,
            total_ocorrencias   = excluded.total_ocorrencias,
            filiais_responderam = excluded.filiais_responderam,
            filiais_pendentes   = excluded.filiais_pendentes,
            filiais_concluidas  = excluded.filiais_concluidas,
            gerado_em           = excluded.gerado_em
    """, (mes, tipo,
          row["total_filiais"], row["total_ocorrencias"],
          row["responderam"], row["pendentes"], row["concluidas"]))


def recalcular_todos_resumos_mensais() -> dict:
    """
    Recalcula resumo_mensal para todas as competências/tipos já existentes.
    Útil após mudança na regra de cálculo (ex.: critério de "concluídas").
    Retorna {'processados': N}.
    """
    criar_tabelas()
    with _lock:
        with _conn() as con:
            meses_div = [r["mes_referencia"] for r in con.execute(
                "SELECT DISTINCT mes_referencia FROM envios_divergencias"
            ).fetchall()]
            meses_fal = [r["mes_referencia"] for r in con.execute(
                "SELECT DISTINCT mes_referencia FROM envios_faltas"
            ).fetchall()]

            processados = 0
            for mes in meses_div:
                _atualizar_resumo_mensal(con, mes, "divergencias")
                processados += 1
            for mes in meses_fal:
                _atualizar_resumo_mensal(con, mes, "faltas")
                processados += 1

    return {"processados": processados}


# =============================================================================
# 🔁 MIGRAÇÃO DO JSON
# =============================================================================

def migrar_json(caminho_json: str) -> dict:
    """
    Migra os dados de historico_envios.json para o banco SQLite.
    Retorna dict com contagem de registros migrados por tipo.
    """
    if not os.path.exists(caminho_json):
        return {"erro": f"Arquivo não encontrado: {caminho_json}"}

    with open(caminho_json, "r", encoding="utf-8") as f:
        dados = json.load(f)

    divergencias = [d for d in dados if d.get("tipo_envio", "semanal") in ("semanal", "divergencias")]
    faltas       = [d for d in dados if d.get("tipo_envio") == "faltas"]

    # Normaliza campo para o banco
    for d in divergencias:
        d["tipo_envio"] = "divergencias"

    qtd_div = salvar_divergencias(divergencias) if divergencias else 0
    qtd_fal = salvar_faltas(faltas)             if faltas       else 0

    return {
        "divergencias_migradas": qtd_div,
        "faltas_migradas":       qtd_fal,
        "total":                 qtd_div + qtd_fal,
    }


# =============================================================================
# 🛠️  HELPERS
# =============================================================================

def _extrair_mes(data_str: str) -> str:
    """Extrai 'AAAA-MM' de uma string de data. Ex: '2026-06-02 15:20' → '2026-06'"""
    if data_str and len(data_str) >= 7:
        return data_str[:7]
    return agora_br().strftime("%Y-%m")


def info_banco() -> dict:
    """Retorna informações sobre o banco: caminho, tamanho, contagem por tabela."""
    criar_tabelas()
    info = {"caminho": DB_PATH, "tamanho_kb": 0, "tabelas": {}}

    if os.path.exists(DB_PATH):
        info["tamanho_kb"] = round(os.path.getsize(DB_PATH) / 1024, 1)

    with _conn() as con:
        for tabela in ("envios_divergencias", "envios_faltas", "resumo_mensal",
                       "fechamentos", "historico_indicadores",
                       "historico_fechamentos_ponto", "emails_filiais"):
            row = con.execute(f"SELECT COUNT(*) AS n FROM {tabela}").fetchone()
            info["tabelas"][tabela] = row["n"]

    return info


# =============================================================================
# 📧 E-MAILS DA FINANCEIRA POR FILIAL  (tabela emails_filiais)
# =============================================================================
# Substitui o antigo arquivo emails_financeiras.txt. `consultar_emails_filiais`
# devolve exatamente a mesma forma que utils.ler_mapeamento_emails
# ({ "MTZ": ["a@x", "b@y"], ... }), para ser um substituto direto.

def _emails_para_lista(emails) -> list[str]:
    """Aceita string ('a@x;b@y' ou 'a@x, b@y') ou lista; devolve lista limpa."""
    if isinstance(emails, (list, tuple)):
        itens = [str(e).strip() for e in emails]
    else:
        itens = re.split(r"[;,]", str(emails or ""))
    return [e.strip() for e in itens if e.strip()]


def consultar_emails_filiais(apenas_ativos: bool = True,
                             incluir_metadados: bool = False) -> dict:
    """
    Mapeamento SIGLA → [e-mails] gravado na tabela emails_filiais.

    apenas_ativos=True     → ignora linhas com ativo=0.
    incluir_metadados=True → cada valor vira
        {"emails": [...], "ativo": bool, "observacao": str, "atualizado_em": str}
        (para telas/relatórios de manutenção); caso contrário, só a lista.

    As chaves já vêm normalizadas por resolver_sigla (o UPSERT grava a forma
    canônica), então o resultado pode ser usado direto no casamento por sigla.
    """
    criar_tabelas()
    sql = "SELECT sigla, emails, ativo, observacao, atualizado_em FROM emails_filiais"
    if apenas_ativos:
        sql += " WHERE ativo = 1"
    sql += " ORDER BY sigla"

    with _conn() as con:
        rows = con.execute(sql).fetchall()

    resultado: dict = {}
    for r in rows:
        lista = _emails_para_lista(r["emails"])
        if incluir_metadados:
            resultado[r["sigla"]] = {
                "emails":        lista,
                "ativo":         bool(r["ativo"]),
                "observacao":    r["observacao"] or "",
                "atualizado_em": r["atualizado_em"] or "",
            }
        else:
            resultado[r["sigla"]] = lista
    return resultado


def upsert_email_filial(sigla: str, emails, ativo: bool = True,
                        observacao: str | None = None) -> bool:
    """
    Insere/atualiza os e-mails de uma filial. `emails` aceita string
    ('a@x;b@y') ou lista. A sigla é gravada na forma canônica (resolver_sigla).
    `observacao=None` preserva a observação já gravada. Retorna False se a
    sigla ou a lista de e-mails ficarem vazias.
    """
    from filiais import resolver_sigla  # lazy: sem dep no topo do módulo

    sig = resolver_sigla(sigla)
    lista = _emails_para_lista(emails)
    if not sig or not lista:
        return False

    with _lock:
        with _conn() as con:
            con.execute("""
                INSERT INTO emails_filiais (sigla, emails, ativo, observacao)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(sigla) DO UPDATE SET
                    emails        = excluded.emails,
                    ativo         = excluded.ativo,
                    observacao    = COALESCE(excluded.observacao, emails_filiais.observacao),
                    atualizado_em = to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI')
            """, (sig, ";".join(lista), 1 if ativo else 0, observacao))
    return True


def definir_ativo_email_filial(sigla: str, ativo: bool) -> bool:
    """Ativa/desativa uma filial sem apagar o registro. Retorna True se achou."""
    from filiais import resolver_sigla
    sig = resolver_sigla(sigla)
    with _lock:
        with _conn() as con:
            cur = con.execute(
                "UPDATE emails_filiais SET ativo = ?, "
                "atualizado_em = to_char(now() AT TIME ZONE 'America/Sao_Paulo', 'YYYY-MM-DD HH24:MI') "
                "WHERE sigla = ?",
                (1 if ativo else 0, sig)
            )
            return cur.rowcount > 0


def remover_email_filial(sigla: str) -> bool:
    """Remove definitivamente o registro de uma filial. Retorna True se achou."""
    from filiais import resolver_sigla
    sig = resolver_sigla(sigla)
    with _lock:
        with _conn() as con:
            cur = con.execute("DELETE FROM emails_filiais WHERE sigla = ?", (sig,))
            return cur.rowcount > 0


# =============================================================================
# 🏦 BANCO DE HORAS — FECHAMENTO TRIMESTRAL
# =============================================================================
# Ciclos fixos (dia 12 → dia 11, span de 3 meses): 12/01–11/04, 12/04–11/07,
# 12/07–11/10, 12/10–11/01. A competência ('AAAA-MM') é sempre o mês final
# do ciclo — igual à convenção de calcular_ciclo_fechamento(), mas só é
# válida se o mês final for um dos 4 meses de fechamento (1, 4, 7, 10).
MESES_FECHAMENTO_TRIMESTRAL = (1, 4, 7, 10)


def _periodo_ciclo_trimestral(competencia: str) -> tuple[str, str]:
    """Retorna (data_inicio, data_fim) do ciclo trimestral de banco de horas.
    O período vai do dia 12, 3 meses antes, ao dia 11 do mês da competência.
    Ex.: '2026-07' → ('2026-04-12', '2026-07-11')
    """
    try:
        ano, mes = int(competencia[:4]), int(competencia[5:7])
        mes_ini, ano_ini = mes - 3, ano
        if mes_ini <= 0:
            mes_ini += 12
            ano_ini -= 1
        return f"{ano_ini:04d}-{mes_ini:02d}-12", f"{ano:04d}-{mes:02d}-11"
    except Exception:
        return "", ""


def calcular_ciclo_trimestral(competencia: str) -> dict:
    """
    Calcula o ciclo trimestral de banco de horas (dia 12, 3 meses antes →
    dia 11 do mês da competência) a partir de uma competência 'AAAA-MM'.
    Só aceita competências cujo mês seja um dos 4 meses de fechamento
    (MESES_FECHAMENTO_TRIMESTRAL) — qualquer outro mês retorna campos vazios,
    igual ao formato de calcular_ciclo_fechamento() para competência inválida.

    Retorna {'competencia', 'data_inicio', 'data_fim', 'ciclo_fechamento'}.
    """
    if not _COMPETENCIA_RE.match(competencia or "") or int(competencia[5:7]) not in MESES_FECHAMENTO_TRIMESTRAL:
        return {"competencia": competencia, "data_inicio": "", "data_fim": "", "ciclo_fechamento": ""}

    data_inicio, data_fim = _periodo_ciclo_trimestral(competencia)
    return {
        "competencia":      competencia,
        "data_inicio":      data_inicio,
        "data_fim":         data_fim,
        "ciclo_fechamento": _formatar_ciclo_fechamento(data_inicio, data_fim),
    }


def salvar_banco_horas(competencia: str, filiais: list[dict],
                        top_positivo: list[dict], top_negativo: list[dict],
                        arquivo: str = "") -> dict:
    """
    Salva o fechamento trimestral do banco de horas — sobrescreve por
    completo os dados da competência informada (mesma regra de negócio de
    salvar_divergencias: DELETE do ciclo + INSERT dos novos dados, numa
    única transação).

    `filiais`: [{'sigla', 'qtd_colaboradores', 'saldo_positivo_horas',
                 'saldo_negativo_horas'}, ...] — já agregado por filial,
    considerando só colaboradores com saldo pendente (ver envio_banco_horas.py).

    `top_positivo` / `top_negativo`: até 10 dicts cada, já ordenados do maior
    saldo para o menor: [{'matricula', 'nome', 'sigla', 'saldo_horas'}, ...].
    A posição (1..10) é derivada do índice na lista.

    Retorna {'filiais': N, 'top_colaboradores': M}.
    """
    criar_tabelas()
    fazer_backup()   # 1x por dia, silencioso
    ciclo = calcular_ciclo_trimestral(competencia).get("ciclo_fechamento") or None

    with _lock:
        with _conn() as con:
            con.execute("BEGIN")
            con.execute("DELETE FROM banco_horas_filiais WHERE competencia = ?", (competencia,))
            con.execute("DELETE FROM banco_horas_top_colaboradores WHERE competencia = ?", (competencia,))

            for f in filiais:
                con.execute("""
                    INSERT INTO banco_horas_filiais
                        (competencia, ciclo_fechamento, sigla, qtd_colaboradores,
                         saldo_positivo_horas, saldo_negativo_horas, arquivo)
                    VALUES (?,?,?,?,?,?,?)
                """, (
                    competencia, ciclo, f["sigla"],
                    int(f.get("qtd_colaboradores") or 0),
                    float(f.get("saldo_positivo_horas") or 0),
                    float(f.get("saldo_negativo_horas") or 0),
                    arquivo,
                ))

            for tipo, lista in (("positivo", top_positivo or []), ("negativo", top_negativo or [])):
                for i, c in enumerate(lista[:10], start=1):
                    con.execute("""
                        INSERT INTO banco_horas_top_colaboradores
                            (competencia, ciclo_fechamento, tipo, posicao,
                             matricula, nome, sigla, saldo_horas)
                        VALUES (?,?,?,?,?,?,?,?)
                    """, (
                        competencia, ciclo, tipo, i,
                        c.get("matricula", ""), c.get("nome", ""),
                        c.get("sigla", ""), float(c.get("saldo_horas") or 0),
                    ))

    return {
        "filiais": len(filiais),
        "top_colaboradores": len((top_positivo or [])[:10]) + len((top_negativo or [])[:10]),
    }


def consultar_banco_horas_filiais(competencia: str | None = None) -> list[dict]:
    """Retorna os totais por filial do banco de horas, do mais recente ao mais antigo."""
    criar_tabelas()
    where, params = [], []
    if competencia:
        where.append("competencia = ?"); params.append(competencia)
    sql = "SELECT * FROM banco_horas_filiais"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY competencia DESC, sigla ASC"
    with _conn() as con:
        rows = con.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


def consultar_banco_horas_top(competencia: str | None = None,
                               tipo: str | None = None) -> list[dict]:
    """Retorna os Top 10 colaboradores (positivo/negativo) do banco de horas."""
    criar_tabelas()
    where, params = [], []
    if competencia:
        where.append("competencia = ?"); params.append(competencia)
    if tipo:
        where.append("tipo = ?"); params.append(tipo)
    sql = "SELECT * FROM banco_horas_top_colaboradores"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY competencia DESC, tipo ASC, posicao ASC"
    with _conn() as con:
        rows = con.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


def meses_disponiveis_banco_horas() -> list[str]:
    """Retorna as competências ('AAAA-MM') com banco de horas já importado, mais recente primeiro."""
    criar_tabelas()
    with _conn() as con:
        rows = con.execute(
            "SELECT DISTINCT competencia FROM banco_horas_filiais ORDER BY competencia DESC"
        ).fetchall()
    return [r["competencia"] for r in rows]


# =============================================================================
# 💾 BACKUP AUTOMÁTICO
# =============================================================================
# Exporta as tabelas do Postgres (fonte de verdade) para um .db SQLite local
# em Data/backups/ — redundância de segurança caso o Supabase fique
# inacessível, não um mecanismo de leitura/gravação do app (o app sempre lê
# e grava direto no Postgres).

BACKUP_DIR      = os.path.join(os.path.dirname(DB_PATH), "backups")
BACKUP_RETENCAO = 30   # dias — backups mais antigos são removidos automaticamente

_TABELAS_BACKUP = (
    "envios_divergencias", "envios_faltas", "resumo_mensal", "fechamentos",
    "historico_indicadores", "historico_fechamentos_ponto", "emails_filiais",
    "banco_horas_filiais", "banco_horas_top_colaboradores",
)


def fazer_backup(forcar: bool = False) -> str | None:
    """
    Exporta as tabelas do Postgres para Data/backups/gestao_ponto_AAAA-MM-DD.db.
    Por padrão só faz um backup por dia (ignora se já existir).
    Com forcar=True cria mesmo que já exista (sobrescreve).
    Retorna o caminho do arquivo de backup ou None se não foi necessário/falhou.
    """
    os.makedirs(BACKUP_DIR, exist_ok=True)
    nome_backup = f"gestao_ponto_{agora_br().strftime('%Y-%m-%d')}.db"
    caminho_backup = os.path.join(BACKUP_DIR, nome_backup)

    if not forcar and os.path.exists(caminho_backup):
        return None   # já foi feito hoje

    # Grava num .tmp e só troca pelo definitivo no final — evita deixar um
    # backup pela metade se a exportação falhar no meio do caminho.
    caminho_tmp = caminho_backup + ".tmp"
    if os.path.exists(caminho_tmp):
        os.remove(caminho_tmp)

    dst = None
    try:
        dst = sqlite3.connect(caminho_tmp)
        with _conn() as con:
            for tabela in _TABELAS_BACKUP:
                cur = con.execute(f"SELECT * FROM {tabela}")
                colunas = [d.name for d in cur.description]
                linhas = cur.fetchall()
                cols_sql = ", ".join(f'"{c}"' for c in colunas)
                dst.execute(f"CREATE TABLE \"{tabela}\" ({cols_sql})")
                if linhas:
                    placeholders = ", ".join("?" * len(colunas))
                    dst.executemany(
                        f"INSERT INTO \"{tabela}\" VALUES ({placeholders})",
                        [tuple(row[c] for c in colunas) for row in linhas],
                    )
        dst.commit()
        dst.close()
        os.replace(caminho_tmp, caminho_backup)
        _limpar_backups_antigos()
        return caminho_backup
    except Exception as e:
        if dst is not None:
            dst.close()
        try:
            if os.path.exists(caminho_tmp):
                os.remove(caminho_tmp)
        except Exception:
            pass
        registrar_log(f"Erro no backup: {e}")
        return None


def _limpar_backups_antigos():
    """Remove backups com mais de BACKUP_RETENCAO dias."""
    if not os.path.isdir(BACKUP_DIR):
        return
    limite = agora_br() - timedelta(days=BACKUP_RETENCAO)
    for arq in os.listdir(BACKUP_DIR):
        if not arq.startswith("gestao_ponto_") or not arq.endswith(".db"):
            continue
        caminho = os.path.join(BACKUP_DIR, arq)
        try:
            data_mod = datetime.fromtimestamp(os.path.getmtime(caminho))
            if data_mod < limite:
                os.remove(caminho)
        except Exception:
            pass


def listar_backups() -> list[dict]:
    """Retorna lista de backups disponíveis com nome, tamanho e data."""
    if not os.path.isdir(BACKUP_DIR):
        return []
    backups = []
    for arq in sorted(os.listdir(BACKUP_DIR), reverse=True):
        if not arq.startswith("gestao_ponto_") or not arq.endswith(".db"):
            continue
        caminho = os.path.join(BACKUP_DIR, arq)
        backups.append({
            "arquivo":   arq,
            "caminho":   caminho,
            "tamanho_kb": round(os.path.getsize(caminho) / 1024, 1),
            "data":      datetime.fromtimestamp(os.path.getmtime(caminho)).strftime("%d/%m/%Y %H:%M"),
        })
    return backups


def restaurar_backup(caminho_backup: str) -> bool:
    """
    Restaura um backup por cima da cópia local (Data/gestao_ponto.db) —
    NÃO grava de volta no Postgres. Útil só para inspecionar um backup
    antigo localmente (ex.: abrir com um cliente SQLite); para restaurar de
    fato os dados de produção é preciso importar o .db no Postgres manualmente.
    Faz um backup do estado atual antes de restaurar (segurança).
    """
    if not os.path.exists(caminho_backup):
        return False
    try:
        # Salva o estado atual antes de restaurar
        fazer_backup(forcar=True)
        src = sqlite3.connect(caminho_backup)
        dst = sqlite3.connect(DB_PATH)
        src.backup(dst)
        src.close()
        dst.close()
        return True
    except Exception as e:
        registrar_log(f"Erro ao restaurar backup: {e}")
        return False


def registrar_log(mensagem: str):
    """Log simples em arquivo — evita importar utils para não criar dependência circular."""
    try:
        log_dir = os.path.join(os.path.dirname(DB_PATH))
        os.makedirs(log_dir, exist_ok=True)
        log_path = os.path.join(log_dir, "db_manager.log")
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"[{agora_br().strftime('%Y-%m-%d %H:%M:%S')}] {mensagem}\n")
    except Exception:
        pass


# =============================================================================
# Instância global (importável como `from db_manager import DB`)
# =============================================================================

class _DB:
    """Namespace para acesso limpo: DB.salvar_divergencias(...)"""
    criar_tabelas            = staticmethod(criar_tabelas)
    salvar_divergencias      = staticmethod(salvar_divergencias)
    salvar_faltas            = staticmethod(salvar_faltas)
    atualizar_status_divergencia = staticmethod(atualizar_status_divergencia)
    atualizar_status_falta   = staticmethod(atualizar_status_falta)
    consultar_divergencias   = staticmethod(consultar_divergencias)
    consultar_faltas         = staticmethod(consultar_faltas)
    meses_disponiveis        = staticmethod(meses_disponiveis)
    consultar_resumo_mensal  = staticmethod(consultar_resumo_mensal)
    recalcular_todos_resumos_mensais = staticmethod(recalcular_todos_resumos_mensais)
    # Ciclo de fechamento (12 do mês anterior → 11 do mês da competência)
    calcular_ciclo_fechamento  = staticmethod(calcular_ciclo_fechamento)
    competencia_do_ciclo_atual = staticmethod(competencia_do_ciclo_atual)
    meta_dias_fechamento       = staticmethod(meta_dias_fechamento)
    DIA_INICIO_TRATAMENTO      = DIA_INICIO_TRATAMENTO
    DIA_PRAZO_FECHAMENTO       = DIA_PRAZO_FECHAMENTO
    # Governança — indicadores
    salvar_fechamento               = staticmethod(salvar_fechamento)
    consultar_fechamentos           = staticmethod(consultar_fechamentos)
    registrar_historico_indicadores = staticmethod(registrar_historico_indicadores)
    consultar_historico_indicadores = staticmethod(consultar_historico_indicadores)
    recalcular_historico_todos      = staticmethod(recalcular_historico_todos)
    # Auditoria — histórico de fechamentos de ponto
    calcular_fechamento_competencia  = staticmethod(calcular_fechamento_competencia)
    salvar_historico_fechamento      = staticmethod(salvar_historico_fechamento)
    consultar_historico_fechamentos  = staticmethod(consultar_historico_fechamentos)
    recalcular_todos_fechamentos     = staticmethod(recalcular_todos_fechamentos)
    # E-mails da financeira por filial (tabela emails_filiais)
    consultar_emails_filiais    = staticmethod(consultar_emails_filiais)
    upsert_email_filial         = staticmethod(upsert_email_filial)
    definir_ativo_email_filial  = staticmethod(definir_ativo_email_filial)
    remover_email_filial        = staticmethod(remover_email_filial)
    # Banco de Horas — fechamento trimestral
    calcular_ciclo_trimestral      = staticmethod(calcular_ciclo_trimestral)
    salvar_banco_horas             = staticmethod(salvar_banco_horas)
    consultar_banco_horas_filiais  = staticmethod(consultar_banco_horas_filiais)
    consultar_banco_horas_top      = staticmethod(consultar_banco_horas_top)
    meses_disponiveis_banco_horas  = staticmethod(meses_disponiveis_banco_horas)
    MESES_FECHAMENTO_TRIMESTRAL    = MESES_FECHAMENTO_TRIMESTRAL
    # Utilitários
    migrar_json              = staticmethod(migrar_json)
    info_banco               = staticmethod(info_banco)
    fazer_backup             = staticmethod(fazer_backup)
    listar_backups           = staticmethod(listar_backups)
    restaurar_backup         = staticmethod(restaurar_backup)

DB = _DB()


# =============================================================================
# ▶️  Execução direta — migra o JSON e exibe relatório
# =============================================================================

if __name__ == "__main__":
    import sys

    print("\n" + "=" * 60)
    print("  🗄️  DB Manager")
    print("=" * 60)

    # Detecta caminho do JSON automaticamente
    json_path = os.path.join(_ROOT_DIR, "Data", "historico_envios.json")
    if len(sys.argv) > 1:
        json_path = sys.argv[1]

    if os.path.exists(json_path):
        print(f"\n  📂 Migrando: {json_path}")
        resultado = migrar_json(json_path)
        print(f"  ✅ Divergências migradas : {resultado.get('divergencias_migradas', 0)}")
        print(f"  ✅ Faltas migradas       : {resultado.get('faltas_migradas', 0)}")
        print(f"  ✅ Total                 : {resultado.get('total', 0)}")
    else:
        print(f"\n  ⚠️  JSON não encontrado em: {json_path}")
        print("  Criando banco vazio...")
        criar_tabelas()

    info = info_banco()
    print(f"\n  🗄️  Banco: {info['caminho']}")
    print(f"  📦 Tamanho: {info['tamanho_kb']} KB")
    for tab, qtd in info["tabelas"].items():
        print(f"  📋 {tab:<28}: {qtd} registro(s)")

    # Exibe resumo mensal gravado
    resumos = consultar_resumo_mensal()
    if resumos:
        print(f"\n  📊 Resumo Mensal:")
        print(f"  {'Mês':<10} {'Tipo':<15} {'Filiais':<9} {'Ocorrências':<13} {'Responderam':<13} {'Pendentes'}")
        print("  " + "─" * 65)
        for r in resumos:
            print(
                f"  {r['mes_referencia']:<10} {r['tipo']:<15} "
                f"{r['total_filiais']:<9} {r['total_ocorrencias']:<13} "
                f"{r['filiais_responderam']:<13} {r['filiais_pendentes']}"
            )

    print(f"\n  ✅ Concluído! Abra o DB Browser e aponte para:\n  {info['caminho']}\n")
