"""
database.py
─────────────────────────────────────────────────────────────────────────────
Camada de conexão com o PostgreSQL (Supabase).

Lê DATABASE_URL do ambiente (.env local ou secrets da plataforma de deploy)
e expõe get_connection(), usado por db_manager.py como substituto direto do
sqlite3.connect() anterior.

SqlConnection adapta a conexão psycopg2 ao estilo sqlite3.Connection
(.execute()/.executescript() direto na conexão, sem precisar abrir cursor
manualmente) — isso permite que o restante do db_manager.py continue
chamando `con.execute(sql, params)` exatamente como antes. Os placeholders
`?` das queries (herdados do SQLite) são convertidos para `%s` (psycopg2)
automaticamente a cada chamada.

DATABASE_URL — connection string do Supabase (Settings → Database →
Connection Pooling → Transaction, porta 6543):
    postgresql://postgres.xxxxx:SENHA@aws-0-xxxx.pooler.supabase.com:6543/postgres
─────────────────────────────────────────────────────────────────────────────
"""

import os
import threading
from contextlib import contextmanager

import psycopg2
import psycopg2.extras
import psycopg2.pool

# ── Caminhos base ─────────────────────────────────────────────────────────
_UTILS_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_UTILS_DIR)

# ── python-dotenv (opcional mas recomendado) ───────────────────────────────
try:
    from dotenv import load_dotenv
    _env_path = os.path.join(_ROOT_DIR, ".env")
    if os.path.exists(_env_path):
        load_dotenv(_env_path, override=True)
except ImportError:
    pass   # sem dotenv: usa os.environ normalmente (ex.: secrets do Streamlit Cloud)

DATABASE_URL = os.getenv("DATABASE_URL", "")

# ── Pool de conexões ─────────────────────────────────────────────────────
# Cada consulta abrindo uma conexão nova (TCP + TLS + autenticação) contra o
# Supabase é caro em latência de rede — um dashboard com ~10 consultas por
# carregamento paga esse custo 10x. O pool reaproveita conexões já abertas
# entre as chamadas, dentro do mesmo processo.
_pool_lock = threading.Lock()
_pool: psycopg2.pool.ThreadedConnectionPool | None = None


def _get_pool() -> psycopg2.pool.ThreadedConnectionPool:
    global _pool
    if _pool is None:
        with _pool_lock:
            if _pool is None:  # checagem dupla — evita criar 2 pools em corrida
                _pool = psycopg2.pool.ThreadedConnectionPool(1, 5, dsn=DATABASE_URL)
    return _pool


class SqlConnection:
    """Adapta uma conexão psycopg2 ao estilo sqlite3.Connection.

    Mantém `.execute()` disponível direto na conexão (sem cursor explícito)
    e converte `?` → `%s` nos placeholders, para que as queries escritas
    originalmente para SQLite continuem funcionando sem reescrita.
    """

    def __init__(self, raw):
        self._raw = raw

    def execute(self, sql: str, params=None):
        cur = self._raw.cursor()
        cur.execute(sql.replace("?", "%s"), params or ())
        return cur

    def executescript(self, sql: str):
        # psycopg2 executa múltiplos statements separados por ';' numa só
        # chamada — não precisa de um método dedicado como o sqlite3.
        cur = self._raw.cursor()
        cur.execute(sql)
        return cur

    def commit(self):
        self._raw.commit()

    def rollback(self):
        self._raw.rollback()

    def close(self):
        self._raw.close()


@contextmanager
def get_connection():
    """Context manager que empresta uma conexão do pool, comita e devolve
    com segurança (em vez de abrir/fechar uma conexão nova a cada chamada)."""
    if not DATABASE_URL:
        raise RuntimeError(
            "DATABASE_URL nao configurada. Defina no .env (local, chave "
            "DATABASE_URL=...) ou nos secrets da plataforma de deploy - "
            "connection string do Supabase, Settings > Database > "
            "Connection Pooling > Transaction (porta 6543)."
        )

    pool = _get_pool()
    raw = pool.getconn()
    raw.cursor_factory = psycopg2.extras.RealDictCursor
    con = SqlConnection(raw)
    try:
        yield con
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        pool.putconn(raw)


def testar_conexao() -> tuple[bool, str]:
    """Testa se dá pra conectar ao Supabase e executar uma query simples.
    Retorna (ok, mensagem) — usado no boot da aplicação para diagnóstico rápido.
    """
    try:
        with get_connection() as con:
            cur = con.execute("SELECT version()")
            row = cur.fetchone()
        versao = row["version"].split(",")[0] if row else "?"
        return True, f"Conectado ao Postgres - {versao}"
    except Exception as e:
        return False, str(e)


if __name__ == "__main__":
    ok, msg = testar_conexao()
    print(f"\n{'✅' if ok else '❌'} {msg}\n")
