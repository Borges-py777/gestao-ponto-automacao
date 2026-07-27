"""
migrar_sqlite_para_supabase.py
─────────────────────────────────────────────────────────────────────────────
Migra os dados de um banco SQLite (.db) para o Postgres do Supabase apontado
por DATABASE_URL (.env). Copia tabela por tabela, coluna por coluna — mesmos
nomes e mesma ordem entre os dois esquemas (schemas espelhados desde a
adaptação de db_manager.py para Postgres) — preservando id e timestamps
originais (importante para as tabelas de auditoria/governança).

Uso:
    python Scripts/migrar_sqlite_para_supabase.py --sqlite Data/sample/gestao_ponto_sample.db
    python Scripts/migrar_sqlite_para_supabase.py --sqlite Data/gestao_ponto.db
    python Scripts/migrar_sqlite_para_supabase.py --sqlite Data/gestao_ponto.db --limpar-antes

--limpar-antes  apaga (TRUNCATE) todas as tabelas no Postgres antes de copiar
                 — usado para descartar uma migração de teste antes da real.
─────────────────────────────────────────────────────────────────────────────
"""

import argparse
import os
import sqlite3
import sys

_SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_SCRIPTS_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

from db_manager import _conn, criar_tabelas  # type: ignore[import-untyped]

# Ordem de cópia — sem FKs entre elas, mas segue a ordem do schema
TABELAS = [
    "envios_divergencias",
    "envios_faltas",
    "resumo_mensal",
    "fechamentos",
    "historico_indicadores",
    "historico_fechamentos_ponto",
]


def _colunas_sqlite(sqlite_con: sqlite3.Connection, tabela: str) -> list[str]:
    cur = sqlite_con.execute(f"PRAGMA table_info({tabela})")
    return [row[1] for row in cur.fetchall()]  # row[1] = nome da coluna


def _limpar_postgres(con):
    print("\n[LIMPEZA] Apagando tabelas no Postgres (--limpar-antes)...")
    tabelas_sql = ", ".join(TABELAS)
    con.execute(f"TRUNCATE TABLE {tabelas_sql} RESTART IDENTITY")
    print("   OK - tabelas esvaziadas e sequences reiniciadas.")


def _reset_sequence(con, tabela: str):
    """Ajusta a sequence do SERIAL para continuar após o maior id migrado."""
    cur = con.execute(f"SELECT MAX(id) AS maxid FROM {tabela}")
    row = cur.fetchone()
    maxid = row["maxid"] if row else None
    if maxid:
        con.execute(
            "SELECT setval(pg_get_serial_sequence(%s, 'id'), %s)",
            (tabela, maxid),
        )


def migrar(sqlite_path: str, limpar_antes: bool = False) -> dict:
    if not os.path.exists(sqlite_path):
        raise FileNotFoundError(f"Banco SQLite não encontrado: {sqlite_path}")

    criar_tabelas()  # garante schema no Postgres antes de copiar

    sqlite_con = sqlite3.connect(sqlite_path)
    sqlite_con.row_factory = sqlite3.Row

    resultado = {}

    with _conn() as pg_con:
        if limpar_antes:
            _limpar_postgres(pg_con)

        for tabela in TABELAS:
            existe = sqlite_con.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name=?",
                (tabela,),
            ).fetchone()
            if not existe:
                print(f"[SKIP] {tabela}: nao existe no SQLite de origem, pulando.")
                resultado[tabela] = 0
                continue

            colunas = _colunas_sqlite(sqlite_con, tabela)
            linhas = sqlite_con.execute(f"SELECT * FROM {tabela}").fetchall()

            if not linhas:
                print(f"[SKIP] {tabela}: 0 registros no SQLite, nada a copiar.")
                resultado[tabela] = 0
                continue

            placeholders = ", ".join(["?"] * len(colunas))
            colunas_sql = ", ".join(colunas)
            insert_sql = (
                f"INSERT INTO {tabela} ({colunas_sql}) VALUES ({placeholders}) "
                f"ON CONFLICT (id) DO NOTHING"
            )

            gravados = 0
            for linha in linhas:
                valores = tuple(linha[c] for c in colunas)
                pg_con.execute(insert_sql, valores)
                gravados += 1

            _reset_sequence(pg_con, tabela)
            resultado[tabela] = gravados
            print(f"[OK] {tabela}: {gravados} registro(s) migrado(s).")

    sqlite_con.close()
    return resultado


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Migra dados do SQLite para o Supabase (Postgres).")
    parser.add_argument("--sqlite", required=True, help="Caminho do arquivo .db de origem")
    parser.add_argument("--limpar-antes", action="store_true", help="Apaga as tabelas no Postgres antes de copiar")
    args = parser.parse_args()

    print(f"\n{'=' * 60}")
    print(f"  Migração SQLite -> Supabase")
    print(f"  Origem: {args.sqlite}")
    print(f"{'=' * 60}")

    resultado = migrar(args.sqlite, limpar_antes=args.limpar_antes)

    print(f"\n{'=' * 60}")
    print(f"  Resumo:")
    for tabela, qtd in resultado.items():
        print(f"    {tabela:<32}: {qtd}")
    print(f"{'=' * 60}\n")
