"""
conftest.py — configuração compartilhada dos testes.

Regra de ouro: os testes NUNCA tocam o banco real, o servidor SMTP nem o
arquivo .env. Por isso, antes de importar qualquer módulo do projeto, este
arquivo:

  1. coloca Utils/ e Scripts/ no sys.path (os módulos se importam entre si
     pelo nome simples, ex.: `from tempo_br import agora_br`);
  2. desliga o `load_dotenv` (senão o .env local, com credenciais reais,
     seria carregado ao importar utils/database);
  3. troca o módulo `database` por um falso que levanta erro se alguém
     tentar abrir conexão com o Postgres;
  4. cria um `tkinter` de mentira se ele não existir (servidores de CI sem
     interface gráfica), pois utils.py o importa no topo.
"""

import os
import sys
import types
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent

for pasta in ("Scripts", "Utils"):
    caminho = str(RAIZ / pasta)
    if caminho not in sys.path:
        sys.path.insert(0, caminho)

# 2) .env nunca é lido durante os testes
try:
    import dotenv

    dotenv.load_dotenv = lambda *args, **kwargs: False
except ImportError:  # pragma: no cover
    pass

# 3) banco de dados falso: qualquer tentativa de conexão falha alto e claro
_database_falso = types.ModuleType("database")


class SqlConnection:  # noqa: D101 - só para satisfazer o import
    pass


def _sem_banco(*args, **kwargs):
    raise RuntimeError("Os testes não podem acessar o banco de dados.")


_database_falso.SqlConnection = SqlConnection
_database_falso.get_connection = _sem_banco
sys.modules["database"] = _database_falso

# 4) tkinter de mentira quando não houver interface gráfica
try:
    import tkinter  # noqa: F401
except Exception:  # pragma: no cover
    _tk = types.ModuleType("tkinter")
    _tk.Tk = object
    _tk.filedialog = types.SimpleNamespace()
    sys.modules["tkinter"] = _tk

import pytest  # noqa: E402


@pytest.fixture(autouse=True)
def ambiente_limpo(monkeypatch):
    """Remove variáveis sensíveis do ambiente de cada teste."""
    for nome in ("APP_USERS", "DATABASE_URL", "SMTP_SENHA", "SMTP_REMETENTE"):
        monkeypatch.delenv(nome, raising=False)
    yield
