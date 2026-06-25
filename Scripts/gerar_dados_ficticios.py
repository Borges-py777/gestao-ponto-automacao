"""
gerar_dados_ficticios.py
========================
Gera um banco de dados SQLite de demonstração com dados 100% fictícios.
Execute este script antes de usar o projeto pela primeira vez.

Uso:
    python scripts/gerar_dados_ficticios.py

Saída:
    Data/sample/gestao_ponto_sample.db
"""

import sqlite3
import random
from pathlib import Path
from datetime import date, timedelta, datetime

# ---------------------------------------------------------------------------
# Dados fictícios fixos (sem dependência de bibliotecas externas)
# ---------------------------------------------------------------------------

NOMES = [
    "Ana Paula Ferreira", "Bruno Oliveira Santos", "Carlos Eduardo Lima",
    "Daniela Costa Souza", "Eduardo Martins Pereira", "Fernanda Alves Rocha",
    "Gabriel Silva Mendes", "Helena Barbosa Cruz", "Igor Nascimento Teixeira",
    "Juliana Cardoso Freitas", "Kevin Rodrigues Moura", "Larissa Gomes Pinto",
    "Marcos Vinícius Araújo", "Natália Correia Dias", "Otávio Cunha Lopes",
    "Patricia Monteiro Reis", "Rafael Henrique Nunes", "Sabrina Tavares Lima",
    "Thiago Batista Campos", "Vanessa Ribeiro Farias", "William Costa Melo",
    "Yasmin Ferreira Borges", "Alexandre Pires Duarte", "Beatriz Sousa Carvalho",
    "Caio Almeida Vasconcelos",
]

FILIAIS = [
    "Filial Norte",
    "Filial Sul",
    "Filial Centro",
    "Filial Leste",
    "Filial Oeste",
]

EMAILS_FILIAIS = {
    "Filial Norte":   "filial.norte@empresa-demo.com.br",
    "Filial Sul":     "filial.sul@empresa-demo.com.br",
    "Filial Centro":  "filial.centro@empresa-demo.com.br",
    "Filial Leste":   "filial.leste@empresa-demo.com.br",
    "Filial Oeste":   "filial.oeste@empresa-demo.com.br",
}

CARGOS = [
    "Auxiliar Administrativo", "Analista de RH", "Supervisor de Vendas",
    "Técnico de TI", "Assistente Financeiro", "Coordenador Operacional",
    "Vendedor", "Estoquista", "Recepcionista", "Motorista",
]

TIPOS_DIVERGENCIA = [
    "Atraso na entrada",
    "Saída antecipada",
    "Falta de registro de ponto",
    "Intervalo excedido",
    "Hora extra não autorizada",
]

TURNOS = ["08:00–17:00", "09:00–18:00", "07:00–16:00", "12:00–21:00"]

# ---------------------------------------------------------------------------
# Setup do banco
# ---------------------------------------------------------------------------

OUTPUT_DIR = Path("Data/sample")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = OUTPUT_DIR / "gestao_ponto_sample.db"

# Remove banco anterior se existir
if DB_PATH.exists():
    DB_PATH.unlink()

conn = sqlite3.connect(DB_PATH)
cursor = conn.cursor()

print("🏗️  Criando estrutura do banco de dados...")

# ---------------------------------------------------------------------------
# Tabelas
# ---------------------------------------------------------------------------

cursor.executescript("""
    CREATE TABLE IF NOT EXISTS filiais (
        id          INTEGER PRIMARY KEY AUTOINCREMENT,
        nome        TEXT NOT NULL UNIQUE,
        email       TEXT NOT NULL,
        ativa       INTEGER DEFAULT 1
    );

    CREATE TABLE IF NOT EXISTS funcionarios (
        id          INTEGER PRIMARY KEY AUTOINCREMENT,
        nome        TEXT NOT NULL,
        matricula   TEXT NOT NULL UNIQUE,
        filial_id   INTEGER NOT NULL,
        cargo       TEXT,
        turno       TEXT,
        ativo       INTEGER DEFAULT 1,
        FOREIGN KEY (filial_id) REFERENCES filiais(id)
    );

    CREATE TABLE IF NOT EXISTS divergencias (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        funcionario_id  INTEGER NOT NULL,
        filial_id       INTEGER NOT NULL,
        data_ocorrencia TEXT NOT NULL,
        tipo            TEXT NOT NULL,
        descricao       TEXT,
        resolvido       INTEGER DEFAULT 0,
        data_registro   TEXT DEFAULT (date('now')),
        FOREIGN KEY (funcionario_id) REFERENCES funcionarios(id),
        FOREIGN KEY (filial_id)      REFERENCES filiais(id)
    );

    CREATE TABLE IF NOT EXISTS faltas (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        funcionario_id  INTEGER NOT NULL,
        filial_id       INTEGER NOT NULL,
        data_falta      TEXT NOT NULL,
        justificada     INTEGER DEFAULT 0,
        observacao      TEXT,
        FOREIGN KEY (funcionario_id) REFERENCES funcionarios(id),
        FOREIGN KEY (filial_id)      REFERENCES filiais(id)
    );

    CREATE TABLE IF NOT EXISTS historico_envios (
        id              INTEGER PRIMARY KEY AUTOINCREMENT,
        filial_id       INTEGER,
        tipo_relatorio  TEXT NOT NULL,
        data_envio      TEXT NOT NULL,
        status          TEXT DEFAULT 'enviado',
        destinatario    TEXT,
        FOREIGN KEY (filial_id) REFERENCES filiais(id)
    );
""")

# ---------------------------------------------------------------------------
# Popular filiais
# ---------------------------------------------------------------------------

print("📍 Inserindo filiais...")
for nome, email in EMAILS_FILIAIS.items():
    cursor.execute(
        "INSERT INTO filiais (nome, email) VALUES (?, ?)",
        (nome, email)
    )

# ---------------------------------------------------------------------------
# Popular funcionários
# ---------------------------------------------------------------------------

print("👥 Inserindo funcionários...")
for i, nome in enumerate(NOMES):
    filial_id = (i % len(FILIAIS)) + 1
    cursor.execute("""
        INSERT INTO funcionarios (nome, matricula, filial_id, cargo, turno)
        VALUES (?, ?, ?, ?, ?)
    """, (
        nome,
        f"MAT{i+1:04d}",
        filial_id,
        random.choice(CARGOS),
        random.choice(TURNOS),
    ))

# ---------------------------------------------------------------------------
# Popular divergências (últimas 8 semanas)
# ---------------------------------------------------------------------------

print("⚠️  Gerando divergências fictícias...")
today = date.today()

for _ in range(60):
    dias_atras   = random.randint(1, 56)
    data_ocorr   = today - timedelta(days=dias_atras)
    func_id      = random.randint(1, len(NOMES))
    filial_id    = ((func_id - 1) % len(FILIAIS)) + 1
    tipo         = random.choice(TIPOS_DIVERGENCIA)
    resolvido    = random.choices([0, 1], weights=[40, 60])[0]

    cursor.execute("""
        INSERT INTO divergencias (funcionario_id, filial_id, data_ocorrencia, tipo, resolvido)
        VALUES (?, ?, ?, ?, ?)
    """, (func_id, filial_id, data_ocorr.isoformat(), tipo, resolvido))

# ---------------------------------------------------------------------------
# Popular faltas (últimas 8 semanas)
# ---------------------------------------------------------------------------

print("📅 Gerando faltas fictícias...")
for _ in range(40):
    dias_atras   = random.randint(1, 56)
    data_falta   = today - timedelta(days=dias_atras)
    # Pula finais de semana
    if data_falta.weekday() >= 5:
        continue
    func_id      = random.randint(1, len(NOMES))
    filial_id    = ((func_id - 1) % len(FILIAIS)) + 1
    justificada  = random.choices([0, 1], weights=[60, 40])[0]

    cursor.execute("""
        INSERT INTO faltas (funcionario_id, filial_id, data_falta, justificada)
        VALUES (?, ?, ?, ?)
    """, (func_id, filial_id, data_falta.isoformat(), justificada))

# ---------------------------------------------------------------------------
# Popular histórico de envios
# ---------------------------------------------------------------------------

print("📧 Gerando histórico de envios fictício...")
tipos = ["semanal", "faltas"]
status_opts = ["enviado", "enviado", "enviado", "falha"]

for semana in range(8):
    for filial_id in range(1, len(FILIAIS) + 1):
        for tipo in tipos:
            data_env = today - timedelta(weeks=semana, days=random.randint(0, 2))
            cursor.execute("""
                INSERT INTO historico_envios (filial_id, tipo_relatorio, data_envio, status, destinatario)
                VALUES (?, ?, ?, ?, ?)
            """, (
                filial_id,
                tipo,
                datetime.combine(data_env, datetime.min.time()).isoformat(),
                random.choice(status_opts),
                EMAILS_FILIAIS[FILIAIS[filial_id - 1]],
            ))

# ---------------------------------------------------------------------------
# Finalizar
# ---------------------------------------------------------------------------

conn.commit()
conn.close()

print()
print("=" * 55)
print(f"✅  Banco de demonstração criado com sucesso!")
print(f"📁  Local: {DB_PATH.resolve()}")
print()
print("   Dados gerados:")
print(f"   • {len(FILIAIS)} filiais fictícias")
print(f"   • {len(NOMES)} funcionários fictícios")
print(f"   • ~60 divergências (últimas 8 semanas)")
print(f"   • ~40 faltas      (últimas 8 semanas)")
print(f"   • Histórico de envios das últimas 8 semanas")
print()
print("⚠️   Todos os dados são 100% fictícios.")
print("    Nenhum dado real foi utilizado.")
print("=" * 55)
