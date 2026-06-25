"""
demo_dados.py
─────────────────────────────────────────────────────────────────────────────
Insere / remove dados fictícios no banco REAL (gestao_ponto.db) para
visualizar todos os KPIs e gráficos do dashboard_demo_bi.py.

Todos os registros são marcados com  observacoes = "DEMO"
e podem ser removidos sem afetar nenhum dado real.

Uso:
    python Scripts/demo_dados.py            → insere dados demo
    python Scripts/demo_dados.py --limpar   → remove dados demo
─────────────────────────────────────────────────────────────────────────────
Castrillon Autopeças  |  By: LuCa$
─────────────────────────────────────────────────────────────────────────────
"""

import os
import sys
import json
import random
import sqlite3
from datetime import datetime, timedelta

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR   = os.path.dirname(_SCRIPT_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

from db_manager import DB_PATH, criar_tabelas, _atualizar_resumo_mensal  # type: ignore[import-untyped]

random.seed(2026)
MARCA = "DEMO"


# ═══════════════════════════════════════════════════════════════════════════
# CONSTANTES DE DOMÍNIO
# ═══════════════════════════════════════════════════════════════════════════

SIGLAS = [
    "GNA","MTZ","QMA","PLA","MDO","VGA","ROO","SNP","SOR","TGA",
    "GTA","AFL","PVA","CAC","LUB","CPA","REI","JNA","LRV","ANA",
    "GN2","GN3","ITU","LUZ","JAT","CAT","CCL","ARI","PVH","VIL",
    "ROL","JAR","STR","ITA","NPG","BAL","IMP","MBA","TNA","MTB",
    "PMS","GUR","BCB","ALT","BL1","BL2","PPB","RED","PRG","CAS",
]

TIPOS_DIV = [
    "* Ausência sem justificativa",
    "* Banco de Horas",
    "* Hora Extra não autorizada",
    "* Atraso na entrada",
    "* Saída antecipada",
]

ABAS = ["Divergências", "Ponto Eletrônico", "Controle", "DP"]

# Meses para divergências — cobre set/2025 → mai/2026
# (não interfere com dados reais de jun/2026)
MESES_DIV = [
    # (mes_referencia,  data_base_envio,        n_filiais)
    ("2025-09", "2025-09-08 08:30",  26),
    ("2025-10", "2025-10-06 09:00",  30),
    ("2025-11", "2025-11-03 08:45",  33),
    ("2025-12", "2025-12-01 09:15",  28),
    ("2026-01", "2026-01-05 08:30",  32),
    ("2026-02", "2026-02-02 09:00",  34),
    ("2026-03", "2026-03-03 08:45",  36),
    ("2026-04", "2026-04-07 09:15",  33),
    ("2026-05", "2026-05-05 08:30",  30),
]

# Pesos de status por mês: [Concluído, Respondido, Ag.Ajuste, Ag.Resposta, Erro]
# Quanto mais antigo o mês, mais resolvido (maior peso em Concluído)
STATUS_PESOS_DIV = {
    "2025-09": [78, 14,  6,  1,  1],
    "2025-10": [65, 18, 10,  5,  2],
    "2025-11": [52, 22, 14,  9,  3],
    "2025-12": [42, 20, 16, 18,  4],
    "2026-01": [30, 22, 18, 26,  4],
    "2026-02": [20, 20, 20, 36,  4],
    "2026-03": [12, 16, 22, 46,  4],
    "2026-04": [ 5, 12, 18, 61,  4],
    "2026-05": [ 2,  6, 12, 76,  4],
}
STATUS_OPTS_DIV = [
    "Concluído", "Respondido", "Aguardando Ajuste", "Aguardando Resposta", "Erro"
]

MESES_FAL = [
    ("2025-09", "2025-09-10 09:00",  20),
    ("2025-10", "2025-10-08 08:30",  23),
    ("2025-11", "2025-11-05 09:15",  26),
    ("2025-12", "2025-12-03 08:45",  22),
    ("2026-01", "2026-01-07 09:00",  24),
    ("2026-02", "2026-02-04 08:30",  26),
    ("2026-03", "2026-03-05 09:00",  28),
    ("2026-04", "2026-04-09 08:45",  25),
    ("2026-05", "2026-05-07 09:15",  22),
]

STATUS_PESOS_FAL = {
    "2025-09": [72, 20,  8],
    "2025-10": [60, 25, 15],
    "2025-11": [48, 28, 24],
    "2025-12": [38, 26, 36],
    "2026-01": [28, 24, 48],
    "2026-02": [16, 22, 62],
    "2026-03": [ 8, 16, 76],
    "2026-04": [ 3, 10, 87],
    "2026-05": [ 1,  5, 94],
}
STATUS_OPTS_FAL = ["Concluído", "Respondido", "Aguardando Resposta"]


# ═══════════════════════════════════════════════════════════════════════════
# HELPERS
# ═══════════════════════════════════════════════════════════════════════════

def _escolher_status(mes: str, pesos_map: dict, opts: list) -> str:
    pesos = pesos_map.get(mes, [20] * len(opts))
    return random.choices(opts, weights=pesos, k=1)[0]


def _gerar_por_tipo(qtd_total: int) -> dict:
    """Distribui qtd_total entre 2-4 tipos aleatórios."""
    n = min(random.randint(2, 4), len(TIPOS_DIV))
    tipos = random.sample(TIPOS_DIV, n)
    if qtd_total <= 0:
        return {t: 0 for t in tipos}
    pontos = sorted(random.randint(0, qtd_total) for _ in range(n - 1))
    pontos = [0] + pontos + [qtd_total]
    return {tipos[i]: pontos[i + 1] - pontos[i] for i in range(n)}


def _add_dias(data_str: str, dias: int, hora: int | None = None) -> str:
    """Soma dias a 'AAAA-MM-DD HH:MM' usando timedelta (evita overflow de mês)."""
    dt = datetime.strptime(data_str[:16], "%Y-%m-%d %H:%M") + timedelta(days=dias)
    if hora is not None:
        dt = dt.replace(hour=hora, minute=random.randint(0, 59))
    return dt.strftime("%Y-%m-%d %H:%M")


def _datas_resposta(status: str, data_envio: str):
    data_resp = data_ajust = None
    if status in ("Respondido", "Aguardando Ajuste", "Concluído"):
        dias_r    = random.randint(1, 5)
        data_resp = _add_dias(data_envio, dias_r, random.randint(9, 17))
        if status == "Concluído":
            data_ajust = _add_dias(data_resp, random.randint(1, 4), random.randint(9, 17))
    return data_resp, data_ajust


def _conn_raw() -> sqlite3.Connection:
    con = sqlite3.connect(DB_PATH, timeout=10)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    return con


# ═══════════════════════════════════════════════════════════════════════════
# GERAÇÃO DE DADOS
# ═══════════════════════════════════════════════════════════════════════════

def gerar_divergencias() -> list[dict]:
    envios = []
    for mes, data_base, n_fil in MESES_DIV:
        for sigla in random.sample(SIGLAS, min(n_fil, len(SIGLAS))):
            status = _escolher_status(mes, STATUS_PESOS_DIV, STATUS_OPTS_DIV)
            status_envio = "Erro" if status == "Erro" else "Sucesso"
            qtd = random.randint(3, 65) if status_envio == "Sucesso" else 0
            respondeu = status in ("Respondido", "Aguardando Ajuste", "Concluído")
            ajustado  = status == "Concluído"
            data_resp, data_ajust = _datas_resposta(status, data_base)

            dt_envio = (datetime.strptime(data_base, "%Y-%m-%d %H:%M")
                        + timedelta(minutes=random.randint(0, 120))
                        ).strftime("%Y-%m-%d %H:%M")

            envios.append({
                "periodo_referencia": mes,
                "sigla":              sigla,
                "email":              f"dp.{sigla.lower()}@empresa-demo.com.br",
                "arquivo":            f"{sigla}_{mes.replace('-','_')}_Divergencias.xlsx",
                "data_envio":         dt_envio,
                "qtd_divergencias":   qtd,
                "por_tipo":           _gerar_por_tipo(qtd) if qtd > 0 else {},
                "aba_lida":           random.choice(ABAS),
                "status_envio":       status_envio,
                "status_final":       status,
                "respondeu":          respondeu,
                "ajustado":           ajustado,
                "data_resposta":      data_resp,
                "data_ajuste":        data_ajust,
                "tentativas":         1 if status_envio == "Sucesso" else random.randint(1, 2),
                "erro":               "Timeout SMTP" if status == "Erro" else "",
                "observacoes":        MARCA,
            })
    return envios


def gerar_faltas() -> list[dict]:
    envios = []
    for mes, data_base, n_fil in MESES_FAL:
        for sigla in random.sample(SIGLAS, min(n_fil, len(SIGLAS))):
            status = _escolher_status(mes, STATUS_PESOS_FAL, STATUS_OPTS_FAL)
            status_envio = random.choices(["Sucesso", "Erro"], weights=[96, 4])[0]
            total_f = random.randint(2, 45) if status_envio == "Sucesso" else 0
            qtd_col = random.randint(1, min(max(total_f, 1), 18))
            qtd_reg = total_f + random.randint(0, 5)
            respondeu  = status in ("Respondido", "Concluído")
            data_resp, _ = _datas_resposta(status, data_base)

            dt_envio = (datetime.strptime(data_base, "%Y-%m-%d %H:%M")
                        + timedelta(minutes=random.randint(0, 90))
                        ).strftime("%Y-%m-%d %H:%M")

            envios.append({
                "periodo_referencia": mes,
                "sigla":              sigla,
                "email":              f"dp.{sigla.lower()}@empresa-demo.com.br",
                "arquivo":            f"{sigla}_{mes.replace('-','_')}_Faltas.xlsx",
                "data_envio":         dt_envio,
                "total_faltas":       total_f,
                "qtd_colaboradores":  qtd_col,
                "qtd_registros":      qtd_reg,
                "status_envio":       status_envio,
                "status_final":       status if status_envio == "Sucesso" else "Erro",
                "respondeu":          respondeu,
                "data_resposta":      data_resp,
                "tentativas":         1 if status_envio == "Sucesso" else 2,
                "erro":               "Falha no envio" if status_envio == "Erro" else "",
                "observacoes":        MARCA,
            })
    return envios


# ═══════════════════════════════════════════════════════════════════════════
# INSERÇÃO (INSERT OR IGNORE — nunca sobrescreve dados reais)
# ═══════════════════════════════════════════════════════════════════════════

def _inserir_divergencias(envios: list[dict]) -> int:
    criar_tabelas()
    gravados = 0
    con = _conn_raw()
    try:
        for e in envios:
            cur = con.execute("""
                INSERT OR IGNORE INTO envios_divergencias
                    (mes_referencia, sigla, email, arquivo, data_envio,
                     qtd_divergencias, por_tipo, aba_lida,
                     status_envio, status_final,
                     respondeu, ajustado, data_resposta, data_ajuste,
                     tentativas, erro, observacoes)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                e["periodo_referencia"], e["sigla"], e["email"], e["arquivo"],
                e["data_envio"],
                int(e.get("qtd_divergencias") or 0),
                json.dumps(e.get("por_tipo") or {}, ensure_ascii=False),
                e.get("aba_lida", ""),
                e["status_envio"], e["status_final"],
                1 if e["respondeu"] else 0,
                1 if e["ajustado"]  else 0,
                e.get("data_resposta"), e.get("data_ajuste"),
                int(e.get("tentativas") or 1),
                e.get("erro", ""),
                e["observacoes"],
            ))
            if cur.rowcount:
                gravados += 1

        for mes in sorted({e["periodo_referencia"] for e in envios}):
            _atualizar_resumo_mensal(con, mes, "divergencias")
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()
    return gravados


def _inserir_faltas(envios: list[dict]) -> int:
    criar_tabelas()
    gravados = 0
    con = _conn_raw()
    try:
        for e in envios:
            cur = con.execute("""
                INSERT OR IGNORE INTO envios_faltas
                    (mes_referencia, sigla, email, arquivo, data_envio,
                     total_faltas, qtd_colaboradores, qtd_registros,
                     status_envio, status_final,
                     respondeu, data_resposta,
                     tentativas, erro, observacoes)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                e["periodo_referencia"], e["sigla"], e["email"], e["arquivo"],
                e["data_envio"],
                int(e.get("total_faltas")      or 0),
                int(e.get("qtd_colaboradores") or 0),
                int(e.get("qtd_registros")     or 0),
                e["status_envio"], e["status_final"],
                1 if e["respondeu"] else 0,
                e.get("data_resposta"),
                int(e.get("tentativas") or 1),
                e.get("erro", ""),
                e["observacoes"],
            ))
            if cur.rowcount:
                gravados += 1

        for mes in sorted({e["periodo_referencia"] for e in envios}):
            _atualizar_resumo_mensal(con, mes, "faltas")
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()
    return gravados


# ═══════════════════════════════════════════════════════════════════════════
# REMOÇÃO
# ═══════════════════════════════════════════════════════════════════════════

def limpar_demo():
    con = _conn_raw()
    try:
        meses_div = [r[0] for r in con.execute(
            "SELECT DISTINCT mes_referencia FROM envios_divergencias WHERE observacoes = ?", (MARCA,)
        ).fetchall()]
        meses_fal = [r[0] for r in con.execute(
            "SELECT DISTINCT mes_referencia FROM envios_faltas WHERE observacoes = ?", (MARCA,)
        ).fetchall()]

        cur_d = con.execute("DELETE FROM envios_divergencias WHERE observacoes = ?", (MARCA,))
        cur_f = con.execute("DELETE FROM envios_faltas       WHERE observacoes = ?", (MARCA,))

        for mes in meses_div:
            n = con.execute(
                "SELECT COUNT(*) FROM envios_divergencias WHERE mes_referencia = ?", (mes,)
            ).fetchone()[0]
            if n == 0:
                con.execute(
                    "DELETE FROM resumo_mensal WHERE mes_referencia = ? AND tipo = 'divergencias'",
                    (mes,)
                )
            else:
                _atualizar_resumo_mensal(con, mes, "divergencias")

        for mes in meses_fal:
            n = con.execute(
                "SELECT COUNT(*) FROM envios_faltas WHERE mes_referencia = ?", (mes,)
            ).fetchone()[0]
            if n == 0:
                con.execute(
                    "DELETE FROM resumo_mensal WHERE mes_referencia = ? AND tipo = 'faltas'",
                    (mes,)
                )
            else:
                _atualizar_resumo_mensal(con, mes, "faltas")

        con.commit()
        return cur_d.rowcount, cur_f.rowcount
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()


# ═══════════════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════════════

def _linha(char="=", n=60):
    print(char * n)

if __name__ == "__main__":
    LIMPAR = "--limpar" in sys.argv

    _linha()
    print("  Demo Dados  --  gestao_ponto.db")
    print(f"  {'Remocao' if LIMPAR else 'Insercao'} de dados ficticios  |  Castrillon")
    _linha()

    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)

    if LIMPAR:
        print("\n  Removendo registros DEMO do banco...")
        qtd_d, qtd_f = limpar_demo()
        print(f"\n  Divergencias removidas : {qtd_d}")
        print(f"  Faltas removidas       : {qtd_f}")
        print("\n  Banco limpo. Dados reais preservados.\n")
    else:
        print(f"\n  Gerando dados ficticios para {len(MESES_DIV)} meses...\n")

        print("  [1/2] Divergencias...")
        divs  = gerar_divergencias()
        qtd_d = _inserir_divergencias(divs)
        ign_d = len(divs) - qtd_d
        print(f"        Gerados  : {len(divs):>4}  |  Inseridos : {qtd_d:>4}  |  Ignorados: {ign_d}")

        print("  [2/2] Faltas...")
        falt  = gerar_faltas()
        qtd_f = _inserir_faltas(falt)
        ign_f = len(falt) - qtd_f
        print(f"        Geradas  : {len(falt):>4}  |  Inseridas : {qtd_f:>4}  |  Ignoradas: {ign_f}")

        meses_cob = sorted({m[0] for m in MESES_DIV})
        print()
        _linha("-")
        print(f"  Total inserido  : {qtd_d + qtd_f} registros")
        print(f"  Periodo coberto : {meses_cob[0]}  ate  {meses_cob[-1]}")
        print(f"  Filiais demo    : {len(SIGLAS)} siglas")
        print(f"  Tipos de diverg : {len(TIPOS_DIV)}")
        _linha("-")
        print()
        print("  Para remover depois:")
        print("    python Scripts/demo_dados.py --limpar")
        print()
        print("  Para abrir o dashboard:")
        print("    python -m streamlit run Dashboards/dashboard_demo_bi.py --server.port 8503")
        print()

    _linha()
