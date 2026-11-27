"""Testes das regras de ciclo de ponto (dia 12 → dia 11) em Utils/db_manager.py.

São funções puras de data: não usam o banco (o módulo `database` é falso,
ver conftest.py).
"""

from datetime import datetime

import pytest

import db_manager as dbm


# ── Competência do ciclo vigente ────────────────────────────────────────────
@pytest.mark.parametrize(
    "hoje, esperado",
    [
        (datetime(2026, 7, 5), "2026-07"),    # até o dia 11 → mês corrente
        (datetime(2026, 7, 11), "2026-07"),   # último dia do ciclo
        (datetime(2026, 7, 12), "2026-08"),   # dia 12 abre o ciclo seguinte
        (datetime(2026, 7, 20), "2026-08"),   # exemplo da documentação
        (datetime(2026, 12, 11), "2026-12"),
        (datetime(2026, 12, 12), "2027-01"),  # virada de ano
        (datetime(2026, 1, 1), "2026-01"),
    ],
)
def test_competencia_do_ciclo_atual(hoje, esperado):
    assert dbm.competencia_do_ciclo_atual(hoje) == esperado


def test_competencia_do_ciclo_atual_usa_relogio_do_sistema(monkeypatch):
    monkeypatch.setattr(dbm, "agora_br", lambda: datetime(2026, 9, 15))
    assert dbm.competencia_do_ciclo_atual() == "2026-10"


# ── Período do ciclo ────────────────────────────────────────────────────────
def test_calcular_ciclo_fechamento():
    ciclo = dbm.calcular_ciclo_fechamento("2026-06")
    assert ciclo["data_inicio"] == "2026-05-12"
    assert ciclo["data_fim"] == "2026-06-11"
    assert ciclo["ciclo_fechamento"] == "12/05/2026 a 11/06/2026"


def test_ciclo_de_janeiro_comeca_em_dezembro_do_ano_anterior():
    ciclo = dbm.calcular_ciclo_fechamento("2026-01")
    assert ciclo["data_inicio"] == "2025-12-12"
    assert ciclo["data_fim"] == "2026-01-11"


@pytest.mark.parametrize("invalida", ["", None, "2026-6", "junho", "26-06", "2026/06"])
def test_competencia_invalida_devolve_campos_vazios(invalida):
    ciclo = dbm.calcular_ciclo_fechamento(invalida)
    assert ciclo["data_inicio"] == ""
    assert ciclo["data_fim"] == ""
    assert ciclo["ciclo_fechamento"] == ""


@pytest.mark.xfail(
    reason="Defeito conhecido: mês 13 passa na validação (só confere 4+2 dígitos) "
    "e gera datas inválidas como 2026-13-11.",
    strict=False,
)
def test_mes_inexistente_deveria_ser_rejeitado():
    assert dbm.calcular_ciclo_fechamento("2026-13")["data_fim"] == ""


# ── Prazo e meta de fechamento ──────────────────────────────────────────────
def test_prazo_de_fechamento_e_dia_24_do_mes_da_competencia():
    assert dbm._prazo_fechamento_competencia("2026-06") == "2026-06-24"
    assert dbm._prazo_fechamento_competencia("2026-12") == "2026-12-24"


def test_prazo_de_fechamento_com_texto_invalido():
    assert dbm._prazo_fechamento_competencia("abc") == ""


def test_meta_de_dias_e_prazo_menos_inicio_do_tratamento():
    assert dbm.DIA_INICIO_TRATAMENTO == 12
    assert dbm.DIA_PRAZO_FECHAMENTO == 24
    assert dbm.meta_dias_fechamento() == 12


# ── Ciclo trimestral (banco de horas) ───────────────────────────────────────
def test_ciclo_trimestral_de_julho():
    ciclo = dbm.calcular_ciclo_trimestral("2026-07")
    assert ciclo["data_inicio"] == "2026-04-12"
    assert ciclo["data_fim"] == "2026-07-11"
    assert ciclo["ciclo_fechamento"] == "12/04/2026 a 11/07/2026"


def test_ciclo_trimestral_de_janeiro_cruza_o_ano():
    ciclo = dbm.calcular_ciclo_trimestral("2026-01")
    assert ciclo["data_inicio"] == "2025-10-12"
    assert ciclo["data_fim"] == "2026-01-11"


@pytest.mark.parametrize("competencia", ["2026-02", "2026-03", "2026-12", "inválida"])
def test_ciclo_trimestral_so_vale_para_jan_abr_jul_out(competencia):
    assert dbm.calcular_ciclo_trimestral(competencia)["data_inicio"] == ""


# ── Auxiliares ──────────────────────────────────────────────────────────────
@pytest.mark.parametrize(
    "entrada, esperado",
    [
        ("a@x.com;b@y.com", ["a@x.com", "b@y.com"]),
        ("a@x.com, b@y.com", ["a@x.com", "b@y.com"]),
        (["a@x.com", "  b@y.com "], ["a@x.com", "b@y.com"]),
        ("a@x.com;;", ["a@x.com"]),
        ("", []),
        (None, []),
    ],
)
def test_emails_para_lista(entrada, esperado):
    assert dbm._emails_para_lista(entrada) == esperado


def test_extrair_mes():
    assert dbm._extrair_mes("2026-06-02 15:20") == "2026-06"


def test_extrair_mes_sem_data_usa_o_mes_atual(monkeypatch):
    monkeypatch.setattr(dbm, "agora_br", lambda: datetime(2026, 11, 3))
    assert dbm._extrair_mes("") == "2026-11"
