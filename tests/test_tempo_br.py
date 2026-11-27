"""Testes do relógio único do sistema (Utils/tempo_br.py)."""

from datetime import datetime, timedelta, timezone

import pytest

import tempo_br


def test_agora_br_devolve_datetime_sem_fuso():
    assert tempo_br.agora_br().tzinfo is None


def test_agora_br_esta_tres_horas_atras_do_utc():
    """O sistema roda em servidores em UTC; os registros precisam sair no
    horário de Brasília (UTC-3, sem horário de verão desde 2019)."""
    if tempo_br._FUSO_BR is None:
        pytest.skip("tzdata indisponível nesta máquina")
    utc = datetime.now(timezone.utc).replace(tzinfo=None)
    diferenca = utc - tempo_br.agora_br()
    assert abs(diferenca - timedelta(hours=3)) < timedelta(seconds=5)


def test_sem_tzdata_cai_para_relogio_local(monkeypatch):
    monkeypatch.setattr(tempo_br, "_FUSO_BR", None)
    diferenca = abs(datetime.now() - tempo_br.agora_br())
    assert diferenca < timedelta(seconds=5)
