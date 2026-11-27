"""Testes do mapa de filiais (Utils/filiais.py): siglas, códigos e aliases."""

import re
from collections import defaultdict

import pytest

from filiais import (
    ALIAS_SIGLA,
    MAPA_CODIGO_SIGLA,
    MAPA_DEPTO_SIGLA_CDPA,
    MAPA_SIGLA_CODIGO,
    codigo_por_sigla,
    resolver_sigla,
)


@pytest.mark.parametrize(
    "entrada, esperado",
    [
        ("ITB", "ITA"),      # alias de digitação
        ("qra", "QRE"),      # alias em minúsculas
        (" mtz ", "MTZ"),    # espaços e caixa
        ("xyz", "XYZ"),      # desconhecida: só maiúscula
        ("", ""),
        (None, ""),
    ],
)
def test_resolver_sigla(entrada, esperado):
    assert resolver_sigla(entrada) == esperado


def test_codigo_por_sigla_conhecida():
    assert codigo_por_sigla("MTZ") == "01001064"
    assert codigo_por_sigla("mtz") == "01001064"  # não diferencia maiúscula


def test_codigo_por_sigla_aceita_alias():
    assert codigo_por_sigla("QRA") == MAPA_SIGLA_CODIGO["QRE"]
    assert codigo_por_sigla("ITB") == MAPA_SIGLA_CODIGO["ITA"]


def test_codigo_por_sigla_desconhecida_retorna_none():
    assert codigo_por_sigla("ZZZ") is None


def test_todo_codigo_tem_oito_digitos():
    invalidos = [c for c in MAPA_SIGLA_CODIGO.values() if not re.fullmatch(r"\d{8}", c)]
    assert invalidos == []


def test_mapa_inverso_e_consistente():
    for codigo, sigla in MAPA_CODIGO_SIGLA.items():
        assert MAPA_SIGLA_CODIGO[sigla] == codigo


def test_so_mtz_e_sede_compartilham_codigo():
    """MTZ e SEDE são a mesma unidade (01001064). Qualquer OUTRO código
    repetido seria erro de cadastro e faria o mapa inverso perder uma filial."""
    por_codigo = defaultdict(list)
    for sigla, codigo in MAPA_SIGLA_CODIGO.items():
        por_codigo[codigo].append(sigla)
    repetidos = {c: sorted(s) for c, s in por_codigo.items() if len(s) > 1}
    assert repetidos == {"01001064": ["MTZ", "SEDE"]}


def test_aliases_apontam_para_siglas_oficiais():
    for alias, oficial in ALIAS_SIGLA.items():
        assert oficial in MAPA_SIGLA_CODIGO, f"alias {alias} → {oficial} não existe"


def test_departamentos_da_cdpa_apontam_para_siglas_validas():
    # CDPAVENDAS é um rótulo interno, não uma filial real
    validas = set(MAPA_SIGLA_CODIGO) | {"CDPAVENDAS"}
    for depto, sigla in MAPA_DEPTO_SIGLA_CDPA.items():
        assert sigla in validas, f"depto {depto} → {sigla} inválido"
