"""Testes da separação do relatório GERAL em um arquivo por filial
(Scripts/separar_relatorio_geral.py), usando planilhas fictícias criadas na hora."""

from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

import separar_relatorio_geral as sep


# ── Normalização de COD.DEPT ────────────────────────────────────────────────
@pytest.mark.parametrize(
    "entrada, esperado",
    [("000000067", "67"), ("67", "67"), (67, "67"), (67.0, "67"), ("000", "0")],
)
def test_norm_depto(entrada, esperado):
    assert sep._norm_depto(entrada) == esperado


# ── Roteamento de cada linha ────────────────────────────────────────────────
def test_filial_comum_vai_para_a_propria_sigla():
    assert sep._sigla_destino("01001048", "", "") == "ABA"


def test_codigo_desconhecido_fica_com_o_proprio_numero():
    assert sep._sigla_destino("99999999", "", "") == "99999999"


@pytest.mark.parametrize("desc", ["VENDAS LOJA", "Televendas", "equipe de vendas"])
def test_vendedores_das_filiais_tlv_vao_para_tlv(desc):
    assert sep._sigla_destino("01001001", desc, "") == "TLV"
    assert sep._sigla_destino("03009031", desc, "") == "TLV"


def test_filial_tlv_fora_de_vendas_continua_na_propria_filial():
    assert sep._sigla_destino("01001001", "ADMINISTRATIVO", "") == "CDMTZ"


def test_cdpa_roteia_pelo_departamento_das_faltas():
    assert sep._sigla_destino("03016095", "", "000000067") == "BL2"
    assert sep._sigla_destino("03016095", "", "64") == "ALT"
    assert sep._sigla_destino("03016095", "", "10") == "CDPAVENDAS"


def test_cdpa_roteia_pela_descricao_das_divergencias():
    assert sep._sigla_destino("03016095", "LOJA 83 ALT ADM", "") == "ALT"
    assert sep._sigla_destino("03016095", "LOJA 94 CAS ENTREGA", "") == "CAS"
    assert sep._sigla_destino("03016095", "ATACADO PA VENDAS", "") == "CDPAVENDAS"


def test_cdpa_departamento_tem_prioridade_sobre_a_descricao():
    assert sep._sigla_destino("03016095", "LOJA 83 ALT ADM", "67") == "BL2"


def test_cdpa_sem_regra_permanece_na_cdpa():
    assert sep._sigla_destino("03016095", "OUTRO SETOR", "999") == "CDPA"


# ── Separação de ponta a ponta ──────────────────────────────────────────────
def _criar_relatorio(caminho: Path, linhas: list[list], cabecalho: list[str]) -> None:
    """Planilha no formato do Protheus: título na linha 1, cabeçalho na linha 2."""
    wb = Workbook()
    ws = wb.active
    ws.append(["Relatório GERAL (fictício)"])
    ws.append(cabecalho)
    for linha in linhas:
        ws.append(linha)
    wb.save(caminho)


def test_separar_relatorio_de_divergencias(tmp_path):
    entrada = tmp_path / "Divergencias_GERAL.xlsx"
    _criar_relatorio(
        entrada,
        [
            ["1001048", "001", "Ana", "ADM"],                  # 7 dígitos: precisa virar 01001048
            ["01001048", "002", "Bruno", "ADM"],
            ["03016095", "003", "Carla", "LOJA 83 ALT ADM"],   # CDPA → ALT
            ["01001001", "004", "Diego", "VENDAS"],            # → TLV
            ["99999999", "005", "Elisa", "ADM"],               # filial sem sigla
        ],
        ["Filial", "Matricula", "Nome", "Desc Moeda 1"],
    )
    saida = tmp_path / "Saida"

    resumo = sep.separar_relatorio(entrada, saida)

    assert resumo["sucesso"] is True
    assert resumo["total_registros"] == 5
    assert {f["sigla"]: f["registros"] for f in resumo["por_filial"]} == {
        "ABA": 2, "ALT": 1, "TLV": 1, "99999999": 1,
    }
    assert resumo["sem_mapeamento"] == ["99999999"]
    assert resumo["log_tlv"] == "log_redistribuicao_TLV.csv"
    for nome in ("ABA.xlsx", "ALT.xlsx", "TLV.xlsx", "99999999.xlsx", "log_redistribuicao_TLV.csv"):
        assert (saida / nome).exists(), nome

    # A coluna Filial é gravada como texto de 8 dígitos
    ws = load_workbook(saida / "ABA.xlsx").active
    assert [c.value for c in ws["A"][1:]] == ["01001048", "01001048"]
    # E o arquivo não ganha a coluna auxiliar que o relatório original não tinha
    cabecalho = [c.value for c in ws[1]]
    assert "Cod. Depto." not in cabecalho


def test_separar_relatorio_de_faltas_usa_o_departamento(tmp_path):
    entrada = tmp_path / "Faltas_GERAL.xlsx"
    _criar_relatorio(
        entrada,
        [
            ["03016095", "010", "Fabio", "000000067"],   # → BL2
            ["03016095", "011", "Gina", "10"],           # → CDPAVENDAS
            ["03016095", "012", "Hugo", "999"],          # → CDPA
        ],
        ["Filial", "Matricula", "Nome", "Cod. Depto."],
    )
    saida = tmp_path / "Saida"

    resumo = sep.separar_relatorio(entrada, saida)

    assert {f["sigla"] for f in resumo["por_filial"]} == {"BL2", "CDPAVENDAS", "CDPA"}
    assert resumo["sem_mapeamento"] == []  # CDPAVENDAS é rótulo interno, não gera aviso
    df = pd.read_excel(saida / "BL2.xlsx", dtype=str)
    assert "Desc Moeda 1" not in df.columns
