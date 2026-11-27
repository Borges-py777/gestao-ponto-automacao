"""Testes de leitura de arquivos e nomes em Utils/utils.py (sem rede, sem e-mail)."""

from datetime import datetime

import pytest

import utils


# ── Competência a partir do caminho da pasta ────────────────────────────────
@pytest.mark.parametrize(
    "caminho, esperado",
    [
        (r"\\arquivos\dados\DP\PONTO\2026\09\Divergencias Semanais\Saida", "2026-09"),
        ("C:/DP/PONTO/2026/04/Relatorio de FALTAS", "2026-04"),
        ("C:/DP/PONTO/2026/09", "2026-09"),          # termina na pasta do mês
        ("C:/qualquer/pasta/sem/padrao", None),
        ("C:/DP/PONTO/2026/13/arquivos", None),       # mês inexistente
        ("C:/DP/PONTO/1999/05/arquivos", None),       # ano fora do intervalo
    ],
)
def test_competencia_da_pasta(caminho, esperado):
    assert utils.competencia_da_pasta(caminho) == esperado


# ── Sigla extraída do nome do arquivo ───────────────────────────────────────
def test_sigla_de_arquivo_com_uma_palavra():
    assert utils.extrair_sigla_do_arquivo("MTZ.xlsx") == "MTZ"


def test_sigla_prefere_a_que_existe_no_mapa():
    mapa = {"MTZ": ["a@x.com"]}
    assert utils.extrair_sigla_do_arquivo("MTZ Semana20.xlsx", mapa_siglas=mapa) == "MTZ"


def test_sigla_sem_mapa_assume_a_ultima_palavra():
    assert utils.extrair_sigla_do_arquivo("Planilha de Faltas ADM.xlsx") == "ADM"


def test_sigla_ignora_separadores_e_caixa():
    assert utils.extrair_sigla_do_arquivo("faltas_geral-cpa.xlsx") == "CPA"


def test_arquivo_sem_letras_devolve_vazio():
    assert utils.extrair_sigla_do_arquivo("2026.xlsx") == ""


# ── Normalização do COD.DEPT ────────────────────────────────────────────────
@pytest.mark.parametrize(
    "entrada, esperado",
    [("000000067", "67"), (67, "67"), (67.0, "67"), ("0", "0"), ("000", "0"), (" 12 ", "12")],
)
def test_norm_num(entrada, esperado):
    assert utils._norm_num(entrada) == esperado


# ── Mapeamento sigla → e-mails ──────────────────────────────────────────────
def test_ler_mapeamento_txt(tmp_path):
    arquivo = tmp_path / "emails.txt"
    arquivo.write_text(
        "MTZ:gerente@x.com;dp@x.com\n"
        "\n"
        "cpa : fin@x.com\n"
        "linha sem separador\n"
        "VAZIA:;\n",
        encoding="utf-8",
    )
    assert utils.ler_mapeamento_emails(str(arquivo)) == {
        "MTZ": ["gerente@x.com", "dp@x.com"],
        "CPA": ["fin@x.com"],
    }


def test_ler_mapeamento_csv(tmp_path):
    arquivo = tmp_path / "emails.csv"
    arquivo.write_text("mtz,a@x.com;b@x.com\ncpa,c@x.com\n", encoding="utf-8")
    assert utils.ler_mapeamento_emails(str(arquivo)) == {
        "MTZ": ["a@x.com", "b@x.com"],
        "CPA": ["c@x.com"],
    }


def test_ler_mapeamento_arquivo_inexistente_devolve_vazio(tmp_path, monkeypatch):
    monkeypatch.setattr(utils, "registrar_log", lambda msg: None)  # não grava log no repo
    assert utils.ler_mapeamento_emails(str(tmp_path / "nao_existe.txt")) == {}


def test_carregar_mapeamento_aplica_alias_de_sigla(tmp_path):
    arquivo = tmp_path / "emails.txt"
    arquivo.write_text("ITB:a@x.com\nQRA:b@x.com\n", encoding="utf-8")
    assert utils.carregar_mapeamento_emails(str(arquivo)) == {
        "ITA": ["a@x.com"],
        "QRE": ["b@x.com"],
    }


def test_carregar_mapeamento_arquivo_inexistente_levanta_erro(tmp_path):
    with pytest.raises(RuntimeError, match="não encontrado"):
        utils.carregar_mapeamento_emails(str(tmp_path / "nao_existe.txt"))


def test_carregar_mapeamento_vazio_levanta_erro(tmp_path):
    arquivo = tmp_path / "vazio.txt"
    arquivo.write_text("", encoding="utf-8")
    with pytest.raises(RuntimeError, match="vazio"):
        utils.carregar_mapeamento_emails(str(arquivo))


# ── Períodos (relógio fixado) ───────────────────────────────────────────────
@pytest.mark.parametrize(
    "data, trimestre",
    [
        (datetime(2026, 1, 15), "2026-T1"),
        (datetime(2026, 3, 31), "2026-T1"),
        (datetime(2026, 4, 1), "2026-T2"),
        (datetime(2026, 10, 12), "2026-T4"),
        (datetime(2026, 12, 31), "2026-T4"),
    ],
)
def test_periodo_trimestral(monkeypatch, data, trimestre):
    monkeypatch.setattr(utils, "agora_br", lambda: data)
    assert utils.periodo_trimestral_atual() == trimestre


def test_periodo_mensal_e_semanal(monkeypatch):
    monkeypatch.setattr(utils, "agora_br", lambda: datetime(2026, 7, 29))
    assert utils.periodo_mensal_atual() == "2026-07"
    assert utils.periodo_semanal_atual() == "2026-W31"
