"""Testes das regras de login do dashboard (Utils/auth.py).

Só a lógica de usuários e senhas é testada aqui — a tela do Streamlit exige
um navegador e fica fora desta suíte.
"""

import pytest

import auth

HASH_ABC = "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"  # SHA-256 de "abc"


def test_hash_conhecido():
    assert auth._hash("abc") == HASH_ABC


def test_hash_nao_guarda_a_senha_em_texto_puro():
    assert "senha123" not in auth._hash("senha123")


def test_senha_correta_e_incorreta():
    assert auth._senha_confere("abc", HASH_ABC) is True
    assert auth._senha_confere("abd", HASH_ABC) is False
    assert auth._senha_confere("", HASH_ABC) is False


def test_carregar_usuarios_ignora_entradas_invalidas(monkeypatch):
    monkeypatch.setenv("APP_USERS", f"ana:{HASH_ABC}, bob : HASH2 ,invalido,")
    assert auth._carregar_usuarios() == {"ana": HASH_ABC, "bob": "hash2"}  # hash em minúsculas


def test_sem_variavel_nao_ha_usuarios():
    assert auth._carregar_usuarios() == {}


def test_login_completo_com_variavel_de_ambiente(monkeypatch):
    monkeypatch.setenv("APP_USERS", f"ana:{HASH_ABC.upper()}")  # maiúsculas no .env
    esperado = auth._carregar_usuarios()["ana"]
    assert auth._senha_confere("abc", esperado)
    assert not auth._senha_confere("errada", esperado)


@pytest.mark.xfail(
    reason="Endurecimento sugerido: uma entrada ':hash' cria um usuário com nome vazio.",
    strict=False,
)
def test_usuario_com_nome_vazio_deveria_ser_ignorado(monkeypatch):
    monkeypatch.setenv("APP_USERS", f":{HASH_ABC}")
    assert auth._carregar_usuarios() == {}
