"""
gerar_hash_senha.py
─────────────────────────────────────────────────────────────────────────────
Gera o hash SHA-256 de uma senha para configurar a variável de ambiente
APP_USERS (login do dashboard) sem nunca escrever a senha em texto puro.

Execute:
    python Scripts/gerar_hash_senha.py

Depois monte a variável no formato:
    APP_USERS=usuario1:hash_gerado,usuario2:outro_hash
─────────────────────────────────────────────────────────────────────────────
"""

import getpass
import hashlib


def main() -> None:
    senha = getpass.getpass("Digite a senha para gerar o hash: ")
    confirmacao = getpass.getpass("Confirme a senha: ")

    if senha != confirmacao:
        print("\n❌ As senhas não conferem.")
        return

    if not senha:
        print("\n❌ Senha vazia não é permitida.")
        return

    hash_senha = hashlib.sha256(senha.encode("utf-8")).hexdigest()
    print(f"\nHash gerado:\n{hash_senha}\n")
    print("Adicione em APP_USERS, ex.:")
    print(f"  APP_USERS=seu_usuario:{hash_senha}\n")


if __name__ == "__main__":
    main()
