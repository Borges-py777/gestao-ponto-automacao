"""
envio_menu.py
─────────────────────────────────────────────────────────────────────────────
Ponto de entrada do sistema. Menu principal limpo e organizado.
Execute: python envio_menu.py
         python envio_menu.py --auto-semanal       ← envio headless (agendável)
         python envio_menu.py --auto-faltas         ← envio headless (agendável)
By: Lucas Borges
─────────────────────────────────────────────────────────────────────────────
"""
import os
import sys
from datetime import datetime

_PROJETO_DIR = os.path.dirname(os.path.abspath(__file__))   # …/Projeto/
_ROOT_DIR = os.path.dirname(_PROJETO_DIR)                 # raiz do projeto

# Adiciona Utils/ e Envio/ ao path para que os imports funcionem
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))
sys.path.insert(0, os.path.join(_ROOT_DIR, "Envio"))

from envio_faltas import menu_faltas  # noqa: E402  type: ignore[import-untyped]
from envio_semanal import executar_envio_semanal, reler_divergencias_historico  # noqa: E402
from envio_avulso import executar_envio_avulso  # noqa: E402  type: ignore[import-untyped]
from envio_banco_horas import menu_banco_horas  # noqa: E402  type: ignore[import-untyped]
from utils import (  # noqa: E402  type: ignore[import-untyped]
    resumo_geral,
    abrir_dashboard,
)


# =============================================================================
# 🖥️  MENU PRINCIPAL
# =============================================================================

LARGURA = 60
LINHA = "═" * LARGURA
LINHA2 = "─" * LARGURA


def _header():
    hora = datetime.now().strftime("%d/%m/%Y  %H:%M")
    print(f"\n{LINHA}")
    print("📊 SISTEMA DE ACOMPANHAMENTO DE DP".center(LARGURA))
    print(hora.center(LARGURA))
    print(LINHA)


def _secao(titulo: str, itens: list):
    print(f"\n  {titulo}")
    for chave, desc in itens:
        print(f"    [{chave}]  {desc}")


def _exibir_menu():
    _header()

    _secao("SEMANAL — Divergências de Ponto", [
        ("1", "Enviar divergências por e-mail"),
        ("2", "Dashboard semanal (Streamlit)"),
    ])

    _secao("FALTAS — Relatório de Faltas", [
        ("f", "Enviar faltas por e-mail"),
    ])

    _secao("AVULSO — Envio simples (não computa no dashboard)", [
        ("e", "Enviar e-mail avulso para todas as filiais"),
    ])

    _secao("TRIMESTRAL — Fechamento de Banco de Horas", [
        ("3", "Importar extrato do ciclo"),
        ("4", "—  (envio por e-mail — em breve)"),
    ])

    _secao("GERAL", [
        ("5", "Resumo geral do histórico"),
        ("6", "Reler divergências do histórico (corrigir dados)"),
    ])

    print(f"\n  {LINHA2}")
    print("    [0]  Sair")
    print(LINHA)


def menu_principal():
    while True:
        _exibir_menu()
        opcao = input("  Opção: ").strip().lower()

        if opcao == "1":
            executar_envio_semanal()

        elif opcao == "2":
            abrir_dashboard("dashboard_semanal.py", 8502, "Dashboard Semanal")

        elif opcao == "f":
            menu_faltas()

        elif opcao == "e":
            executar_envio_avulso()

        elif opcao == "3":
            menu_banco_horas()

        elif opcao == "4":
            print("\n  ⚠️  Envio por e-mail do banco de horas ainda não disponível.")

        elif opcao == "5":
            resumo_geral()

        elif opcao == "6":
            reler_divergencias_historico()

        elif opcao == "0":
            print(
                f"\n  ✅ Sistema encerrado.  {datetime.now().strftime('%H:%M')}\n")
            break

        else:
            print("\n  ❌ Opção inválida. Tente novamente.")

        # Pausa antes de redesenhar o menu.
        # O "break" do "0" encerra o loop antes de chegar aqui,
        # mas a guarda torna o fluxo explícito para futuras edições.
        if opcao != "0":
            input("\n  [ ENTER para continuar ]")


# =============================================================================
# ⚡ MODO HEADLESS (agendável via Task Scheduler / cron)
# =============================================================================

if __name__ == "__main__":
    args = sys.argv[1:]

    if "--auto-semanal" in args:
        print("⚡ Modo headless — envio semanal automático")
        executar_envio_semanal()

    elif "--auto-faltas" in args:
        print("⚡ Modo headless — envio de faltas automático")
        menu_faltas()

    else:
        try:
            menu_principal()
        except KeyboardInterrupt:
            print("\n\n  ✅ Sistema encerrado.\n")
