"""
envio_menu.pyq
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

from envio_faltas import menu_faltas  # type: ignore[import-untyped]
from envio_semanal import executar_envio_semanal, reler_divergencias_historico
from envio_avulso import executar_envio_avulso  # type: ignore[import-untyped]
from utils import (  # type: ignore[import-untyped]
    resumo_geral,
    atualizar_status_filiais,
    exportar_historico_csv,
    alertas_pendentes,
    abrir_dashboard,
    SCRIPT_DIR,
)


# =============================================================================
# 🖥️  MENU PRINCIPAL
# =============================================================================

LINHA = "═" * 60
LINHA2 = "─" * 60


def _header():
    hora = datetime.now().strftime("%d/%m/%Y  %H:%M")
    print(f"\n{LINHA}")
    print(f"  📊 Sistema de Acompanhamento de DP")
    print(f"  {hora}")
    print(LINHA)


def _exibir_menu():
    _header()
    print(f"  {LINHA2}")
    print("    📅  SEMANAL — Divergências de Ponto")
    print(f"  {LINHA2}")
    print("    1  →  Enviar divergências por e-mail")
    print("    2  →  Dashboard semanal  (Streamlit)")
    print()
    print(f"  {LINHA2}")
    print("    🔴  FALTAS — Relatório de Faltas")
    print(f"  {LINHA2}")
    print("    f  →  Enviar faltas por e-mail")
    print()
    print(f"  {LINHA2}")
    print("    ✉️   AVULSO — Envio simples (não computa no dashboard)")
    print(f"  {LINHA2}")
    print("    e  →  Enviar e-mail avulso para todas as filiais")
    print()
    print(f"  {LINHA2}")
    print("    📆  TRIMESTRAL — Fechamento de Banco de Horas")
    print(f"  {LINHA2}")
    print("    3  →  (em breve)")
    print("    4  →  (em breve)")
    print()
    print(f"  {LINHA2}")
    print("    🗂️   GERAL")
    print(f"  {LINHA2}")
    print("    5  →  Atualizar status das filiais")
    print("    6  →  Resumo geral do histórico")
    print("    7  →  Exportar histórico para CSV")
    print("    8  →  Alertas — filiais com prazo vencido")
    print("    9  →  Reler divergências do histórico  (corrigir dados)")
    print()
    print(f"  {LINHA2}")
    print("    0  →  Sair")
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
            print("\n  ⚠️  Módulo trimestral ainda não disponível.")

        elif opcao == "4":
            print("\n  ⚠️  Módulo trimestral ainda não disponível.")

        elif opcao == "5":
            atualizar_status_filiais()

        elif opcao == "6":
            resumo_geral()

        elif opcao == "7":
            exportar_historico_csv(SCRIPT_DIR)

        elif opcao == "8":
            vencidos = alertas_pendentes()
            if vencidos:
                print(f"\n  ⚠️  {len(vencidos)} filial(is) com prazo vencido:")
                for v in vencidos:
                    print(
                        f"     - {v['sigla']:10} | "
                        f"{v.get('tipo_envio', '?'):12} | "
                        f"{v['status_final']:22} | "
                        f"enviado: {v['data_envio']}"
                    )
            else:
                print("\n  ✅ Nenhuma filial com prazo vencido!")

        elif opcao == "9":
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
        menu_principal()
