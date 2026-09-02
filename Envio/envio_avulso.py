"""
envio_avulso.py
─────────────────────────────────────────────────────────────────────────────
Envio avulso de e-mail para todas as filiais.

Modos de envio:
  1) um arquivo por filial (pasta + mapeamento, igual ao semanal/faltas);
  2) mesmo anexo para todas as filiais;
  3) somente texto, sem anexo.

Em todos os modos:
  • NÃO lê/conta divergências ou faltas do Excel;
  • NÃO grava histórico (historico_envios.json / banco);
  • NÃO registra governança (fechamento / indicadores).

Ou seja: apenas dispara os e-mails. Nada é computado ou salvo para o dashboard.
By: LuCa$
─────────────────────────────────────────────────────────────────────────────
Dependências: pip install python-dotenv
─────────────────────────────────────────────────────────────────────────────
"""

import os
import sys

# Adiciona Utils/ ao path (envio_avulso.py está em Envio/)
_ENVIO_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_ENVIO_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

from utils import (  # type: ignore[import-untyped]
    NOME_EMPRESA,
    selecionar_pasta, selecionar_arquivo,
    ler_mapeamento_emails, extrair_sigla_do_arquivo, listar_arquivos_pasta,
    executar_lote_envios,
)
from filiais import MAPA_SIGLA_CODIGO, resolver_sigla  # type: ignore[import-untyped]


# =============================================================================
# ✍️  EDITOR DE E-MAIL — AVULSO
# =============================================================================

def _editor_email_avulso() -> tuple:
    print("\n" + "=" * 60)
    print("  📧 CONFIGURAR E-MAIL — AVULSO")
    print("=" * 60)
    print("  (use {sigla} no assunto/corpo para inserir a sigla da filial)")

    base_assunto = input("\n  Assunto: ").strip() or "Comunicado – {sigla}"

    print("\n  Corpo do e-mail (digite FIM numa linha para encerrar):")
    linhas = []
    while True:
        linha = input()
        if linha.strip().upper() == "FIM":
            break
        linhas.append(linha)
    corpo = "\n".join(linhas).strip() or (
        "Prezado(a),\n\n"
        "Segue em anexo o documento referente à filial {sigla}.\n\n"
        "Atenciosamente,\nDepartamento de Pessoal – " + NOME_EMPRESA
    )

    print(f"\n  ✓ Assunto: '{base_assunto}' | Corpo OK")
    return base_assunto, corpo


# =============================================================================
# 🚀 ENVIO AVULSO — ARQUIVO POR FILIAL / ANEXO ÚNICO / SOMENTE TEXTO
# =============================================================================

def _selecionar_mapeamento() -> dict | None:
    """Seleciona e carrega o arquivo de mapeamento SIGLA → e-mail."""
    print("\n  📄 Selecione o arquivo de mapeamento (TXT ou CSV):")
    caminho_txt = selecionar_arquivo(
        "Mapeamento SIGLA → E-mail",
        [("TXT/CSV", "*.txt *.csv"), ("Todos", "*.*")]
    )
    if not caminho_txt:
        print("  ❌ Cancelado.")
        return None

    mapeamento = ler_mapeamento_emails(caminho_txt)
    if not mapeamento:
        print("  ❌ Arquivo de mapeamento vazio ou inválido.")
        return None
    print(f"  ✅ {len(mapeamento)} mapeamento(s) carregados")
    return mapeamento


def _montar_envios_por_filial(pasta: str, mapeamento: dict) -> tuple[list, list]:
    """Casa cada arquivo da pasta com o e-mail do mapeamento pela sigla."""
    arquivos = listar_arquivos_pasta(pasta)
    # Normaliza as chaves do mapeamento por alias (ITB→ITA, QRA→QRE) para que
    # divergência de digitação entre o nome do arquivo e o TXT não impeça o match.
    mapeamento_norm = {resolver_sigla(k): v for k, v in mapeamento.items()}
    envios, nao_encontrados = [], []
    for arquivo in arquivos:
        sigla = resolver_sigla(
            extrair_sigla_do_arquivo(arquivo, mapa_siglas=MAPA_SIGLA_CODIGO))
        if sigla in mapeamento_norm:
            emails = mapeamento_norm[sigla]
            envios.append({
                "arquivo": arquivo,
                "sigla":   sigla,
                "email":   emails[0],
                "emails":  emails,
            })
        else:
            nao_encontrados.append({"arquivo": arquivo, "sigla": sigla})
    return envios, nao_encontrados


def _montar_envios_para_todos(mapeamento: dict, arquivo: str = "") -> list:
    """Um envio por sigla do mapeamento, todos com o mesmo anexo (ou nenhum)."""
    return [
        {
            "arquivo": arquivo,
            "sigla":   resolver_sigla(sigla),
            "email":   emails[0],
            "emails":  emails,
        }
        for sigla, emails in mapeamento.items()
    ]


def executar_envio_avulso():
    """
    Dispara e-mails para as filiais do mapeamento — sem gravar nada.
    Modos: um arquivo por filial, mesmo anexo para todas, ou somente texto.
    """
    print("\n" + "=" * 70)
    print("  ✉️  ENVIO AVULSO — não computa nem salva no dashboard")
    print("=" * 70)

    print("\n  Como deseja enviar?")
    print("  1. Um arquivo por filial (pasta com arquivos nomeados por sigla)")
    print("  2. Mesmo anexo para todas as filiais (ex.: um PDF informativo)")
    print("  3. Somente texto, sem anexo (comunicado)")
    modo = input("\n  Opção (1/2/3): ").strip()
    if modo not in ("1", "2", "3"):
        print("  ❌ Opção inválida.")
        return

    pasta = ""
    nao_encontrados = []

    if modo == "1":
        print("\n  📂 Selecione a pasta com os arquivos (um por filial)...")
        pasta = selecionar_pasta()
        if not pasta:
            print("  ❌ Cancelado.")
            return
        arquivos = listar_arquivos_pasta(pasta)
        if not arquivos:
            print("  ❌ Nenhum arquivo encontrado na pasta.")
            return
        print(f"  ✅ {len(arquivos)} arquivo(s) encontrado(s)")

        mapeamento = _selecionar_mapeamento()
        if not mapeamento:
            return

        envios, nao_encontrados = _montar_envios_por_filial(pasta, mapeamento)
        if not envios:
            print("  ❌ Nenhum arquivo correspondeu ao mapeamento.")
            if nao_encontrados:
                print("\n  ⚠️  Arquivos sem match:")
                for item in nao_encontrados:
                    print(f"     - {item['arquivo']} (sigla: {item['sigla']})")
            return

    elif modo == "2":
        print("\n  📎 Selecione o arquivo que será enviado a TODAS as filiais:")
        caminho_anexo = selecionar_arquivo(
            "Anexo único para todas as filiais",
            [("Documentos", "*.pdf *.xlsx *.xls *.docx *.png *.jpg"), ("Todos", "*.*")]
        )
        if not caminho_anexo:
            print("  ❌ Cancelado.")
            return
        pasta = os.path.dirname(caminho_anexo)
        nome_anexo = os.path.basename(caminho_anexo)
        print(f"  ✅ Anexo: {nome_anexo}")

        mapeamento = _selecionar_mapeamento()
        if not mapeamento:
            return
        envios = _montar_envios_para_todos(mapeamento, arquivo=nome_anexo)

    else:  # modo == "3"
        mapeamento = _selecionar_mapeamento()
        if not mapeamento:
            return
        envios = _montar_envios_para_todos(mapeamento)
        print("  ✅ Envio somente texto (sem anexo)")

    base_assunto, corpo = _editor_email_avulso()

    # Resumo antes de enviar
    print(f"\n  ✅ {len(envios)} envio(s) prontos:")
    for i, e in enumerate(envios[:5], 1):
        dest_txt = ", ".join(e.get("emails", [e.get("email", "")]))
        anexo_txt = e["arquivo"] or "(sem anexo)"
        print(f"  {i}. {anexo_txt} → {e['sigla']} → {dest_txt}")
    if len(envios) > 5:
        print(f"  ... e mais {len(envios)-5}")

    if nao_encontrados:
        print(f"\n  ⚠️  {len(nao_encontrados)} arquivo(s) SEM e-mail configurado (não serão enviados):")
        for item in nao_encontrados:
            print(f"     - {item['arquivo']}  (sigla detectada: {item['sigla']})")

    print("\n  ℹ️  Este envio NÃO será computado nem salvo no dashboard.")
    print(f"  Enviar {len(envios)} e-mail(s)? (s/n): ", end="")
    if input().strip().lower() != "s":
        print("  ❌ Cancelado pelo usuário.")
        return

    print("\n  ⏳ Iniciando envios...")
    # O motor retorna um relatório, mas aqui NÃO chamamos salvar_historico
    # nem DB — nada é persistido.
    _relatorio, enviados_ok, erros_qtd = executar_lote_envios(
        envios=envios,
        pasta=pasta,
        base_assunto=base_assunto,
        corpo=corpo,
        periodo="",
        tipo="avulso",
    )

    print(
        f"\n  📊 RESUMO: ✅ {enviados_ok} enviados | "
        f"❌ {erros_qtd} erros | "
        f"⚠️ {len(nao_encontrados)} sem match"
    )
    print("  ✅ CONCLUÍDO! (nada gravado no dashboard)")


if __name__ == "__main__":
    executar_envio_avulso()
