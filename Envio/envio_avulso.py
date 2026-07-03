"""
envio_avulso.py
─────────────────────────────────────────────────────────────────────────────
Envio avulso de e-mail para todas as filiais.

Fluxo idêntico ao semanal/faltas na seleção de pasta e mapeamento, porém:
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
from filiais import MAPA_SIGLA_CODIGO  # type: ignore[import-untyped]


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
# 🚀 ENVIO AVULSO — ARQUIVO POR FILIAL
# =============================================================================

def executar_envio_avulso():
    """
    Seleciona uma pasta com um arquivo por filial, casa cada arquivo com o
    e-mail do mapeamento (sigla → e-mail) e envia — sem gravar nada.
    """
    print("\n" + "=" * 70)
    print("  ✉️  ENVIO AVULSO — não computa nem salva no dashboard")
    print("=" * 70)

    print("  📂 Selecione a pasta com os arquivos (um por filial)...")
    pasta = selecionar_pasta()
    if not pasta:
        print("  ❌ Cancelado.")
        return

    arquivos = listar_arquivos_pasta(pasta)
    if not arquivos:
        print("  ❌ Nenhum arquivo encontrado na pasta.")
        return
    print(f"  ✅ {len(arquivos)} arquivo(s) encontrado(s)")

    print("\n  📄 Selecione o arquivo de mapeamento (TXT ou CSV):")
    caminho_txt = selecionar_arquivo(
        "Mapeamento SIGLA → E-mail",
        [("TXT/CSV", "*.txt *.csv"), ("Todos", "*.*")]
    )
    if not caminho_txt:
        print("  ❌ Cancelado.")
        return

    mapeamento = ler_mapeamento_emails(caminho_txt)
    if not mapeamento:
        print("  ❌ Arquivo de mapeamento vazio ou inválido.")
        return
    print(f"  ✅ {len(mapeamento)} mapeamento(s) carregados")

    # Casa arquivos com o mapeamento pela sigla
    envios, nao_encontrados = [], []
    for arquivo in arquivos:
        sigla = extrair_sigla_do_arquivo(arquivo, mapa_siglas=MAPA_SIGLA_CODIGO)
        if sigla in mapeamento:
            emails = mapeamento[sigla]
            envios.append({
                "arquivo": arquivo,
                "sigla":   sigla,
                "email":   emails[0],
                "emails":  emails,
            })
        else:
            nao_encontrados.append({"arquivo": arquivo, "sigla": sigla})

    if not envios:
        print("  ❌ Nenhum arquivo correspondeu ao mapeamento.")
        if nao_encontrados:
            print("\n  ⚠️  Arquivos sem match:")
            for item in nao_encontrados:
                print(f"     - {item['arquivo']} (sigla: {item['sigla']})")
        return

    base_assunto, corpo = _editor_email_avulso()

    # Resumo antes de enviar
    print(f"\n  ✅ {len(envios)} envio(s) prontos:")
    for i, e in enumerate(envios[:5], 1):
        dest_txt = ", ".join(e.get("emails", [e.get("email", "")]))
        print(f"  {i}. {e['arquivo']} → {e['sigla']} → {dest_txt}")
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
