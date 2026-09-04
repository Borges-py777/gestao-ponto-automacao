"""
envio_banco_horas.py
─────────────────────────────────────────────────────────────────────────────
Importação do fechamento trimestral do Banco de Horas.
Lê o extrato (.xlsx) exportado do Protheus — um lançamento por linha, saldo
corrente acumulado por colaborador — agrega por filial e grava no banco.

Diferente de envio_faltas.py / envio_semanal.py, este módulo NÃO envia
e-mail: v1 é só ingestão de dados para o dashboard (aba "Banco de Horas").
Os campos de e-mail trimestral já reservados em Utils/utils.py (linha
~629, "campos trimestral") continuam disponíveis para quando esse envio
for implementado.

Estrutura esperada do Excel (linha 1 = título, linha 2 = cabeçalho):
  Coluna A → Filial (código, ex: 01001064)
  Coluna B → Matricula
  Coluna C → Nome
  Coluna D → Saldo Anterior (saldo herdado de antes do início do extrato)
  Coluna E → Data (vazia na 1ª linha de cada colaborador)
  Coluna F → Evento (código do lançamento)
  Coluna G → (sem cabeçalho) descrição do evento — não usada na v1
  Coluna H → Debito
  Coluna I → Credito
  Coluna J → Saldo (acumulado corrente após o lançamento)
  Coluna K → Status ('Pendente' | 'Baixado')

Cada colaborador ocupa um bloco contíguo de linhas: a 1ª (sem Data) traz o
saldo herdado; as seguintes são os lançamentos do período, em ordem
cronológica. Pode haver várias filiais no mesmo arquivo (um bloco de
colaboradores por filial, em sequência).

Regra de negócio — saldo considerado no fechamento:
  Pega-se a ÚLTIMA linha do bloco de cada colaborador.
    • Status "Pendente" (ou em branco, quando não há nenhum lançamento no
      período) → o saldo (coluna Saldo, positivo ou negativo) ainda não foi
      resolvido → entra nos totais da filial e concorre no Top 10.
    • Status "Baixado" (ou qualquer outro valor) → já foi processado/pago/
      descontado → não entra nos totais nem no ranking deste ciclo.
    • Saldo == 0 → nada a pagar/descontar → não entra em nenhum dos dois.
  A coluna "Saldo" já vem calculada pelo Protheus (acumulado); não é
  recalculada a partir de Débito/Crédito.

Modo interativo (padrão):
  python envio_banco_horas.py

Modo automático (para n8n / Task Scheduler — não abre tkinter, imprime um
resumo em JSON entre marcadores e termina com exit code 0/1):
  python envio_banco_horas.py --auto --arquivo "C:\\caminho\\extrato.xlsx" \\
      --competencia "2026-10" [--dry-run]

By: LuCa$
─────────────────────────────────────────────────────────────────────────────
Dependências: pip install openpyxl python-dotenv
─────────────────────────────────────────────────────────────────────────────
"""

import argparse
import json
import os
import sys
from collections import OrderedDict, defaultdict
from datetime import datetime

# Adiciona Utils/ ao path (envio_banco_horas.py está em Envio/)
_ENVIO_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_ENVIO_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

from db_manager import DB  # noqa: E402  type: ignore[import-untyped]
from tempo_br import agora_br  # noqa: E402  type: ignore[import-untyped]
from utils import registrar_log, selecionar_arquivo  # noqa: E402  type: ignore[import-untyped]
from filiais import MAPA_CODIGO_SIGLA as _CODIGO_PARA_SIGLA  # noqa: E402  type: ignore[import-untyped]

# Status que ainda não foi resolvido — só esses entram nos totais/ranking.
# Comparação sempre normalizada (strip + lower); "" cobre o colaborador sem
# nenhum lançamento no período (só a linha de saldo herdado).
_STATUS_PENDENTES = {"", "pendente"}


# =============================================================================
# 🔧 HELPERS
# =============================================================================

def _norm_cod(val) -> str:
    """Normaliza código de filial para string de 8 dígitos (mesmo padrão de envio_faltas.py)."""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    return str(val).strip().zfill(8)


def competencia_trimestral_sugerida() -> str:
    """Sugere a próxima competência de fechamento (mês final do ciclo trimestral
    igual ou posterior ao mês atual)."""
    hoje = agora_br()
    ano, mes = hoje.year, hoje.month
    for delta in range(13):
        m = mes + delta
        a = ano
        while m > 12:
            m -= 12
            a += 1
        if m in DB.MESES_FECHAMENTO_TRIMESTRAL:
            return f"{a:04d}-{m:02d}"
    return f"{ano:04d}-{mes:02d}"  # nunca deveria cair aqui


# =============================================================================
# 📊 LEITURA DO EXCEL — EXTRATO DE BANCO DE HORAS
# =============================================================================

def ler_extrato_banco_horas(caminho_arquivo: str) -> dict | None:
    """
    Lê o extrato de banco de horas do Protheus e retorna os colaboradores com
    saldo ainda pendente (ver regra de negócio no topo do arquivo).

    Retorna dict com:
      colaboradores      — [{'matricula','nome','codigo_filial','sigla','saldo_horas'}, ...]
      total_linhas        — total de linhas de dados lidas
      total_colaboradores — total de colaboradores distintos no arquivo (pendentes + baixados)
      total_baixados      — quantos ficaram de fora por já estarem "Baixado"
      total_saldo_zero    — quantos ficaram de fora por saldo == 0
    Retorna None em caso de erro de leitura.
    """
    ext = os.path.splitext(caminho_arquivo)[1].lower()
    if ext not in (".xlsx", ".xls"):
        return None

    try:
        from openpyxl import load_workbook

        wb = load_workbook(caminho_arquivo, read_only=True, data_only=True)
        aba = wb.sheetnames[0]
        todas_linhas = list(wb[aba].iter_rows(values_only=True))
        wb.close()

        if len(todas_linhas) < 2:
            return {"colaboradores": [], "total_linhas": 0, "total_colaboradores": 0,
                    "total_baixados": 0, "total_saldo_zero": 0}

        # Detecta automaticamente a linha de cabeçalho (primeira linha com "filial").
        header_idx = 0
        for i, linha in enumerate(todas_linhas):
            celulas = [str(v).strip().lower() if v else "" for v in linha]
            if any("filial" in c for c in celulas):
                header_idx = i
                break

        cabecalho = [str(v).strip().lower() if v else "" for v in todas_linhas[header_idx]]

        def achar_col(termos, exato=False):
            for t in termos:
                for i, h in enumerate(cabecalho):
                    if (h == t) if exato else (t in h):
                        return i
            return None

        col_filial         = achar_col(["filial"]) or 0
        col_matricula       = achar_col(["matricula", "matrícula"]) or 1
        col_nome            = achar_col(["nome"]) or 2
        col_saldo_anterior  = achar_col(["saldo anterior"]) or 3
        col_data            = achar_col(["data"]) or 4
        # "Saldo" (exato) precisa vir depois de descartar "Saldo Anterior",
        # senão a busca por substring "saldo" acerta a coluna errada.
        col_saldo           = achar_col(["saldo"], exato=True)
        if col_saldo is None:
            col_saldo = 9
        col_status          = achar_col(["status"]) or 10

        dados = [r for r in todas_linhas[header_idx + 1:] if any(v is not None for v in r)]

        # Agrupa por (filial, matrícula), preservando a ordem de aparição —
        # cada colaborador ocupa um bloco contíguo no arquivo.
        blocos: "OrderedDict[tuple, list]" = OrderedDict()
        for r in dados:
            if not r[col_matricula]:
                continue
            chave = (r[col_filial], r[col_matricula])
            blocos.setdefault(chave, []).append(r)

        colaboradores = []
        total_baixados = 0
        total_saldo_zero = 0

        for (filial_raw, matricula), linhas in blocos.items():
            header_row = linhas[0] if not linhas[0][col_data] else None
            eventos = linhas[1:] if header_row is not None else linhas

            saldo_anterior = (header_row[col_saldo_anterior]
                               if header_row and col_saldo_anterior is not None else 0) or 0

            if eventos:
                ultima = eventos[-1]
                saldo_final = ultima[col_saldo] if ultima[col_saldo] is not None else saldo_anterior
                status_raw = ultima[col_status] if col_status is not None else ""
            else:
                saldo_final = saldo_anterior
                status_raw = (header_row[col_status]
                               if header_row and col_status is not None else "")

            status_norm = str(status_raw or "").strip().lower()
            if status_norm not in _STATUS_PENDENTES:
                total_baixados += 1
                continue

            saldo_final = float(saldo_final or 0)
            if saldo_final == 0:
                total_saldo_zero += 1
                continue

            codigo_filial = _norm_cod(filial_raw)
            sigla = _CODIGO_PARA_SIGLA.get(codigo_filial, codigo_filial)
            nome = str(header_row[col_nome]).strip() if header_row and header_row[col_nome] else (
                str(linhas[0][col_nome]).strip() if linhas[0][col_nome] else "")

            colaboradores.append({
                "matricula":     str(matricula).strip(),
                "nome":          nome,
                "codigo_filial": codigo_filial,
                "sigla":         sigla,
                "saldo_horas":   saldo_final,
            })

        return {
            "colaboradores":        colaboradores,
            "total_linhas":         len(dados),
            "total_colaboradores":  len(blocos),
            "total_baixados":       total_baixados,
            "total_saldo_zero":     total_saldo_zero,
        }

    except ImportError:
        registrar_log("openpyxl não instalado. Execute: pip install openpyxl")
        print("⚠️  openpyxl não encontrado. Instale com: pip install openpyxl")
        return None
    except Exception as e:
        registrar_log(f"Erro ao ler extrato de banco de horas em {caminho_arquivo}: {e}")
        print(f"⚠️  Não foi possível ler '{os.path.basename(caminho_arquivo)}': {e}")
        return None


# =============================================================================
# 📈 AGREGAÇÃO — POR FILIAL E TOP 10 EXTREMOS
# =============================================================================

def agregar_por_filial(colaboradores: list[dict]) -> list[dict]:
    """Agrega os colaboradores considerados (saldo pendente) por filial."""
    por_filial = defaultdict(lambda: {
        "qtd_colaboradores": 0, "saldo_positivo_horas": 0.0, "saldo_negativo_horas": 0.0,
    })
    for c in colaboradores:
        e = por_filial[c["sigla"]]
        e["qtd_colaboradores"] += 1
        if c["saldo_horas"] > 0:
            e["saldo_positivo_horas"] += c["saldo_horas"]
        else:
            e["saldo_negativo_horas"] += abs(c["saldo_horas"])
    return [{"sigla": sigla, **valores} for sigla, valores in
            sorted(por_filial.items(), key=lambda kv: kv[0])]


def top_extremos(colaboradores: list[dict], n: int = 10) -> tuple[list[dict], list[dict]]:
    """Retorna (top_positivo, top_negativo) — os N maiores saldos a pagar e a descontar."""
    positivos = sorted((c for c in colaboradores if c["saldo_horas"] > 0),
                       key=lambda c: c["saldo_horas"], reverse=True)[:n]
    negativos = sorted((c for c in colaboradores if c["saldo_horas"] < 0),
                       key=lambda c: c["saldo_horas"])[:n]
    return positivos, negativos


# =============================================================================
# 🚀 FLUXO PRINCIPAL — IMPORTAÇÃO
# =============================================================================

def _processar_e_gravar(caminho_arquivo: str, competencia: str, dry_run: bool = False) -> dict:
    """
    Lê o extrato, agrega por filial, calcula os Top 10 e grava no banco
    (a menos que dry_run=True). Levanta RuntimeError com mensagem clara em
    caso de falha de validação. Retorna um dict-resumo.
    """
    ciclo_info = DB.calcular_ciclo_trimestral(competencia)
    if not ciclo_info.get("ciclo_fechamento"):
        meses_validos = ", ".join(f"{m:02d}" for m in DB.MESES_FECHAMENTO_TRIMESTRAL)
        raise RuntimeError(
            f"Competência '{competencia}' inválida para fechamento trimestral — "
            f"o mês precisa ser um dos meses de fechamento ({meses_validos})."
        )

    resultado_leitura = ler_extrato_banco_horas(caminho_arquivo)
    if resultado_leitura is None:
        raise RuntimeError(f"Não foi possível ler o arquivo: {caminho_arquivo}")

    colaboradores = resultado_leitura["colaboradores"]
    if not colaboradores:
        raise RuntimeError("Nenhum colaborador com saldo pendente encontrado no arquivo.")

    filiais = agregar_por_filial(colaboradores)
    top_positivo, top_negativo = top_extremos(colaboradores, n=10)

    if not dry_run:
        DB.salvar_banco_horas(
            competencia=competencia,
            filiais=filiais,
            top_positivo=top_positivo,
            top_negativo=top_negativo,
            arquivo=os.path.basename(caminho_arquivo),
        )

    total_positivo = sum(f["saldo_positivo_horas"] for f in filiais)
    total_negativo = sum(f["saldo_negativo_horas"] for f in filiais)

    return {
        "sucesso":              True,
        "dry_run":              dry_run,
        "competencia":          competencia,
        "ciclo_fechamento":     ciclo_info["ciclo_fechamento"],
        "arquivo":              os.path.basename(caminho_arquivo),
        "total_linhas":         resultado_leitura["total_linhas"],
        "total_colaboradores_arquivo": resultado_leitura["total_colaboradores"],
        "total_baixados":       resultado_leitura["total_baixados"],
        "total_saldo_zero":     resultado_leitura["total_saldo_zero"],
        "total_colaboradores_pendentes": len(colaboradores),
        "total_filiais":        len(filiais),
        "total_saldo_positivo_horas": round(total_positivo, 2),
        "total_saldo_negativo_horas": round(total_negativo, 2),
        "top_positivo":         top_positivo,
        "top_negativo":         top_negativo,
        "por_filial":           filiais,
    }


def executar_importacao_banco_horas():
    """Fluxo interativo: seleciona o extrato, confirma a competência e grava no banco."""
    print("\n" + "=" * 70)
    print("  🏦 IMPORTAR EXTRATO — Banco de Horas (fechamento trimestral)")
    print("=" * 70)

    padrao = competencia_trimestral_sugerida()
    ciclo_padrao = DB.calcular_ciclo_trimestral(padrao).get("ciclo_fechamento", "")
    competencia = input(
        f"  📅 Competência do fechamento (mês final, AAAA-MM) [{padrao} → {ciclo_padrao}]: "
    ).strip() or padrao

    ciclo_info = DB.calcular_ciclo_trimestral(competencia)
    if not ciclo_info.get("ciclo_fechamento"):
        meses_validos = ", ".join(f"{m:02d}" for m in DB.MESES_FECHAMENTO_TRIMESTRAL)
        print(f"  ❌ Competência inválida — o mês precisa ser um dos meses de fechamento ({meses_validos}).")
        return
    print(f"  ✅ Ciclo: {ciclo_info['ciclo_fechamento']}")

    print("\n  📄 Selecione o extrato de banco de horas (Excel):")
    caminho = selecionar_arquivo(
        "Extrato de Banco de Horas",
        [("Excel", "*.xlsx *.xls"), ("Todos", "*.*")]
    )
    if not caminho:
        print("  ❌ Cancelado.")
        return
    print(f"  ✅ Arquivo: {os.path.basename(caminho)}")

    print("\n  🔍 Lendo e agregando o extrato...")
    try:
        resultado = _processar_e_gravar(caminho, competencia, dry_run=True)
    except RuntimeError as e:
        print(f"  ❌ {e}")
        return

    print(f"\n  ✅ {resultado['total_colaboradores_arquivo']} colaborador(es) no arquivo:")
    print(f"     • {resultado['total_colaboradores_pendentes']} com saldo pendente (considerados)")
    print(f"     • {resultado['total_baixados']} já baixados (ignorados)")
    print(f"     • {resultado['total_saldo_zero']} com saldo zero (ignorados)")
    print(f"\n  📊 {resultado['total_filiais']} filial(is):")
    print(f"     • Total a pagar (positivo):    {resultado['total_saldo_positivo_horas']:.2f}h")
    print(f"     • Total a descontar (negativo): {resultado['total_saldo_negativo_horas']:.2f}h")
    print(f"\n  🏆 Top 3 maior saldo positivo:")
    for c in resultado["top_positivo"][:3]:
        print(f"     {c['nome']} ({c['sigla']}) — {c['saldo_horas']:.2f}h")
    print(f"  🔻 Top 3 maior saldo negativo:")
    for c in resultado["top_negativo"][:3]:
        print(f"     {c['nome']} ({c['sigla']}) — {c['saldo_horas']:.2f}h")

    print(f"\n  Gravar no banco (competência {competencia})? (s/n): ", end="")
    if input().strip().lower() != "s":
        print("  ❌ Cancelado pelo usuário.")
        return

    resultado_final = _processar_e_gravar(caminho, competencia, dry_run=False)
    print(f"\n  🎉 Gravado! {resultado_final['total_filiais']} filial(is), "
          f"{len(resultado_final['top_positivo']) + len(resultado_final['top_negativo'])} colaborador(es) no Top 10.")
    print("  ✅ CONCLUÍDO! Recarregue o dashboard para ver os dados atualizados.")


# =============================================================================
# 🤖 MODO AUTOMÁTICO — chamadas não-interativas (n8n / Task Scheduler)
# =============================================================================

def _cli_banco_horas():
    parser = argparse.ArgumentParser(
        prog="envio_banco_horas.py",
        description="Importação do extrato de banco de horas — modo interativo (padrão) "
                    "ou automático (--auto, para n8n/Task Scheduler).",
    )
    parser.add_argument("--auto", action="store_true",
                        help="Modo automático: não abre tkinter nem pede confirmação.")
    parser.add_argument("--arquivo", help="Caminho do extrato de banco de horas (Excel).")
    parser.add_argument("--competencia", help="Competência do fechamento (mês final, AAAA-MM).")
    parser.add_argument("--dry-run", action="store_true",
                        help="[--auto] Lê e agrega o arquivo normalmente, mas não grava no banco.")
    args = parser.parse_args()

    if not args.auto:
        try:
            executar_importacao_banco_horas()
        except KeyboardInterrupt:
            print("\n\n  ✅ Cancelado pelo usuário.\n")
        return

    if not args.arquivo:
        print("Erro: --auto requer --arquivo.", file=sys.stderr)
        sys.exit(1)
    if not args.competencia:
        print("Erro: --auto requer --competencia.", file=sys.stderr)
        sys.exit(1)
    if not os.path.isfile(args.arquivo):
        print(f"Erro: arquivo não encontrado: {args.arquivo}", file=sys.stderr)
        sys.exit(1)

    try:
        resultado = _processar_e_gravar(args.arquivo, args.competencia, dry_run=args.dry_run)
    except Exception as e:
        print(f"Erro: {e}", file=sys.stderr)
        registrar_log(f"Erro envio_banco_horas --auto: {e}")
        sys.exit(1)

    print("\n===RESULTADO_AUTO_JSON===")
    print(json.dumps(resultado, ensure_ascii=False))
    print("===FIM_RESULTADO_AUTO_JSON===")
    sys.exit(0 if resultado.get("sucesso") else 1)


def menu_banco_horas():
    print("\n" + "=" * 70)
    print("  🏦 BANCO DE HORAS — Selecione o modo")
    print("=" * 70)
    print("  1 - Importar extrato do ciclo trimestral")
    print("  0 - Voltar")
    print("=" * 70)

    opcao = input("  Opção: ").strip()
    if opcao == "1":
        executar_importacao_banco_horas()
    elif opcao == "0":
        return
    else:
        print("  ❌ Opção inválida.")


if __name__ == "__main__":
    _cli_banco_horas()
