"""
importar_retornos_excel.py
─────────────────────────────────────────────────────────────────────────────
Lê um arquivo Excel de faltas/divergências, identifica a qual filial cada
colaborador pertence e verifica se a linha está colorida.

Regra única:
  • Linha colorida  → colaborador dessa filial foi tratado
  • Linha sem cor   → ainda não tratado
  • Filial com pelo menos 1 linha colorida → marcada como Respondido no banco

Execute:
  python Scripts/importar_retornos_excel.py              (abre seletor de arquivo)
  python Scripts/importar_retornos_excel.py arquivo.xltx --mes 2026-06
  python Scripts/importar_retornos_excel.py arquivo.xltx --mes 2026-06 --dry-run
  python Scripts/importar_retornos_excel.py arquivo.xltx --inspecionar

Para arquivos com 2 linhas de cabeçalho (ex: Relatório de Faltas GERAL):
  python Scripts/importar_retornos_excel.py arquivo.xltx --mes 2026-06 --linha-header 2

By: LuCa$
─────────────────────────────────────────────────────────────────────────────
"""

from __future__ import annotations

import io
import json
import os
import re
import sys
from datetime import datetime

# ─── Path setup ──────────────────────────────────────────────────────────────
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR   = os.path.dirname(_SCRIPT_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

from tempo_br import agora_br  # type: ignore[import-untyped]

try:
    from db_manager import DB  # type: ignore[import-untyped]
    _DB_DISPONIVEL = True
except ImportError:
    _DB_DISPONIVEL = False

# ─── Tema Office 2016+ (índice → RGB hex 6 chars) ────────────────────────────
_TEMA_RGB: dict[int, str] = {
    0: "FFFFFF", 1: "000000", 2: "E7E6E6", 3: "44546A",
    4: "4472C4", 5: "ED7D31", 6: "A5A5A5", 7: "FFC000",
    8: "5B9BD5", 9: "70AD47",
}

# Paleta indexada legacy (BIFF8)
_INDEXED_RGB: list[str] = [
    "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF",
    "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF",
    "800000","008000","000080","808000","800080","008080","C0C0C0","808080",
    "9999FF","993366","FFFFCC","CCFFFF","660066","FF8080","0066CC","CCCCFF",
    "000080","FF00FF","FFFF00","00FFFF","800080","800000","008080","0000FF",
    "00CCFF","CCFFFF","CCFFCC","FFFF99","99CCFF","FF99CC","CC99FF","FFCC99",
    "3366FF","33CCCC","99CC00","FFCC00","FF9900","FF6600","666699","969696",
    "003366","339966","003300","333300","993300","993366","333399","333333",
]

# Mapeamento inverso: código numérico → sigla
from filiais import MAPA_CODIGO_SIGLA as _MAPA_CODIGO_SIGLA  # type: ignore[import-untyped]

# Nomes de colunas que identificam a filial (após normalização)
_COLS_FILIAL = {
    "filial", "sigla", "branch", "loja", "unidade",
    "cod", "codigo", "funcionarios", "funcionario",
}


# =============================================================================
# Utilitários de cor
# =============================================================================

def _aplicar_tint(hex_rgb: str, tint: float) -> str:
    r, g, b = int(hex_rgb[0:2], 16)/255, int(hex_rgb[2:4], 16)/255, int(hex_rgb[4:6], 16)/255
    if tint >= 0:
        r, g, b = r+(1-r)*tint, g+(1-g)*tint, b+(1-b)*tint
    else:
        r, g, b = r*(1+tint), g*(1+tint), b*(1+tint)
    r, g, b = max(0, min(1, r)), max(0, min(1, g)), max(0, min(1, b))
    return f"{int(r*255):02X}{int(g*255):02X}{int(b*255):02X}"


def _extrair_hex_rgb(color) -> str | None:
    if color is None:
        return None
    tipo = getattr(color, "type", None)
    if tipo == "rgb":
        val = str(getattr(color, "rgb", "") or "").upper().strip()
        if not val or val == "00000000":
            return None
        if len(val) == 8:
            return None if val[:2] == "00" else val[2:]
        return val if len(val) == 6 else None
    if tipo == "theme":
        idx  = int(getattr(color, "theme", 0) or 0)
        tint = float(getattr(color, "tint",  0.0) or 0.0)
        base = _TEMA_RGB.get(idx, "808080")
        return _aplicar_tint(base, tint) if tint else base
    if tipo == "indexed":
        idx = int(getattr(color, "indexed", 0) or 0)
        return _INDEXED_RGB[idx] if 0 <= idx < len(_INDEXED_RGB) else None
    return None


def _cor_da_celula(cell) -> str | None:
    try:
        fill = cell.fill
        if getattr(fill, "patternType", None) != "solid":
            return None
        return _extrair_hex_rgb(fill.fgColor)
    except Exception:
        return None


def _tem_cor(hex_rgb: str | None) -> bool:
    """
    True apenas se a cor foi CLARAMENTE aplicada pelo usuário.

    Usa saturação HSV (S >= 30%) para diferenciar cores reais de:
      • branco / quase-branco
      • cinza / tons neutros
      • pastéis muito claros de formatação automática ou banding de tabela
      • cores de tema do Office sem preenchimento explícito

    Cores marcadas pelo usuário (verde, amarelo, azul, laranja, vermelho, etc.)
    têm saturação tipicamente acima de 40-50%.
    """
    if not hex_rgb or len(hex_rgb) < 6:
        return False
    try:
        r = int(hex_rgb[0:2], 16) / 255
        g = int(hex_rgb[2:4], 16) / 255
        b = int(hex_rgb[4:6], 16) / 255
    except ValueError:
        return False

    cmax = max(r, g, b)
    cmin = min(r, g, b)

    if cmax < 0.01:
        return False  # preto absoluto

    # Saturação HSV = (cmax - cmin) / cmax
    saturation = (cmax - cmin) / cmax

    # Exige S >= 30% E brilho mínimo de 20% (rejeita quase-preto)
    return saturation >= 0.30 and cmax >= 0.20


# =============================================================================
# Utilitários de texto
# =============================================================================

def _sem_acentos(s: str) -> str:
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFD", s)
                   if unicodedata.category(c) != "Mn")


def _norm_col(nome: str) -> str:
    return _sem_acentos(str(nome)).lower().strip()


def _resolver_sigla(valor: str) -> str:
    """Converte código numérico (01001001) ou sigla direta (MTZ) para sigla."""
    v = str(valor).strip().upper()
    ignorar = {"FILIAL", "SIGLA", "FUNCIONARIOS", "FUNCIONARIO",
               "COD", "CODIGO", "—", "NONE", "NAN", ""}
    if v in ignorar:
        return ""
    cod = re.sub(r"\.0$", "", v)
    cod_padded = cod.zfill(8) if re.match(r"^\d+$", cod) else cod
    return _MAPA_CODIGO_SIGLA.get(cod_padded, v)


def _normalizar_mes(valor) -> str | None:
    if valor is None:
        return None
    s = str(valor).strip()
    if s in ("", "nan", "None", "—", "NaT"):
        return None
    if re.match(r"^\d{4}-\d{2}$", s):
        return s
    m = re.match(r"^(\d{4}-\d{2})-\d{2}", s)
    if m:
        return m.group(1)
    m = re.match(r"^\d{2}/(\d{2})/(\d{4})", s)
    if m:
        return f"{m.group(2)}-{m.group(1)}"
    m = re.match(r"^(\d{1,2})/(\d{4})$", s)
    if m:
        return f"{m.group(2)}-{int(m.group(1)):02d}"
    _MESES = {"jan":"01","fev":"02","mar":"03","abr":"04","mai":"05","jun":"06",
               "jul":"07","ago":"08","set":"09","out":"10","nov":"11","dez":"12"}
    m = re.match(r"^([a-zA-Z]{3})[/\s\-](\d{4})$", s)
    if m:
        num = _MESES.get(m.group(1).lower())
        if num:
            return f"{m.group(2)}-{num}"
    return None


# =============================================================================
# Leitura do Excel
# =============================================================================

def ler_retornos_excel(
    fonte: "str | bytes | io.BytesIO",
    tipo_envio: str = "faltas",
    aba: "str | None" = None,
    linha_header: int = 1,
    mes_override: "str | None" = None,
) -> list[dict]:
    """
    Lê o arquivo Excel e retorna uma lista com uma entrada por filial.

    Lógica:
      • Percorre todas as linhas de dados (após o(s) cabeçalho(s))
      • Identifica a filial de cada colaborador (coluna 'Filial' ou código numérico)
      • Verifica se a linha tem qualquer cor de preenchimento
      • Filial com pelo menos 1 linha colorida → respondeu = True
      • Filial sem nenhuma linha colorida     → respondeu = False

    Parâmetros
    ----------
    fonte         : Caminho do arquivo (.xlsx/.xltx), bytes ou BytesIO
    tipo_envio    : 'faltas' ou 'divergencias'
    aba           : Nome da aba. Se None, usa a aba ativa.
    linha_header  : Qual linha tem os cabeçalhos (padrão 1).
                    Use 2 para o Relatório de Faltas GERAL.
    mes_override  : Mês fixo 'YYYY-MM'. Obrigatório quando o arquivo
                    não tem coluna de mês.

    Retorno
    -------
    Lista de dicts — uma entrada por filial:
        sigla             : sigla da filial (ex: 'MTZ')
        mes               : mês de referência (ex: '2026-06')
        tipo              : 'faltas' ou 'divergencias'
        respondeu         : True se algum colaborador tem linha colorida
        linhas_coloridas  : quantidade de linhas coloridas desta filial
        linhas_total      : total de colaboradores desta filial no arquivo
    """
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise RuntimeError("openpyxl não instalado. Execute: pip install openpyxl")

    if isinstance(fonte, (bytes, bytearray)):
        fonte = io.BytesIO(fonte)
    wb = load_workbook(fonte, data_only=True, read_only=False)
    ws = wb[aba] if aba and aba in wb.sheetnames else wb.active

    col_filial: int | None = None
    col_mes:    int | None = None
    tipo_detectado = tipo_envio

    # Contagem por filial: sigla → {total, coloridas}
    contagem: dict[str, dict] = {}
    # Para o mês: tenta extrair da coluna, ou usa mes_override
    mes_encontrado: str | None = mes_override

    for i_row, row in enumerate(ws.iter_rows(), start=1):
        valores = [cell.value for cell in row]

        # ── Linhas de cabeçalho ───────────────────────────────────────────
        if i_row <= linha_header:
            if i_row == linha_header:
                for i, raw in enumerate(valores):
                    h = _norm_col(str(raw or ""))
                    if h in _COLS_FILIAL and col_filial is None:
                        col_filial = i
                    if h in {"mes ref.", "mes ref", "mes", "periodo",
                              "referencia", "competencia"} and col_mes is None:
                        col_mes = i
                    if "divergen" in h:
                        tipo_detectado = "divergencias"
                    elif "falta" in h and tipo_detectado == "faltas":
                        tipo_detectado = "faltas"
            continue

        # ── Ignora linhas vazias ──────────────────────────────────────────
        if not any(v for v in valores if v is not None):
            continue

        # ── Resolve sigla ─────────────────────────────────────────────────
        sigla: str | None = None
        if col_filial is not None and col_filial < len(valores):
            val = valores[col_filial]
            if val is not None:
                sigla = _resolver_sigla(str(val)) or None

        if not sigla:
            continue

        # ── Tenta capturar mês da coluna (se não foi forçado) ────────────
        if not mes_encontrado and col_mes is not None and col_mes < len(valores):
            mes_encontrado = _normalizar_mes(valores[col_mes])

        # ── Verifica se a linha tem cor ───────────────────────────────────
        # Percorre TODAS as células até achar uma cor real (S >= 30%).
        # NÃO para no primeiro fill encontrado, pois o fundo do template
        # (azul claro do zebra striping) está em todas as colunas e
        # seria detectado antes da cor real pintada pelo usuário.
        colorida = False
        for cell in row[:min(len(row), 13)]:
            c = _cor_da_celula(cell)
            if c and _tem_cor(c):
                colorida = True
                break

        # ── Acumula por filial ────────────────────────────────────────────
        if sigla not in contagem:
            contagem[sigla] = {"total": 0, "coloridas": 0}
        contagem[sigla]["total"]    += 1
        contagem[sigla]["coloridas"] += (1 if colorida else 0)

    wb.close()

    mes_final = mes_encontrado or agora_br().strftime("%Y-%m")

    resultado = []
    for sigla in sorted(contagem):
        info = contagem[sigla]
        resultado.append({
            "sigla":            sigla,
            "mes":              mes_final,
            "tipo":             tipo_detectado,
            "respondeu":        info["coloridas"] > 0,
            "linhas_coloridas": info["coloridas"],
            "linhas_total":     info["total"],
        })

    return resultado


# =============================================================================
# Aplicação no banco
# =============================================================================

def estado_atual_banco(mes: str, tipo: str, siglas: list[str]) -> dict[str, dict]:
    """
    Consulta (somente leitura) o estado atual no banco para as siglas
    informadas, num mês/tipo — usado para saber, ANTES de aplicar qualquer
    atualização, quais filiais já estavam marcadas como Respondido. Isso
    permite diferenciar, numa reexecução, "reconfirmação" de "mudança real".
    """
    if not _DB_DISPONIVEL or not siglas:
        return {}
    consulta = DB.consultar_divergencias if tipo == "divergencias" else DB.consultar_faltas
    linhas = consulta(mes=mes)
    siglas_set = set(siglas)
    return {
        r["sigla"]: {"respondeu": bool(r.get("respondeu")), "status_final": r.get("status_final")}
        for r in linhas if r.get("sigla") in siglas_set
    }


def aplicar_retornos(
    retornos: list[dict],
    data_resposta: "str | None" = None,
    estado_antes: "dict | None" = None,
) -> dict:
    """
    Atualiza no banco as filiais que responderam (respondeu=True).
    As que não responderam são ignoradas (não altera o status atual).

    estado_antes (opcional): saída de estado_atual_banco(), usada para saber
    se a filial já estava marcada como Respondido ANTES desta chamada. Se já
    estava, o UPDATE é pulado (idempotência real: reexecutar sobre o mesmo
    estado do arquivo não reescreve data_resposta nem re-dispara nada — o
    banco só é gravado na transição "não respondido → respondido").
    """
    if not _DB_DISPONIVEL:
        return {"atualizados": 0, "ignorados": 0, "erros": ["DB não disponível"], "detalhes": []}

    estado_antes = estado_antes or {}
    data_r = data_resposta or agora_br().strftime("%Y-%m-%d %H:%M")
    atualizados, ignorados = 0, 0
    erros: list[str] = []
    detalhes: list[dict] = []

    for r in retornos:
        if not r["respondeu"]:
            ignorados += 1
            detalhes.append({**r, "ok": False, "msg": "Sem retorno — não alterado"})
            continue

        sigla = r["sigla"]
        mes   = r["mes"]
        tipo  = r.get("tipo", "faltas")
        ja_estava_respondido = bool(estado_antes.get(sigla, {}).get("respondeu"))

        if ja_estava_respondido:
            # Já estava Respondido antes desta execução — não regrava no banco
            # (evita reescrever data_resposta a cada reexecução sobre o mesmo
            # arquivo sem mudanças, garantindo idempotência real).
            ignorados += 1
            detalhes.append({**r, "ok": True, "ja_estava_respondido": True,
                              "msg": "Já estava Respondido — não alterado"})
            continue

        try:
            if tipo == "divergencias":
                ok = DB.atualizar_status_divergencia(
                    sigla=sigla, mes=mes,
                    status_final="Respondido",
                    respondeu=True,
                    ajustado=True,
                    data_resposta=data_r,
                )
            else:
                ok = DB.atualizar_status_falta(
                    sigla=sigla, mes=mes,
                    status_final="Respondido",
                    respondeu=True,
                    data_resposta=data_r,
                )
            if ok:
                atualizados += 1
                detalhes.append({**r, "ok": True, "ja_estava_respondido": ja_estava_respondido, "msg": "Atualizado"})
            else:
                ignorados += 1
                detalhes.append({**r, "ok": False, "ja_estava_respondido": ja_estava_respondido,
                                  "msg": f"{sigla}/{mes} não encontrado no banco"})
        except Exception as e:
            erros.append(f"{sigla}/{mes}: {e}")
            detalhes.append({**r, "ok": False, "ja_estava_respondido": ja_estava_respondido, "msg": str(e)})

    return {"atualizados": atualizados, "ignorados": ignorados,
            "erros": erros, "detalhes": detalhes}


# =============================================================================
# CLI
# =============================================================================

def _imprimir_resultado_auto(resultado: dict) -> None:
    """Imprime o resumo do --auto em JSON entre marcadores, padrão dos outros scripts."""
    print("\n===RESULTADO_AUTO_JSON===")
    print(json.dumps(resultado, ensure_ascii=False))
    print("===FIM_RESULTADO_AUTO_JSON===")


def _selecionar_arquivo_dialogo() -> str:
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    root.withdraw()
    root.wm_attributes("-topmost", 1)
    caminho = filedialog.askopenfilename(
        title="Selecionar arquivo Excel com retornos",
        filetypes=[("Excel", "*.xlsx *.xltx *.xls"), ("Todos", "*.*")],
    )
    root.destroy()
    return caminho or ""


def _cli():
    import argparse

    parser = argparse.ArgumentParser(
        prog="importar_retornos_excel",
        description="Identifica filiais com colaboradores coloridos e atualiza o dashboard.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Qualquer cor de preenchimento = filial respondeu.
Linhas sem cor = filial ainda não respondeu.

Exemplos:
  python Scripts/importar_retornos_excel.py
  python Scripts/importar_retornos_excel.py relatorio.xltx --mes 2026-06
  python Scripts/importar_retornos_excel.py relatorio.xltx --mes 2026-06 --linha-header 2 --dry-run
  python Scripts/importar_retornos_excel.py relatorio.xltx --inspecionar
        """,
    )
    parser.add_argument("arquivo", nargs="?", default=None,
                        help="Caminho do arquivo. Se omitido, abre seletor.")
    parser.add_argument("--mes", default=None,
                        help="Mês de referência YYYY-MM (ex: 2026-06). Necessário quando o arquivo não tem coluna de mês.")
    parser.add_argument("--linha-header", type=int, default=1, dest="linha_header",
                        help="Qual linha tem os cabeçalhos (padrão: 1). Use 2 para o Relatório de Faltas GERAL.")
    parser.add_argument("--tipo", default="faltas", choices=["faltas", "divergencias"],
                        help="Tipo de registro (padrão: faltas).")
    parser.add_argument("--data", default=None, dest="data_resposta",
                        help="Data real da resposta/fechamento, 'YYYY-MM-DD' ou "
                             "'YYYY-MM-DD HH:MM' (ex: 2026-08-21). Use quando o "
                             "import for feito depois do fechamento real — sem "
                             "isso, a data gravada é a de hoje (data do import).")
    parser.add_argument("--aba", default=None, help="Nome da aba (padrão: primeira aba).")
    parser.add_argument("--dry-run", action="store_true",
                        help="Mostra o resultado sem salvar no banco.")
    parser.add_argument("--inspecionar", action="store_true",
                        help="Mostra a estrutura do arquivo (abas, colunas, primeiras linhas).")
    parser.add_argument("--auto", action="store_true",
                        help="Modo automático (n8n/Task Scheduler): pula a confirmação "
                             "interativa final e imprime um resumo em JSON entre "
                             "marcadores ===RESULTADO_AUTO_JSON===. Combinável com "
                             "--dry-run (simula e imprime o JSON sem gravar no banco). "
                             "Exit code 0 em sucesso — mesmo com 0 filiais novas "
                             "marcadas, o que é esperado ao reprocessar o mesmo "
                             "arquivo sem mudanças — exit code 1 em erro real.")
    args = parser.parse_args()

    # Abre seletor se não foi informado arquivo
    if not args.arquivo:
        print("\n  Nenhum arquivo informado. Abrindo seletor...")
        try:
            args.arquivo = _selecionar_arquivo_dialogo()
        except Exception as e:
            print(f"  Erro ao abrir seletor: {e}")
            print("  Use: python Scripts/importar_retornos_excel.py caminho\\arquivo.xltx")
            sys.exit(1)
        if not args.arquivo:
            print("  Nenhum arquivo selecionado.")
            sys.exit(0)

    if not os.path.exists(args.arquivo):
        print(f"\n  Erro: arquivo não encontrado: {args.arquivo}")
        sys.exit(1)

    # ── Valida e normaliza --data (data real da resposta, se informada) ────
    data_resposta_final: str | None = None
    if args.data_resposta:
        bruto = args.data_resposta.strip()
        m = re.match(r"^(\d{4}-\d{2}-\d{2})(?:\s+(\d{2}:\d{2}))?$", bruto)
        if not m:
            print(f"\n  Erro: --data inválida ({bruto!r}). Use 'YYYY-MM-DD' ou 'YYYY-MM-DD HH:MM'.")
            sys.exit(1)
        data_resposta_final = f"{m.group(1)} {m.group(2) or '00:00'}"

    # ── Modo inspeção ─────────────────────────────────────────────────────
    if args.inspecionar:
        from openpyxl import load_workbook
        wb = load_workbook(args.arquivo, data_only=True, read_only=False)
        print(f"\n{'='*64}")
        print(f"  Inspeção — {os.path.basename(args.arquivo)}")
        print(f"{'='*64}")
        print(f"\n  Abas disponíveis : {wb.sheetnames}")
        ws = wb[args.aba] if args.aba and args.aba in wb.sheetnames else wb.active
        print(f"  Aba lida         : {ws.title}")
        print(f"  Dimensões        : {ws.dimensions}\n")

        # Cabeçalho
        linhas_cab = list(ws.iter_rows(max_row=args.linha_header))
        for n_linha, row in enumerate(linhas_cab, start=1):
            marcador = " ← cabeçalho" if n_linha == args.linha_header else ""
            print(f"  ── Linha {n_linha}{marcador} ──")
            for cell in row:
                if cell.value is not None:
                    print(f"     Col {cell.column:<4} {str(cell.value)[:40]}")

        # Primeiras linhas de dados com diagnóstico de cores
        print(f"\n  ── Primeiras linhas de dados (cores detectadas) ──")
        print(f"  {'Linha':<6}  {'Filial col A':<18}  {'Fill tipo':<10}  {'Hex RGB':<8}  {'Colorida?'}")
        print(f"  {'-'*6}  {'-'*18}  {'-'*10}  {'-'*8}  {'-'*9}")
        dados = list(ws.iter_rows(min_row=args.linha_header + 1, max_row=args.linha_header + 20))
        for row in dados:
            valores = [c.value for c in row]
            if not any(v for v in valores if v is not None):
                continue
            val_a = str(valores[0] if valores else "") if valores else ""

            # Diagnóstico: percorre todas as células buscando cor real
            # (ignora o fundo do template — azul claro de todas as linhas)
            fill_tipo = "—"
            fill_hex  = "—"
            colorida  = "não"
            for cell in row[:min(len(row), 13)]:
                try:
                    fill = cell.fill
                    pt = getattr(fill, "patternType", None)
                    if pt != "solid":
                        continue
                    fc = fill.fgColor
                    hex_c = _extrair_hex_rgb(fc)
                    if not hex_c:
                        continue
                    if _tem_cor(hex_c):
                        fill_tipo = getattr(fc, "type", "?") or "?"
                        fill_hex  = f"#{hex_c} col{cell.column}"
                        colorida  = "SIM"
                        break
                    # cor de fundo do template — anota mas continua buscando
                    if fill_hex == "—":
                        fill_tipo = getattr(fc, "type", "?") or "?"
                        fill_hex  = f"#{hex_c}(bg)"
                except Exception:
                    pass

            n_linha_excel = row[0].row if row else "?"
            print(f"  {n_linha_excel:<6}  {val_a[:18]:<18}  {fill_tipo:<10}  {fill_hex:<8}  {colorida}")

        wb.close()
        print()
        return

    # ── Processamento ─────────────────────────────────────────────────────
    print(f"\n{'='*64}")
    print(f"  Importar Retornos")
    print(f"{'='*64}")
    print(f"  Arquivo      : {args.arquivo}")
    print(f"  Tipo         : {args.tipo}")
    print(f"  Cabeçalho    : linha {args.linha_header}")
    if args.mes:
        print(f"  Mês          : {args.mes}")
    if data_resposta_final:
        print(f"  Data resposta: {data_resposta_final}  (informada via --data)")
    if args.dry_run:
        print(f"  Modo         : DRY-RUN")
    print()

    try:
        retornos = ler_retornos_excel(
            args.arquivo,
            tipo_envio=args.tipo,
            aba=args.aba,
            linha_header=args.linha_header,
            mes_override=args.mes,
        )
    except Exception as e:
        print(f"  Erro ao ler arquivo: {e}")
        if args.auto:
            sys.exit(1)
        return

    if not retornos:
        msg = "Nenhuma filial encontrada no arquivo. Verifique --linha-header e o nome da coluna de filial."
        print(f"  {msg}")
        if args.auto:
            _imprimir_resultado_auto({
                "sucesso": False, "erro": msg, "arquivo": args.arquivo,
            })
            sys.exit(1)
        return

    com_retorno = [r for r in retornos if     r["respondeu"]]
    sem_retorno = [r for r in retornos if not r["respondeu"]]
    mes_ref  = retornos[0]["mes"]
    tipo_ref = retornos[0]["tipo"]

    if com_retorno:
        print(f"  Filiais COM retorno — serão marcadas como Respondido ({len(com_retorno)}):")
        for r in com_retorno:
            print(f"    ✓  {r['sigla']:<10}  {r['linhas_coloridas']}/{r['linhas_total']} colaboradores coloridos")
    print()
    if sem_retorno:
        print(f"  Filiais SEM retorno — não serão alteradas ({len(sem_retorno)}):")
        for r in sem_retorno:
            print(f"    ✗  {r['sigla']:<10}  0/{r['linhas_total']} colaboradores coloridos")
    print()

    # Estado atual no banco ANTES de qualquer atualização — só leitura, usado
    # tanto pelo --dry-run quanto pelo resumo final, para saber quais filiais
    # já estavam Respondido (reconfirmação) x quais mudam de fato nesta execução.
    estado_antes = estado_atual_banco(mes_ref, tipo_ref, [r["sigla"] for r in com_retorno])

    if args.dry_run:
        print("  [dry-run] Nenhuma alteração salva.\n")
        if args.auto:
            siglas_novas = [r["sigla"] for r in com_retorno
                            if not estado_antes.get(r["sigla"], {}).get("respondeu")]
            siglas_ja    = [r["sigla"] for r in com_retorno
                            if estado_antes.get(r["sigla"], {}).get("respondeu")]
            siglas_sem_registro = [r["sigla"] for r in com_retorno if r["sigla"] not in estado_antes]
            siglas_marcadas = siglas_novas + siglas_ja
            _imprimir_resultado_auto({
                "sucesso": True, "dry_run": True, "arquivo": args.arquivo,
                "mes": mes_ref, "tipo": tipo_ref,
                "total_filiais_arquivo": len(retornos),
                "com_retorno_no_arquivo": len(com_retorno),
                "sem_retorno_no_arquivo": len(sem_retorno),
                "marcadas_respondido":      len(siglas_marcadas),
                "siglas_marcadas":          siglas_marcadas,
                "novas_desta_execucao":     len(siglas_novas),
                "siglas_novas":             siglas_novas,
                "ja_estavam_respondido":    len(siglas_ja),
                "siglas_ja_respondidas_antes": siglas_ja,
                "nao_encontradas_no_banco": len(siglas_sem_registro),
                "siglas_nao_encontradas":   siglas_sem_registro,
                "erros": [],
            })
        return

    if not com_retorno:
        print("  Nenhuma filial com retorno para atualizar.\n")
        if args.auto:
            _imprimir_resultado_auto({
                "sucesso": True, "dry_run": False, "arquivo": args.arquivo,
                "mes": mes_ref, "tipo": tipo_ref,
                "total_filiais_arquivo": len(retornos),
                "com_retorno_no_arquivo": 0, "sem_retorno_no_arquivo": len(sem_retorno),
                "marcadas_respondido": 0, "siglas_marcadas": [],
                "novas_desta_execucao": 0, "siglas_novas": [],
                "ja_estavam_respondido": 0, "siglas_ja_respondidas_antes": [],
                "nao_encontradas_no_banco": 0, "siglas_nao_encontradas": [],
                "erros": [],
            })
        return

    if not args.auto:
        try:
            resp = input(f"  Atualizar {len(com_retorno)} filial(is) no banco? [s/N] ").strip().lower()
        except (KeyboardInterrupt, EOFError):
            print("\n  Cancelado.")
            return

        if resp not in ("s", "sim", "y", "yes"):
            print("  Cancelado.")
            return

    resultado = aplicar_retornos(com_retorno, data_resposta=data_resposta_final, estado_antes=estado_antes)
    print(f"\n  Atualizadas : {resultado['atualizados']}")
    print(f"  Não achadas : {resultado['ignorados']}")
    for e in resultado["erros"]:
        print(f"  Erro: {e}")
    print(f"\n  Concluído! Recarregue o dashboard para ver as mudanças.\n")

    if args.auto:
        detalhes = resultado["detalhes"]
        siglas_marcadas        = [d["sigla"] for d in detalhes if d.get("ok")]
        siglas_novas           = [d["sigla"] for d in detalhes if d.get("ok") and not d.get("ja_estava_respondido")]
        siglas_ja_respondidas  = [d["sigla"] for d in detalhes if d.get("ok") and d.get("ja_estava_respondido")]
        siglas_nao_encontradas = [d["sigla"] for d in detalhes
                                  if not d.get("ok") and "não encontrado" in d.get("msg", "")]
        sucesso = len(resultado["erros"]) == 0
        _imprimir_resultado_auto({
            "sucesso": sucesso, "dry_run": False, "arquivo": args.arquivo,
            "mes": mes_ref, "tipo": tipo_ref,
            "total_filiais_arquivo": len(retornos),
            "com_retorno_no_arquivo": len(com_retorno),
            "sem_retorno_no_arquivo": len(sem_retorno),
            "marcadas_respondido":      len(siglas_marcadas),
            "siglas_marcadas":          siglas_marcadas,
            "novas_desta_execucao":     len(siglas_novas),
            "siglas_novas":             siglas_novas,
            "ja_estavam_respondido":    len(siglas_ja_respondidas),
            "siglas_ja_respondidas_antes": siglas_ja_respondidas,
            "nao_encontradas_no_banco": len(siglas_nao_encontradas),
            "siglas_nao_encontradas":   siglas_nao_encontradas,
            "erros": resultado["erros"],
        })
        sys.exit(0 if sucesso else 1)


if __name__ == "__main__":
    _cli()
