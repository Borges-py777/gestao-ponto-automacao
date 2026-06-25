"""
diagnostico_match.py
─────────────────────────────────────────────────────────────────────────────
Script de diagnóstico: cruza os arquivos Excel de uma pasta com o arquivo
de mapeamento SIGLA → E-mail e gera relatório completo de auditoria.

Mostra:
  • Quais arquivos encontraram match
  • Quais falharam e POR QUÊ (sigla destruída, ausente no mapeamento, etc.)
  • Siglas cadastradas no mapeamento sem arquivo Excel correspondente
  • Leitura interna do Excel para confirmar código real da filial

Saída:
  • Tabela no terminal
  • CSV de auditoria salvo em Projeto/
  • Relatório HTML aberto automaticamente no navegador

Castrillon Autopeças  |  By: LuCa$
─────────────────────────────────────────────────────────────────────────────
"""

import os
import sys
import re
import csv
import tempfile
import shutil
import webbrowser
from datetime import datetime

# ── Caminhos base ────────────────────────────────────────────────────────────
_SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))   # …/Diagnostico/
_ROOT_DIR    = os.path.dirname(_SCRIPT_DIR)                  # raiz do projeto
_SAIDAS_DIR  = os.path.join(_SCRIPT_DIR, "Saidas")          # …/Diagnostico/Saidas/
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

from utils import (  # type: ignore[import-untyped]
    selecionar_pasta, selecionar_arquivo,
    ler_mapeamento_emails, listar_arquivos_pasta,
)

# =============================================================================
# 🗺️  MAPEAMENTO SIGLA → CÓDIGO  (espelho do envio_semanal / envio_faltas)
# =============================================================================

MAPA_SIGLA_CODIGO: dict[str, str] = {
    "ABA": "01001048", "ACL": "01008100", "ADA": "04017001", "AFL": "01001010",
    "AGL": "01006065", "AGR": "03009032", "AGUIPAR": "04012034", "ALT": "01008083",
    "ANA": "01006049", "APA": "01006050", "ARA": "03015074", "ARI": "01005024",
    "BAL": "01008078", "BAR": "01006077", "BCB": "01008084", "BGA": "01001013",
    "BL1": "01008089", "BL2": "01008090", "CAC": "01001037", "CAR": "01001019",
    "CAS": "01008094", "CAT": "01006040", "CCL": "01005039", "CDPA": "03016095",
    "CNP": "01001014", "CNR": "01001072", "CNZ": "01001102", "COL": "01001058",
    "COM": "03009031", "CON": "01001053", "COX": "01001015", "CPA": "01001035",
    "CRI": "01006061", "CVE": "01001016", "D&D": "04014001", "DIST": "03008030",
    "DLR": "02007029", "DTO": "01001018", "FOR": "01006055", "FS1": "01006075",
    "FS2": "01006076", "GN2": "01006043", "GN3": "01006047", "GN4": "01006054",
    "GNA": "01006027", "GOA": "01006060", "GTA": "01001009", "GUR": "01008088",
    "IMP": "01008079", "ITA": "01007073", "ITU": "01006042", "JAR": "01005059",
    "JAT": "01006038", "JIP": "01005023", "JIP 2": "01005066", "JNA": "01001057",
    "JUA": "01001044", "LEM": "01006069", "LRV": "01001056", "LUB": "01001036",
    "LUFEM": "04011033", "LUZ": "01006041", "MBA": "01008082", "MDO": "01001003",
    "MIN": "01006067", "MTB": "01008086", "MTZ": "01001001", "NMT": "01001017",
    "NPG": "01007070", "PAR": "01008098", "PLA": "01001004", "PM2": "01008101",
    "PMS": "01008087", "PNA": "01008097", "PNEUS": "01001046", "PPB": "01008091",
    "PRG": "01008093", "PRT": "01006063", "PV2": "01005051", "PVA": "01001012",
    "PVH": "01005026", "QMA": "01001002", "QRE": "01001071", "RED": "01008092",
    "REI": "01001045", "ROL": "01005052", "ROO": "01001006", "RV1": "01006028",
    "SAJ": "01006085", "SANDOM": "13013001", "SAP": "01001068", "SCA": "01006062",
    "SEDE": "01001064", "SL1": "01008099", "SNP": "01001007", "SOR": "01001008",
    "STI": "01008103", "STR": "01007080", "TAQ": "01008096", "TGA": "01001011",
    "TNA": "01008081", "VGA": "01001005", "VIL": "01005025", "ÁGUIA": "04010032",
}

_CODIGO_PARA_SIGLA = {v: k for k, v in MAPA_SIGLA_CODIGO.items()}

# Palavras que NUNCA são siglas de filial (retorno do fallback partes[-1])
_PALAVRAS_GENERICAS = {
    "SEMANAL", "SEMANA", "PONTO", "DIVERGENCIAS", "DIVERGÊNCIA",
    "FALTAS", "FALTA", "RELATORIO", "RELATÓRIO", "PLANILHA",
    "BATIDAS", "IMPARES", "ÍMPARES", "REGISTROS", "EXCEL",
    "ARQUIVO", "DADOS", "EXPORTA", "PERIODO", "PERÍODO",
}


# =============================================================================
# 🔧 HELPERS
# =============================================================================

def _norm_cod(v) -> str:
    """Remove .0 de floats e normaliza para 8 dígitos."""
    s = str(v).strip()
    if "." in s:
        try:
            s = str(int(float(s)))
        except Exception:
            pass
    return s.zfill(8)


def _ler_codigos_no_excel(caminho: str) -> set[str]:
    """
    Abre o Excel e lê todos os códigos de filial únicos encontrados na
    coluna 'Filial'. Usa normalização de float para capturar 1005025.0
    como '01005025'. Retorna set vazio se falhar.
    """
    codigos: set[str] = set()
    tmp = None
    try:
        from openpyxl import load_workbook

        ext = os.path.splitext(caminho)[1].lower()
        if ext == ".xltx":
            tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
            tmp.close()
            shutil.copy2(caminho, tmp.name)
            caminho_leitura = tmp.name
        else:
            caminho_leitura = caminho

        wb = load_workbook(caminho_leitura, read_only=True, data_only=True)
        aba = wb.sheetnames[0]
        linhas = list(wb[aba].iter_rows(values_only=True))
        wb.close()

        if len(linhas) < 3:
            return codigos

        # Cabeçalho na linha 2 (índice 1) ou linha 1 (índice 0) como fallback
        cab = [str(v).strip().lower() if v else "" for v in linhas[1]]
        col_filial = next((i for i, h in enumerate(cab) if "filial" in h), 0)

        for r in linhas[2:]:
            if r and col_filial < len(r) and r[col_filial] is not None:
                cod = _norm_cod(r[col_filial])
                if re.match(r"^\d{8}$", cod):
                    codigos.add(cod)
    except Exception:
        pass
    finally:
        if tmp:
            try:
                os.remove(tmp.name)
            except Exception:
                pass
    return codigos


def _extrair_sigla_com_diagnostico(nome_arquivo: str, mapeamento: dict) -> dict:
    """
    Replica a lógica de extrair_sigla_do_arquivo() e retorna diagnóstico
    detalhado explicando cada decisão tomada.

    Retorna:
      sigla_final       — sigla que o sistema atual usaria
      sigla_correta     — sigla que deveria ser usada (quando detectamos bug)
      no_mapa           — se sigla_final está em MAPA_SIGLA_CODIGO
      no_mapeamento     — se sigla_final está no arquivo de e-mails
      status            — ✅ MATCH | ⚠️ SEM EMAIL | ⚠️ MATCH ERRADO | ❌ SEM MATCH
      motivo            — descrição da falha
    """
    nome_sem_ext = os.path.splitext(nome_arquivo)[0].strip().upper()
    nome_limpo   = re.sub(r"[_\-.]+", " ", nome_sem_ext)
    tokens_raw   = nome_limpo.split()

    # Partes que contêm letras (antes de limpar caracteres especiais)
    tokens_com_letras = [t for t in tokens_raw if re.search(r"[A-Z]", t)]

    # Partes após a limpeza que o código original aplica
    partes_limpas = [re.sub(r"[^A-Z0-9]", "", t) for t in tokens_com_letras]
    partes_limpas = [p for p in partes_limpas if p]

    if not partes_limpas:
        return {
            "sigla_final": "", "sigla_correta": "",
            "no_mapa": False, "no_mapeamento": False,
            "status": "❌ SEM MATCH",
            "motivo": "Nome do arquivo não contém partes identificáveis como sigla",
        }

    # ── Tenta match com o mapa (ordem de prioridade: primeiro que bater) ──────
    sigla_pelo_mapa: str | None = None
    for candidata in partes_limpas:
        if candidata in MAPA_SIGLA_CODIGO:
            sigla_pelo_mapa = candidata
            break

    # ── Sigla que o sistema retornaria hoje ──────────────────────────────────
    sigla_final = sigla_pelo_mapa if sigla_pelo_mapa else partes_limpas[-1]

    # ── Detecta casos especiais de destruição de sigla ───────────────────────
    sigla_correta = sigla_final
    motivo_especial = ""

    # Caso 1: "ÁGUIA" — acento removido
    for raw in tokens_com_letras:
        raw_norm = raw.replace("Á", "A").replace("Ã", "A").replace("Ç", "C")
        if raw_norm == "AGUIA" and raw != "AGUIA":
            sigla_correta = "ÁGUIA"
            motivo_especial = "Sigla 'ÁGUIA' com acento — regex [^A-Z0-9] remove 'Á' → extrai 'GUIA'"
            sigla_final = re.sub(r"[^A-Z0-9]", "", raw)  # "GUIA"
            break

    # Caso 2: "D&D" — & removido
    for raw in tokens_com_letras:
        if "&" in raw:
            limpo = re.sub(r"[^A-Z0-9]", "", raw)
            original_esperado = raw  # ex: "D&D"
            if original_esperado in MAPA_SIGLA_CODIGO:
                sigla_correta = original_esperado
                motivo_especial = f"Sigla '{original_esperado}' com '&' — regex remove '&' → extrai '{limpo}'"
                sigla_final = limpo
                break

    # Caso 3: "JIP 2" — espaço divide a sigla composta em dois tokens
    if not motivo_especial:
        partes_originais_upper = [re.sub(r"[^A-Z0-9 ]", "", t) for t in tokens_com_letras]
        for i in range(len(partes_originais_upper) - 1):
            composta = partes_limpas[i] + " " + partes_limpas[i + 1] if i + 1 < len(partes_limpas) else ""
            if composta in MAPA_SIGLA_CODIGO:
                sigla_correta = composta
                if sigla_final == partes_limpas[i]:
                    motivo_especial = (
                        f"Sigla composta '{composta}' (com espaço) — sistema detecta só '{partes_limpas[i]}' "
                        f"e mapeia para filial errada"
                    )
                break

    # ── Avalia o resultado final ──────────────────────────────────────────────
    no_mapa        = sigla_final in MAPA_SIGLA_CODIGO
    no_mapeamento  = sigla_final in mapeamento
    correto_no_mapa = sigla_correta in MAPA_SIGLA_CODIGO

    if motivo_especial:
        # Há um bug estrutural de extração
        if sigla_correta in mapeamento:
            status = "❌ SEM MATCH"
            motivo = f"{motivo_especial}. Sigla correta '{sigla_correta}' ESTÁ no mapeamento mas não é usada."
        else:
            status = "❌ SEM MATCH"
            motivo = f"{motivo_especial}. Além disso, '{sigla_correta}' não está no mapeamento de e-mails."
    elif no_mapeamento:
        status = "✅ MATCH"
        motivo = "OK"
    elif no_mapa and not no_mapeamento:
        status = "⚠️ SEM EMAIL"
        motivo = f"Sigla '{sigla_final}' está no MAPA de filiais mas NÃO foi cadastrada no arquivo de e-mails"
    elif not no_mapa:
        if sigla_final in _PALAVRAS_GENERICAS:
            status = "❌ SEM MATCH"
            motivo = (
                f"Nenhuma parte do nome bateu com o MAPA → fallback retornou palavra genérica '{sigla_final}'. "
                f"Renomeie o arquivo para começar com a sigla da filial."
            )
        else:
            status = "❌ SEM MATCH"
            motivo = f"Sigla '{sigla_final}' não existe no MAPA de filiais. Verifique o nome do arquivo."
    else:
        status = "❌ SEM MATCH"
        motivo = "Razão não identificada automaticamente."

    return {
        "sigla_final":    sigla_final,
        "sigla_correta":  sigla_correta,
        "no_mapa":        no_mapa,
        "no_mapeamento":  no_mapeamento,
        "status":         status,
        "motivo":         motivo,
    }


# =============================================================================
# 🚀 DIAGNÓSTICO PRINCIPAL
# =============================================================================

def executar_diagnostico():
    print("\n" + "=" * 72)
    print("  🔍 DIAGNÓSTICO DE MATCH — Arquivos Excel × Mapeamento de E-mails")
    print("=" * 72)

    # ── Seleciona pasta ───────────────────────────────────────────────────────
    print("\n  📂 Selecione a PASTA com os arquivos Excel (ou PDF)...")
    pasta = selecionar_pasta()
    if not pasta:
        print("  ❌ Cancelado.")
        return

    arquivos = listar_arquivos_pasta(pasta)
    if not arquivos:
        print("  ❌ Nenhum arquivo Excel/PDF encontrado na pasta.")
        return

    qtd_excel = len([a for a in arquivos if a.lower().endswith((".xlsx", ".xls", ".xltx"))])
    qtd_pdf   = len([a for a in arquivos if a.lower().endswith(".pdf")])
    print(f"  ✅ {len(arquivos)} arquivo(s): {qtd_excel} Excel + {qtd_pdf} PDF")

    # ── Seleciona mapeamento ──────────────────────────────────────────────────
    print("\n  📄 Selecione o arquivo de MAPEAMENTO (TXT ou CSV)...")
    caminho_mapeamento = selecionar_arquivo(
        "Mapeamento SIGLA → E-mail",
        [("TXT/CSV", "*.txt *.csv"), ("Todos", "*.*")],
    )
    if not caminho_mapeamento:
        print("  ❌ Cancelado.")
        return

    mapeamento = ler_mapeamento_emails(caminho_mapeamento)
    if not mapeamento:
        print("  ❌ Mapeamento vazio ou inválido.")
        return
    print(f"  ✅ {len(mapeamento)} sigla(s) no mapeamento de e-mails\n")

    # ── Analisa cada arquivo ──────────────────────────────────────────────────
    print(f"  {'#':<4} {'ARQUIVO':<42} {'DETECTADA':<11} {'CORRETA':<11} {'STATUS'}")
    print("  " + "─" * 90)

    resultados = []
    for idx, arquivo in enumerate(arquivos, 1):
        diag = _extrair_sigla_com_diagnostico(arquivo, mapeamento)

        # Lê códigos reais do interior do arquivo Excel
        sigla_pelo_codigo = ""
        if arquivo.lower().endswith((".xlsx", ".xls", ".xltx")):
            codigos = _ler_codigos_no_excel(os.path.join(pasta, arquivo))
            for cod in codigos:
                if cod in _CODIGO_PARA_SIGLA:
                    sigla_pelo_codigo = _CODIGO_PARA_SIGLA[cod]
                    break

        emails_str = "; ".join(mapeamento.get(diag["sigla_final"], []))

        resultados.append({
            "arquivo":          arquivo,
            "sigla_detectada":  diag["sigla_final"],
            "sigla_correta":    diag["sigla_correta"],
            "sigla_no_excel":   sigla_pelo_codigo,
            "no_mapa":          diag["no_mapa"],
            "no_mapeamento":    diag["no_mapeamento"],
            "status":           diag["status"],
            "motivo":           diag["motivo"],
            "emails":           emails_str,
        })

        correta_txt = diag["sigla_correta"] if diag["sigla_correta"] != diag["sigla_final"] else ""
        print(
            f"  {idx:<4} {arquivo:<42} "
            f"{diag['sigla_final']:<11} "
            f"{correta_txt:<11} "
            f"{diag['status']}"
        )

    # ── Separa grupos ─────────────────────────────────────────────────────────
    matches       = [r for r in resultados if r["status"].startswith("✅")]
    sem_email     = [r for r in resultados if r["status"].startswith("⚠️ SEM EMAIL")]
    match_errado  = [r for r in resultados if "ERRADO" in r["status"]]
    sem_match     = [r for r in resultados if r["status"].startswith("❌")]

    # Siglas no mapeamento sem arquivo na pasta
    siglas_com_arquivo = {r["sigla_detectada"] for r in resultados}
    siglas_so_mapeamento = sorted(set(mapeamento.keys()) - siglas_com_arquivo)

    # ── Terminal: detalhe dos sem match ──────────────────────────────────────
    problemas = sem_email + match_errado + sem_match
    if problemas:
        print(f"\n{'─'*72}")
        print(f"  ⚠️  DETALHE DOS {len(problemas)} ARQUIVO(S) COM PROBLEMA:\n")
        for r in problemas:
            print(f"  → {r['arquivo']}")
            print(f"     Sigla detectada : {r['sigla_detectada']}")
            if r["sigla_correta"] and r["sigla_correta"] != r["sigla_detectada"]:
                print(f"     Sigla correta   : {r['sigla_correta']}")
            if r["sigla_no_excel"]:
                print(f"     Cód. no Excel   : {r['sigla_no_excel']}")
            print(f"     Motivo          : {r['motivo']}\n")

    # ── Siglas só no mapeamento ───────────────────────────────────────────────
    if siglas_so_mapeamento:
        print(f"{'─'*72}")
        print(f"  📭 {len(siglas_so_mapeamento)} SIGLA(S) NO MAPEAMENTO SEM ARQUIVO NA PASTA:\n")
        for s in siglas_so_mapeamento:
            print(f"     {s:<12} → {'; '.join(mapeamento[s])}")

    # ── Resumo final ─────────────────────────────────────────────────────────
    print(f"\n{'='*72}")
    print(f"  📊 RESUMO FINAL")
    print(f"{'='*72}")
    print(f"  📁 Arquivos na pasta              : {len(arquivos)}")
    print(f"  ✅ Com match (prontos p/ envio)    : {len(matches)}")
    print(f"  ⚠️  Sigla correta mas sem e-mail   : {len(sem_email)}")
    print(f"  ⚠️  Match para filial errada       : {len(match_errado)}")
    print(f"  ❌ Sem match nenhum               : {len(sem_match)}")
    print(f"  📋 Siglas no mapeamento            : {len(mapeamento)}")
    print(f"  📭 Siglas no mapeamento s/ arquivo : {len(siglas_so_mapeamento)}")
    print(f"{'='*72}")

    # ── Salva CSV ─────────────────────────────────────────────────────────────
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    pasta_saida = _SAIDAS_DIR
    os.makedirs(pasta_saida, exist_ok=True)

    campos_csv = [
        "arquivo", "sigla_detectada", "sigla_correta", "sigla_no_excel",
        "no_mapa", "no_mapeamento", "status", "motivo", "emails",
    ]
    caminho_csv = os.path.join(pasta_saida, f"auditoria_match_{ts}.csv")
    with open(caminho_csv, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=campos_csv, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(resultados)
    print(f"\n  💾 CSV salvo : {caminho_csv}")

    # ── Gera e abre HTML ──────────────────────────────────────────────────────
    caminho_html = os.path.join(pasta_saida, f"auditoria_match_{ts}.html")
    _gerar_html(resultados, mapeamento, siglas_so_mapeamento, caminho_html)
    print(f"  🌐 HTML salvo: {caminho_html}")
    webbrowser.open(f"file:///{os.path.abspath(caminho_html)}")
    print("\n  ✅ DIAGNÓSTICO CONCLUÍDO!")


# =============================================================================
# 🌐 GERADOR DE RELATÓRIO HTML
# =============================================================================

def _gerar_html(resultados, mapeamento, siglas_so_mapeamento, caminho_html):
    total        = len(resultados)
    matches      = len([r for r in resultados if r["status"].startswith("✅")])
    sem_email    = len([r for r in resultados if r["status"].startswith("⚠️ SEM EMAIL")])
    match_errado = len([r for r in resultados if "ERRADO" in r["status"]])
    sem_match    = len([r for r in resultados if r["status"].startswith("❌")])

    def _badge(status):
        if status.startswith("✅"):
            return f'<span style="background:#10b981;color:white;padding:3px 10px;border-radius:12px;font-size:0.77rem;font-weight:700;">{status}</span>'
        if "ERRADO" in status or status.startswith("⚠️"):
            return f'<span style="background:#f59e0b;color:white;padding:3px 10px;border-radius:12px;font-size:0.77rem;font-weight:700;">{status}</span>'
        return f'<span style="background:#ef4444;color:white;padding:3px 10px;border-radius:12px;font-size:0.77rem;font-weight:700;">{status}</span>'

    linhas = ""
    for r in resultados:
        correta_cell = (
            f'<span style="color:#f59e0b;font-weight:700;">{r["sigla_correta"]}</span>'
            if r["sigla_correta"] and r["sigla_correta"] != r["sigla_detectada"]
            else r["sigla_detectada"]
        )
        cod_int = (
            f'<br><small style="color:#94a3b8;">Excel: {r["sigla_no_excel"]}</small>'
            if r["sigla_no_excel"] else ""
        )
        linhas += f"""
        <tr>
          <td style="padding:10px 14px;font-size:0.85rem;">{r['arquivo']}</td>
          <td style="padding:10px 14px;font-weight:700;">{r['sigla_detectada']}{cod_int}</td>
          <td style="padding:10px 14px;">{correta_cell}</td>
          <td style="padding:10px 14px;text-align:center;">{'✅' if r['no_mapa'] else '❌'}</td>
          <td style="padding:10px 14px;text-align:center;">{'✅' if r['no_mapeamento'] else '❌'}</td>
          <td style="padding:10px 14px;">{_badge(r['status'])}</td>
          <td style="padding:10px 14px;font-size:0.82rem;color:#64748b;">{r['motivo']}</td>
          <td style="padding:10px 14px;font-size:0.82rem;">{r['emails']}</td>
        </tr>"""

    linhas_so_map = ""
    for s in siglas_so_mapeamento:
        linhas_so_map += f"""
        <tr>
          <td style="padding:10px 14px;font-weight:700;">{s}</td>
          <td style="padding:10px 14px;">{'; '.join(mapeamento.get(s, []))}</td>
          <td style="padding:10px 14px;color:#ef4444;">Nenhum arquivo encontrado na pasta</td>
        </tr>"""

    bloco_so_map = ""
    if siglas_so_mapeamento:
        bloco_so_map = f"""
      <div class="card">
        <h3>📭 Siglas no mapeamento SEM arquivo Excel correspondente ({len(siglas_so_mapeamento)})</h3>
        <div style="overflow-x:auto;">
        <table>
          <thead><tr>
            <th>Sigla</th><th>E-mail(s) cadastrado(s)</th><th>Situação</th>
          </tr></thead>
          <tbody>{linhas_so_map}</tbody>
        </table>
        </div>
      </div>"""

    ts = datetime.now().strftime("%d/%m/%Y às %H:%M:%S")

    html = f"""<!DOCTYPE html>
<html lang="pt-br">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Auditoria de Match — Castrillon</title>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    *{{margin:0;padding:0;box-sizing:border-box;}}
    body{{font-family:'Inter',sans-serif;background:linear-gradient(135deg,#1e3a8a,#3b82f6);
         min-height:100vh;padding:24px;color:#1f2937;}}
    .container{{max-width:1500px;margin:0 auto;}}
    .card{{background:white;border-radius:20px;padding:28px;margin-bottom:20px;
           box-shadow:0 15px 35px rgba(0,0,0,.12);}}
    h1{{color:#1e3a8a;font-size:1.9rem;margin-bottom:4px;}}
    h3{{color:#1e3a8a;margin-bottom:16px;font-size:1.1rem;}}
    .stats{{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:14px;}}
    .stat{{background:#f8fafc;border-radius:14px;padding:18px;text-align:center;border-top:4px solid #3b82f6;}}
    .stat.verde{{border-top-color:#10b981;}}
    .stat.vermelho{{border-top-color:#ef4444;}}
    .stat.amarelo{{border-top-color:#f59e0b;}}
    .stat-num{{font-size:2.4rem;font-weight:700;color:#1e40af;}}
    .stat-label{{font-size:0.80rem;color:#64748b;font-weight:500;margin-top:4px;}}
    table{{width:100%;border-collapse:collapse;font-size:0.87rem;}}
    th{{background:#1e40af;color:white;padding:12px 14px;text-align:left;font-weight:600;}}
    td{{border-bottom:1px solid #f1f5f9;vertical-align:middle;}}
    tr:hover td{{background:#f8fafc;}}
    .footer{{text-align:center;padding:20px;color:rgba(255,255,255,.7);font-size:0.82rem;margin-top:8px;}}
  </style>
</head>
<body>
<div class="container">

  <div class="card">
    <h1>🔍 Auditoria de Match — Arquivos Excel × E-mails</h1>
    <p style="color:#64748b;margin-top:4px;">📅 {ts} &nbsp;·&nbsp; Castrillon Autopeças &nbsp;·&nbsp; By: LuCa$</p>
  </div>

  <div class="card stats">
    <div class="stat"><div class="stat-num">{total}</div><div class="stat-label">📁 Arquivos na Pasta</div></div>
    <div class="stat verde"><div class="stat-num">{matches}</div><div class="stat-label">✅ Com Match</div></div>
    <div class="stat vermelho"><div class="stat-num">{sem_match}</div><div class="stat-label">❌ Sem Match</div></div>
    <div class="stat amarelo"><div class="stat-num">{sem_email}</div><div class="stat-label">⚠️ Sem E-mail</div></div>
    <div class="stat amarelo"><div class="stat-num">{match_errado}</div><div class="stat-label">⚠️ Match Errado</div></div>
    <div class="stat"><div class="stat-num">{len(mapeamento)}</div><div class="stat-label">📋 No Mapeamento</div></div>
    <div class="stat amarelo"><div class="stat-num">{len(siglas_so_mapeamento)}</div><div class="stat-label">📭 Mapeadas s/ Arquivo</div></div>
  </div>

  <div class="card">
    <h3>📋 Tabela de Auditoria — Todos os Arquivos ({total})</h3>
    <div style="overflow-x:auto;">
    <table>
      <thead><tr>
        <th>Arquivo Excel</th>
        <th>Sigla Detectada</th>
        <th>Sigla Correta</th>
        <th style="text-align:center;">No Mapa</th>
        <th style="text-align:center;">No Mapeamento</th>
        <th>Status</th>
        <th>Motivo da Falha</th>
        <th>E-mail(s)</th>
      </tr></thead>
      <tbody>{linhas}</tbody>
    </table>
    </div>
  </div>

  {bloco_so_map}

  <div class="footer">Castrillon Autopeças &nbsp;·&nbsp; Diagnóstico de Match &nbsp;·&nbsp; By: LuCa$</div>
</div>
</body>
</html>"""

    with open(caminho_html, "w", encoding="utf-8") as f:
        f.write(html)


# =============================================================================
# ▶️  PONTO DE ENTRADA
# =============================================================================

if __name__ == "__main__":
    executar_diagnostico()