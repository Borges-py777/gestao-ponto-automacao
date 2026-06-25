"""
envio_semanal.py
─────────────────────────────────────────────────────────────────────────────
Rotina de envio semanal de divergências de ponto.
Lê arquivos Excel/PDF, conta divergências por filial, envia por e-mail
e salva o histórico em historico_envios.json.
Castrillon Autopeças  |  By: LuCa$
─────────────────────────────────────────────────────────────────────────────
Dependências: pip install openpyxl python-dotenv
─────────────────────────────────────────────────────────────────────────────
"""

from db_manager import DB  # type: ignore[import-untyped]
from utils import (  # type: ignore[import-untyped]
    REMETENTE, NOME_EMPRESA, SCRIPT_DIR, HISTORICO_PATH, MAX_TENTATIVAS, RESPONSAVEL,
    registrar_log, logo_para_base64, CAMINHO_LOGO,
    selecionar_pasta, selecionar_arquivo,
    ler_mapeamento_emails, extrair_sigla_do_arquivo, listar_arquivos_pasta,
    salvar_historico, carregar_historico,
    alertas_pendentes, periodo_semanal_atual,
    executar_lote_envios, abrir_relatorio,
)
import os
import sys
import json
import time
import zipfile
import xml.etree.ElementTree as ET
import tempfile
import shutil
from collections import Counter
from datetime import datetime, timedelta

# Adiciona Utils/ ao path (envio_semanal.py está em Envio/)
_ENVIO_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_ENVIO_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))


# =============================================================================
# 🗺️  MAPEAMENTO SIGLA → CÓDIGO DE FILIAL
# =============================================================================

MAPA_SIGLA_CODIGO = {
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
    "GNA": "01006027", "GOA": "01006060", "GUA": "01001009", "GUR": "01008088",
    "IMP": "01008079", "ITA": "01007073", "ITU": "01006042", "JAR": "01005059",
    "JAT": "01006038", "JIP": "01005023", "JIP 2": "01005066", "JNA": "01001057",
    "JUA": "01001044", "LEM": "01006069", "LRV": "01001056", "LUB": "01001036",
    "LUFEM": "04011033", "LUZ": "01006041", "MBA": "01008082", "MDO": "01001003",
    "MIN": "01006067", "MTB": "01008086", "CDMTZ": "01001001", "NMT": "01001017",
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


# =============================================================================
# 📊 LEITURA DO EXCEL — DIVERGÊNCIAS
# =============================================================================

def _norm_cod(v) -> str:
    """Normaliza código de filial para comparação: remove .0, zfill(8)."""
    s = str(v).strip()
    if "." in s:
        try:
            s = str(int(float(s)))
        except Exception:
            pass
    return s.zfill(8)


def _ler_codigo_filtro_excel(caminho: str) -> list:
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    codigos = []
    try:
        with zipfile.ZipFile(caminho) as z:
            sheets = [f for f in z.namelist()
                      if f.startswith("xl/worksheets/sheet") and f.endswith(".xml")]
            for sheet in sheets:
                root = ET.fromstring(z.read(sheet))
                for af in root.iter(f"{{{NS}}}autoFilter"):
                    for fc in af.iter(f"{{{NS}}}filterColumn"):
                        if fc.get("colId") == "0":
                            for fi in fc.iter(f"{{{NS}}}filter"):
                                val = fi.get("val")
                                if val:
                                    codigos.append(str(val).strip())
    except Exception:
        pass
    return codigos


def contar_divergencias_excel(caminho_arquivo: str, sigla: str | None = None) -> dict | None:
    ext = os.path.splitext(caminho_arquivo)[1].lower()
    if ext not in (".xlsx", ".xls", ".xltx"):
        return None

    tmp = None
    try:
        from openpyxl import load_workbook

        if ext == ".xltx":
            tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
            tmp.close()
            shutil.copy2(caminho_arquivo, tmp.name)
            caminho_leitura = tmp.name
        else:
            caminho_leitura = caminho_arquivo

        codigos_filtro = _ler_codigo_filtro_excel(caminho_leitura)
        codigo_mapa = MAPA_SIGLA_CODIGO.get(sigla.upper()) if sigla else None
        if codigos_filtro:
            codigo_filial = codigos_filtro[0]
            if codigo_mapa and _norm_cod(codigo_filial) != _norm_cod(codigo_mapa):
                print(
                    f"     ⚠️  Filtro XML ({codigo_filial}) ≠ mapa ({codigo_mapa}) para '{sigla}' — priorizando mapa")
                codigo_filial = codigo_mapa
        elif codigo_mapa:
            codigo_filial = codigo_mapa
            print(
                f"     (sem filtro no XML — usando mapa: {sigla} → {codigo_filial})")
        else:
            codigo_filial = None
            print(
                f"     ⚠️  Código não encontrado para '{sigla}'; contando todas as linhas.")

        wb = load_workbook(caminho_leitura, read_only=True, data_only=True)
        aba_escolhida = next(
            (n for n in wb.sheetnames if wb[n]
             .max_row and wb[n].max_row > 0), None
        )
        if not aba_escolhida:
            wb.close()
            return {"qtd_divergencias": 0, "aba_lida": "—", "por_tipo": {}, "codigo_filial": codigo_filial}

        todas_linhas = list(wb[aba_escolhida].iter_rows(values_only=True))
        wb.close()

        idx_cab = next(
            (i for i, row in enumerate(todas_linhas[:10])
             if any(v is not None and "ocorr" in str(v).strip().lower() for v in row)),
            0
        )
        cabecalho = todas_linhas[idx_cab]

        col_filial = next(
            (i for i, v in enumerate(cabecalho)
             if v is not None and "filial" in str(v).strip().lower()), 0
        )
        col_ocorr = next(
            (i for i, v in enumerate(cabecalho)
             if v is not None and "ocorr" in str(v).strip().lower()), None
        )

        todas_dados = [r for r in todas_linhas[idx_cab + 1:]
                       if any(v is not None for v in r)]
        if codigo_filial:
            dados = [r for r in todas_dados
                     if r[col_filial] is not None
                     and _norm_cod(r[col_filial]) == _norm_cod(codigo_filial)]
            # Fallback: se filtrou 0 e há código alternativo pelo mapa, tenta com ele
            if not dados and codigo_mapa and _norm_cod(codigo_mapa) != _norm_cod(codigo_filial):
                dados_alt = [r for r in todas_dados
                             if r[col_filial] is not None
                             and _norm_cod(r[col_filial]) == _norm_cod(codigo_mapa)]
                if dados_alt:
                    print(
                        f"     ⚠️  0 linhas com cód {codigo_filial}; fallback para mapa ({sigla} → {codigo_mapa}): {len(dados_alt)} linha(s)")
                    dados = dados_alt
                    codigo_filial = codigo_mapa
        else:
            dados = todas_dados

        por_tipo = {}
        if col_ocorr is not None:
            por_tipo = dict(Counter(
                str(r[col_ocorr]).strip() for r in dados if r[col_ocorr] is not None
            ).most_common())

        return {
            "qtd_divergencias": len(dados),
            "aba_lida":         aba_escolhida,
            "por_tipo":         por_tipo,
            "codigo_filial":    codigo_filial,
        }

    except ImportError:
        registrar_log("openpyxl não instalado. Execute: pip install openpyxl")
        print("⚠️  openpyxl não encontrado. Instale com: pip install openpyxl")
        return None
    except Exception as e:
        registrar_log(f"Erro ao contar divergências em {caminho_arquivo}: {e}")
        print(
            f"⚠️  Não foi possível ler '{os.path.basename(caminho_arquivo)}': {e}")
        return None
    finally:
        if tmp:
            try:
                os.remove(tmp.name)
            except Exception:
                pass


# =============================================================================
# ✍️  TEMPLATES DE E-MAIL — SEMANAL
# =============================================================================

TEMPLATES = {
    "1": {
        "nome": "Relatório de Batidas Ímpares",
        "assunto": "Relatório de Batidas Ímpares – {sigla}",
        "corpo": (
            "Prezado(a),\n\n"
            "Segue em anexo o relatório de batidas ímpares referente à filial {sigla}.\n"
            "Pedimos que verifiquem as ocorrências e realizem os devidos ajustes no sistema.\n\n"
            "Em caso de dúvidas, estamos à disposição.\n\n"
            "Atenciosamente,\nDepartamento de Pessoal – {empresa}"
        ),
    },
    "2": {
        "nome": "Divergência de Ponto",
        "assunto": "Divergência de Ponto – {sigla}",
        "corpo": (
            "Prezado(a),\n\n"
            "Identificamos divergências no registro de ponto da filial {sigla}.\n"
            "Solicitamos análise e regularização até {prazo}.\n\n"
            "Atenciosamente,\nDepartamento de Pessoal – {empresa}"
        ),
    },
    "3": {
        "nome": "Personalizado",
        "assunto": None,
        "corpo": None,
    },
}


def editor_email_semanal() -> tuple:
    print("\n" + "=" * 60)
    print("  📧 CONFIGURAR E-MAIL — SEMANAL")
    print("=" * 60)
    for k, v in TEMPLATES.items():
        print(f"  {k} - {v['nome']}")

    escolha = input("  Template (1/2/3): ").strip() or "1"
    template = TEMPLATES.get(escolha, TEMPLATES["1"])
    prazo = (datetime.now() + timedelta(days=3)).strftime("%d/%m/%Y")

    if template["assunto"] is None:
        base_assunto = input("  Assunto: ").strip(
        ) or "Relatório de Divergências"
        print("\n  Corpo do e-mail (digite FIM para encerrar):")
        linhas = []
        while True:
            linha = input()
            if linha.strip().upper() == "FIM":
                break
            linhas.append(linha)
        corpo = "\n".join(linhas).strip(
        ) or "Segue em anexo o relatório solicitado."
    else:
        base_assunto = template["assunto"]
        corpo = (
            template["corpo"]
            .replace("{empresa}", NOME_EMPRESA)
            .replace("{prazo}", prazo)
        )

    print(f"\n  ✓ Assunto: '{base_assunto}' | Corpo OK")
    return base_assunto, corpo


# =============================================================================
# 📄 RELATÓRIO HTML
# =============================================================================

def gerar_relatorio_html_semanal(envios_relatorio, nao_encontrados, enviados, erros):
    logo_base64 = logo_para_base64(CAMINHO_LOGO)

    total_processados = len(envios_relatorio) + len(nao_encontrados)
    taxa_sucesso = round((enviados / total_processados * 100) if total_processados else 0, 1)

    logo_html = (
        f'<div style="display:flex;align-items:center;justify-content:center;gap:30px;margin-bottom:20px;">'
        f'<img src="{logo_base64}" style="height:100px;border-radius:12px;">'
        f'<div><h1 style="color:#1e3a8a;font-size:2.5rem;">{NOME_EMPRESA}</h1>'
        f'<p style="color:#64748b;">Resultado do Envio — {datetime.now().strftime("%d/%m/%Y às %H:%M")}</p></div></div>'
        if logo_base64
        else f'<h1 style="color:#1e3a8a">{NOME_EMPRESA} — Resultado do Envio</h1>'
    )

    linhas_enviados = "".join(
        f'<tr>'
        f'<td style="padding:11px 16px;font-weight:600;">{e.get("sigla","")}</td>'
        f'<td style="padding:11px 16px;">{e.get("arquivo","")}</td>'
        f'<td style="padding:11px 16px;color:#64748b;">{", ".join(e.get("emails", [e.get("email","")]))}</td>'
        f'</tr>'
        for e in envios_relatorio
    )

    nao_enviados_html = ""
    if nao_encontrados:
        linhas_nao = "".join(
            f'<tr>'
            f'<td style="padding:11px 16px;font-weight:600;color:#991b1b;">{n.get("sigla","")}</td>'
            f'<td style="padding:11px 16px;color:#991b1b;">{n.get("arquivo","")}</td>'
            f'<td style="padding:11px 16px;color:#94a3b8;">— sem e-mail configurado</td>'
            f'</tr>'
            for n in nao_encontrados
        )
        nao_enviados_html = f"""
<div class="card" style="border-left:4px solid #ef4444;">
  <h3 style="margin-bottom:16px;color:#991b1b;">❌ Não enviados — {len(nao_encontrados)} arquivo(s)</h3>
  <p style="font-size:.85rem;color:#64748b;margin-bottom:12px;">Esses arquivos precisam ser enviados manualmente.</p>
  <table><thead><tr><th>Filial</th><th>Arquivo</th><th>Motivo</th></tr></thead>
  <tbody>{linhas_nao}</tbody></table>
</div>"""

    return f"""<!DOCTYPE html><html lang="pt-br"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Resultado do Envio — {NOME_EMPRESA}</title>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
*{{margin:0;padding:0;box-sizing:border-box;}}
body{{font-family:'Inter',sans-serif;background:linear-gradient(135deg,#667eea,#764ba2);min-height:100vh;padding:20px;color:#1f2937;}}
.container{{max-width:1100px;margin:0 auto;}}
.card{{background:white;border-radius:20px;padding:32px;margin-bottom:20px;box-shadow:0 15px 35px rgba(0,0,0,.1);}}
.stats{{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:16px;margin-bottom:24px;}}
.stat{{background:#f8fafc;border-radius:14px;padding:20px;text-align:center;border-top:4px solid #3b82f6;}}
.stat.verde{{border-top-color:#10b981;}} .stat.vermelho{{border-top-color:#ef4444;}}
.stat-num{{font-size:2.5rem;font-weight:700;color:#1e40af;}}
.stat-label{{font-size:.85rem;color:#64748b;font-weight:500;margin-top:4px;}}
table{{width:100%;border-collapse:collapse;}}
th{{background:#1e40af;color:white;padding:13px 16px;text-align:left;font-weight:600;}}
td{{border-bottom:1px solid #f1f5f9;}}
tr:hover td{{background:#f8fafc;}}
.footer{{text-align:center;padding:20px;color:#94a3b8;font-size:.85rem;background:rgba(255,255,255,.5);border-radius:16px;margin-top:16px;}}
</style></head><body><div class="container">
<div class="card">{logo_html}</div>
<div class="stats">
  <div class="stat verde"><div class="stat-num">{enviados}</div><div class="stat-label">✅ Enviados</div></div>
  <div class="stat"><div class="stat-num">{total_processados}</div><div class="stat-label">📄 Processados</div></div>
  <div class="stat vermelho"><div class="stat-num">{erros}</div><div class="stat-label">❌ Erros</div></div>
  <div class="stat"><div class="stat-num">{taxa_sucesso}%</div><div class="stat-label">📊 Taxa de Envio</div></div>
</div>
{nao_enviados_html}
<div class="card">
  <h3 style="margin-bottom:16px;">✅ Enviados com sucesso — {enviados} filial(is)</h3>
  <table><thead><tr><th>Filial</th><th>Arquivo</th><th>Destinatário(s)</th></tr></thead>
  <tbody>{linhas_enviados or '<tr><td colspan="3" style="text-align:center;padding:32px;color:#94a3b8;">Nenhum envio realizado</td></tr>'}</tbody></table>
</div>
<div class="footer">{NOME_EMPRESA} · Envio Semanal de Divergências · By: LuCa$</div>
</div></body></html>"""


# =============================================================================
# 🔄 RELER DIVERGÊNCIAS DO HISTÓRICO
# =============================================================================

def reler_divergencias_historico():
    historico = carregar_historico()
    if not historico:
        print("\n❌ Nenhum histórico encontrado.")
        return

    registros_excel = [
        (i, h) for i, h in enumerate(historico)
        if h.get("tipo_envio", "semanal") == "semanal"
        and h.get("arquivo", "").lower().endswith((".xlsx", ".xls", ".xltx"))
    ]
    if not registros_excel:
        print("\n❌ Nenhum registro Excel semanal no histórico.")
        return

    print(
        f"\n  📋 {len(registros_excel)} registro(s) Excel semanal(is) encontrado(s).")

    periodos = sorted(set(
        h.get("periodo_referencia", "") for _, h in registros_excel
        if h.get("periodo_referencia")
    ))
    if periodos:
        print("\n  📅 Períodos disponíveis:")
        for idx, p in enumerate(periodos, 1):
            print(f"     {idx} - {p}")
        print("     0 - Todos")
        escolha = input(
            "  Filtrar por período (número ou ENTER = todos): ").strip()
        if escolha.isdigit() and 1 <= int(escolha) <= len(periodos):
            pf = periodos[int(escolha) - 1]
            registros_excel = [(i, h) for i, h in registros_excel
                               if h.get("periodo_referencia") == pf]
            print(f"  ✅ Filtrando: {pf} ({len(registros_excel)} registros)")

    print("\n  📂 Selecione a pasta com os arquivos Excel...")
    pasta = selecionar_pasta()
    if not pasta:
        print("  ❌ Cancelado.")
        return

    print(f"\n  🔍 Relendo {len(registros_excel)} arquivo(s)...\n")
    atualizados = nao_achados = sem_alteracao = 0

    for idx_hist, registro in registros_excel:
        nome = registro.get("arquivo", "")
        sigla = registro.get("sigla", "?")
        caminho = os.path.join(pasta, nome)

        if not os.path.exists(caminho):
            print(f"  ⚠️  {sigla:10} → não encontrado: {nome}")
            nao_achados += 1
            continue

        resultado = contar_divergencias_excel(caminho, sigla=sigla)
        if resultado is None:
            print(f"  ❌  {sigla:10} → erro na leitura")
            nao_achados += 1
            continue

        qtd_nova = resultado["qtd_divergencias"]
        qtd_velha = registro.get("qtd_divergencias")
        codigo = resultado.get("codigo_filial", "?")

        historico[idx_hist]["qtd_divergencias"] = qtd_nova
        historico[idx_hist]["aba_lida"] = resultado["aba_lida"]
        historico[idx_hist]["por_tipo"] = resultado.get("por_tipo", {})

        if qtd_nova == qtd_velha:
            print(
                f"  ✔  {sigla:10} → {qtd_nova:>4} diverg. (sem alteração)  cód: {codigo}")
            sem_alteracao += 1
        else:
            diff = qtd_nova - (qtd_velha or 0)
            sinal = f"+{diff}" if diff > 0 else str(diff)
            print(
                f"  ✅  {sigla:10} → {qtd_nova:>4} diverg. (era {qtd_velha}, Δ {sinal})  cód: {codigo}")
            for tipo, qtd in resultado.get("por_tipo", {}).items():
                print(f"        └─ {tipo}: {qtd}")
            atualizados += 1

    # Gravação atômica: escreve em arquivo temporário e substitui o original ao final
    # (evita perda de dados se o processo for interrompido durante a escrita)
    import tempfile as _tmp
    fd, tmp_path = _tmp.mkstemp(
        dir=os.path.dirname(HISTORICO_PATH), suffix=".tmp")
    import json as _json
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        _json.dump(historico, f, indent=2, ensure_ascii=False)
    os.replace(tmp_path, HISTORICO_PATH)

    print(f"\n  {'='*50}")
    print(f"  ✅ Atualizados    : {atualizados}")
    print(f"  ✔  Sem alteração  : {sem_alteracao}")
    print(f"  ⚠️  Não encontrados: {nao_achados}")
    print(f"  {'='*50}")


# =============================================================================
# 🚀 FUNÇÃO PRINCIPAL — ENVIO SEMANAL
# =============================================================================

def executar_envio_semanal():
    print("\n" + "=" * 70)
    print("  📅 ENVIO SEMANAL — Divergências de Ponto")
    print("=" * 70)

    data_inicio = datetime.now().strftime("%Y-%m-%d %H:%M")

    padrao = periodo_semanal_atual()
    periodo = input(
        f"  📅 Período de referência [{padrao}]: ").strip() or padrao
    print(f"  ✅ Período: {periodo}")

    prazo_previsto = None
    print()

    print("  📂 Selecione a pasta com os arquivos...")
    pasta = selecionar_pasta()
    if not pasta:
        print("  ❌ Cancelado.")
        return

    arquivos = listar_arquivos_pasta(pasta)
    if not arquivos:
        print("  ❌ Nenhum arquivo encontrado na pasta.")
        return

    qtd_pdf = len([a for a in arquivos if a.lower().endswith(".pdf")])
    qtd_excel = len(
        [a for a in arquivos if a.lower().endswith((".xlsx", ".xls", ".xltx"))])
    print(f"  ✅ {qtd_pdf} PDF(s) + {qtd_excel} Excel(s) encontrados")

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

    # Monta lista de envios — suporte a múltiplos destinatários
    envios, nao_encontrados = [], []
    for arquivo in arquivos:
        sigla = extrair_sigla_do_arquivo(
            arquivo, mapa_siglas=MAPA_SIGLA_CODIGO)
        if sigla in mapeamento:
            emails = mapeamento[sigla]   # já é lista
            envios.append({
                "arquivo": arquivo,
                "sigla":   sigla,
                "email":   emails[0],    # para compatibilidade de exibição
                "emails":  emails,
            })
        else:
            nao_encontrados.append({"arquivo": arquivo, "sigla": sigla})

    if not envios:
        print("  ❌ Nenhum arquivo correspondeu ao mapeamento.")
        if nao_encontrados:
            print("\n  ⚠️ Arquivos sem match:")
            for item in nao_encontrados:
                print(f"     - {item['arquivo']} (sigla: {item['sigla']})")
        return

    # Lê divergências dos Excels
    print(f"\n  🔍 Lendo divergências dos Excels...")
    for envio in envios:
        caminho = os.path.join(pasta, envio["arquivo"])
        resultado = contar_divergencias_excel(caminho, sigla=envio["sigla"])
        if resultado:
            envio["qtd_divergencias"] = resultado["qtd_divergencias"]
            envio["aba_lida"] = resultado["aba_lida"]
            envio["por_tipo"] = resultado.get("por_tipo", {})
            codigo = resultado.get("codigo_filial", "?")
            print(
                f"  📊 {envio['sigla']:10} → {resultado['qtd_divergencias']:>4} divergências  (cód: {codigo})")
            for tipo, qtd in resultado.get("por_tipo", {}).items():
                print(f"       └─ {tipo}: {qtd}")
        else:
            envio["qtd_divergencias"] = None
            envio["aba_lida"] = ""
            envio["por_tipo"] = {}
            print(f"  📄 {envio['sigla']:10} → PDF ou erro na leitura")

        envio["periodo_referencia"] = periodo
        envio["tipo_envio"] = "semanal"

    # Confirma lista
    print(f"\n  ✅ {len(envios)} envio(s) prontos:")
    for i, e in enumerate(envios[:5], 1):
        divs = e.get("qtd_divergencias")
        divs_txt = f"  [{divs} div.]" if divs is not None else ""
        dest_txt = ", ".join(e.get("emails", [e.get("email", "")]))
        print(f"  {i}. {e['arquivo']} → {e['sigla']} → {dest_txt}{divs_txt}")
    if len(envios) > 5:
        print(f"  ... e mais {len(envios)-5}")

    if nao_encontrados:
        print(
            f"\n  ⚠️  {len(nao_encontrados)} arquivo(s) SEM e-mail configurado (não serão enviados):")
        for item in nao_encontrados:
            print(
                f"     - {item['arquivo']}  (sigla detectada: {item['sigla']})")

    base_assunto, corpo = editor_email_semanal()

    print(f"\n  Enviar {len(envios)} e-mail(s)? (s/n): ", end="")
    if input().strip().lower() != "s":
        print("  ❌ Cancelado pelo usuário.")
        return

    print("\n  ⏳ Iniciando envios...")
    envios_relatorio, enviados_ok, erros_qtd = executar_lote_envios(
        envios=envios,
        pasta=pasta,
        base_assunto=base_assunto,
        corpo=corpo,
        periodo=periodo,
        tipo="semanal",
    )

    print(
        f"\n  📊 RESUMO: ✅ {enviados_ok} enviados | ❌ {erros_qtd} erros | ⚠️ {len(nao_encontrados)} sem match")

    if nao_encontrados:
        print("\n  ⚠️ Arquivos sem correspondência:")
        for item in nao_encontrados:
            print(f"     - {item['arquivo']} (sigla: {item['sigla']})")

    salvar_historico(envios_relatorio)

    # ── Governança: registrar fechamento e atualizar indicadores históricos ──
    try:
        data_conclusao = datetime.now().strftime("%Y-%m-%d %H:%M")
        _ini = datetime.strptime(data_inicio, "%Y-%m-%d %H:%M")
        _fim = datetime.strptime(data_conclusao, "%Y-%m-%d %H:%M")
        duracao = int((_fim - _ini).total_seconds() / 60)
        DB.salvar_fechamento({
            "competencia":         periodo,
            "tipo":                "divergencias",
            "responsavel":         RESPONSAVEL,
            "data_inicio":         data_inicio,
            "data_conclusao":      data_conclusao,
            "duracao_minutos":     duracao,
            "prazo_previsto":      prazo_previsto,
            "filiais_esperadas":   len(mapeamento),
            "filiais_processadas": enviados_ok,
            "total_ocorrencias":   sum(int(e.get("qtd_divergencias") or 0) for e in envios_relatorio),
        })
        DB.registrar_historico_indicadores(
            periodo, "divergencias", prazo_previsto, data_conclusao)
        print(
            f"  📋 Governança registrada: {enviados_ok} filiais | {duracao} min")
    except Exception as _e:
        registrar_log(f"Erro ao registrar governança semanal: {_e}")

    html = gerar_relatorio_html_semanal(
        envios_relatorio, nao_encontrados, enviados_ok, erros_qtd)
    pasta_relatorio = os.path.join(_ROOT_DIR, "Projeto")
    # cria a pasta se ainda não existir
    os.makedirs(pasta_relatorio, exist_ok=True)
    relatorio_path = os.path.join(
        pasta_relatorio, f"relatorio_semanal_{datetime.now().strftime('%Y%m%d_%H%M')}.html"
    )
    with open(relatorio_path, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"\n  🎉 Relatório salvo: {relatorio_path}")
    abrir_relatorio(relatorio_path)
    print("  ✅ CONCLUÍDO!")
