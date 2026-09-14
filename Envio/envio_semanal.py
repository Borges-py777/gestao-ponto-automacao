"""
envio_semanal.py
─────────────────────────────────────────────────────────────────────────────
Rotina de envio semanal de divergências de ponto.
Lê arquivos Excel/PDF, conta divergências por filial, envia por e-mail
e salva o histórico em historico_envios.json.

Modo interativo (padrão — sem alterações):
  python envio_semanal.py            (chamado normalmente via envio_menu.py)

Modo automático (para n8n / Task Scheduler — não abre tkinter, não pede
confirmação, imprime um resumo em JSON entre marcadores e termina com
exit code 0 (sucesso) ou 1 (falha)):
  python envio_semanal.py --auto --pasta "C:\\caminho\\excel" \\
      --mapeamento "C:\\caminho\\mapeamento.csv" --competencia "2026-08"

By: LuCa$
─────────────────────────────────────────────────────────────────────────────
Dependências: pip install openpyxl python-dotenv
─────────────────────────────────────────────────────────────────────────────
"""

import argparse
import os
import re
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

from db_manager import DB  # noqa: E402  type: ignore[import-untyped]
from tempo_br import agora_br  # noqa: E402  type: ignore[import-untyped]
from utils import (  # noqa: E402  type: ignore[import-untyped]
    REMETENTE, NOME_EMPRESA, SCRIPT_DIR, HISTORICO_PATH, MAX_TENTATIVAS, RESPONSAVEL,
    registrar_log, logo_para_base64, CAMINHO_LOGO,
    selecionar_pasta,
    carregar_mapeamento_emails, extrair_sigla_do_arquivo, listar_arquivos_pasta,
    salvar_historico, carregar_historico,
    alertas_pendentes,
    executar_lote_envios, abrir_relatorio,
    separar_grupos_cdpa, gerar_excel_grupo,
)


# =============================================================================
# 🗺️  MAPEAMENTO SIGLA → CÓDIGO DE FILIAL
# =============================================================================

from filiais import MAPA_SIGLA_CODIGO, codigo_por_sigla, resolver_sigla  # type: ignore[import-untyped]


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
        codigo_mapa = codigo_por_sigla(sigla) if sigla else None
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

        resultado = {
            "qtd_divergencias": len(dados),
            "aba_lida":         aba_escolhida,
            "por_tipo":         por_tipo,
            "codigo_filial":    codigo_filial,
        }

        # Colaboradores de outras filiais lotados no CNPJ da CDPA: separa por
        # COD.DEPT e gera um Excel filtrado por filial real (se aplicável).
        cabecalho_lower = [str(v).strip().lower() if v is not None else ""
                            for v in cabecalho]
        grupos_linhas = separar_grupos_cdpa(
            todas_linhas, idx_cab, cabecalho_lower, col_filial, codigo_filial)
        if grupos_linhas:
            grupos = {}
            for sigla_grupo, linhas_grupo in grupos_linhas.items():
                nome_gerado = gerar_excel_grupo(
                    caminho_arquivo, todas_linhas, idx_cab, linhas_grupo, sigla_grupo)
                por_tipo_grupo = {}
                if col_ocorr is not None:
                    por_tipo_grupo = dict(Counter(
                        str(r[col_ocorr]).strip() for r in linhas_grupo if r[col_ocorr] is not None
                    ).most_common())
                grupos[sigla_grupo] = {
                    "qtd_divergencias": len(linhas_grupo),
                    "aba_lida":         aba_escolhida,
                    "por_tipo":         por_tipo_grupo,
                    "arquivo":          nome_gerado,
                }
            # Linhas de outras filiais foram redistribuídas para `grupos` —
            # o topo do resultado passa a refletir só o que sobrou da CDPA.
            resultado["qtd_divergencias"] = grupos.get("CDPA", {}).get("qtd_divergencias", 0)
            resultado["por_tipo"] = grupos.get("CDPA", {}).get("por_tipo", {})
            resultado["grupos"] = grupos

        return resultado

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
            "Identificamos divergências no registro de ponto da filial {sigla}, "
            "referentes ao período de {periodo}.\n"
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


def editor_email_semanal(periodo: str = "") -> tuple:
    print("\n" + "=" * 60)
    print("  📧 CONFIGURAR E-MAIL — SEMANAL")
    print("=" * 60)
    for k, v in TEMPLATES.items():
        print(f"  {k} - {v['nome']}")

    escolha = input("  Template (1/2/3): ").strip() or "1"
    template = TEMPLATES.get(escolha, TEMPLATES["1"])
    prazo = (agora_br() + timedelta(days=3)).strftime("%d/%m/%Y")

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
            .replace("{periodo}", periodo or "—")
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
        f'<p style="color:#64748b;">Resultado do Envio — {agora_br().strftime("%d/%m/%Y às %H:%M")}</p></div></div>'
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

    data_inicio = agora_br().strftime("%Y-%m-%d %H:%M")

    # Descobre automaticamente o ciclo de fechamento vigente (12 do mês
    # anterior → 11 do mês da competência) a partir da data de hoje. Tanto o
    # envio parcial (início do ciclo) quanto o consolidado (fim do ciclo)
    # caem na mesma competência, então ambos sobrescrevem o mesmo ciclo no banco.
    padrao = DB.competencia_do_ciclo_atual()
    ciclo_padrao = DB.calcular_ciclo_fechamento(padrao).get("ciclo_fechamento") or padrao
    periodo = input(
        f"  📅 Competência do ciclo de fechamento [{padrao} | {ciclo_padrao}]: "
    ).strip() or padrao
    ciclo_atual = DB.calcular_ciclo_fechamento(periodo).get("ciclo_fechamento") or "—"
    print(f"  ✅ Competência: {periodo}  (ciclo: {ciclo_atual})")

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

    try:
        # Mapeamento SIGLA → e-mail vem da tabela emails_filiais (banco).
        # Chaves já normalizadas por alias (ITB→ITA, QRA→QRE) pelo helper.
        mapeamento = carregar_mapeamento_emails()
    except RuntimeError as e:
        print(f"  ❌ {e}")
        return
    print(f"  ✅ {len(mapeamento)} filial(is) com e-mail carregada(s) do banco")

    # Monta lista de envios — suporte a múltiplos destinatários.
    envios, nao_encontrados = [], []
    for arquivo in arquivos:
        sigla = resolver_sigla(extrair_sigla_do_arquivo(
            arquivo, mapa_siglas=MAPA_SIGLA_CODIGO))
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
    envios_lidos = []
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

        grupos = (resultado or {}).get("grupos")
        if not grupos:
            envios_lidos.append(envio)
            continue

        # Colaboradores de outras filiais lotados no CNPJ da CDPA (COD.DEPT):
        # substitui a entrada única da CDPA por uma entrada por filial real.
        print(f"     ↳ COD.DEPT detectado — dividindo em {len(grupos)} filial(is) real(is):")
        for sigla_grupo, dados_grupo in grupos.items():
            if sigla_grupo not in mapeamento:
                nao_encontrados.append(
                    {"arquivo": dados_grupo["arquivo"], "sigla": sigla_grupo})
                print(f"       ⚠️  {sigla_grupo:10} → sem e-mail no mapeamento (não enviado)")
                continue
            emails_grupo = mapeamento[sigla_grupo]
            envios_lidos.append({
                "arquivo":            dados_grupo["arquivo"],
                "sigla":              sigla_grupo,
                "email":              emails_grupo[0],
                "emails":             emails_grupo,
                "qtd_divergencias":   dados_grupo["qtd_divergencias"],
                "aba_lida":           dados_grupo["aba_lida"],
                "por_tipo":           dados_grupo["por_tipo"],
                "periodo_referencia": periodo,
                "tipo_envio":         "semanal",
            })
            print(
                f"       📊 {sigla_grupo:10} → {dados_grupo['qtd_divergencias']:>4} divergências "
                f"(arquivo: {dados_grupo['arquivo']})")

    envios = envios_lidos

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

    base_assunto, corpo = editor_email_semanal(ciclo_atual)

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
        data_conclusao = agora_br().strftime("%Y-%m-%d %H:%M")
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
        pasta_relatorio, f"relatorio_semanal_{agora_br().strftime('%Y%m%d_%H%M')}.html"
    )
    with open(relatorio_path, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"\n  🎉 Relatório salvo: {relatorio_path}")
    abrir_relatorio(relatorio_path)
    print("  ✅ CONCLUÍDO!")


# =============================================================================
# 🤖 MODO AUTOMÁTICO — chamada não-interativa (n8n / Task Scheduler)
# =============================================================================

def _competencia_da_pasta(pasta: str) -> str | None:
    """Extrai a competência (AAAA-MM) do caminho da pasta, pela convenção de
    organização dos exports do Protheus — .../PONTO/<ano>/<mes>/... (ex.:
    '.../2026/09/Divergencias Semanais/Saida' → competência '2026-09', que é
    justamente o ciclo 12/08 a 11/09). É mais confiável que a data do
    relógio: reflete a intenção de quem salvou o arquivo (a que ciclo ele
    pertence), não o dia em que ele chegou.

    Retorna None se não achar esse padrão no caminho (ex.: pasta de teste
    fora da estrutura /PONTO/<ano>/<mes>/).
    """
    m = re.search(r"[\\/](\d{4})[\\/](\d{2})[\\/]", pasta.replace("\\", "/") + "/")
    if not m:
        return None
    ano, mes = m.group(1), m.group(2)
    if not (2000 <= int(ano) <= 2100 and 1 <= int(mes) <= 12):
        return None
    return f"{ano}-{mes}"


def executar_envio_semanal_auto(pasta: str, caminho_mapeamento: str = "",
                                competencia: str = "", template: str = "1",
                                dry_run: bool = False,
                                forcar_competencia: str = "") -> dict:
    """
    Versão não-interativa de executar_envio_semanal(): recebe pasta e
    mapeamento prontos, não abre tkinter, não pede confirmação e não abre o
    relatório no navegador. Reaproveita as mesmas funções de
    contagem/envio/governança da rotina interativa.

    A competência é decidida nesta ordem de prioridade:
    1. `forcar_competencia` (AAAA-MM), se informado — uso manual/backfill,
       sempre vence.
    2. Competência extraída do caminho de `pasta`, pela convenção
       .../PONTO/<ano>/<mes>/... (ver `_competencia_da_pasta`) — reflete a
       intenção de quem salvou o arquivo, não depende do relógio.
    3. Ciclo de fechamento vigente (DB.competencia_do_ciclo_atual()), se a
       pasta não seguir esse padrão — fallback pelo relógio da máquina.

    `competencia` (o palpite que o n8n manda, ex.: $now.format('yyyy-MM'))
    só é usado para o aviso de divergência no caso 3 — nunca decide sozinho.

    Com dry_run=True: executa toda a leitura/contagem e gera o relatório
    HTML normalmente, mas não conecta no SMTP (nenhum e-mail é enviado de
    verdade) e não grava nada no banco (nem histórico, nem governança).
    Usado para validar a mecânica do script (--auto --dry-run) sem efeitos
    colaterais reais.

    Levanta RuntimeError com mensagem clara em caso de falha de validação
    (pasta/arquivo inexistente, mapeamento vazio, nenhum arquivo casado).
    Retorna um dict-resumo — em modo normal, "sucesso" é True apenas se
    nenhum e-mail falhou; em dry_run, "sucesso" é True se a simulação
    completou sem erro de validação.
    """
    data_inicio = agora_br().strftime("%Y-%m-%d %H:%M")

    # Prioridade: forcar_competencia > competência derivada da pasta (ver
    # _competencia_da_pasta) > ciclo vigente pelo relógio. A pasta é o sinal
    # mais confiável em uso normal: reflete a que ciclo o arquivo pertence
    # (ex.: .../2026/09/... → competência 2026-09, ciclo 12/08 a 11/09),
    # independente de o arquivo ter chegado atrasado em relação ao dia 11.
    if forcar_competencia:
        ciclo_forcado = DB.calcular_ciclo_fechamento(forcar_competencia)
        if not ciclo_forcado.get("ciclo_fechamento"):
            raise RuntimeError(
                f"--forcar-competencia inválida: '{forcar_competencia}' "
                "(formato esperado AAAA-MM)."
            )
        periodo = forcar_competencia
        print(f"  ⚠️  --forcar-competencia ativo: usando {periodo} "
              f"({ciclo_forcado['ciclo_fechamento']}) em vez do ciclo vigente.")
    else:
        competencia_pasta = _competencia_da_pasta(pasta)
        if competencia_pasta:
            periodo = competencia_pasta
            ciclo_pasta = DB.calcular_ciclo_fechamento(periodo).get("ciclo_fechamento") or "—"
            print(f"  📁 Competência derivada da pasta: {periodo} ({ciclo_pasta}).")
        else:
            periodo_vigente = DB.competencia_do_ciclo_atual()
            if competencia and competencia != periodo_vigente:
                print(f"  ⚠️  --competencia {competencia} não corresponde ao ciclo "
                      f"vigente ({periodo_vigente}); usando {periodo_vigente}.")
            periodo = periodo_vigente

    if not os.path.isdir(pasta):
        raise RuntimeError(f"Pasta não encontrada: {pasta}")

    ciclo_atual = DB.calcular_ciclo_fechamento(periodo).get("ciclo_fechamento") or "—"

    arquivos = listar_arquivos_pasta(pasta)
    if not arquivos:
        raise RuntimeError(f"Nenhum arquivo encontrado na pasta: {pasta}")

    # caminho_mapeamento vazio/None → tabela emails_filiais (banco); um caminho
    # de arquivo → lê o .txt/.csv (compatibilidade). Chaves já normalizadas.
    mapeamento = carregar_mapeamento_emails(caminho_mapeamento or None)
    envios, nao_encontrados = [], []
    for arquivo in arquivos:
        sigla = resolver_sigla(
            extrair_sigla_do_arquivo(arquivo, mapa_siglas=MAPA_SIGLA_CODIGO))
        if sigla in mapeamento:
            emails = mapeamento[sigla]
            envios.append({
                "arquivo": arquivo, "sigla": sigla,
                "email": emails[0], "emails": emails,
            })
        else:
            nao_encontrados.append({"arquivo": arquivo, "sigla": sigla})

    if not envios:
        raise RuntimeError("Nenhum arquivo correspondeu ao mapeamento.")

    envios_lidos = []
    for envio in envios:
        caminho = os.path.join(pasta, envio["arquivo"])
        resultado = contar_divergencias_excel(caminho, sigla=envio["sigla"])
        if resultado:
            envio["qtd_divergencias"] = resultado["qtd_divergencias"]
            envio["aba_lida"] = resultado["aba_lida"]
            envio["por_tipo"] = resultado.get("por_tipo", {})
        else:
            envio["qtd_divergencias"] = None
            envio["aba_lida"] = ""
            envio["por_tipo"] = {}

        envio["periodo_referencia"] = periodo
        envio["tipo_envio"] = "semanal"

        grupos = (resultado or {}).get("grupos")
        if not grupos:
            envios_lidos.append(envio)
            continue

        for sigla_grupo, dados_grupo in grupos.items():
            if sigla_grupo not in mapeamento:
                nao_encontrados.append(
                    {"arquivo": dados_grupo["arquivo"], "sigla": sigla_grupo})
                continue
            emails_grupo = mapeamento[sigla_grupo]
            envios_lidos.append({
                "arquivo":            dados_grupo["arquivo"],
                "sigla":              sigla_grupo,
                "email":              emails_grupo[0],
                "emails":             emails_grupo,
                "qtd_divergencias":   dados_grupo["qtd_divergencias"],
                "aba_lida":           dados_grupo["aba_lida"],
                "por_tipo":           dados_grupo["por_tipo"],
                "periodo_referencia": periodo,
                "tipo_envio":         "semanal",
            })

    envios = envios_lidos

    template_info = TEMPLATES.get(template, TEMPLATES["1"])
    if template_info["assunto"] is None:
        raise RuntimeError(
            "Template 'personalizado' (3) exige corpo definido manualmente — "
            "use template 1 ou 2 no modo --auto."
        )
    prazo = (agora_br() + timedelta(days=3)).strftime("%d/%m/%Y")
    base_assunto = template_info["assunto"]
    corpo = (
        template_info["corpo"]
        .replace("{empresa}", NOME_EMPRESA)
        .replace("{prazo}", prazo)
        .replace("{periodo}", ciclo_atual)
    )

    if dry_run:
        print(f"\n  🧪 [dry-run] Simulando envio — competência {periodo} (ciclo: {ciclo_atual})... "
              f"nenhum e-mail será enviado, nada será gravado no banco.")
        envios_relatorio = [{**envio, "status_envio": "Simulado"} for envio in envios]
        enviados_ok = len(envios_relatorio)
        erros_qtd = 0
        duracao = None
    else:
        print(f"\n  ⏳ [auto] Iniciando envios — competência {periodo} (ciclo: {ciclo_atual})...")
        envios_relatorio, enviados_ok, erros_qtd = executar_lote_envios(
            envios=envios,
            pasta=pasta,
            base_assunto=base_assunto,
            corpo=corpo,
            periodo=periodo,
            tipo="semanal",
        )

        salvar_historico(envios_relatorio)

        duracao = None
        try:
            data_conclusao = agora_br().strftime("%Y-%m-%d %H:%M")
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
                "prazo_previsto":      None,
                "filiais_esperadas":   len(mapeamento),
                "filiais_processadas": enviados_ok,
                "total_ocorrencias":   sum(int(e.get("qtd_divergencias") or 0) for e in envios_relatorio),
            })
            DB.registrar_historico_indicadores(periodo, "divergencias", None, data_conclusao)
        except Exception as _e:
            registrar_log(f"Erro ao registrar governança semanal (auto): {_e}")

    html = gerar_relatorio_html_semanal(
        envios_relatorio, nao_encontrados, enviados_ok, erros_qtd)
    pasta_relatorio = os.path.join(_ROOT_DIR, "Projeto")
    os.makedirs(pasta_relatorio, exist_ok=True)
    relatorio_path = os.path.join(
        pasta_relatorio, f"relatorio_semanal_{agora_br().strftime('%Y%m%d_%H%M')}.html"
    )
    with open(relatorio_path, "w", encoding="utf-8") as f:
        f.write(html)

    prefixo_resumo = "🧪 [dry-run] " if dry_run else ""
    print(f"  📊 {prefixo_resumo}RESUMO: ✅ {enviados_ok} enviados | ❌ {erros_qtd} erros | ⚠️ {len(nao_encontrados)} sem match")
    print(f"  🎉 Relatório salvo: {relatorio_path}")

    return {
        "sucesso":            True if dry_run else erros_qtd == 0,
        "dry_run":            dry_run,
        "competencia":        periodo,
        "ciclo_fechamento":   ciclo_atual,
        "enviados":           enviados_ok,
        "erros":              erros_qtd,
        "sem_mapeamento":     len(nao_encontrados),
        "total_divergencias": sum(int(e.get("qtd_divergencias") or 0) for e in envios_relatorio),
        "duracao_minutos":    duracao,
        "relatorio_html":     relatorio_path,
        "por_filial": [
            {
                "sigla":             e["sigla"],
                "status":            e.get("status_envio"),
                "qtd_divergencias":  e.get("qtd_divergencias"),
            }
            for e in envios_relatorio
        ],
        "nao_encontrados": [n.get("sigla") for n in nao_encontrados],
    }


def _cli_semanal():
    parser = argparse.ArgumentParser(
        prog="envio_semanal.py",
        description="Envio semanal de divergências de ponto — modo interativo "
                    "(padrão) ou automático (--auto, para n8n/Task Scheduler).",
    )
    parser.add_argument("--auto", action="store_true",
                        help="Modo automático: não abre tkinter nem pede confirmação. "
                             "Requer --pasta.")
    parser.add_argument("--pasta", help="Pasta com os arquivos Excel/PDF por filial.")
    parser.add_argument("--mapeamento",
                        help="[opcional] Arquivo .txt/.csv SIGLA → e-mail. Se omitido, "
                             "usa a tabela emails_filiais do banco.")
    parser.add_argument("--competencia",
                        help="[opcional] Palpite de competência AAAA-MM. O modo --auto "
                             "sempre usa o ciclo vigente calculado pelo relógio da máquina; "
                             "se este valor divergir, é ignorado com um aviso.")
    parser.add_argument("--forcar-competencia",
                        help="[opcional] Uso manual/backfill: força a competência AAAA-MM "
                             "(e o período/{periodo} do e-mail) em vez do ciclo vigente "
                             "calculado automaticamente. Use para reenviar um ciclo já "
                             "fechado fora da janela em que ele seria o vigente.")
    parser.add_argument("--template", default="1", choices=["1", "2"],
                        help="Template de e-mail (padrão: 1).")
    parser.add_argument("--dry-run", action="store_true",
                        help="[--auto] Simula o envio: lê e conta os arquivos e gera o "
                             "relatório HTML normalmente, mas não conecta no SMTP (nenhum "
                             "e-mail é enviado de verdade) nem grava no banco. O JSON de "
                             "saída ganha o campo 'dry_run': true.")
    args = parser.parse_args()

    if not args.auto:
        try:
            executar_envio_semanal()
        except KeyboardInterrupt:
            print("\n\n  ✅ Cancelado pelo usuário.\n")
        return

    if not args.pasta:
        print("Erro: --auto requer --pasta.", file=sys.stderr)
        sys.exit(1)

    try:
        resultado = executar_envio_semanal_auto(
            pasta=args.pasta,
            caminho_mapeamento=args.mapeamento,
            competencia=args.competencia,
            template=args.template,
            dry_run=args.dry_run,
            forcar_competencia=args.forcar_competencia,
        )
    except Exception as e:
        print(f"Erro: {e}", file=sys.stderr)
        registrar_log(f"Erro envio_semanal --auto: {e}")
        sys.exit(1)

    print("\n===RESULTADO_AUTO_JSON===")
    print(json.dumps(resultado, ensure_ascii=False))
    print("===FIM_RESULTADO_AUTO_JSON===")
    sys.exit(0 if resultado["sucesso"] else 1)


if __name__ == "__main__":
    _cli_semanal()
