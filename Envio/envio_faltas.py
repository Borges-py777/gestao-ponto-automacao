"""
envio_faltas.py
─────────────────────────────────────────────────────────────────────────────
Rotina de envio do Relatório de Faltas por filial.
Lê o arquivo Excel (.xltx/.xlsx) exportado do Protheus, contabiliza faltas
(horas, colaboradores afetados, registros) por filial e envia por e-mail.
O histórico é compartilhado com envio_semanal.py (historico_envios.json).

Estrutura esperada do Excel (linha 1 = título, linha 2 = cabeçalho):
  Coluna A → Filial (código, ex: 01001001)
  Coluna B → Desc.Filial
  Coluna C → Matricula
  Coluna D → Nome
  Coluna E → Data
  Coluna F → Autorizadas (carga horária da jornada — 4, 6 ou 8h; cada linha = 1 falta)
  Coluna G → Abonadas
  Coluna H → Justificativa

By: LuCa$
─────────────────────────────────────────────────────────────────────────────
Dependências: pip install openpyxl python-dotenv
─────────────────────────────────────────────────────────────────────────────
"""

from utils import (  # type: ignore[import-untyped]
    REMETENTE, NOME_EMPRESA, SCRIPT_DIR, HISTORICO_PATH, MAX_TENTATIVAS, RESPONSAVEL,
    registrar_log, logo_para_base64, CAMINHO_LOGO,
    selecionar_pasta, selecionar_arquivo,
    ler_mapeamento_emails, extrair_sigla_do_arquivo, listar_arquivos_pasta,
    salvar_historico, carregar_historico,
    alertas_pendentes, periodo_mensal_atual,
    executar_lote_envios, abrir_relatorio,
    separar_grupos_cdpa, gerar_excel_grupo, _norm_num,
)
import os
import sys
import tempfile
import shutil
from collections import defaultdict
from datetime import datetime, timedelta

# Adiciona Utils/ ao path (envio_faltas.py está em Envio/)
_ENVIO_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_ENVIO_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

from db_manager import DB  # type: ignore[import-untyped]


# =============================================================================
# 🗺️  MAPEAMENTO SIGLA → CÓDIGO DE FILIAL
# =============================================================================

from filiais import MAPA_SIGLA_CODIGO, MAPA_CODIGO_SIGLA as _CODIGO_PARA_SIGLA, MAPA_DEPTO_SIGLA_CDPA  # type: ignore[import-untyped]


def _norm_cod(val) -> str:
    """Normaliza código de filial para string de 8 dígitos com zeros à esquerda.
    Converte float (ex: 1005025.0) para int antes de formatar, evitando que
    str(float) produza '1005025.0' que nunca iguala '01005025'.
    """
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    return str(val).strip().zfill(8)


# =============================================================================
# 📊 LEITURA DO EXCEL — FALTAS
# =============================================================================

def contar_faltas_excel(caminho_arquivo: str, sigla: str | None = None) -> dict | None:
    """
    Lê o relatório de faltas do Protheus e retorna um resumo por filial.

    Estrutura esperada:
      L1: título (ignorado)
      L2: cabeçalho — Filial | Desc.Filial | Matricula | Nome | Data |
                       Autorizadas | Abonadas | Justificativa
      L3+: dados

    Retorna dict com:
      qtd_colaboradores  — funcionários distintos com falta
      total_horas_falta  — mantido para compatibilidade (sempre 0; contagem é por linha)
      qtd_registros      — total de linhas (ocorrências de falta)
      codigo_filial      — código da filial filtrada (ou None se GERAL)
      por_colaborador    — {matricula: {'nome': ..., 'faltas': ..., 'ocorrencias': ...}}
    """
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

        wb = load_workbook(caminho_leitura, read_only=True, data_only=True)
        aba = wb.sheetnames[0]
        todas_linhas = list(wb[aba].iter_rows(values_only=True))
        wb.close()

        if len(todas_linhas) < 2:
            return {"qtd_colaboradores": 0, "total_faltas": 0,
                    "qtd_registros": 0, "codigo_filial": None, "por_colaborador": {}}

        # Detecta automaticamente a linha de cabeçalho: primeira linha que contenha
        # "filial" em alguma célula. Isso suporta arquivos com ou sem linha de título.
        header_idx = 0
        for i, linha in enumerate(todas_linhas):
            celulas = [str(v).strip().lower() if v else "" for v in linha]
            if any("filial" in c for c in celulas):
                header_idx = i
                break

        cabecalho = [str(v).strip().lower()
                     if v else "" for v in todas_linhas[header_idx]]

        # Localiza colunas pelo cabeçalho (flexível a variações de nome)
        def achar_col(termos):
            for t in termos:
                for i, h in enumerate(cabecalho):
                    if t in h:
                        return i
            return None

        col_filial = achar_col(["filial"]) or 0
        col_mat = achar_col(["matricula", "matrícula"]) or 2
        col_nome = achar_col(["nome"]) or 3
        col_horas = achar_col(["autorizada"]) or 5   # "Autorizadas"

        dados = [r for r in todas_linhas[header_idx + 1:] if any(v is not None for v in r)]

        # Determina código da filial a filtrar
        if sigla and sigla.upper() in MAPA_SIGLA_CODIGO:
            codigo_filial = MAPA_SIGLA_CODIGO[sigla.upper()]
        else:
            codigo_filial = None

        # Filtra por filial quando aplicável
        if codigo_filial:
            dados_filial = [
                r for r in dados
                if r[col_filial] is not None
                and _norm_cod(r[col_filial]) == _norm_cod(codigo_filial)
            ]
            # Fallback: código do mapa não bateu com o Excel (Protheus exportou
            # com código diferente). Para arquivo individual, usa todas as linhas.
            if not dados_filial and dados:
                codigos_encontrados = {
                    _norm_cod(r[col_filial])
                    for r in dados
                    if r[col_filial] is not None
                }
                print(
                    f"  ⚠️  [{sigla}] Código {codigo_filial} não encontrado no Excel "
                    f"(códigos reais: {', '.join(sorted(codigos_encontrados)[:5])}). "
                    f"Usando todas as {len(dados)} linha(s)."
                )
                dados_filial = dados
        else:
            dados_filial = dados

        # Colaboradores de outras filiais lotados no CNPJ da CDPA: separa por
        # COD.DEPT e gera um Excel filtrado por filial real (se aplicável).
        grupos = {}
        grupos_linhas = separar_grupos_cdpa(
            todas_linhas, header_idx, cabecalho, col_filial, codigo_filial)
        if grupos_linhas:
            for sigla_grupo, linhas_grupo in grupos_linhas.items():
                nome_gerado = gerar_excel_grupo(
                    caminho_arquivo, todas_linhas, header_idx, linhas_grupo, sigla_grupo)
                por_colab_grupo = defaultdict(lambda: {"nome": "", "faltas": 0})
                for r in linhas_grupo:
                    mat = str(r[col_mat]).strip() if r[col_mat] else "?"
                    nome = str(r[col_nome]).strip() if r[col_nome] else "?"
                    por_colab_grupo[mat]["nome"] = nome
                    por_colab_grupo[mat]["faltas"] += 1
                grupos[sigla_grupo] = {
                    "qtd_colaboradores": len(por_colab_grupo),
                    "total_faltas":      len(linhas_grupo),
                    "qtd_registros":     len(linhas_grupo),
                    "por_colaborador":   dict(por_colab_grupo),
                    "arquivo":           nome_gerado,
                }
            # Linhas de outras filiais foram redistribuídas para `grupos` —
            # o topo do resultado passa a refletir só o que sobrou da CDPA.
            dados_filial = grupos_linhas.get("CDPA", [])

        # Contabiliza
        por_colaborador = defaultdict(lambda: {"nome": "", "faltas": 0})
        total_faltas = 0

        for r in dados_filial:
            mat = str(r[col_mat]).strip() if r[col_mat] else "?"
            nome = str(r[col_nome]).strip() if r[col_nome] else "?"
            # Cada linha = 1 falta, independente do valor de "Autorizadas" (4, 6 ou 8h)
            por_colaborador[mat]["nome"] = nome
            por_colaborador[mat]["faltas"] += 1
            total_faltas += 1

        resultado = {
            "qtd_colaboradores": len(por_colaborador),
            "total_faltas":      total_faltas,
            "qtd_registros":     total_faltas,
            "codigo_filial":     codigo_filial,
            "por_colaborador":   dict(por_colaborador),
        }
        if grupos:
            resultado["grupos"] = grupos
        return resultado

    except ImportError:
        registrar_log("openpyxl não instalado. Execute: pip install openpyxl")
        print("⚠️  openpyxl não encontrado. Instale com: pip install openpyxl")
        return None
    except Exception as e:
        registrar_log(f"Erro ao ler faltas em {caminho_arquivo}: {e}")
        print(
            f"⚠️  Não foi possível ler '{os.path.basename(caminho_arquivo)}': {e}")
        return None
    finally:
        if tmp:
            try:
                os.remove(tmp.name)
            except Exception:
                pass


def contar_faltas_geral(caminho_arquivo: str) -> dict:
    """
    Lê o arquivo GERAL de faltas (todas as filiais num único Excel)
    e retorna um dicionário indexado por código de filial.

    Retorna:
      { "01001001": { qtd_colaboradores, total_faltas, qtd_registros,
                      sigla, por_colaborador }, ... }
    """
    ext = os.path.splitext(caminho_arquivo)[1].lower()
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

        wb = load_workbook(caminho_leitura, read_only=True, data_only=True)
        aba = wb.sheetnames[0]
        todas_linhas = list(wb[aba].iter_rows(values_only=True))
        wb.close()

        if len(todas_linhas) < 2:
            return {}

        # Detecta automaticamente a linha de cabeçalho: primeira linha que contenha
        # "filial" em alguma célula. Suporta arquivos com ou sem linha de título.
        header_idx = 0
        for i, linha in enumerate(todas_linhas):
            celulas = [str(v).strip().lower() if v else "" for v in linha]
            if any("filial" in c for c in celulas):
                header_idx = i
                break

        cabecalho = [str(v).strip().lower()
                     if v else "" for v in todas_linhas[header_idx]]

        def achar_col(termos):
            for t in termos:
                for i, h in enumerate(cabecalho):
                    if t in h:
                        return i
            return None

        col_filial = achar_col(["filial"]) or 0
        col_mat = achar_col(["matricula", "matrícula"]) or 2
        col_nome = achar_col(["nome"]) or 3
        col_horas = achar_col(["autorizada"]) or 5
        col_depto = achar_col(["depto", "departamento", "dept"])

        # Colaboradores de outras filiais lotados no CNPJ da CDPA: se houver
        # coluna de departamento, os códigos mapeados são resolvidos para o
        # código real da filial antes de agregar (linha 311+), em vez de
        # ficarem todos lançados como CDPA.
        codigo_cdpa = MAPA_SIGLA_CODIGO.get("CDPA")
        codigo_cdpa_norm = _norm_cod(codigo_cdpa) if codigo_cdpa else None

        dados = [r for r in todas_linhas[header_idx + 1:] if any(v is not None for v in r)]

        # Diagnóstico: mostra linhas puladas por código vazio e códigos desconhecidos
        puladas_sem_cod = sum(1 for r in dados if not r[col_filial])
        codigos_desconhecidos = {
            _norm_cod(r[col_filial])
            for r in dados
            if r[col_filial] is not None
            and _norm_cod(r[col_filial]) not in _CODIGO_PARA_SIGLA
        }
        if puladas_sem_cod:
            print(f"  ℹ️  GERAL: {puladas_sem_cod} linha(s) com código de filial vazio — ignoradas")
        if codigos_desconhecidos:
            print(f"  ℹ️  GERAL: códigos sem sigla mapeada: {', '.join(sorted(codigos_desconhecidos))}")

        por_filial = defaultdict(lambda: {
            "colaboradores": {},   # mat → {nome, faltas}
            "total_faltas": 0,
            "registros": 0,
        })

        for r in dados:
            if not r[col_filial]:
                continue
            cod = _norm_cod(r[col_filial])
            if col_depto is not None and codigo_cdpa_norm and cod == codigo_cdpa_norm:
                cod_depto = _norm_num(r[col_depto]) if r[col_depto] is not None else ""
                sigla_real = MAPA_DEPTO_SIGLA_CDPA.get(cod_depto)
                if sigla_real and sigla_real in MAPA_SIGLA_CODIGO:
                    cod = _norm_cod(MAPA_SIGLA_CODIGO[sigla_real])
            mat = str(r[col_mat]).strip() if r[col_mat] else "?"
            nome = str(r[col_nome]).strip() if r[col_nome] else "?"
            # Cada linha = 1 falta, independente do valor de "Autorizadas" (4, 6 ou 8h)
            entry = por_filial[cod]
            if mat not in entry["colaboradores"]:
                entry["colaboradores"][mat] = {"nome": nome, "faltas": 0}
            entry["colaboradores"][mat]["faltas"] += 1
            entry["total_faltas"] += 1
            entry["registros"] += 1

        # Formata saída final
        resultado = {}
        for cod, dados_f in por_filial.items():
            resultado[cod] = {
                "qtd_colaboradores": len(dados_f["colaboradores"]),
                "total_faltas":      dados_f["total_faltas"],
                "qtd_registros":     dados_f["registros"],
                "sigla":             _CODIGO_PARA_SIGLA.get(cod, cod),
                "por_colaborador":   dados_f["colaboradores"],
            }
        return resultado

    except Exception as e:
        registrar_log(f"Erro ao ler GERAL de faltas: {e}")
        print(f"⚠️  Erro ao processar arquivo GERAL: {e}")
        return {}
    finally:
        if tmp:
            try:
                os.remove(tmp.name)
            except Exception:
                pass


# =============================================================================
# ✍️  TEMPLATES DE E-MAIL — FALTAS
# =============================================================================

TEMPLATES_FALTAS = {
    "1": {
        "nome": "Relatório de Faltas — Padrão",
        "assunto": "Relatório de Faltas – {sigla} | {periodo}",
        "corpo": (
            "Prezado(a),\n\n"
            "Segue em anexo o Relatório de Faltas referente à filial {sigla}, "
            "período {periodo}.\n\n"
            "Resumo da filial:\n"
            "  • Colaboradores com falta : {qtd_colaboradores}\n"
            "  • Total de faltas         : {total_faltas}\n"
            "  • Total de ocorrências    : {qtd_registros}\n\n"
            "Por gentileza, verificar as ausências e providenciar as devidas "
            "justificativas ou descontos conforme política vigente.\n\n"
            "Em caso de dúvidas, estamos à disposição.\n\n"
            "Atenciosamente,\nDepartamento de Pessoal – {empresa}"
        ),
    },
    "2": {
        "nome": "Relatório de Faltas — Urgente",
        "assunto": "⚠️ Faltas Pendentes de Regularização – {sigla}",
        "corpo": (
            "Prezado(a),\n\n"
            "Identificamos faltas pendentes de regularização na filial {sigla}.\n\n"
            "  • Colaboradores afetados  : {qtd_colaboradores}\n"
            "  • Total de faltas         : {total_faltas}\n"
            "  • Registros no período    : {qtd_registros}\n\n"
            "Solicitamos regularização até {prazo}.\n\n"
            "Atenciosamente,\nDepartamento de Pessoal – {empresa}"
        ),
    },
    "3": {
        "nome": "Personalizado",
        "assunto": None,
        "corpo":   None,
    },
}


def editor_email_faltas() -> tuple:
    print("\n" + "=" * 60)
    print("  📧 CONFIGURAR E-MAIL — FALTAS")
    print("=" * 60)
    for k, v in TEMPLATES_FALTAS.items():
        print(f"  {k} - {v['nome']}")

    escolha = input("  Template (1/2/3): ").strip() or "1"
    template = TEMPLATES_FALTAS.get(escolha, TEMPLATES_FALTAS["1"])
    prazo = (datetime.now() + timedelta(days=3)).strftime("%d/%m/%Y")

    if template["assunto"] is None:
        base_assunto = input("  Assunto: ").strip() or "Relatório de Faltas"
        print("\n  Corpo do e-mail (digite FIM para encerrar):")
        linhas = []
        while True:
            linha = input()
            if linha.strip().upper() == "FIM":
                break
            linhas.append(linha)
        corpo = "\n".join(linhas).strip(
        ) or "Segue em anexo o relatório de faltas."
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
# 📄 RELATÓRIO HTML — FALTAS
# =============================================================================

def gerar_relatorio_html_faltas(envios_relatorio, nao_encontrados, enviados, erros):
    historico_completo = carregar_historico()
    # Filtra apenas registros de faltas para o histórico recente
    hist_faltas = [h for h in historico_completo if h.get(
        "tipo_envio") == "faltas"]
    historico_recente = hist_faltas[-20:]

    logo_base64 = logo_para_base64(CAMINHO_LOGO)
    total_processados = len(envios_relatorio) + len(nao_encontrados)
    taxa_sucesso = round((enviados / total_processados * 100)
                         if total_processados else 0, 1)

    total_faltas_geral = sum(
        e.get("total_faltas", 0) or 0 for e in envios_relatorio
    )
    total_colab_geral = sum(
        e.get("qtd_colaboradores", 0) or 0 for e in envios_relatorio
    )

    logo_html = (
        f'<div style="display:flex;align-items:center;justify-content:center;gap:30px;margin-bottom:20px;">'
        f'<img src="{logo_base64}" style="height:100px;border-radius:12px;">'
        f'<div><h1 style="color:#1e3a8a;font-size:2.5rem;">{NOME_EMPRESA}</h1>'
        f'<p style="color:#64748b;">Relatório de Envios — Faltas</p></div></div>'
        if logo_base64
        else f'<h1 style="color:#1e3a8a">{NOME_EMPRESA} — Faltas</h1>'
    )

    def badge(status):
        cores = {
            "Concluído": "#10b981", "Respondido": "#3b82f6",
            "Aguardando Ajuste": "#f59e0b", "Aguardando Resposta": "#94a3b8",
            "Erro": "#ef4444",
        }
        cor = cores.get(status, "#94a3b8")
        return (f'<span style="background:{cor};color:white;padding:3px 10px;'
                f'border-radius:12px;font-size:0.78rem;font-weight:600;">{status}</span>')

    linhas_hist = "".join(
        f'<tr>'
        f'<td style="padding:12px 16px;">{h.get("data_envio", "")}</td>'
        f'<td style="padding:12px 16px;font-weight:700;">{h.get("sigla", "")}</td>'
        f'<td style="padding:12px 16px;">{h.get("qtd_colaboradores", "—")}</td>'
        f'<td style="padding:12px 16px;">{h.get("total_faltas", "—")}</td>'
        f'<td style="padding:12px 16px;">{badge(h.get("status_final", ""))}</td>'
        f'</tr>'
        for h in reversed(historico_recente)
    )

    return f"""<!DOCTYPE html><html lang="pt-br"><head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Relatório Faltas — {NOME_EMPRESA}</title>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
*{{margin:0;padding:0;box-sizing:border-box;}}
body{{font-family:'Inter',sans-serif;background:linear-gradient(135deg,#f59e0b,#dc2626);min-height:100vh;padding:20px;color:#1f2937;}}
.container{{max-width:1200px;margin:0 auto;}}
.card{{background:white;border-radius:20px;padding:32px;margin-bottom:20px;box-shadow:0 15px 35px rgba(0,0,0,.1);}}
.stats{{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:16px;margin-bottom:24px;}}
.stat{{background:#f8fafc;border-radius:14px;padding:20px;text-align:center;border-top:4px solid #f59e0b;}}
.stat.verde{{border-top-color:#10b981;}} .stat.vermelho{{border-top-color:#ef4444;}}
.stat-num{{font-size:2.5rem;font-weight:700;color:#92400e;}}
.stat-label{{font-size:0.85rem;color:#64748b;font-weight:500;margin-top:4px;}}
table{{width:100%;border-collapse:collapse;}}
th{{background:#92400e;color:white;padding:14px 16px;text-align:left;font-weight:600;}}
td{{padding:12px 16px;border-bottom:1px solid #f1f5f9;}}
tr:hover td{{background:#fffbeb;}}
.footer{{text-align:center;padding:24px;color:#94a3b8;font-size:0.85rem;background:rgba(255,255,255,.5);border-radius:16px;margin-top:16px;}}
</style></head><body><div class="container">
<div class="card">{logo_html}
<p style="text-align:center;color:#94a3b8;margin-top:8px;">📅 {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}</p></div>
<div class="stats">
  <div class="stat verde"><div class="stat-num">{enviados}</div><div class="stat-label">✅ Enviados</div></div>
  <div class="stat"><div class="stat-num">{total_processados}</div><div class="stat-label">📄 Processados</div></div>
  <div class="stat vermelho"><div class="stat-num">{erros}</div><div class="stat-label">❌ Erros</div></div>
  <div class="stat"><div class="stat-num">{taxa_sucesso}%</div><div class="stat-label">📊 Taxa de Envio</div></div>
  <div class="stat"><div class="stat-num">{total_colab_geral}</div><div class="stat-label">👤 Colaboradores c/ Falta</div></div>
  <div class="stat"><div class="stat-num">{total_faltas_geral}h</div><div class="stat-label">⏱️ Total Horas de Falta</div></div>
</div>
<div class="card">
  <h3 style="margin-bottom:16px;">📋 Histórico de Envios — Faltas (últimos 20)</h3>
  <table><thead><tr>
    <th>Data/Hora</th><th>Filial</th><th>Colaboradores</th><th>Horas</th><th>Status</th>
  </tr></thead>
  <tbody>{linhas_hist or '<tr><td colspan="5" style="text-align:center;padding:32px;color:#94a3b8;">Sem histórico</td></tr>'}</tbody>
  </table>
</div>
<div class="footer">{NOME_EMPRESA} · Relatório de Faltas · By: LuCa$</div>
</div></body></html>"""


# =============================================================================
# 🚀 MODO 1 — ARQUIVO ÚNICO POR FILIAL (mesmo fluxo do envio_semanal)
# =============================================================================

def executar_envio_faltas_individual():
    """
    Seleciona uma pasta com um arquivo por filial (ex: MTZ_Faltas.xlsx),
    lê as faltas de cada um e envia individualmente.
    """
    print("\n" + "=" * 70)
    print("  📅 ENVIO DE FALTAS — Arquivo por Filial")
    print("=" * 70)

    data_inicio = datetime.now().strftime("%Y-%m-%d %H:%M")

    padrao = periodo_mensal_atual()
    periodo = input(
        f"  📅 Período de referência [{padrao}]: ").strip() or padrao
    print(f"  ✅ Período: {periodo}")

    prazo_str = input("  📌 Prazo previsto para o fechamento (DD/MM/AAAA ou ENTER para pular): ").strip()
    prazo_previsto = None
    if prazo_str:
        try:
            prazo_previsto = datetime.strptime(prazo_str, "%d/%m/%Y").strftime("%Y-%m-%d")
            print(f"  ✅ Prazo: {prazo_str}")
        except ValueError:
            print("  ⚠️  Data inválida — prazo não registrado.")
    print()

    print("  📂 Selecione a pasta com os arquivos de falta por filial...")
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

    envios, nao_encontrados = [], []
    for arquivo in arquivos:
        sigla = extrair_sigla_do_arquivo(
            arquivo, mapa_siglas=MAPA_SIGLA_CODIGO)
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
        return

    # Lê faltas de cada arquivo
    print(f"\n  🔍 Lendo faltas dos arquivos...")
    envios_lidos = []
    for envio in envios:
        caminho = os.path.join(pasta, envio["arquivo"])
        resultado = contar_faltas_excel(caminho, sigla=envio["sigla"])
        if resultado:
            envio["qtd_colaboradores"] = resultado["qtd_colaboradores"]
            envio["total_faltas"] = resultado["total_faltas"]
            envio["qtd_registros"] = resultado["qtd_registros"]
            print(
                f"  📊 {envio['sigla']:10} → "
                f"{resultado['qtd_colaboradores']} colab. | "
                f"{resultado['total_faltas']} faltas | "
                f"{resultado['qtd_registros']} ocorr."
            )
        else:
            envio["qtd_colaboradores"] = None
            envio["total_faltas"] = None
            envio["qtd_registros"] = None
            print(f"  ⚠️  {envio['sigla']:10} → erro na leitura")

        envio["periodo_referencia"] = periodo
        envio["tipo_envio"] = "faltas"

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
                "qtd_colaboradores":  dados_grupo["qtd_colaboradores"],
                "total_faltas":       dados_grupo["total_faltas"],
                "qtd_registros":      dados_grupo["qtd_registros"],
                "periodo_referencia": periodo,
                "tipo_envio":         "faltas",
            })
            print(
                f"       📊 {sigla_grupo:10} → {dados_grupo['qtd_colaboradores']} colab. | "
                f"{dados_grupo['total_faltas']} faltas (arquivo: {dados_grupo['arquivo']})")

    envios = envios_lidos

    _confirmar_e_enviar(envios, nao_encontrados, pasta, periodo,
                        data_inicio=data_inicio, prazo_previsto=prazo_previsto,
                        filiais_esperadas=len(mapeamento))


# =============================================================================
# 🚀 MODO 2 — ARQUIVO GERAL (todas as filiais num único Excel)
# =============================================================================

def executar_envio_faltas_geral():
    """
    Seleciona um único arquivo GERAL com todas as filiais,
    fatia por filial, envia para cada destinatário do mapeamento.
    O arquivo GERAL é enviado como anexo para todas as filiais.
    """
    print("\n" + "=" * 70)
    print("  📅 ENVIO DE FALTAS — Arquivo GERAL (todas as filiais)")
    print("=" * 70)

    data_inicio = datetime.now().strftime("%Y-%m-%d %H:%M")

    padrao = periodo_mensal_atual()
    periodo = input(
        f"  📅 Período de referência [{padrao}]: ").strip() or padrao
    print(f"  ✅ Período: {periodo}")

    prazo_str = input("  📌 Prazo previsto para o fechamento (DD/MM/AAAA ou ENTER para pular): ").strip()
    prazo_previsto = None
    if prazo_str:
        try:
            prazo_previsto = datetime.strptime(prazo_str, "%d/%m/%Y").strftime("%Y-%m-%d")
            print(f"  ✅ Prazo: {prazo_str}")
        except ValueError:
            print("  ⚠️  Data inválida — prazo não registrado.")
    print()

    print("  📄 Selecione o arquivo GERAL de faltas (Excel):")
    caminho_geral = selecionar_arquivo(
        "Arquivo GERAL de Faltas",
        [("Excel", "*.xlsx *.xltx *.xls"), ("Todos", "*.*")]
    )
    if not caminho_geral:
        print("  ❌ Cancelado.")
        return

    print(f"  ✅ Arquivo: {os.path.basename(caminho_geral)}")
    print("\n  🔍 Lendo faltas por filial...")
    dados_geral = contar_faltas_geral(caminho_geral)

    if not dados_geral:
        print("  ❌ Não foi possível ler os dados do arquivo GERAL.")
        return
    print(f"  ✅ {len(dados_geral)} filial(is) encontrada(s) no arquivo")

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

    # Monta envios cruzando dados_geral × mapeamento
    envios, nao_encontrados = [], []
    pasta = os.path.dirname(caminho_geral)
    nome_arquivo = os.path.basename(caminho_geral)

    for codigo, dados_f in dados_geral.items():
        sigla = dados_f["sigla"]
        if sigla in mapeamento:
            emails = mapeamento[sigla]
            envios.append({
                "arquivo":           nome_arquivo,
                "sigla":             sigla,
                "email":             emails[0],
                "emails":            emails,
                "qtd_colaboradores": dados_f["qtd_colaboradores"],
                "total_faltas":      dados_f["total_faltas"],
                "qtd_registros":     dados_f["qtd_registros"],
                "periodo_referencia": periodo,
                "tipo_envio":        "faltas",
            })
            print(
                f"  📊 {sigla:10} → "
                f"{dados_f['qtd_colaboradores']} colab. | "
                f"{dados_f['total_faltas']} faltas | "
                f"{dados_f['qtd_registros']} ocorr."
            )
        else:
            nao_encontrados.append({"arquivo": nome_arquivo, "sigla": sigla})
            print(f"  ⚠️  {sigla:10} → sem e-mail no mapeamento")

    if not envios:
        print("  ❌ Nenhuma filial do arquivo GERAL correspondeu ao mapeamento.")
        return

    _confirmar_e_enviar(envios, nao_encontrados, pasta, periodo,
                        data_inicio=data_inicio, prazo_previsto=prazo_previsto,
                        filiais_esperadas=len(mapeamento))


# =============================================================================
# 🔧 HELPER INTERNO — CONFIRMA E DESPACHA ENVIOS
# =============================================================================

def _confirmar_e_enviar(envios, nao_encontrados, pasta, periodo,
                        data_inicio=None, prazo_previsto=None, filiais_esperadas=0):
    """Exibe resumo, solicita confirmação e executa os envios."""
    base_assunto, corpo = editor_email_faltas()

    print(f"\n  ✅ {len(envios)} envio(s) prontos:")
    for i, e in enumerate(envios[:5], 1):
        dest_txt = ", ".join(e.get("emails", [e.get("email", "")]))
        print(
            f"  {i}. {e['sigla']} → {dest_txt} "
            f"[{e.get('qtd_colaboradores', '?')} colab. | "
            f"{e.get('total_faltas', '?')} faltas]"
        )
    if len(envios) > 5:
        print(f"  ... e mais {len(envios)-5}")

    if nao_encontrados:
        print(f"\n  ⚠️  {len(nao_encontrados)} arquivo(s)/filial(is) SEM e-mail configurado (não serão enviados):")
        for item in nao_encontrados:
            print(f"     - {item.get('arquivo', item.get('sigla', '?'))}  (sigla: {item.get('sigla', '?')})")

    print(f"\n  Enviar {len(envios)} e-mail(s)? (s/n): ", end="")
    if input().strip().lower() != "s":
        print("  ❌ Cancelado pelo usuário.")
        return

    # Substitui variáveis específicas de faltas no corpo de cada envio
    envios_processados = []
    for envio in envios:
        corpo_envio = (
            corpo
            .replace("{qtd_colaboradores}", str(envio.get("qtd_colaboradores") or "—"))
            .replace("{total_faltas}", str(envio.get("total_faltas") or "—"))
            .replace("{qtd_registros}",     str(envio.get("qtd_registros") or "—"))
            .replace("{periodo}",           envio.get("periodo_referencia", ""))
        )
        envios_processados.append({**envio, "_corpo_override": corpo_envio})

    print("\n  ⏳ Iniciando envios...")
    envios_relatorio, enviados_ok, erros_qtd = executar_lote_envios(
        envios=envios_processados,
        pasta=pasta,
        base_assunto=base_assunto,
        corpo=corpo,
        periodo=periodo,
        tipo="faltas",
    )

    print(
        f"\n  📊 RESUMO: ✅ {enviados_ok} enviados | "
        f"❌ {erros_qtd} erros | "
        f"⚠️ {len(nao_encontrados)} sem match"
    )

    if nao_encontrados:
        print("\n  ⚠️ Filiais sem correspondência no mapeamento:")
        for item in nao_encontrados:
            print(f"     - {item['sigla']}")

    salvar_historico(envios_relatorio)

    # ── Governança: registrar fechamento e atualizar indicadores históricos ──
    try:
        data_conclusao = datetime.now().strftime("%Y-%m-%d %H:%M")
        duracao = None
        if data_inicio:
            _ini = datetime.strptime(data_inicio, "%Y-%m-%d %H:%M")
            _fim = datetime.strptime(data_conclusao, "%Y-%m-%d %H:%M")
            duracao = int((_fim - _ini).total_seconds() / 60)
        DB.salvar_fechamento({
            "competencia":         periodo,
            "tipo":                "faltas",
            "responsavel":         RESPONSAVEL,
            "data_inicio":         data_inicio,
            "data_conclusao":      data_conclusao,
            "duracao_minutos":     duracao,
            "prazo_previsto":      prazo_previsto,
            "filiais_esperadas":   filiais_esperadas,
            "filiais_processadas": enviados_ok,
            "total_ocorrencias":   sum(int(e.get("total_faltas") or 0) for e in envios_relatorio),
        })
        DB.registrar_historico_indicadores(periodo, "faltas", prazo_previsto, data_conclusao)
        print(f"  📋 Governança registrada: {enviados_ok} filiais | {duracao} min")
    except Exception as _e:
        registrar_log(f"Erro ao registrar governança faltas: {_e}")

    html = gerar_relatorio_html_faltas(
        envios_relatorio, nao_encontrados, enviados_ok, erros_qtd)
    pasta_rel = os.path.join(_ROOT_DIR, "Projeto")
    os.makedirs(pasta_rel, exist_ok=True)
    relatorio_path = os.path.join(
        pasta_rel, f"relatorio_faltas_{datetime.now().strftime('%Y%m%d_%H%M')}.html"
    )
    with open(relatorio_path, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"\n  🎉 Relatório salvo: {relatorio_path}")
    abrir_relatorio(relatorio_path)
    print("  ✅ CONCLUÍDO!")


# =============================================================================
# 🖥️  MENU PRINCIPAL
# =============================================================================

def reparar_banco_faltas():
    """
    Relê o arquivo Excel de faltas e corrige total_faltas / qtd_colaboradores
    nos registros já gravados no banco, SEM reenviar e-mails.
    """
    print("\n" + "=" * 70)
    print("  🔧 CORRIGIR BANCO — Faltas (sem reenvio de e-mail)")
    print("=" * 70)

    print("  Modo de leitura:")
    print("  1 - Arquivo GERAL (todas as filiais)")
    print("  2 - Arquivos individuais por filial")
    modo = input("  Opção (1/2): ").strip()

    sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))
    try:
        from db_manager import DB  # type: ignore[import-untyped]
    except Exception as e:
        print(f"  ❌ Erro ao acessar banco: {e}")
        return

    padrao = periodo_mensal_atual()
    periodo = input(f"  📅 Mês de referência a corrigir [{padrao}]: ").strip() or padrao

    if modo == "1":
        print("\n  📄 Selecione o arquivo GERAL de faltas:")
        caminho = selecionar_arquivo(
            "Arquivo GERAL de Faltas",
            [("Excel", "*.xlsx *.xltx *.xls"), ("Todos", "*.*")]
        )
        if not caminho:
            print("  ❌ Cancelado.")
            return

        print(f"  🔍 Lendo faltas por filial em '{os.path.basename(caminho)}'...")
        dados = contar_faltas_geral(caminho)
        if not dados:
            print("  ❌ Nenhum dado encontrado no arquivo.")
            return

        corrigidos = 0
        for cod, info in dados.items():
            sigla = info["sigla"]
            ok = DB.atualizar_status_falta(
                sigla=sigla,
                mes=periodo,
                total_faltas=info["total_faltas"],
                qtd_colaboradores=info["qtd_colaboradores"],
                qtd_registros=info["qtd_registros"],
            )
            if ok:
                print(
                    f"  ✅ {sigla:10} → {info['total_faltas']} faltas | "
                    f"{info['qtd_colaboradores']} colab."
                )
                corrigidos += 1
            else:
                print(f"  ⚠️  {sigla:10} → registro não encontrado no banco para {periodo}")

        print(f"\n  📊 {corrigidos} registro(s) corrigido(s) no banco.")

    elif modo == "2":
        print("\n  📂 Selecione a pasta com os arquivos individuais por filial:")
        pasta = selecionar_pasta()
        if not pasta:
            print("  ❌ Cancelado.")
            return

        arquivos = listar_arquivos_pasta(pasta)
        if not arquivos:
            print("  ❌ Nenhum arquivo encontrado na pasta.")
            return

        corrigidos = 0
        for arquivo in arquivos:
            sigla = extrair_sigla_do_arquivo(arquivo, mapa_siglas=MAPA_SIGLA_CODIGO)
            caminho = os.path.join(pasta, arquivo)
            resultado = contar_faltas_excel(caminho, sigla=sigla)
            if resultado:
                ok = DB.atualizar_status_falta(
                    sigla=sigla,
                    mes=periodo,
                    total_faltas=resultado["total_faltas"],
                    qtd_colaboradores=resultado["qtd_colaboradores"],
                    qtd_registros=resultado["qtd_registros"],
                )
                if ok:
                    print(
                        f"  ✅ {sigla:10} → {resultado['total_faltas']} faltas | "
                        f"{resultado['qtd_colaboradores']} colab."
                    )
                    corrigidos += 1
                else:
                    print(f"  ⚠️  {sigla:10} → não encontrado no banco para {periodo}")
            else:
                print(f"  ⚠️  {sigla:10} → erro ao ler arquivo")

        print(f"\n  📊 {corrigidos} registro(s) corrigido(s) no banco.")
    else:
        print("  ❌ Opção inválida.")
        return

    print("  ✅ Corrija concluído! Recarregue o dashboard para ver os dados atualizados.")


def menu_faltas():
    print("\n" + "=" * 70)
    print("  📋 ENVIO DE FALTAS — Selecione o modo")
    print("=" * 70)
    print("  1 - Arquivos individuais por filial (ex: MTZ_Faltas.xlsx)")
    print("  2 - Arquivo GERAL com todas as filiais (ex: Planilha_de_Faltas_GERAL.xltx)")
    print("  3 - Corrigir banco (reprocessa Excel sem reenviar e-mail)")
    print("  0 - Voltar")
    print("=" * 70)

    opcao = input("  Opção: ").strip()
    if opcao == "1":
        executar_envio_faltas_individual()
    elif opcao == "2":
        executar_envio_faltas_geral()
    elif opcao == "3":
        reparar_banco_faltas()
    elif opcao == "0":
        return
    else:
        print("  ❌ Opção inválida.")


if __name__ == "__main__":
    menu_faltas()
