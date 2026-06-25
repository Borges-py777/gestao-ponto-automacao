"""
utils.py
─────────────────────────────────────────────────────────────────────────────
Funções compartilhadas entre envio_semanal.py e envio_trimestral.py
Castrillon Autopeças  |  By: LuCa$
─────────────────────────────────────────────────────────────────────────────
Melhorias aplicadas:
  • Credenciais via variáveis de ambiente (.env) — senha removida do código
  • Gravação atômica do histórico JSON (sem risco de corrupção)
  • Reconexão SMTP automática dentro do loop de lote
  • webbrowser.open() no lugar de os.startfile() (cross-platform)
  • Múltiplos destinatários por filial (separados por ; no mapeamento)
  • Loop de lote centralizado: executar_lote_envios()
  • Extração de sigla totalmente automática: valida contra MAPA_SIGLA_CODIGO, sem interação
  • E-mail enviado como multipart/alternative (plain + HTML)
  • Arquivo de configuração externo via .env (python-dotenv)
─────────────────────────────────────────────────────────────────────────────
"""

import smtplib
import os
import re
import base64
import json
import csv
import glob as _glob
import subprocess
import sys
import tempfile
import time
import webbrowser
from collections import Counter
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email.mime.image import MIMEImage
from email import encoders
from tkinter import Tk, filedialog
from datetime import datetime, timedelta

# ── Caminhos base (precisam vir antes do load_dotenv) ────────────────────
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))   # …/Utils/
ROOT_DIR = os.path.dirname(SCRIPT_DIR)                   # raiz do projeto

# ── python-dotenv (opcional mas recomendado) ──────────────────────────────
try:
    from dotenv import load_dotenv
    # Tenta carregar o .env em ordem de prioridade
    _candidatos = [
        # pasta principal do projeto
        os.path.join(ROOT_DIR, "gestao_ponto", ".env"),
        # mesmo diretório do utils.py
        os.path.join(SCRIPT_DIR, ".env"),
        os.path.join(ROOT_DIR, ".env"),               # raiz do projeto
        os.path.join(os.getcwd(), ".env"),            # diretório de execução
    ]
    _env_carregado = False
    for _env_path in _candidatos:
        if os.path.exists(_env_path):
            load_dotenv(_env_path, override=True)
            _env_carregado = True
            break
    if not _env_carregado:
        print(f"  ⚠️  Arquivo .env não encontrado. Caminhos tentados:")
        for p in _candidatos:
            print(f"     {p}")
except ImportError:
    pass   # sem dotenv: usa os.environ normalmente


# =============================================================================
# ⚙️  CONFIGURAÇÕES GLOBAIS — lidas do ambiente (.env ou variáveis do SO)
# =============================================================================
# Crie um arquivo .env na mesma pasta com o conteúdo:
#   SMTP_REMETENTE=ponto@castrillon.com.br
#   SMTP_SENHA=sua_senha_de_app_aqui
#   SMTP_HOST=smtp.gmail.com
#   SMTP_PORT=465
#   NOME_EMPRESA=Castrillon
#   DIAS_LIMITE_REENVIO=3
#   MAX_TENTATIVAS=2

REMETENTE = os.getenv("SMTP_REMETENTE", "ponto@castrillon.com.br")
SENHA = os.getenv("SMTP_SENHA", "")           # NUNCA coloque a senha aqui
SMTP_HOST = os.getenv("SMTP_HOST",    "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "465"))
NOME_EMPRESA = os.getenv("NOME_EMPRESA", "Castrillon")

HISTORICO_PATH = os.path.join(ROOT_DIR, "Data",   "historico_envios.json")
LOG_PATH = os.path.join(ROOT_DIR, "Projeto", "log_erros.txt")
CAMINHO_LOGO = os.path.join(ROOT_DIR, "Assets", "logo.png")

DIAS_LIMITE_REENVIO = int(os.getenv("DIAS_LIMITE_REENVIO", "3"))
MAX_TENTATIVAS = int(os.getenv("MAX_TENTATIVAS",      "2"))
RESPONSAVEL    = os.getenv("RESPONSAVEL", "")


def _checar_senha():
    """Avisa se a senha SMTP não foi configurada no .env."""
    if not SENHA:
        print("\n  ⚠️  AVISO: variável SMTP_SENHA não encontrada no ambiente.")
        print("     Crie um arquivo .env com SMTP_SENHA=sua_senha_de_app")
        print("     Veja o README.md para instruções.\n")


# =============================================================================
# 📝 LOG
# =============================================================================

def registrar_log(mensagem: str):
    """Grava erros em log com timestamp."""
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {mensagem}\n")


# =============================================================================
# 🖼️  LOGO
# =============================================================================

def logo_para_base64(caminho: str = CAMINHO_LOGO) -> str | None:
    locais = [caminho, os.path.join(
        ROOT_DIR, "Assets", "logo.png"), os.path.join(os.getcwd(), "logo.png")]
    for local in locais:
        if os.path.exists(local):
            try:
                with open(local, "rb") as f:
                    dados = f.read()
                mime = "image/png" if local.lower().endswith(".png") else "image/jpeg"
                return f"data:{mime};base64,{base64.b64encode(dados).decode('utf-8')}"
            except Exception as e:
                registrar_log(f"Erro ao carregar logo: {e}")
    return None


def carregar_logo_b64() -> str:
    nomes = ["logo.png", "Logo.png", "LOGO.png",
             "logo_castrillon.png", "castrillon_logo.png"]
    for nome in nomes:
        caminho = os.path.join(ROOT_DIR, "Assets", nome)
        if os.path.isfile(caminho):
            with open(caminho, "rb") as f:
                return base64.b64encode(f.read()).decode("utf-8")
    encontrados = _glob.glob(os.path.join(ROOT_DIR, "Assets", "*.png"))
    if encontrados:
        with open(encontrados[0], "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")
    return ""


# =============================================================================
# 📁 INTERFACE TKINTER
# =============================================================================

def selecionar_pasta() -> str:
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    pasta = filedialog.askdirectory(
        title="📂 Selecione a pasta com os arquivos")
    root.destroy()
    return pasta


def selecionar_arquivo(titulo: str, tipos: list) -> str:
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    caminho = filedialog.askopenfilename(title=titulo, filetypes=tipos)
    root.destroy()
    return caminho


# =============================================================================
# 📄 MAPEAMENTO E ARQUIVOS
# =============================================================================

def ler_mapeamento_emails(caminho_txt: str) -> dict:
    """
    Lê mapeamento SIGLA → e-mail(s) de TXT (SIGLA:email) ou CSV (sigla,email).
    Suporta múltiplos destinatários separados por ';':
      MTZ:gerente@cas.com.br;dp@cas.com.br
    Retorna dict: { "MTZ": ["gerente@cas.com.br", "dp@cas.com.br"], ... }
    """
    mapeamento = {}
    extensao = os.path.splitext(caminho_txt)[1].lower()

    def _parse_emails(raw: str) -> list:
        return [e.strip() for e in raw.split(";") if e.strip()]

    try:
        with open(caminho_txt, "r", encoding="utf-8") as f:
            if extensao == ".csv":
                reader = csv.reader(f)
                for row in reader:
                    if len(row) >= 2:
                        sigla = row[0].strip().upper()
                        emails = _parse_emails(row[1])
                        if emails:
                            mapeamento[sigla] = emails
            else:
                for linha in f:
                    linha = linha.strip()
                    if linha and ":" in linha:
                        sigla, resto = linha.split(":", 1)
                        emails = _parse_emails(resto)
                        if emails:
                            mapeamento[sigla.strip().upper()] = emails
    except Exception as e:
        print(f"❌ Erro leitura mapeamento: {e}")
        registrar_log(f"Erro ler_mapeamento_emails: {e}")
    return mapeamento


def extrair_sigla_do_arquivo(nome_arquivo: str, interativo: bool = False,
                             mapa_siglas: dict | None = None) -> str:
    """
    Extrai a sigla da filial do nome do arquivo de forma totalmente automática.

    Estratégia (sem interação manual):
      1. Limpa o nome e separa em partes com letras.
      2. Se só há uma parte, retorna ela.
      3. Se há ambiguidade, valida cada candidata contra mapa_siglas (se fornecido):
         - Retorna a primeira candidata que estiver no mapa.
      4. Sem mapa ou sem match no mapa, retorna a primeira palavra com letras
         (padrão mais confiável: nomes como "MTZ Semana20.xlsx" → "MTZ").
      5. Se nenhuma parte for encontrada, retorna string vazia.

    O parâmetro `interativo` é mantido por compatibilidade mas ignorado —
    o modo automático é sempre usado para não travar envios em lote.
    """
    nome = os.path.splitext(nome_arquivo)[0].strip().upper()
    nome = re.sub(r"[_\-.]+", " ", nome)
    # Apenas partes que contenham ao menos uma letra
    partes = [re.sub(r"[^A-Z0-9]", "", p)
              for p in nome.split() if re.search(r"[A-Z]", p)]
    partes = [p for p in partes if p]  # remove vazios após limpeza

    if not partes:
        return ""

    if len(partes) == 1:
        return partes[0]

    # Com mapa disponível: testa cada candidata em ordem e retorna a primeira que bater
    if mapa_siglas:
        for candidata in partes:
            if candidata in mapa_siglas:
                return candidata

    # Sem mapa ou nenhuma candidata no mapa: assume a última palavra com letras
    # (padrão de nomenclatura: "Planilha de Faltas ADM" → sigla é a última parte)
    return partes[-1]


def listar_arquivos_pasta(pasta: str) -> list:
    arquivos = []
    try:
        for arquivo in os.listdir(pasta):
            if arquivo.lower().endswith((".pdf", ".xlsx", ".xls", ".xltx")):
                arquivos.append(arquivo)
    except Exception as e:
        print(f"❌ Erro ao listar pasta: {e}")
    return sorted(arquivos)


# =============================================================================
# 📧 ENVIO DE E-MAIL — HTML + texto puro (multipart/alternative)
# =============================================================================

def _corpo_html(corpo_plain: str, assunto: str, logo_cid: str | None = None) -> str:
    """
    Converte corpo texto puro em HTML simples estilizado.
    logo_cid: Content-ID da logo anexada via MIME (ex: 'logo_castrillon').
              Se fornecido, usa cid: no src — compatível com todos os clientes de e-mail.
              Se None, exibe apenas o nome da empresa em texto.
    """
    paragrafos = "".join(
        f"<p style='margin:0 0 12px 0;'>{linha}</p>" if linha.strip() else "<br>"
        for linha in corpo_plain.splitlines()
    )
    logo_tag = (
        f'<img src="cid:{logo_cid}" style="height:60px;margin-bottom:16px;" alt="{NOME_EMPRESA}">'
        if logo_cid else f'<strong style="font-size:18px;color:#1e3a8a;">{NOME_EMPRESA}</strong>'
    )
    return f"""<!DOCTYPE html>
<html lang="pt-br"><head><meta charset="UTF-8"></head>
<body style="font-family:Arial,sans-serif;background:#f8fafc;padding:30px;">
<div style="max-width:600px;margin:0 auto;background:white;border-radius:12px;
     padding:32px;box-shadow:0 4px 16px rgba(0,0,0,.08);">
  <div style="text-align:center;margin-bottom:24px;border-bottom:2px solid #e2e8f0;padding-bottom:16px;">
    {logo_tag}
  </div>
  <div style="font-size:15px;line-height:1.7;color:#374151;">
    {paragrafos}
  </div>
  <div style="margin-top:24px;padding-top:16px;border-top:1px solid #e2e8f0;
       font-size:12px;color:#94a3b8;text-align:center;">
    {NOME_EMPRESA} · Departamento de Pessoal
  </div>
</div>
</body></html>"""


def enviar_email(
    destinatarios,          # str ou list[str]
    caminho_arquivo: str,
    assunto: str,
    corpo: str,
    nome_arquivo: str,
    servidor_smtp=None,
    cc: list | None = None,
):
    """
    Envia e-mail com anexo como multipart/alternative (plain + HTML).
    A logo é anexada como parte MIME com Content-ID (CID) e referenciada
    no HTML via cid: — compatível com Gmail, Outlook e demais clientes.
    Aceita destinatario único (str) ou lista de destinatários.
    servidor_smtp: conexão reutilizável; se None, abre uma nova.
    """
    if isinstance(destinatarios, str):
        destinatarios = [destinatarios]
    cc = cc or []

    msg = MIMEMultipart("mixed")
    msg["From"] = REMETENTE
    msg["To"] = ", ".join(destinatarios)
    msg["Subject"] = assunto
    if cc:
        msg["Cc"] = ", ".join(cc)

    # ── Logo via CID (inline attachment) ────────────────────────────────────
    # Lê o arquivo de imagem diretamente; não usa base64 inline no src.
    LOGO_CID = "logo_castrillon"
    logo_dados = None
    logo_mime = "image/png"
    locais_logo = [
        CAMINHO_LOGO,
        os.path.join(ROOT_DIR, "Assets", "logo.png"),
        os.path.join(os.getcwd(), "logo.png"),
    ]
    for local in locais_logo:
        if os.path.exists(local):
            try:
                with open(local, "rb") as f:
                    logo_dados = f.read()
                logo_mime = "image/png" if local.lower().endswith(".png") else "image/jpeg"
                break
            except Exception as e:
                registrar_log(f"Erro ao carregar logo para CID: {e}")

    # ── Parte alternativa: plain + HTML (com referência cid: se logo OK) ────
    cid_para_html = LOGO_CID if logo_dados else None
    alternativa = MIMEMultipart("alternative")
    alternativa.attach(MIMEText(corpo, "plain", "utf-8"))
    alternativa.attach(MIMEText(_corpo_html(corpo, assunto, logo_cid=cid_para_html), "html", "utf-8"))
    msg.attach(alternativa)

    # ── Anexa a logo como parte MIME relacionada ─────────────────────────────
    if logo_dados:
        tipo_principal, subtipo = logo_mime.split("/")
        img_part = MIMEImage(logo_dados, _subtype=subtipo)
        img_part.add_header("Content-ID", f"<{LOGO_CID}>")
        img_part.add_header("Content-Disposition", "inline", filename="logo.png")
        msg.attach(img_part)

    # ── Anexo principal (relatório) ──────────────────────────────────────────
    with open(caminho_arquivo, "rb") as f:
        parte = MIMEBase("application", "octet-stream")
        parte.set_payload(f.read())
    encoders.encode_base64(parte)
    parte.add_header("Content-Disposition",
                     f'attachment; filename="{nome_arquivo}"')
    msg.attach(parte)

    todos_destinos = destinatarios + cc

    if servidor_smtp:
        servidor_smtp.sendmail(REMETENTE, todos_destinos, msg.as_string())
    else:
        with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as server:
            server.login(REMETENTE, SENHA)
            server.sendmail(REMETENTE, todos_destinos, msg.as_string())


def conectar_smtp():
    """Abre e retorna uma conexão SMTP_SSL autenticada."""
    _checar_senha()
    servidor = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT)
    servidor.login(REMETENTE, SENHA)
    return servidor


def _reconectar_smtp(servidor_atual):
    """Tenta reconectar ao SMTP se a conexão tiver caído."""
    try:
        servidor_atual.noop()
        return servidor_atual        # conexão ainda viva
    except Exception:
        pass
    try:
        servidor_atual.quit()
    except Exception:
        pass
    print("  🔄 Reconectando ao SMTP...")
    nova = conectar_smtp()
    print("  ✅ Reconectado.")
    return nova


# =============================================================================
# 📦 LOOP DE LOTE CENTRALIZADO
# =============================================================================

def executar_lote_envios(
    envios: list,
    pasta: str,
    base_assunto: str,
    corpo: str,
    periodo: str,
    tipo: str,              # "semanal" ou "faltas"
) -> tuple[list, int, int]:
    """
    Executa o loop de envio para uma lista de envios.
    Reconecta automaticamente se a conexão SMTP cair.

    Retorna: (envios_relatorio, enviados_ok, erros_qtd)
    """
    enviados_ok = 0
    erros_qtd = 0
    envios_relatorio = []

    servidor = None
    try:
        servidor = conectar_smtp()
        print("  ✅ Conexão SMTP estabelecida.")
    except Exception as e:
        print(f"  ❌ Falha na conexão SMTP: {e}")
        registrar_log(f"Falha conexão SMTP ({tipo}): {e}")
        return [], 0, len(envios)

    for i, envio in enumerate(envios, 1):
        destinatarios = envio.get("emails", [envio.get("email", "")])
        caminho_arquivo = os.path.join(pasta, envio["arquivo"])
        assunto_final = (
            base_assunto
            .replace("{sigla}", envio["sigla"])
            .replace("{periodo}", periodo)
        )
        corpo_final = corpo.replace("{sigla}", envio["sigla"])
        sucesso = False
        ultimo_erro = ""

        for tentativa in range(1, MAX_TENTATIVAS + 1):
            try:
                servidor = _reconectar_smtp(servidor)
                enviar_email(
                    destinatarios=destinatarios,
                    caminho_arquivo=caminho_arquivo,
                    assunto=assunto_final,
                    corpo=corpo_final,
                    nome_arquivo=envio["arquivo"],
                    servidor_smtp=servidor,
                )
                sucesso = True
                break
            except Exception as e:
                ultimo_erro = str(e)
                registrar_log(
                    f"Tentativa {tentativa} falhou — {envio['sigla']}: {e}")
                if tentativa < MAX_TENTATIVAS:
                    print(
                        f"  ⚠️  Tentativa {tentativa} falhou, aguardando 3s...")
                    time.sleep(3)
                    try:
                        servidor = conectar_smtp()
                    except Exception:
                        pass

        # Monta registro base (campos comuns)
        registro_base = {
            "arquivo":            envio["arquivo"],
            "sigla":              envio["sigla"],
            "email":              ", ".join(destinatarios),
            "data_envio":         datetime.now().strftime("%Y-%m-%d %H:%M"),
            "respondeu":          False,
            "data_resposta":      None,
            "ajustado":           False,
            "data_ajuste":        None,
            "periodo_referencia": periodo,
            "tipo_envio":         tipo,
            # campos semanal
            "qtd_divergencias":   envio.get("qtd_divergencias"),
            "aba_lida":           envio.get("aba_lida", ""),
            "por_tipo":           envio.get("por_tipo", {}),
            # campos faltas
            "total_faltas":       envio.get("total_faltas"),
            "qtd_colaboradores":  envio.get("qtd_colaboradores"),
            "qtd_registros":      envio.get("qtd_registros"),
            # campos trimestral
            "total_colaboradores":   envio.get("total_colaboradores"),
            "saldo_positivo_horas":  envio.get("saldo_positivo_horas"),
            "saldo_negativo_horas":  envio.get("saldo_negativo_horas"),
            "horas_a_pagar":         envio.get("horas_a_pagar"),
            "horas_a_descontar":     envio.get("horas_a_descontar"),
            "pendencias_aprovacao":  envio.get("pendencias_aprovacao"),
            "observacao_trimestral": envio.get("observacao_trimestral", ""),
        }

        if sucesso:
            enviados_ok += 1
            print(
                f"  ✅ [{i}/{len(envios)}] {envio['sigla']} → {', '.join(destinatarios)}")
            envios_relatorio.append({
                **registro_base,
                "status_envio": "Sucesso",
                "status_final": "Aguardando Resposta",
                "tentativas":   1,
                "erro":         "",
            })
        else:
            erros_qtd += 1
            registrar_log(
                f"Erro envio {tipo} {envio['sigla']} → {', '.join(destinatarios)}: {ultimo_erro}")
            print(
                f"  ❌ [{i}/{len(envios)}] Erro {envio['sigla']}: {ultimo_erro[:80]}")
            envios_relatorio.append({
                **registro_base,
                "status_envio": "Erro",
                "status_final": "Erro",
                "erro":         ultimo_erro[:200],
                "tentativas":   MAX_TENTATIVAS,
            })

    try:
        servidor.quit()
    except Exception:
        pass

    return envios_relatorio, enviados_ok, erros_qtd


# =============================================================================
# 💾 HISTÓRICO — leitura, gravação atômica, exportação
# =============================================================================

def carregar_historico() -> list:
    """Carrega histórico completo do banco SQLite."""
    try:
        from db_manager import DB  # type: ignore[import-untyped]
        divs = DB.consultar_divergencias()
        fals = DB.consultar_faltas()
        for d in divs:
            d.setdefault("tipo_envio", "semanal")
        for f in fals:
            f.setdefault("tipo_envio", "faltas")
        return divs + fals
    except Exception as e:
        registrar_log(f"Erro ao carregar histórico do banco: {e}")
        return []


def salvar_historico(novos_registros: list):
    """
    Salva envios no banco SQLite.
    Separa automaticamente divergências de faltas pelo campo tipo_envio.
    """
    if not novos_registros:
        return
    try:
        from db_manager import DB  # type: ignore[import-untyped]
        divergencias = [r for r in novos_registros
                        if r.get("tipo_envio", "semanal") in ("semanal", "divergencias")]
        faltas       = [r for r in novos_registros
                        if r.get("tipo_envio") == "faltas"]
        if divergencias:
            DB.salvar_divergencias(divergencias)
        if faltas:
            DB.salvar_faltas(faltas)
    except Exception as e:
        registrar_log(f"Erro ao salvar no banco: {e}")
        raise


def atualizar_registro_historico(idx: int, campos: dict):
    """
    Atualiza status de um registro no banco pelo índice lógico.
    Mantém assinatura compatível com atualizar_status_filiais.
    """
    try:
        from db_manager import DB  # type: ignore[import-untyped]
        mes   = campos.get("periodo_referencia") or campos.get("data_envio", "")[:7]
        sigla = campos.get("sigla", "")
        tipo  = campos.get("tipo_envio", "semanal")
        campos_db = {k: v for k, v in campos.items()
                     if k in ("status_final", "respondeu", "ajustado",
                               "data_resposta", "data_ajuste", "observacoes")}
        if campos_db:
            if tipo == "faltas":
                DB.atualizar_status_falta(sigla=sigla, mes=mes, **campos_db)
            else:
                DB.atualizar_status_divergencia(sigla=sigla, mes=mes, **campos_db)
    except Exception as e:
        registrar_log(f"Erro ao atualizar registro no banco: {e}")


def exportar_historico_csv(script_dir: str = SCRIPT_DIR):
    """Exporta todo o histórico para CSV."""
    historico = carregar_historico()
    if not historico:
        print("❌ Nenhum histórico para exportar.")
        return

    campos_semanal = [
        "data_envio", "sigla", "email", "arquivo", "tipo_envio",
        "status_envio", "status_final", "respondeu", "data_resposta",
        "ajustado", "data_ajuste", "tentativas", "erro", "periodo_referencia",
        "qtd_divergencias", "aba_lida",
    ]
    campos_trimestral = [
        "total_colaboradores", "saldo_positivo_horas", "saldo_negativo_horas",
        "horas_a_pagar", "horas_a_descontar", "pendencias_aprovacao",
        "observacao_trimestral",
    ]
    campos = campos_semanal + campos_trimestral

    caminho_csv = os.path.join(
        script_dir, f"historico_{datetime.now().strftime('%Y%m%d_%H%M')}.csv")
    with open(caminho_csv, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=campos, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(historico)

    print(f"✅ CSV exportado: {caminho_csv}")


# =============================================================================
# ⚠️  ALERTAS DE PRAZO
# =============================================================================

def alertas_pendentes() -> list:
    historico = carregar_historico()
    limite = datetime.now() - timedelta(days=DIAS_LIMITE_REENVIO)
    vencidos = []
    for h in historico:
        if h.get("status_final") in ("Aguardando Resposta", "Aguardando Ajuste"):
            try:
                data = datetime.strptime(h["data_envio"], "%Y-%m-%d %H:%M")
                if data < limite:
                    vencidos.append(h)
            except Exception:
                pass
    return vencidos


# =============================================================================
# 📊 RESUMO GERAL (terminal)
# =============================================================================

def resumo_geral():
    historico = carregar_historico()
    if not historico:
        print("\n❌ Nenhum histórico encontrado.")
        return

    total = len(historico)
    enviados = len(
        [h for h in historico if h.get("status_envio") == "Sucesso"])
    respondidos = len([h for h in historico if h.get("respondeu")])
    ajustados = len([h for h in historico if h.get("ajustado")])
    concluidos = len(
        [h for h in historico if h.get("status_final") == "Concluído"])
    erros = len([h for h in historico if h.get("status_envio") == "Erro"])
    pend_resp = len([h for h in historico if h.get(
        "status_final") == "Aguardando Resposta"])
    pend_ajst = len([h for h in historico if h.get(
        "status_final") == "Aguardando Ajuste"])

    taxa_resp = (respondidos / enviados * 100) if enviados else 0
    taxa_conc = (concluidos / enviados * 100) if enviados else 0

    divs_vals = [h["qtd_divergencias"]
                 for h in historico if h.get("qtd_divergencias") is not None]
    total_divs = sum(divs_vals) if divs_vals else 0
    media_divs = total_divs / len(divs_vals) if divs_vals else 0

    semanais = [h for h in historico if h.get("tipo_envio") == "semanal"]
    trimestrais = [h for h in historico if h.get("tipo_envio") == "trimestral"]
    sem_tipo = [h for h in historico if not h.get("tipo_envio")]

    vencidos = alertas_pendentes()

    print("\n" + "=" * 70)
    print("                       📊 RESUMO GERAL")
    print("=" * 70)
    print(f"  Total de registros       : {total}")
    print(f"  Enviados com sucesso     : {enviados}")
    print(f"  Com erro no envio        : {erros}")
    print(f"  Respondidos              : {respondidos}")
    print(f"  Ajustados                : {ajustados}")
    print(f"  Concluídos               : {concluidos}")
    print(f"  Pendentes de resposta    : {pend_resp}")
    print(f"  Pendentes de ajuste      : {pend_ajst}")
    print(f"  ⚠️  Com prazo vencido     : {len(vencidos)}")
    print(f"  Taxa de resposta         : {taxa_resp:.1f}%")
    print(f"  Taxa de conclusão        : {taxa_conc:.1f}%")
    if divs_vals:
        print(f"  Total de divergências    : {total_divs}")
        print(f"  Média por filial         : {media_divs:.1f}")
    print("─" * 70)
    print(f"  📅 Envios Semanais       : {len(semanais)}")
    print(f"  📆 Envios Trimestrais    : {len(trimestrais)}")
    if sem_tipo:
        print(
            f"  (sem classificação)      : {len(sem_tipo)}  ← registros antigos")
    print("=" * 70)

    if vencidos:
        print(
            f"\n⚠️  Filiais sem resposta há mais de {DIAS_LIMITE_REENVIO} dias:")
        for v in vencidos:
            print(
                f"   - {v['sigla']} | {v['status_final']} | enviado em {v['data_envio']}")


# =============================================================================
# 📌 ATUALIZAR STATUS (terminal)
# =============================================================================

def atualizar_status_filiais():
    historico = carregar_historico()
    if not historico:
        print("\n❌ Nenhum histórico encontrado.")
        return

    print("\n" + "=" * 70)
    print("              📌 ATUALIZAÇÃO DE STATUS DAS FILIAIS")
    print("=" * 70)
    print("Filtrar por:  1 - Todos   2 - Aguardando Resposta   3 - Aguardando Ajuste")
    filtro = input("Filtro (Enter = Todos): ").strip()
    filtros_map = {"2": "Aguardando Resposta", "3": "Aguardando Ajuste"}
    status_filtro = filtros_map.get(filtro)

    lista = [
        (idx, item) for idx, item in enumerate(historico)
        if not status_filtro or item.get("status_final") == status_filtro
    ]

    if not lista:
        print("❌ Nenhum registro encontrado com esse filtro.")
        return

    for num, (_, item) in enumerate(lista, 1):
        divs = item.get("qtd_divergencias")
        divs_txt = f"  [{divs} div.]" if divs is not None else ""
        tipo_txt = f"  [{item.get('tipo_envio', '?')}]"
        print(
            f"  {num:>3}. {item.get('sigla', '?'):10} "
            f"| {item.get('status_final', '?'):22} "
            f"| {item.get('data_envio', '?')}"
            f"{divs_txt}{tipo_txt}"
        )

    print("\nNúmero do registro para atualizar (0 para cancelar): ", end="")
    try:
        escolha = int(input().strip())
    except ValueError:
        print("❌ Entrada inválida.")
        return

    if escolha == 0:
        print("⚠️  Cancelado.")
        return

    if not 1 <= escolha <= len(lista):
        print("❌ Número inválido.")
        return

    idx_real, item = lista[escolha - 1]

    print(f"\n{'─'*70}")
    print(f"  Filial  : {item.get('sigla')}")
    print(f"  E-mail  : {item.get('email')}")
    print(f"  Arquivo : {item.get('arquivo')}")
    print(f"  Enviado : {item.get('data_envio')}")
    print(f"  Status  : {item.get('status_final')}")
    print(f"  Tipo    : {item.get('tipo_envio', '?')}")

    resposta = input("A filial/setor respondeu? (s/n): ").strip().lower()
    if resposta == "s":
        item["respondeu"] = True
        item["data_resposta"] = datetime.now().strftime("%Y-%m-%d %H:%M")
        item["status_final"] = "Respondido"

        ajuste = input("Já foi ajustado/aprovado? (s/n): ").strip().lower()
        if ajuste == "s":
            item["ajustado"] = True
            item["data_ajuste"] = datetime.now().strftime("%Y-%m-%d %H:%M")
            item["status_final"] = "Concluído"
        else:
            item["ajustado"] = False
            item["data_ajuste"] = None
            item["status_final"] = "Aguardando Ajuste"
    else:
        item["respondeu"] = False
        item["data_resposta"] = None
        item["ajustado"] = False
        item["data_ajuste"] = None
        item["status_final"] = "Aguardando Resposta"

    # ── Atualiza direto no banco via atualizar_registro_historico ───────────
    atualizar_registro_historico(idx_real, item)
    print("✅ Status atualizado com sucesso!")


# =============================================================================
# 🌐 ABRIR DASHBOARD STREAMLIT (cross-platform)
# =============================================================================

def abrir_dashboard(nome_arquivo: str, porta: int, titulo: str):
    dashboard_py = os.path.join(ROOT_DIR, "Dashboards", nome_arquivo)

    if not os.path.exists(dashboard_py):
        print(f"\n❌ Arquivo não encontrado: {dashboard_py}")
        return

    try:
        subprocess.run(
            [sys.executable, "-m", "streamlit", "--version"],
            capture_output=True, check=True
        )
    except subprocess.CalledProcessError:
        print("\n❌ Streamlit não instalado. Execute: pip install streamlit")
        return

    import socket
    try:
        ip_local = socket.gethostbyname(socket.gethostname())
    except Exception:
        ip_local = "SEU-IP"

    print(f"\n🚀 Iniciando {titulo}...")
    print(f"   Local:  http://localhost:{porta}")
    print(f"   Rede:   http://{ip_local}:{porta}  ← envie este link para os gestores")
    print("   Para encerrar, pressione CTRL+C no terminal.\n")

    try:
        subprocess.Popen(
            [sys.executable, "-m", "streamlit", "run", dashboard_py,
             "--server.port", str(porta),
             "--server.address", "0.0.0.0",
             "--server.headless", "true"],
            cwd=os.path.join(ROOT_DIR, "Dashboards")
        )
        print("✅ Dashboard iniciado! Verifique o navegador.")
    except Exception as e:
        print(f"❌ Erro ao iniciar Streamlit: {e}")
        registrar_log(f"Erro abrir_dashboard({nome_arquivo}): {e}")


def abrir_relatorio(caminho: str):
    """Abre relatório HTML no navegador padrão (funciona em Windows, Linux e macOS)."""
    try:
        webbrowser.open(f"file:///{os.path.abspath(caminho)}")
    except Exception as e:
        print(f"  ⚠️  Não foi possível abrir o relatório automaticamente: {e}")
        print(f"  Abra manualmente: {caminho}")


# =============================================================================
# 🗓️  HELPERS DE DATA / PERÍODO
# =============================================================================

def periodo_semanal_atual() -> str:
    return datetime.now().strftime("%Y-W%V")


def periodo_mensal_atual() -> str:
    return datetime.now().strftime("%Y-%m")


def periodo_trimestral_atual() -> str:
    mes = datetime.now().month
    trimestre = (mes - 1) // 3 + 1
    return f"{datetime.now().year}-T{trimestre}"
