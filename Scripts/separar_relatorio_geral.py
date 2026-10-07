"""
separar_relatorio_geral.py
─────────────────────────────────────────────────────────────────────────────
Separa o Relatorio GERAL (Divergencias ou Faltas) exportado do Protheus em
um arquivo por filial de destino.

Migrado para o repositorio a partir de "Script SALVA ARQUIVO.py", que vivia
fora dele — copiado manualmente em cada pasta mensal/semanal (Data/, e
outras). Existiam 5 copias que haviam divergido em features diferentes sem
nunca serem reconciliadas; este arquivo mescla as duas:

  • Redistribuicao TLV — colaboradores de VENDAS/TELEVENDAS das filiais
    01001001/03009031 sao consolidados em TLV.xlsx, com log de auditoria
    (existia so na linhagem "Semanais").
  • MAPA_DEPTO_SIGLA_CDPA (Utils/filiais.py) — redireciona colaboradores da CDPA lotados em outra
    filial via "Cod. Depto.", usado no Relatorio de Faltas (que nao tem a
    coluna "Desc Moeda 1", usada pelo MAPA_CDPA) (existia so na linhagem
    "Fechamento").

Correcoes aplicadas na migracao (ver Utils/filiais.py deste repositorio,
que e a fonte de verdade usada por envio_semanal.py e envio_faltas.py):
  • Codigo 01001001 e "CDMTZ", nao "MTZ" — "MTZ" e o codigo 01001064.
  • Codigos 01007073 e 01001071 sao "ITA" e "QRE" — "ITB"/"QRA" sao os
    aliases de digitacao que Utils/filiais.py tolera, nao as siglas
    canonicas. Usar ITB/QRA aqui geraria um arquivo cujo nome nao bate
    com o que o mapeamento sigla->e-mail do envio espera.
  • Bug corrigido: a comparacao de "Prioridade 1: TLV" comparava o texto
    de "Desc Moeda 1" ja em minusculas (`desc.lower()`) contra os nomes de
    DEPARTAMENTOS_TLV em maiusculas ("VENDAS", "TELEVENDAS") — a condicao
    nunca era verdadeira. Corrigido para comparar minusculas com minusculas.
  • "DIST" removido do mapeamento: nem "01001041" (copia original) nem
    "03008030" (Utils/filiais.py) correspondem a uma filial real —
    confirmado pelo usuario. Removido dos dois lugares; uma linha com
    qualquer um desses codigos agora cai em "sem_mapeamento" e e salva
    com o codigo numerico, em vez de ser rotulada incorretamente como DIST.

Uso:
  python Scripts\\separar_relatorio_geral.py --arquivo "<caminho do Relatorio_GERAL.xlsx>" --saida "<pasta de saida>"

Ao final, imprime um resumo em JSON entre marcadores e termina com exit
code 0 (sucesso, >=1 arquivo gerado) ou 1 (falha — arquivo nao encontrado,
erro de leitura, excecao nao tratada; mensagem em stderr).

By: LuCa$
─────────────────────────────────────────────────────────────────────────────
"""

import argparse
import json
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

# Utils/ no sys.path ANTES do import local (este script esta em Scripts/)
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "Utils"))

from filiais import (  # type: ignore[import-untyped]  # noqa: E402
    MAPA_SIGLA_CODIGO,
    MAPA_CODIGO_SIGLA,
    MAPA_DEPTO_SIGLA_CDPA,
)

# ─────────────────────────────────────────────────────────────
# EXCECAO TLV (Prioridade 1)
# Colaboradores das filiais abaixo cujo "Desc Moeda 1" contenha
# VENDAS ou TELEVENDAS sao consolidados em TLV.xlsx
# ─────────────────────────────────────────────────────────────
FILIAIS_TLV = {"01001001", "03009031"}
DEPARTAMENTOS_TLV = {"VENDAS", "TELEVENDAS"}
# ─────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────
# EXCECAO CDPA (03016095)
# Colaboradores transferidos de outras filiais aparecem com o
# CNPJ da CDPA. No Relatorio de Divergencias a filial real e
# identificada pela coluna "Desc Moeda 1" (MAPA_CDPA). No
# Relatorio de Faltas, que nao tem essa coluna, e identificada
# por "Cod. Depto." (MAPA_DEPTO_SIGLA_CDPA, em Utils/filiais.py —
# mesma fonte usada por envio_semanal.py / envio_faltas.py).
# Para adicionar ou remover regras de Divergencias, edite MAPA_CDPA;
# as de Faltas ficam em Utils/filiais.py.
# ─────────────────────────────────────────────────────────────
CODIGO_CDPA = "03016095"

MAPA_CDPA = {
    "LOJA 83 ALT ADM":      "ALT",
    "LOJA 83 ALT ENTREGA":  "ALT",
    "LOJA 86 MTB ADM":      "MTB",
    "LOJA 86 MTB ENTREGA":  "MTB",
    "LOJA 89 BL1 ADM":      "BL1",
    "LOJA 89 BL1 ENTREGA":  "BL1",
    "LOJA 90 BL2 ADM":      "BL2",
    "LOJA 90 BL2 ENTREGA":  "BL2",
    "LOJA 93 PRG ADM":      "PRG",
    "LOJA 93 PRG ENTREGA":  "PRG",
    "LOJA 94 CAS ADM":      "CAS",
    "LOJA 94 CAS ENTREGA":  "CAS",
    # Vendedores do CNPJ da CDPA (equivale ao COD.DEPT 10 do Relatorio de Faltas)
    "ATACADO PA VENDAS":    "CDPAVENDAS",
}


def _norm_depto(valor) -> str:
    """Normaliza 'Cod. Depto.' para digitos sem zeros a esquerda
    ('000000067', '67', 67, 67.0 -> '67'), igual ao MAPA_DEPTO_SIGLA_CDPA."""
    texto = str(valor).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    return texto.lstrip("0") or "0"


def _sigla_destino(filial_str, desc_moeda1, cod_depto):
    """Retorna a sigla de destino de uma linha.

    Prioridade 1 — TLV: filiais FILIAIS_TLV + 'Desc Moeda 1' contem
    VENDAS/TELEVENDAS.
    Prioridade 2 — CDPA: tenta primeiro MAPA_DEPTO_SIGLA_CDPA via 'Cod. Depto.'
    (Relatorio de Faltas) e depois MAPA_CDPA via 'Desc Moeda 1' (Relatorio
    de Divergencias) para redirecionar colaboradores transferidos. Linhas
    sem match permanecem em CDPA.
    Prioridade 3 — Mapeamento padrao por codigo de filial.
    """
    desc = str(desc_moeda1).strip().lower()

    # Prioridade 1: TLV
    if filial_str in FILIAIS_TLV:
        if any(dept.lower() in desc for dept in DEPARTAMENTOS_TLV):
            return "TLV"

    # Prioridade 2: CDPA
    if filial_str == CODIGO_CDPA:
        sigla_depto = MAPA_DEPTO_SIGLA_CDPA.get(_norm_depto(cod_depto))
        if sigla_depto is not None:
            return sigla_depto
        desc_original = str(desc_moeda1)
        for chave, sigla in MAPA_CDPA.items():
            if chave in desc_original:
                return sigla
        return "CDPA"

    # Prioridade 3: Mapeamento padrao
    sigla = MAPA_CODIGO_SIGLA.get(filial_str)
    return sigla if sigla is not None else filial_str
# ─────────────────────────────────────────────────────────────


def separar_relatorio(arquivo_entrada: Path, pasta_saida: Path) -> dict:
    """
    Le o Excel GERAL, separa por filial de destino e salva um arquivo por
    filial em pasta_saida. Retorna um dict-resumo (consumido pela CLI para
    montar o JSON de saida). Levanta exceção em caso de erro de leitura.
    """
    print(f"Arquivo encontrado: {arquivo_entrada.name}")

    # 1. Le o arquivo lendo Filial e Cod. Depto. como string para nao perder o zero a esquerda
    df = pd.read_excel(arquivo_entrada, header=1, engine="openpyxl",
                       dtype={"Filial": str, "Cod. Depto.": str})

    # Normaliza: garante 8 digitos com zero a esquerda (ex: "1001048" -> "01001048")
    df["Filial"] = df["Filial"].str.zfill(8)

    # Garante que as colunas existem (podem estar ausentes dependendo do relatorio).
    # Servem so para o roteamento (_sigla_destino); as que o relatorio de origem
    # nao tem (Divergencias nao tem "Cod. Depto."; Faltas nao tem "Desc Moeda 1")
    # sao removidas antes de salvar, para o anexo nao ganhar coluna vazia.
    COL_DESC = "Desc Moeda 1"
    COL_DEPTO = "Cod. Depto."
    colunas_auxiliares = [c for c in (COL_DESC, COL_DEPTO) if c not in df.columns]
    for col in colunas_auxiliares:
        df[col] = ""

    # Resolve o destino de cada linha antes do loop para evitar sobrescrita de arquivos
    # quando colaboradores da CDPA sao mesclados com linhas normais da mesma filial.
    df["_destino"] = df.apply(
        lambda r: _sigla_destino(r["Filial"], r[COL_DESC], r[COL_DEPTO]), axis=1
    )

    # 2. Cria a pasta de saida
    pasta_saida.mkdir(parents=True, exist_ok=True)

    # ─────────────────────────────────────────────────────────────
    # LOG DE AUDITORIA — redistribuicoes para TLV
    # ─────────────────────────────────────────────────────────────
    log_tlv_path = None
    df_tlv = df[df["_destino"] == "TLV"]
    if not df_tlv.empty:
        # Detecta colunas de matricula e nome de forma flexivel
        col_matricula = next(
            (c for c in df.columns if "matr" in c.lower()), None
        )
        col_nome = next(
            (c for c in df.columns if c.lower() in (
                "nome", "nome colaborador", "colaborador")), None
        )

        registros_audit = []
        for _, row in df_tlv.iterrows():
            registros_audit.append({
                "Matricula":               row[col_matricula] if col_matricula else "",
                "Nome":                    row[col_nome] if col_nome else "",
                "Filial Original":         row["Filial"],
                "Departamento Identificado": row[COL_DESC],
                "Motivo": (
                    f"Redistribuicao TLV: filial {row['Filial']} pertence a FILIAIS_TLV "
                    f"e departamento '{row[COL_DESC]}' contem VENDAS/TELEVENDAS"
                ),
            })

        df_audit = pd.DataFrame(registros_audit)
        log_tlv_path = pasta_saida / "log_redistribuicao_TLV.csv"
        df_audit.to_csv(log_tlv_path, index=False, encoding="utf-8-sig")
        print(
            f"\n[TLV] {len(registros_audit)} colaborador(es) redirecionado(s) -> TLV.xlsx")
        print(f"[TLV] Log de auditoria salvo em: {log_tlv_path.name}")
    # ─────────────────────────────────────────────────────────────

    # 3. Identifica siglas sem correspondencia no mapeamento (codigos numericos),
    #    excluindo siglas especiais conhecidas que nao precisam de aviso.
    SIGLAS_ESPECIAIS = {"TLV", "CDPAVENDAS"}
    sem_sigla = [
        s for s in df["_destino"].unique()
        if s not in MAPA_SIGLA_CODIGO and s not in SIGLAS_ESPECIAIS
    ]

    # 4. Percorre cada sigla de destino unica
    arquivos_gerados = []
    for sigla in sorted(df["_destino"].unique()):

        # 5. Filtra as linhas desta sigla e remove a coluna auxiliar
        df_filial = df[df["_destino"] == sigla].drop(
            columns=["_destino", *colunas_auxiliares]).copy()

        # 6. Salva o arquivo Excel
        nome_arquivo = pasta_saida / f"{sigla}.xlsx"
        df_filial.to_excel(nome_arquivo, index=False)

        # 7. Reabre e formata a coluna Filial como TEXTO (preserva o zero a esquerda)
        #    Isso garante que o script de envio compare "01001048" == "01001048"
        wb = load_workbook(nome_arquivo)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
            for cell in row:
                cell.number_format = "@"
                cell.value = str(cell.value).zfill(8)
        wb.save(nome_arquivo)

        print(
            f"OK {sigla:10s}  ({len(df_filial):4d} registros)  ->  {nome_arquivo.name}")
        arquivos_gerados.append({
            "sigla": sigla,
            "registros": int(len(df_filial)),
            "arquivo": nome_arquivo.name,
        })

    # 8. Aviso sobre filiais sem sigla no mapeamento
    if sem_sigla:
        print(
            f"\nAtencao: {len(sem_sigla)} filial(is) nao encontrada(s) no mapeamento.")
        for cod in sem_sigla:
            print(f"  Codigo {cod} -> salvo com nome numerico")

    print(
        f"\nConcluido! {df['_destino'].nunique()} arquivo(s) gerado(s) na pasta '{pasta_saida}'.")

    return {
        "sucesso":         len(arquivos_gerados) > 0,
        "arquivo_entrada": arquivo_entrada.name,
        "pasta_saida":     str(pasta_saida),
        "arquivos_gerados": len(arquivos_gerados),
        "total_registros": int(len(df)),
        "sem_mapeamento":  sem_sigla,
        "log_tlv":         log_tlv_path.name if log_tlv_path else None,
        "por_filial":      arquivos_gerados,
    }


def main():
    parser = argparse.ArgumentParser(
        prog="separar_relatorio_geral.py",
        description="Separa o Relatorio GERAL (Divergencias ou Faltas) do Protheus "
                    "em um arquivo por filial de destino.",
    )
    parser.add_argument("--arquivo", required=True,
                        help="Caminho completo do Excel geral "
                             "(Relatorio_de_Divergencias_GERAL ou Relatorio_de_Faltas_GERAL).")
    parser.add_argument("--saida", required=True,
                        help="Pasta onde os arquivos por filial devem ser salvos.")
    args = parser.parse_args()

    arquivo_entrada = Path(args.arquivo)
    pasta_saida = Path(args.saida)

    if not arquivo_entrada.is_file():
        print(f"Erro: arquivo nao encontrado: {arquivo_entrada}", file=sys.stderr)
        sys.exit(1)

    try:
        resultado = separar_relatorio(arquivo_entrada, pasta_saida)
    except Exception as e:
        print(f"Erro: {e}", file=sys.stderr)
        sys.exit(1)

    print("\n===RESULTADO_AUTO_JSON===")
    print(json.dumps(resultado, ensure_ascii=False))
    print("===FIM_RESULTADO_AUTO_JSON===")
    sys.exit(0 if resultado["sucesso"] else 1)


if __name__ == "__main__":
    main()
