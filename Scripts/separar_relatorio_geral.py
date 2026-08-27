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
  • MAPA_CDPA_DEPTO — redireciona colaboradores da CDPA lotados em outra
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

# ─────────────────────────────────────────────────────────────
# EXCECAO TLV (Prioridade 1)
# Colaboradores das filiais abaixo cujo "Desc Moeda 1" contenha
# VENDAS ou TELEVENDAS sao consolidados em TLV.xlsx
# ─────────────────────────────────────────────────────────────
FILIAIS_TLV = {"01001001", "03009031"}
DEPARTAMENTOS_TLV = {"VENDAS", "TELEVENDAS"}
# ─────────────────────────────────────────────────────────────

# Mapeamento: sigla -> codigo da filial
MAPA_SIGLA_CODIGO = {
    "ABA": "01001048", "ACL": "01008100", "ADA": "04017001", "AFL": "01001010",
    "AGL": "01006065", "AGR": "03009032", "AGUIPAR": "04012034", "ALT": "01008083",
    "ANA": "01006049", "APA": "01006050", "ARA": "03015074", "ARI": "01005024",
    "BAL": "01008078", "BAR": "01006077", "BCB": "01008084", "BGA": "01001013",
    "BL1": "01008089", "BL2": "01008090", "CAC": "01001037", "CAR": "01001019",
    "CAS": "01008094", "CAT": "01006040", "CCL": "01005039", "CDPA": "03016095",
    "CNP": "01001014", "CNR": "01001072", "CNZ": "01001102", "COL": "01001058",
    "COM": "03009031", "CON": "01001053", "COX": "01001015", "CPA": "01001035",
    "CRI": "01006061", "CVE": "01001016", "D&D": "04014001",
    "DLR": "02007029", "DTO": "01001018", "FOR": "01006055", "FS1": "01006075",
    "FS2": "01006076", "GN2": "01006043", "GN3": "01006047", "GN4": "01006054",
    "GNA": "01006027", "GOA": "01006060", "GUA": "01001009", "GUR": "01008088",
    "IMP": "01008079", "ITA": "01007073", "ITU": "01006042", "JAR": "01005059",
    "JAT": "01006038", "JIP": "01005023", "JIP2": "01005066", "JNA": "01001057",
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
    "TNA": "01008081", "VGA": "01001005", "VIL": "01005025", "AGUIA": "04010032",
}

# Inverte o mapa: codigo (como inteiro) -> sigla
MAPA_CODIGO_SIGLA = {int(cod): sigla for sigla,
                     cod in MAPA_SIGLA_CODIGO.items()}

# ─────────────────────────────────────────────────────────────
# EXCECAO CDPA (03016095)
# Colaboradores transferidos de outras filiais aparecem com o
# CNPJ da CDPA. No Relatorio de Divergencias a filial real e
# identificada pela coluna "Desc Moeda 1" (MAPA_CDPA). No
# Relatorio de Faltas, que nao tem essa coluna, e identificada
# por "Cod. Depto." (MAPA_CDPA_DEPTO).
# Para adicionar ou remover regras, edite apenas os dois mapas abaixo.
# ─────────────────────────────────────────────────────────────
CODIGO_CDPA = "03016095"

MAPA_CDPA = {
    "LOJA 83 ALT ADM":      "ALT",
    "LOJA 83 ALT ENTREGA":  "ALT",
    "LOJA 86 MTB ADM":      "MTB",
    "LOJA 89 BL1 ADM":      "BL1",
    "LOJA 89 BL1 ENTREGA":  "BL1",
    "LOJA 90 BL2 ADM":      "BL2",
    "LOJA 93 PRG ENTREGA":  "PRG",
    "LOJA 94 CAS ADM":      "CAS",
    "LOJA 94 CAS ENTREGA":  "CAS",
}

MAPA_CDPA_DEPTO = {
    "000000064": "ALT",
    "000000065": "MTB",
    "000000066": "BL1",
    "000000067": "BL2",
    "000000068": "CAS",
    "000000069": "PRG",
}


def _sigla_destino(filial_str, desc_moeda1, cod_depto):
    """Retorna a sigla de destino de uma linha.

    Prioridade 1 — TLV: filiais FILIAIS_TLV + 'Desc Moeda 1' contem
    VENDAS/TELEVENDAS.
    Prioridade 2 — CDPA: tenta primeiro MAPA_CDPA_DEPTO via 'Cod. Depto.'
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
        sigla_depto = MAPA_CDPA_DEPTO.get(str(cod_depto).strip())
        if sigla_depto is not None:
            return sigla_depto
        desc_original = str(desc_moeda1)
        for chave, sigla in MAPA_CDPA.items():
            if chave in desc_original:
                return sigla
        return "CDPA"

    # Prioridade 3: Mapeamento padrao
    codigo = int(filial_str)
    sigla = MAPA_CODIGO_SIGLA.get(codigo)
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

    # Garante que as colunas existem (podem estar ausentes dependendo do relatorio)
    COL_DESC = "Desc Moeda 1"
    if COL_DESC not in df.columns:
        df[COL_DESC] = ""

    COL_DEPTO = "Cod. Depto."
    if COL_DEPTO not in df.columns:
        df[COL_DEPTO] = ""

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
    SIGLAS_ESPECIAIS = {"TLV"}
    sem_sigla = [
        s for s in df["_destino"].unique()
        if s not in MAPA_SIGLA_CODIGO and s not in SIGLAS_ESPECIAIS
    ]

    # 4. Percorre cada sigla de destino unica
    arquivos_gerados = []
    for sigla in sorted(df["_destino"].unique()):

        # 5. Filtra as linhas desta sigla e remove a coluna auxiliar
        df_filial = df[df["_destino"] == sigla].drop(columns=["_destino"]).copy()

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
