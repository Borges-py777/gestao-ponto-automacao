"""
filiais.py
─────────────────────────────────────────────────────────────────────────────
Fonte única de verdade para o mapeamento de filiais.
Importe daqui em todos os módulos que precisem de MAPA_SIGLA_CODIGO ou
MAPA_CODIGO_SIGLA — nunca duplique esses dicionários.
─────────────────────────────────────────────────────────────────────────────
"""

MAPA_SIGLA_CODIGO: dict[str, str] = {
    "ABA": "01001048", "ACL": "01008100", "ADA": "04017001", "AFL": "01001010",
    "AGL": "01006065", "AGR": "03009032", "AGUIPAR": "04012034", "ALT": "01008083",
    "ANA": "01006049", "APA": "01006050", "ARA": "03015074", "ARI": "01005024",
    "BAL": "01008078", "BAR": "01006077", "BCB": "01008084", "BGA": "01001013",
    "BL1": "01008089", "BL2": "01008090", "CAC": "01001037", "CAR": "01001019",
    "CAS": "01008094", "CAT": "01006040", "CCL": "01005039", "CDPA": "03016095",
    "CDMTZ": "01001001", "CNP": "01001014", "CNR": "01001072", "CNZ": "01001102",
    "COL": "01001058", "COM": "03009031", "CON": "01001053", "COX": "01001015",
    "CPA": "01001035", "CRI": "01006061", "CVE": "01001016", "D&D": "04014001",
    "DLR": "02007029", "DTO": "01001018", "FOR": "01006055",
    "FS1": "01006075", "FS2": "01006076", "GN2": "01006043", "GN3": "01006047",
    "GN4": "01006054", "GNA": "01006027", "GOA": "01006060", "GUA": "01001009",
    "GUR": "01008088", "IMP": "01008079", "ITA": "01007073", "ITU": "01006042",
    "JAR": "01005059", "JAT": "01006038", "JIP": "01005023", "JIP2": "01005066",
    "JNA": "01001057", "JUA": "01001044", "LEM": "01006069", "LRV": "01001056",
    "LUB": "01001036", "LUFEM": "04011033", "LUZ": "01006041", "MBA": "01008082",
    "MDO": "01001003", "MIN": "01006067", "MTB": "01008086", "MTZ": "01001064",
    "NMT": "01001017",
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

MAPA_CODIGO_SIGLA: dict[str, str] = {v: k for k, v in MAPA_SIGLA_CODIGO.items()}

# Colaboradores lotados no CNPJ da filial CDPA (03016095) mas que pertencem
# operacionalmente a outra filial — o Protheus não reflete isso na coluna
# Filial (sempre CDPA), só no COD.DEPT. Chaves normalizadas sem zeros à
# esquerda (ex.: "000000067" e "67" apontam para a mesma entrada).
MAPA_DEPTO_SIGLA_CDPA: dict[str, str] = {
    "64": "ALT", "65": "MTB", "66": "BL1",
    "67": "BL2", "68": "CAS", "69": "PRG",
    # "CPA-VEND" não é sigla de filial real — é só um rótulo interno para
    # rotear os vendedores do CNPJ da CDPA (COD.DEPT 10, DESC.DEPT "VENDAS")
    # para a colaboradora responsável por eles, em vez do responsável geral
    # da CDPA. Precisa de uma linha em emails_filiais com essa sigla.
    "10": "CPA-VEND",
}

# Siglas que aparecem no nome de arquivos exportados mas não correspondem à
# sigla oficial da filial em MAPA_SIGLA_CODIGO (variação de digitação de quem
# gera o arquivo). Mapeia sigla-do-arquivo → sigla oficial.
ALIAS_SIGLA: dict[str, str] = {
    "QRA": "QRE",
    "ITB": "ITA",
}


def resolver_sigla(sigla: str) -> str:
    """Normaliza uma sigla para a forma canônica de MAPA_SIGLA_CODIGO,
    aplicando ALIAS_SIGLA (ex.: 'ITB' → 'ITA', 'qra' → 'QRE'). Siglas
    desconhecidas são apenas colocadas em maiúsculas e devolvidas como estão.

    Use nos dois lados de qualquer comparação de sigla (a extraída do nome do
    arquivo e as chaves do mapeamento SIGLA→e-mail) para que aliases de
    digitação não impeçam o casamento do destinatário."""
    sigla = (sigla or "").strip().upper()
    return ALIAS_SIGLA.get(sigla, sigla)


def codigo_por_sigla(sigla: str) -> str | None:
    """Resolve o código de filial a partir de uma sigla, aceitando aliases
    conhecidos (ex.: 'QRA' → código de 'QRE')."""
    sigla = sigla.upper()
    return MAPA_SIGLA_CODIGO.get(sigla) or MAPA_SIGLA_CODIGO.get(ALIAS_SIGLA.get(sigla, ""))
