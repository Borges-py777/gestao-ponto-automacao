"""
migrar_emails_para_db.py
─────────────────────────────────────────────────────────────────────────────
Migra o mapeamento SIGLA → e-mail(s) do antigo arquivo emails_financeiras.txt
para a tabela `emails_filiais` no Postgres (Supabase) apontado por
DATABASE_URL (.env).

O arquivo continua funcionando como antes até você tirar o --mapeamento das
rotinas (n8n / linha de comando) — esta migração só popula o banco, não apaga
nem altera o .txt.

Uso:
    python Scripts/migrar_emails_para_db.py --txt "..\\emails_financeiras.txt"
    python Scripts/migrar_emails_para_db.py --txt "..\\emails_financeiras.txt" --dry-run
    python Scripts/migrar_emails_para_db.py            # tenta achar o .txt sozinho

--dry-run   mostra o que faria, sem gravar no banco.

É idempotente: rodar de novo só atualiza o que mudou no .txt.
─────────────────────────────────────────────────────────────────────────────
"""

import argparse
import os
import sys

_SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_SCRIPTS_DIR)
sys.path.insert(0, os.path.join(_ROOT_DIR, "Utils"))

from utils import ler_mapeamento_emails            # type: ignore[import-untyped]
from filiais import resolver_sigla, MAPA_SIGLA_CODIGO  # type: ignore[import-untyped]
from db_manager import DB                          # type: ignore[import-untyped]

# Locais prováveis do arquivo, em ordem de preferência
_CANDIDATOS_TXT = [
    os.path.join(_ROOT_DIR, "emails_financeiras.txt"),
    os.path.join(os.path.dirname(_ROOT_DIR), "emails_financeiras.txt"),
    os.path.join(os.path.dirname(os.path.dirname(_ROOT_DIR)), "emails_financeiras.txt"),
]


def _achar_txt() -> str | None:
    for p in _CANDIDATOS_TXT:
        if os.path.isfile(p):
            return p
    return None


def main() -> int:
    parser = argparse.ArgumentParser(prog="migrar_emails_para_db.py")
    parser.add_argument("--txt", help="Caminho do emails_financeiras.txt (ou .csv).")
    parser.add_argument("--dry-run", action="store_true",
                        help="Mostra o que faria, sem gravar no banco.")
    args = parser.parse_args()

    caminho = args.txt or _achar_txt()
    if not caminho or not os.path.isfile(caminho):
        print("ERRO: arquivo de mapeamento não encontrado. Passe --txt <caminho>.",
              file=sys.stderr)
        return 1

    print("=" * 64)
    print("  MIGRAÇÃO  emails_financeiras.txt  →  tabela emails_filiais")
    print("=" * 64)
    print(f"  Origem : {caminho}")
    print(f"  Modo   : {'DRY-RUN (não grava)' if args.dry_run else 'GRAVANDO no banco'}")
    print()

    origem = ler_mapeamento_emails(caminho)
    if not origem:
        print("ERRO: arquivo vazio ou em formato inválido.", file=sys.stderr)
        return 1

    # Colapsa por sigla canônica (ITB→ITA, QRA→QRE). Se duas linhas do TXT
    # caírem na mesma sigla canônica, une os e-mails preservando a ordem.
    canon: dict[str, list[str]] = {}
    for sigla_txt, emails in origem.items():
        sig = resolver_sigla(sigla_txt)
        dest = canon.setdefault(sig, [])
        for e in emails:
            if e not in dest:
                dest.append(e)

    atual = DB.consultar_emails_filiais(apenas_ativos=False)

    novas, alteradas, iguais = [], [], []
    for sig, emails in sorted(canon.items()):
        if sig not in atual:
            novas.append((sig, emails))
        elif atual[sig] != emails:
            alteradas.append((sig, atual[sig], emails))
        else:
            iguais.append(sig)

    desconhecidas = [s for s in canon if s not in MAPA_SIGLA_CODIGO]

    for sig, emails in novas:
        print(f"  + NOVA      {sig:8} → {';'.join(emails)}")
    for sig, antigo, novo in alteradas:
        print(f"  ~ ALTERADA  {sig:8} → {';'.join(novo)}")
        print(f"              (antes: {';'.join(antigo)})")
    if iguais:
        print(f"  = {len(iguais)} sigla(s) já idêntica(s) no banco")
    if desconhecidas:
        print()
        print(f"  ⚠️  {len(desconhecidas)} sigla(s) fora de MAPA_SIGLA_CODIGO "
              f"(migradas mesmo assim): {', '.join(sorted(desconhecidas))}")

    print()
    if args.dry_run:
        print(f"  DRY-RUN: {len(novas)} nova(s) + {len(alteradas)} alterada(s) "
              f"seriam gravadas. Nada foi alterado.")
        return 0

    gravadas = 0
    for sig, emails in novas:
        if DB.upsert_email_filial(sig, emails):
            gravadas += 1
    for sig, _antigo, novo in alteradas:
        if DB.upsert_email_filial(sig, novo):
            gravadas += 1

    print(f"  ✅ {gravadas} registro(s) gravado(s) em emails_filiais.")
    total = len(DB.consultar_emails_filiais(apenas_ativos=False))
    print(f"  📋 Tabela agora tem {total} filial(is).")
    print()
    print("  Próximo passo: rodar um envio em --dry-run SEM --mapeamento para")
    print("  confirmar que ele lê do banco, e então tirar --mapeamento do n8n.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
