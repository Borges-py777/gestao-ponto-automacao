"""
tempo_br.py
─────────────────────────────────────────────────────────────────────────────
Fonte única de "agora" no fuso America/Sao_Paulo, independente do fuso
horário do sistema operacional onde o script roda.

Motivo: `datetime.now()` puro usa o relógio/fuso configurado no SO. Em
execução via n8n/servidor (frequentemente em UTC), isso grava data_envio,
data_inicio, data_conclusao etc. com ~3h de atraso em relação ao
`gravado_em` calculado no Postgres, que já usa
`now() AT TIME ZONE 'America/Sao_Paulo'` explícito nos DEFAULT das colunas
(ver Utils/db_manager.py::_criar_tabelas_impl).

Sem dependências de outros módulos do projeto — importável de qualquer
lugar (Utils/, Envio/, Scripts/) sem risco de import circular.
─────────────────────────────────────────────────────────────────────────────
"""

from datetime import datetime

try:
    from zoneinfo import ZoneInfo
    _FUSO_BR = ZoneInfo("America/Sao_Paulo")
except Exception:
    # zoneinfo/tzdata indisponível (no Windows requer o pacote `tzdata` —
    # ver requirements.txt). Sinaliza para agora_br() cair no fallback.
    _FUSO_BR = None


def agora_br() -> datetime:
    """
    Retorna o horário atual como datetime *naive* (sem tzinfo), com os
    valores (hora, minuto, ...) já correspondentes ao fuso America/Sao_Paulo
    — não ao fuso do SO.

    Naive de propósito: todo o resto do código trata datetimes como naive
    (grava/compara via strftime/strptime de strings "%Y-%m-%d %H:%M"), então
    isto substitui `datetime.now()` sem exigir nenhuma outra mudança.

    Se zoneinfo/tzdata não estiver disponível, cai de volta para
    `datetime.now()` puro — mesmo comportamento de antes (não quebra nada,
    só deixa de corrigir o fuso).
    """
    if _FUSO_BR is not None:
        return datetime.now(_FUSO_BR).replace(tzinfo=None)
    return datetime.now()
