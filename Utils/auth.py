"""
auth.py
─────────────────────────────────────────────────────────────────────────────
Gate de autenticação básica para o dashboard Streamlit público.

As credenciais NÃO ficam em texto puro em lugar nenhum: usuário e hash
SHA-256 da senha vêm da variável de ambiente APP_USERS (.env local ou
Secrets do Streamlit Cloud em produção), no formato:

    APP_USERS=usuario1:hash1,usuario2:hash2

Gere o hash de uma senha com:
    python Scripts/gerar_hash_senha.py

Uso no dashboard (logo após st.set_page_config, antes de qualquer dado):
    from auth import exigir_login, botao_logout
    exigir_login()
    ...
    with st.sidebar:
        botao_logout()
─────────────────────────────────────────────────────────────────────────────
"""

import hashlib
import hmac
import os
import time

import streamlit as st

# ── python-dotenv (opcional mas recomendado) ────────────────────────────────
# Carregado aqui também (não só em database.py) porque exigir_login() roda
# antes do db_manager ser importado no dashboard — sem isso, APP_USERS do
# .env local não estaria disponível ainda na hora do login.
try:
    from dotenv import load_dotenv
    _UTILS_DIR = os.path.dirname(os.path.abspath(__file__))
    _ROOT_DIR = os.path.dirname(_UTILS_DIR)
    _env_path = os.path.join(_ROOT_DIR, ".env")
    if os.path.exists(_env_path):
        load_dotenv(_env_path, override=False)
except ImportError:
    pass  # sem dotenv: usa os.environ normalmente (ex.: secrets do Streamlit Cloud)

_MAX_TENTATIVAS_ANTES_DE_ATRASAR = 3


def _carregar_usuarios() -> dict[str, str]:
    bruto = os.getenv("APP_USERS", "")
    usuarios: dict[str, str] = {}
    for par in bruto.split(","):
        par = par.strip()
        if not par or ":" not in par:
            continue
        usuario, hash_senha = par.split(":", 1)
        usuarios[usuario.strip()] = hash_senha.strip().lower()
    return usuarios


def _hash(senha: str) -> str:
    return hashlib.sha256(senha.encode("utf-8")).hexdigest()


def _senha_confere(senha_digitada: str, hash_esperado: str) -> bool:
    return hmac.compare_digest(_hash(senha_digitada), hash_esperado)


def exigir_login() -> None:
    """Bloqueia a execução do app com uma tela de login até autenticação válida.

    Chamar logo após st.set_page_config(), antes de ler/renderizar qualquer
    dado. Usa st.stop() para impedir que o restante do script rode enquanto
    o usuário não estiver autenticado nesta sessão.
    """
    if st.session_state.get("autenticado"):
        return

    usuarios = _carregar_usuarios()

    st.markdown(
        "<div style='max-width:400px;margin:14vh auto 0;text-align:center;'>"
        "<div style='font-size:2rem;margin-bottom:4px;'>🔒</div>"
        "<h2 style='margin-bottom:4px;'>DP — Acesso Restrito</h2>"
        "<p style='color:#9ba6b8;margin-bottom:24px;'>"
        "Entre com suas credenciais para continuar.</p>"
        "</div>",
        unsafe_allow_html=True,
    )

    # Marcador temporário de versão — só para confirmar visualmente qual
    # deploy está de fato no ar. Remover junto com o debug do login.
    st.markdown(
        "<p style='text-align:center;color:#555;font-size:.7rem;'>build: diag-v2</p>",
        unsafe_allow_html=True,
    )

    _, col, _ = st.columns([1, 1.2, 1])
    with col:
        with st.form("login_form"):
            usuario_digitado = st.text_input("Usuário")
            senha_digitada = st.text_input("Senha", type="password")
            entrar = st.form_submit_button("Entrar", use_container_width=True)

        if entrar:
            tentativas = st.session_state.get("tentativas_login", 0)

            # Pequeno atraso crescente após falhas — não impede força bruta
            # sofisticada, mas encarece scripts simples de tentativa e erro.
            if tentativas >= _MAX_TENTATIVAS_ANTES_DE_ATRASAR:
                time.sleep(min(tentativas, 8))

            hash_esperado = usuarios.get(usuario_digitado.strip())
            ok = bool(hash_esperado) and _senha_confere(senha_digitada, hash_esperado)

            # DEBUG TEMPORÁRIO — só vai para os logs privados do Streamlit
            # Cloud (Manage app → Logs), nunca para a tela pública. Mostra só
            # os 10 primeiros caracteres de cada hash (não expõe segredo
            # nenhum) para diagnosticar por que um login está falhando.
            # Remover depois de confirmar a causa.
            print(
                f"[auth-debug] usuario_digitado={usuario_digitado.strip()!r} "
                f"encontrado_em_APP_USERS={hash_esperado is not None} "
                f"usuarios_carregados={list(usuarios.keys())!r} "
                f"hash_digitado[:10]={_hash(senha_digitada)[:10]!r} "
                f"hash_esperado[:10]={(hash_esperado or '')[:10]!r} "
                f"resultado={ok}",
                flush=True,
            )

            if ok:
                st.session_state["autenticado"] = True
                st.session_state["usuario_logado"] = usuario_digitado.strip()
                st.session_state.pop("tentativas_login", None)
                st.rerun()
            else:
                st.session_state["tentativas_login"] = tentativas + 1
                st.error("Usuário ou senha inválidos.")

        if not usuarios:
            st.warning(
                "⚠️ Nenhum usuário configurado (variável de ambiente "
                "**APP_USERS** ausente ou vazia). O acesso fica bloqueado "
                "até a configuração ser feita — veja `.env.example`."
            )

    st.stop()


def botao_logout() -> None:
    """Mostra o usuário logado e um botão de logout. Chamar dentro de `with st.sidebar:`."""
    usuario = st.session_state.get("usuario_logado", "")
    if usuario:
        st.caption(f"Conectado como **{usuario}**")
    if st.button("Sair", use_container_width=True):
        st.session_state.pop("autenticado", None)
        st.session_state.pop("usuario_logado", None)
        st.rerun()
