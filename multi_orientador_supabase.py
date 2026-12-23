# -*- coding: utf-8 -*-
"""
Módulo de suporte multi-orientador (modelo estrito 1-para-1),
auto-cadastro com aprovação, recuperação de senha via token,
notificações por perfil (SMTP SSL 465) e Supabase Storage privado.
"""
from __future__ import annotations

import hashlib
import hmac
import mimetypes
import os
import re
import secrets
import smtplib
import ssl
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.parse import quote

import pandas as pd
import requests
import streamlit as st
from sqlalchemy import create_engine, text
from sqlalchemy.engine import Engine
from sqlalchemy.exc import SQLAlchemyError

PBKDF2_ITERATIONS = 200_000
ALLOWED_DOMAINS: Set[str] = {"ufsc.br", "posgrad.ufsc.br"}
RESET_TOKEN_TTL_MINUTES = 30


# ---------------------------------------------------------------------------
# 1. CONEXÃO COM POSTGRESQL (SUPABASE)
# ---------------------------------------------------------------------------
def get_db_url() -> str:
    if "DATABASE_URL" in st.secrets:
        return str(st.secrets["DATABASE_URL"]).strip()
    return os.environ.get("DATABASE_URL", "").strip()


def _normalizar_db_url(db_url: str) -> str:
    if db_url.startswith("postgres://"):
        return db_url.replace("postgres://", "postgresql+psycopg://", 1)
    if db_url.startswith("postgresql://"):
        return db_url.replace("postgresql://", "postgresql+psycopg://", 1)
    return db_url


@st.cache_resource(show_spinner=False)
def _criar_engine_cacheado(db_url_normalizada: str) -> Engine:
    return create_engine(db_url_normalizada, pool_pre_ping=True)


def get_engine() -> Engine:
    db_url = get_db_url()
    if not db_url:
        raise RuntimeError("DATABASE_URL não configurada nos Secrets.")
    return _criar_engine_cacheado(_normalizar_db_url(db_url))


def _flag_ativa(valor: Any) -> bool:
    if isinstance(valor, bool):
        return valor
    if valor is None:
        return False
    return str(valor).strip().lower() in ("sim", "true", "1", "s", "yes")


def _get_app_base_url() -> str:
    if "APP_BASE_URL" in st.secrets:
        return str(st.secrets["APP_BASE_URL"]).strip().rstrip("/")
    app_sec = st.secrets.get("app", {})
    if isinstance(app_sec, dict) and app_sec.get("base_url"):
        return str(app_sec["base_url"]).strip().rstrip("/")
    return os.environ.get("APP_BASE_URL", "").strip().rstrip("/")


def _get_admin_notify_email() -> str:
    if "ADMIN_NOTIFY_EMAIL" in st.secrets:
        return str(st.secrets["ADMIN_NOTIFY_EMAIL"]).strip()
    smtp_sec = st.secrets.get("smtp", {})
    if isinstance(smtp_sec, dict) and smtp_sec.get("admin_email"):
        return str(smtp_sec["admin_email"]).strip()
    return os.environ.get("ADMIN_NOTIFY_EMAIL", "").strip()


# ---------------------------------------------------------------------------
# 2. HASH DE SENHAS E TOKENS (PBKDF2-HMAC-SHA256 / SHA-256)
# ---------------------------------------------------------------------------
def gerar_hash_pbkdf2(senha: str, iteracoes: int = PBKDF2_ITERATIONS) -> str:
    salt = os.urandom(16).hex()
    dk = hashlib.pbkdf2_hmac(
        "sha256",
        senha.encode("utf-8"),
        salt.encode("utf-8"),
        iteracoes,
    ).hex()
    return f"pbkdf2_sha256${iteracoes}${salt}${dk}"


def verificar_senha_pbkdf2(senha: str, stored_hash: Optional[str]) -> bool:
    if not senha or not stored_hash:
        return False
    try:
        alg, iters, salt, digest = str(stored_hash).strip().split("$", 3)
        if alg != "pbkdf2_sha256":
            return False
        n_iters = int(iters)
        if n_iters <= 0 or not salt or not digest:
            return False
        dk = hashlib.pbkdf2_hmac(
            "sha256",
            senha.encode("utf-8"),
            salt.encode("utf-8"),
            n_iters,
        ).hex()
        return hmac.compare_digest(dk, digest)
    except Exception:
        return False


def _hash_token(token: str) -> str:
    return hashlib.sha256(token.strip().encode("utf-8")).hexdigest()


def _slug_orientador_id(engine: Engine, email: str) -> str:
    base = re.sub(r"[^a-z0-9]+", "_", email.split("@", 1)[0].lower()).strip("_") or "orientador"
    candidato = base
    contador = 1
    with engine.connect() as conn:
        while True:
            existe = conn.execute(
                text('SELECT 1 FROM public.orientandos_orientadores WHERE "Orientador_ID" = :oid'),
                {"oid": candidato},
            ).first()
            if not existe:
                return candidato
            contador += 1
            candidato = f"{base}_{contador}"


# ---------------------------------------------------------------------------
# 3. NOTIFICAÇÕES INDEPENDENTES POR PERFIL (SMTP SSL 465)
# ---------------------------------------------------------------------------
def _get_smtp_config() -> Dict[str, Any]:
    smtp_sec = st.secrets.get("smtp", {})
    return {
        "host": str(smtp_sec.get("host", "smtp.ufsc.br")),
        "port": int(smtp_sec.get("port", 465)),
        "user": str(smtp_sec.get("user", "")),
        "password": str(smtp_sec.get("password", "")),
        "from_email": str(smtp_sec.get("from_email", smtp_sec.get("user", ""))),
    }


def enviar_email_ssl(
    destinatarios: List[str],
    assunto: str,
    corpo_texto: str,
    reply_to: Optional[str] = None,
    nome_remetente: Optional[str] = None,
) -> Tuple[bool, str]:
    """Envia e-mail via SMTP_SSL na porta 465 com Reply-To por perfil."""
    cfg = _get_smtp_config()
    if not cfg["user"] or not cfg["password"]:
        return False, "Credenciais SMTP não configuradas em [smtp] nos Secrets."

    destinos_limpos = [d.strip() for d in destinatarios if d and d.strip()]
    if not destinos_limpos:
        return False, "Nenhum destinatário válido informado."

    msg = EmailMessage()
    remetente = cfg["from_email"] or cfg["user"]
    msg["From"] = f"{nome_remetente} <{remetente}>" if nome_remetente else remetente
    msg["To"] = ", ".join(destinos_limpos)
    msg["Subject"] = assunto
    if reply_to:
        msg["Reply-To"] = reply_to
    msg.set_content(corpo_texto)

    context = ssl.create_default_context()
    try:
        with smtplib.SMTP_SSL(cfg["host"], cfg["port"], context=context, timeout=20) as server:
            server.login(cfg["user"], cfg["password"])
            server.send_message(msg)
        return True, "E-mail enviado com sucesso."
    except Exception as exc:
        return False, f"Falha ao enviar e-mail: {exc}"


def _buscar_emails_admins(engine: Engine) -> List[str]:
    emails: List[str] = []
    admin_env = _get_admin_notify_email()
    if admin_env:
        emails.append(admin_env)

    try:
        with engine.connect() as conn:
            rows = conn.execute(
                text(
                    """
                    SELECT "Email", "Ativo", "Is_Admin"
                    FROM public.orientandos_orientadores
                    """
                )
            ).mappings().all()
        for r in rows:
            if _flag_ativa(r.get("Is_Admin")) and _flag_ativa(r.get("Ativo")):
                em = str(r.get("Email") or "").strip().lower()
                if em and em not in [e.lower() for e in emails]:
                    emails.append(em)
    except SQLAlchemyError:
        pass

    return emails


# ---------------------------------------------------------------------------
# 4. CADASTRO COM APROVAÇÃO E RECUPERAÇÃO DE SENHA
# ---------------------------------------------------------------------------
def solicitar_cadastro_orientador(
    nome: str,
    email: str,
    senha: str,
    allowed_domains: Optional[Set[str]] = None,
) -> Tuple[bool, str]:
    """
    Cria solicitação de orientador com Ativo='Não', Is_Admin='Não' e Status_Cadastro='pendente'.
    Notifica administradores via SMTP SSL 465.
    """
    nome_limpo = " ".join((nome or "").strip().split())
    email_limpo = (email or "").strip().lower()
    dominios = ALLOWED_DOMAINS if allowed_domains is None else allowed_domains

    if len(nome_limpo) < 3:
        return False, "Informe o nome completo."
    if "@" not in email_limpo or "." not in email_limpo.split("@", 1)[1]:
        return False, "Informe um e-mail institucional válido."
    dominio = email_limpo.split("@", 1)[1]
    if dominios and dominio not in dominios:
        return False, f"Cadastro restrito aos domínios: {', '.join(sorted(dominios))}."
    if len(senha or "") < 8:
        return False, "A senha deve ter pelo menos 8 caracteres."

    engine = get_engine()
    senha_hash = gerar_hash_pbkdf2(senha)
    orientador_id = _slug_orientador_id(engine, email_limpo)

    try:
        with engine.begin() as conn:
            existente = conn.execute(
                text(
                    """
                    SELECT "Orientador_ID"
                    FROM public.orientandos_orientadores
                    WHERE lower(btrim("Email")) = :email
                    LIMIT 1
                    """
                ),
                {"email": email_limpo},
            ).first()
            if existente:
                return False, "Já existe uma solicitação ou conta vinculada a este e-mail."

            conn.execute(
                text(
                    """
                    INSERT INTO public.orientandos_orientadores
                        ("Orientador_ID", "Nome", "Email", "Senha_Hash", "Ativo", "Is_Admin", "Status_Cadastro", "Solicitado_Em")
                    VALUES
                        (:oid, :nome, :email, :hash_senha, 'Não', 'Não', 'pendente', now())
                    """
                ),
                {
                    "oid": orientador_id,
                    "nome": nome_limpo,
                    "email": email_limpo,
                    "hash_senha": senha_hash,
                },
            )
    except SQLAlchemyError as exc:
        return False, f"Erro ao registrar solicitação no banco: {exc}"

    admins = _buscar_emails_admins(engine)
    if admins:
        enviar_email_ssl(
            destinatarios=admins,
            assunto="[Gestão de Orientandos] Novo cadastro de orientador pendente",
            corpo_texto=(
                "Um novo cadastro de orientador aguarda aprovação:\n\n"
                f"Nome: {nome_limpo}\n"
                f"E-mail: {email_limpo}\n"
                f"Orientador_ID: {orientador_id}\n"
                "Status inicial: pendente (Ativo = Não)\n\n"
                "Acesse o painel administrativo do sistema para aprovar ou rejeitar."
            ),
            nome_remetente="Sistema de Orientandos",
        )

    return True, "Solicitação enviada. Seu acesso será liberado após aprovação da administração."


def listar_cadastros_pendentes() -> List[Dict[str, Any]]:
    engine = get_engine()
    try:
        with engine.connect() as conn:
            rows = conn.execute(
                text(
                    """
                    SELECT "Orientador_ID", "Nome", "Email", "Ativo", "Status_Cadastro", "Solicitado_Em"
                    FROM public.orientandos_orientadores
                    WHERE lower(coalesce("Status_Cadastro", 'aprovado')) = 'pendente'
                    ORDER BY "Solicitado_Em" ASC NULLS LAST, "Nome" ASC
                    """
                )
            ).mappings().all()
        return [dict(r) for r in rows]
    except SQLAlchemyError:
        return []


def decidir_cadastro_orientador(
    orientador_id: str,
    aprovar: bool,
    aprovado_por_id: str,
) -> Tuple[bool, str]:
    oid = (orientador_id or "").strip()
    if not oid:
        return False, "Orientador_ID inválido."

    novo_status = "aprovado" if aprovar else "rejeitado"
    ativo_flag = "Sim" if aprovar else "Não"
    engine = get_engine()

    try:
        with engine.begin() as conn:
            res = conn.execute(
                text(
                    """
                    UPDATE public.orientandos_orientadores
                    SET "Status_Cadastro" = :status,
                        "Ativo" = :ativo,
                        "Aprovado_Em" = CASE WHEN :aprovar THEN now() ELSE NULL END,
                        "Aprovado_Por" = CASE WHEN :aprovar THEN :admin_id ELSE NULL END
                    WHERE "Orientador_ID" = :oid
                    """
                ),
                {
                    "status": novo_status,
                    "ativo": ativo_flag,
                    "aprovar": aprovar,
                    "admin_id": aprovado_por_id,
                    "oid": oid,
                },
            )
            if res.rowcount == 0:
                return False, "Orientador não encontrado."
    except SQLAlchemyError as exc:
        return False, f"Erro ao atualizar cadastro: {exc}"

    return True, f"Cadastro '{oid}' marcado como {novo_status}."


def solicitar_recuperacao_senha(
    email: str,
    ttl_minutos: int = RESET_TOKEN_TTL_MINUTES,
) -> Tuple[bool, str]:
    """
    Gera token aleatório de uso único, grava apenas o SHA-256 em
    public.password_reset_tokens e envia o link por SMTP SSL 465.
    Retorna sempre mensagem neutra para não vazar existência de contas.
    """
    mensagem_neutra = (
        "Se o e-mail estiver cadastrado e ativo, enviamos instruções para redefinir a senha."
    )
    email_limpo = (email or "").strip().lower()
    if "@" not in email_limpo:
        return True, mensagem_neutra

    engine = get_engine()
    try:
        with engine.begin() as conn:
            row = conn.execute(
                text(
                    """
                    SELECT "Orientador_ID", "Nome", "Email", "Ativo"
                    FROM public.orientandos_orientadores
                    WHERE lower(btrim("Email")) = :email
                    LIMIT 1
                    """
                ),
                {"email": email_limpo},
            ).mappings().first()

            if not row or not _flag_ativa(row.get("Ativo")):
                return True, mensagem_neutra

            oid = str(row["Orientador_ID"]).strip()
            nome = str(row["Nome"]).strip()
            email_db = str(row["Email"]).strip()

            token_puro = secrets.token_urlsafe(32)
            token_hash = _hash_token(token_puro)
            expira_em = datetime.now(timezone.utc) + timedelta(minutes=ttl_minutos)

            conn.execute(
                text(
                    """
                    UPDATE public.password_reset_tokens
                    SET used_at = now()
                    WHERE orientador_id = :oid AND used_at IS NULL
                    """
                ),
                {"oid": oid},
            )
            conn.execute(
                text(
                    """
                    INSERT INTO public.password_reset_tokens
                        (orientador_id, token_hash, expires_at)
                    VALUES
                        (:oid, :thash, :exp)
                    """
                ),
                {"oid": oid, "thash": token_hash, "exp": expira_em},
            )
    except SQLAlchemyError:
        return True, mensagem_neutra

    base_url = _get_app_base_url()
    link_txt = f"{base_url}/?reset_token={token_puro}\n\n" if base_url else ""
    enviar_email_ssl(
        destinatarios=[email_db],
        assunto="[Gestão de Orientandos] Redefinição de senha",
        corpo_texto=(
            f"Olá, {nome}.\n\n"
            f"Recebemos uma solicitação para redefinir sua senha (válida por {ttl_minutos} minutos).\n\n"
            f"{link_txt}"
            f"Token de redefinição:\n{token_puro}\n\n"
            "Se você não solicitou esta alteração, ignore este e-mail."
        ),
        nome_remetente="Sistema de Orientandos",
    )
    return True, mensagem_neutra


def redefinir_senha_com_token(token_puro: str, nova_senha: str) -> Tuple[bool, str]:
    token_limpo = (token_puro or "").strip()
    if not token_limpo:
        return False, "Token inválido."
    if len(nova_senha or "") < 8:
        return False, "A nova senha deve ter pelo menos 8 caracteres."

    token_hash = _hash_token(token_limpo)
    novo_hash = gerar_hash_pbkdf2(nova_senha)
    engine = get_engine()

    try:
        with engine.begin() as conn:
            registro = conn.execute(
                text(
                    """
                    SELECT id, orientador_id, expires_at, used_at
                    FROM public.password_reset_tokens
                    WHERE token_hash = :thash
                    FOR UPDATE
                    """
                ),
                {"thash": token_hash},
            ).mappings().first()

            if not registro:
                return False, "Token inválido ou inexistente."
            if registro["used_at"] is not None:
                return False, "Este token já foi utilizado."

            expira_em = registro["expires_at"]
            if expira_em.tzinfo is None:
                expira_em = expira_em.replace(tzinfo=timezone.utc)
            if expira_em <= datetime.now(timezone.utc):
                return False, "Este token expirou. Solicite uma nova recuperação."

            conn.execute(
                text(
                    """
                    UPDATE public.orientandos_orientadores
                    SET "Senha_Hash" = :hash_senha
                    WHERE "Orientador_ID" = :oid
                    """
                ),
                {"hash_senha": novo_hash, "oid": registro["orientador_id"]},
            )
            conn.execute(
                text(
                    """
                    UPDATE public.password_reset_tokens
                    SET used_at = now()
                    WHERE id = :id
                    """
                ),
                {"id": registro["id"]},
            )
    except SQLAlchemyError as exc:
        return False, f"Erro ao redefinir senha: {exc}"

    return True, "Senha redefinida com sucesso. Faça login na aba Entrar."


# ---------------------------------------------------------------------------
# 5. AUTENTICAÇÃO E SESSÃO DO ORIENTADOR
# ---------------------------------------------------------------------------
def autenticar_orientador(email: str, senha: str) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
    """
    Valida e-mail + senha + status contra public.orientandos_orientadores.
    Retorna (perfil, motivo_bloqueio).
    """
    email_limpo = (email or "").strip().lower()
    if not email_limpo or not senha:
        return None, "E-mail ou senha inválidos, ou conta inativa."

    engine = get_engine()
    try:
        query = text(
            """
            SELECT "Orientador_ID", "Nome", "Email", "Senha_Hash", "Ativo", "Is_Admin", "Status_Cadastro"
            FROM public.orientandos_orientadores
            WHERE lower(btrim("Email")) = :email
            LIMIT 1
            """
        )
        with engine.connect() as conn:
            row = conn.execute(query, {"email": email_limpo}).mappings().first()
    except SQLAlchemyError:
        query_fallback = text(
            """
            SELECT "Orientador_ID", "Nome", "Email", "Senha_Hash", "Ativo", "Is_Admin"
            FROM public.orientandos_orientadores
            WHERE lower(btrim("Email")) = :email
            LIMIT 1
            """
        )
        with engine.connect() as conn:
            row = conn.execute(query_fallback, {"email": email_limpo}).mappings().first()

    if not row:
        return None, "E-mail ou senha inválidos, ou conta inativa."

    status_cad = str(row.get("Status_Cadastro") or "aprovado").strip().lower()
    if status_cad == "pendente":
        return None, "Seu cadastro está pendente de aprovação da administração."
    if status_cad == "rejeitado":
        return None, "Seu cadastro não foi aprovado. Entre em contato com a administração."

    if not _flag_ativa(row.get("Ativo")):
        return None, "E-mail ou senha inválidos, ou conta inativa."
    if not verificar_senha_pbkdf2(senha, row.get("Senha_Hash")):
        return None, "E-mail ou senha inválidos, ou conta inativa."

    return {
        "orientador_id": str(row["Orientador_ID"]).strip(),
        "orientador_nome": str(row["Nome"]).strip(),
        "orientador_email": str(row["Email"]).strip(),
        "is_admin": _flag_ativa(row.get("Is_Admin")),
    }, None


def render_login_orientador() -> bool:
    """
    Exibe Entrar, Solicitar cadastro e Esqueci minha senha se não autenticado.
    Retorna True quando autenticado.
    """
    if st.session_state.get("orientador_autenticado"):
        return True

    st.subheader("Acesso do Orientador")
    token_url = str(st.query_params.get("reset_token", "") or "").strip()
    aba_padrao = 2 if token_url else 0

    abas = st.tabs(["Entrar", "Solicitar cadastro", "Esqueci minha senha"])

    with abas[0]:
        with st.form("form_login_orientador", clear_on_submit=False):
            email = st.text_input("E-mail institucional", placeholder="nome@ufsc.br")
            senha = st.text_input("Senha", type="password")
            entrar = st.form_submit_button("Entrar", use_container_width=True)

        if entrar:
            perfil, motivo = autenticar_orientador(email, senha)
            if perfil:
                st.session_state["orientador_autenticado"] = True
                st.session_state["orientador_id"] = perfil["orientador_id"]
                st.session_state["orientador_nome"] = perfil["orientador_nome"]
                st.session_state["orientador_email"] = perfil["orientador_email"]
                st.session_state["orientador_is_admin"] = perfil["is_admin"]
                st.rerun()
            else:
                st.error(motivo or "E-mail ou senha inválidos, ou conta inativa.")

    with abas[1]:
        st.caption("O cadastro passa por aprovação do administrador antes de liberar o acesso.")
        with st.form("form_solicitar_cadastro", clear_on_submit=True):
            nome_cad = st.text_input("Nome completo")
            email_cad = st.text_input("E-mail institucional", placeholder="nome@ufsc.br", key="cad_email")
            senha_cad = st.text_input("Senha (mín. 8 caracteres)", type="password", key="cad_senha")
            senha_cad2 = st.text_input("Confirmar senha", type="password", key="cad_senha2")
            enviar_cad = st.form_submit_button("Solicitar acesso", use_container_width=True)

        if enviar_cad:
            if senha_cad != senha_cad2:
                st.error("As senhas não coincidem.")
            else:
                ok, msg = solicitar_cadastro_orientador(nome_cad, email_cad, senha_cad)
                if ok:
                    st.success(msg)
                else:
                    st.error(msg)

    with abas[2]:
        if aba_padrao == 2 or token_url:
            st.caption("Informe o token recebido por e-mail e defina uma nova senha.")
            with st.form("form_redefinir_senha", clear_on_submit=True):
                token_inp = st.text_input("Token de redefinição", value=token_url)
                nova_s1 = st.text_input("Nova senha (mín. 8 caracteres)", type="password")
                nova_s2 = st.text_input("Confirmar nova senha", type="password")
                salvar_nova = st.form_submit_button("Redefinir senha", use_container_width=True)

            if salvar_nova:
                if nova_s1 != nova_s2:
                    st.error("As senhas não coincidem.")
                else:
                    ok, msg = redefinir_senha_com_token(token_inp, nova_s1)
                    if ok:
                        st.query_params.pop("reset_token", None)
                        st.success(msg)
                    else:
                        st.error(msg)
            st.divider()

        st.caption("Solicitar link/token de redefinição por e-mail:")
        with st.form("form_solicitar_reset", clear_on_submit=True):
            email_reset = st.text_input("E-mail cadastrado", placeholder="nome@ufsc.br", key="reset_email")
            enviar_reset = st.form_submit_button("Enviar instruções", use_container_width=True)

        if enviar_reset:
            _, msg = solicitar_recuperacao_senha(email_reset)
            st.info(msg)

    return False


def logout_orientador() -> None:
    for chave in (
        "orientador_autenticado",
        "orientador_id",
        "orientador_nome",
        "orientador_email",
        "orientador_is_admin",
    ):
        st.session_state.pop(chave, None)
    st.rerun()


def orientador_atual() -> Dict[str, Any]:
    return {
        "orientador_id": st.session_state.get("orientador_id", ""),
        "orientador_nome": st.session_state.get("orientador_nome", ""),
        "orientador_email": st.session_state.get("orientador_email", ""),
        "is_admin": bool(st.session_state.get("orientador_is_admin", False)),
    }


# ---------------------------------------------------------------------------
# 6. ISOLAMENTO ESTRITO 1-PARA-1 POR ORIENTADOR_ID
# ---------------------------------------------------------------------------
def get_matriculas_do_orientador(orientador_id: str) -> Set[str]:
    """Retorna o conjunto exato de matrículas pertencentes à carteira."""
    oid = (orientador_id or "").strip()
    if not oid:
        return set()
    engine = get_engine()
    query = text(
        """
        SELECT "Matricula"
        FROM public.orientandos_orientandos
        WHERE "Orientador_ID" = :oid
        """
    )
    with engine.connect() as conn:
        rows = conn.execute(query, {"oid": oid}).fetchall()
    return {str(r[0]).strip() for r in rows if r[0] is not None and str(r[0]).strip()}


def filtrar_df_por_orientador(
    df: pd.DataFrame,
    orientador_id: str,
    matriculas_permitidas: Optional[Set[str]] = None,
    coluna_oid: str = "Orientador_ID",
    coluna_matricula: str = "Matricula",
) -> pd.DataFrame:
    """Filtra qualquer DataFrame para respeitar o isolamento 1-para-1."""
    if df is None or df.empty:
        return df

    oid = str(orientador_id or "").strip()
    if coluna_oid in df.columns:
        return df[df[coluna_oid].astype(str).str.strip() == oid].copy()

    if coluna_matricula in df.columns:
        mats = (
            matriculas_permitidas
            if matriculas_permitidas is not None
            else get_matriculas_do_orientador(oid)
        )
        return df[df[coluna_matricula].astype(str).str.strip().isin(mats)].copy()

    return df.iloc[0:0].copy()


# ---------------------------------------------------------------------------
# 7. ROTAS DE E-MAIL POR PERFIL
# ---------------------------------------------------------------------------
def get_contato_orientador_por_matricula(matricula: str) -> Optional[Dict[str, str]]:
    """Dada a matrícula do discente, retorna o orientador responsável."""
    mat = (matricula or "").strip()
    if not mat:
        return None

    engine = get_engine()
    query = text(
        """
        SELECT o."Orientador_ID", o."Nome", o."Email", o."Ativo"
        FROM public.orientandos_orientandos a
        JOIN public.orientandos_orientadores o
          ON o."Orientador_ID" = a."Orientador_ID"
        WHERE btrim(a."Matricula") = :mat
        LIMIT 1
        """
    )
    with engine.connect() as conn:
        row = conn.execute(query, {"mat": mat}).mappings().first()

    if not row or not _flag_ativa(row.get("Ativo")):
        return None
    return {
        "orientador_id": str(row["Orientador_ID"]).strip(),
        "nome": str(row["Nome"]).strip(),
        "email": str(row["Email"]).strip(),
    }


def notificar_orientador_sobre_discente(
    matricula: str,
    assunto: str,
    mensagem: str,
    email_discente: Optional[str] = None,
) -> Tuple[bool, str]:
    """Orientando -> Orientador: roteia exclusivamente para o dono da matrícula."""
    orientador = get_contato_orientador_por_matricula(matricula)
    if not orientador:
        return False, f"Orientador não encontrado para a matrícula {matricula}."

    corpo = (
        f"Olá, Prof(a). {orientador['nome']},\n\n"
        f"{mensagem}\n\n"
        f"Matrícula: {matricula}\n"
        "Mensagem automática do Sistema de Gestão de Orientandos."
    )
    return enviar_email_ssl(
        destinatarios=[orientador["email"]],
        assunto=assunto,
        corpo_texto=corpo,
        reply_to=email_discente,
        nome_remetente="Sistema de Orientandos",
    )


def notificar_discente_pelo_orientador(
    email_discente: str,
    assunto: str,
    mensagem: str,
) -> Tuple[bool, str]:
    """Orientador -> Orientando: assina e define Reply-To do orientador logado."""
    perfil = orientador_atual()
    corpo = (
        f"{mensagem}\n\n"
        "Atenciosamente,\n"
        f"{perfil['orientador_nome']}\n"
        f"{perfil['orientador_email']}"
    )
    return enviar_email_ssl(
        destinatarios=[email_discente],
        assunto=assunto,
        corpo_texto=corpo,
        reply_to=perfil["orientador_email"],
        nome_remetente=perfil["orientador_nome"],
    )


# ---------------------------------------------------------------------------
# 8. SUPABASE STORAGE PRIVADO (BUCKET: anexos-orientandos)
# ---------------------------------------------------------------------------
def _get_storage_config() -> Optional[Dict[str, str]]:
    if "storage" not in st.secrets:
        return None
    sec = st.secrets["storage"]
    url = str(sec.get("url", "")).rstrip("/")
    key = str(sec.get("service_role_key", "")).strip()
    bucket = str(sec.get("bucket", "anexos-orientandos")).strip()
    if not url or not key or not bucket:
        return None
    return {"url": url, "key": key, "bucket": bucket}


def _sanitizar_nome_arquivo(nome: str) -> str:
    nome_base = os.path.basename(nome or "anexo.bin")
    nome_limpo = re.sub(r"[^a-zA-Z0-9._-]+", "_", nome_base).strip("._")
    return nome_limpo or "anexo.bin"


def _storage_headers(key: str, content_type: Optional[str] = None) -> Dict[str, str]:
    headers = {
        "apikey": key,
        "Authorization": f"Bearer {key}",
    }
    if content_type:
        headers["Content-Type"] = content_type
    return headers


def salvar_anexo(
    uploaded_file,
    orientador_id: str,
    matricula: str,
    pasta_local_fallback: str = "planos_trabalho",
) -> Tuple[bool, str]:
    if uploaded_file is None:
        return False, "Nenhum arquivo enviado."

    oid_seguro = _sanitizar_nome_arquivo(orientador_id)
    mat_segura = _sanitizar_nome_arquivo(matricula)
    raw_bytes = uploaded_file.getvalue()
    nome_seguro = _sanitizar_nome_arquivo(uploaded_file.name)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    object_path = f"{oid_seguro}/{mat_segura}/{ts}_{nome_seguro}"
    mime = uploaded_file.type or mimetypes.guess_type(nome_seguro)[0] or "application/octet-stream"

    cfg = _get_storage_config()
    if not cfg:
        destino = Path(pasta_local_fallback) / oid_seguro / mat_segura
        destino.mkdir(parents=True, exist_ok=True)
        caminho_local = destino / f"{ts}_{nome_seguro}"
        caminho_local.write_bytes(raw_bytes)
        return True, str(caminho_local)

    encoded_path = quote(object_path, safe="/")
    endpoint = f"{cfg['url']}/storage/v1/object/{cfg['bucket']}/{encoded_path}"
    headers = _storage_headers(cfg["key"], content_type=mime)
    headers["x-upsert"] = "true"

    resp = requests.post(endpoint, headers=headers, data=raw_bytes, timeout=60)
    if resp.status_code in (200, 201):
        return True, object_path
    detalhe = resp.text[:300] if resp.text else ""
    return False, f"Erro HTTP {resp.status_code} no Supabase Storage: {detalhe}"


def baixar_anexo(
    object_path: str,
    pasta_local_fallback: str = "planos_trabalho",
) -> Optional[Tuple[bytes, str]]:
    if not object_path or not str(object_path).strip():
        return None
    caminho = str(object_path).strip()

    base_dir = Path(pasta_local_fallback).resolve()
    local_p = (base_dir / caminho).resolve() if not Path(caminho).is_absolute() else Path(caminho).resolve()
    if local_p.exists() and local_p.is_file():
        if Path(caminho).is_absolute() or local_p.is_relative_to(base_dir):
            return local_p.read_bytes(), local_p.name

    cfg = _get_storage_config()
    if not cfg:
        return None

    encoded_path = quote(caminho, safe="/")
    endpoint = f"{cfg['url']}/storage/v1/object/{cfg['bucket']}/{encoded_path}"
    resp = requests.get(endpoint, headers=_storage_headers(cfg["key"]), timeout=60)
    if resp.status_code == 200:
        return resp.content, os.path.basename(caminho)
    return None


def renderizar_botao_download_anexo(
    object_path: str,
    label: str = "Baixar anexo",
    key: Optional[str] = None,
) -> None:
    if not object_path:
        return
    dados = baixar_anexo(object_path)
    if not dados:
        st.warning("Anexo indisponível ou não encontrado no Storage.")
        return
    conteudo, nome_arquivo = dados
    mime = mimetypes.guess_type(nome_arquivo)[0] or "application/octet-stream"
    st.download_button(
        label=label,
        data=conteudo,
        file_name=nome_arquivo,
        mime=mime,
        key=key or f"dl_{hashlib.md5(object_path.encode()).hexdigest()[:10]}",
    )


# ---------------------------------------------------------------------------
# 9. PAINEL ADMIN: APROVAÇÃO E GERENCIAMENTO DE ORIENTADORES
# ---------------------------------------------------------------------------
def render_admin_orientadores() -> None:
    """Visível apenas para orientadores com Is_Admin = 'Sim'."""
    perfil = orientador_atual()
    if not perfil["is_admin"]:
        return

    st.subheader("Gerenciar Orientadores")
    engine = get_engine()

    # Fila de cadastros pendentes
    pendentes = listar_cadastros_pendentes()
    if pendentes:
        st.markdown("### Cadastros pendentes de aprovação")
        for item in pendentes:
            oid_p = str(item["Orientador_ID"])
            c1, c2, c3 = st.columns([4, 1, 1])
            c1.write(f"**{item['Nome']}** — `{item['Email']}` (`{oid_p}`)")
            if c2.button("Aprovar", key=f"apr_{oid_p}", use_container_width=True):
                ok, msg = decidir_cadastro_orientador(oid_p, True, perfil["orientador_id"])
                (st.success if ok else st.error)(msg)
                st.rerun()
            if c3.button("Rejeitar", key=f"rej_{oid_p}", use_container_width=True):
                ok, msg = decidir_cadastro_orientador(oid_p, False, perfil["orientador_id"])
                (st.success if ok else st.error)(msg)
                st.rerun()
        st.divider()

    # Cadastro / upsert direto pelo admin
    with st.form("form_novo_orientador", clear_on_submit=True):
        c1, c2 = st.columns(2)
        oid = c1.text_input("Orientador_ID (sem espaços)", placeholder="ex.: maria_silva")
        nome = c2.text_input("Nome completo")
        c3, c4 = st.columns(2)
        email = c3.text_input("E-mail institucional", placeholder="maria.silva@ufsc.br")
        senha_ini = c4.text_input("Senha inicial", type="password")
        is_admin = st.checkbox("Conceder permissão de Admin?", value=False)
        salvar = st.form_submit_button("Cadastrar / Atualizar Orientador")

    if salvar:
        oid_limpo = oid.strip().lower()
        email_limpo = email.strip().lower()
        if not oid_limpo or not nome.strip() or not email_limpo or not senha_ini:
            st.error("Preencha todos os campos obrigatórios.")
        else:
            senha_hash = gerar_hash_pbkdf2(senha_ini)
            upsert_sql = text(
                """
                INSERT INTO public.orientandos_orientadores
                    ("Orientador_ID", "Nome", "Email", "Senha_Hash", "Ativo", "Is_Admin", "Status_Cadastro", "Aprovado_Em", "Aprovado_Por")
                VALUES
                    (:oid, :nome, :email, :senha_hash, 'Sim', :admin, 'aprovado', now(), :admin_id)
                ON CONFLICT ("Orientador_ID") DO UPDATE
                SET "Nome" = EXCLUDED."Nome",
                    "Email" = EXCLUDED."Email",
                    "Senha_Hash" = EXCLUDED."Senha_Hash",
                    "Ativo" = 'Sim',
                    "Is_Admin" = EXCLUDED."Is_Admin",
                    "Status_Cadastro" = 'aprovado',
                    "Aprovado_Em" = now(),
                    "Aprovado_Por" = EXCLUDED."Aprovado_Por"
                """
            )
            with engine.begin() as conn:
                conn.execute(
                    upsert_sql,
                    {
                        "oid": oid_limpo,
                        "nome": nome.strip(),
                        "email": email_limpo,
                        "senha_hash": senha_hash,
                        "admin": "Sim" if is_admin else "Não",
                        "admin_id": perfil["orientador_id"],
                    },
                )
            st.success(f"Orientador '{nome.strip()}' salvo com sucesso.")
            st.rerun()

    try:
        with engine.connect() as conn:
            rows = conn.execute(
                text(
                    """
                    SELECT "Orientador_ID", "Nome", "Email", "Ativo", "Is_Admin", "Status_Cadastro"
                    FROM public.orientandos_orientadores
                    ORDER BY "Nome"
                    """
                )
            ).mappings().all()
    except SQLAlchemyError:
        with engine.connect() as conn:
            rows = conn.execute(
                text(
                    """
                    SELECT "Orientador_ID", "Nome", "Email", "Ativo", "Is_Admin"
                    FROM public.orientandos_orientadores
                    ORDER BY "Nome"
                    """
                )
            ).mappings().all()

    df_or = pd.DataFrame([dict(r) for r in rows])
    st.dataframe(df_or, use_container_width=True, hide_index=True)