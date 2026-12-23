# -*- coding: utf-8 -*-
"""
Módulo de suporte multi-orientador (modelo estrito 1-para-1),
notificações por perfil (SMTP SSL 465) e Supabase Storage privado.
"""
from __future__ import annotations

import hashlib
import hmac
import mimetypes
import os
import re
import smtplib
import ssl
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.parse import quote

import pandas as pd
import requests
import streamlit as st
from sqlalchemy import create_engine, text
from sqlalchemy.engine import Engine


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


# ---------------------------------------------------------------------------
# 2. HASH DE SENHAS (PBKDF2-HMAC-SHA256)
# ---------------------------------------------------------------------------
def gerar_hash_pbkdf2(senha: str, iteracoes: int = 200_000) -> str:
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


# ---------------------------------------------------------------------------
# 3. AUTENTICAÇÃO E SESSÃO DO ORIENTADOR
# ---------------------------------------------------------------------------
def autenticar_orientador(email: str, senha: str) -> Optional[Dict[str, Any]]:
    """Valida e-mail + senha contra public.orientandos_orientadores."""
    email_limpo = (email or "").strip().lower()
    if not email_limpo or not senha:
        return None

    engine = get_engine()
    query = text(
        """
        SELECT "Orientador_ID", "Nome", "Email", "Senha_Hash", "Ativo", "Is_Admin"
        FROM public.orientandos_orientadores
        WHERE lower(btrim("Email")) = :email
        LIMIT 1
        """
    )
    with engine.connect() as conn:
        row = conn.execute(query, {"email": email_limpo}).mappings().first()

    if not row:
        return None
    if not _flag_ativa(row.get("Ativo")):
        return None
    if not verificar_senha_pbkdf2(senha, row.get("Senha_Hash")):
        return None

    return {
        "orientador_id": str(row["Orientador_ID"]).strip(),
        "orientador_nome": str(row["Nome"]).strip(),
        "orientador_email": str(row["Email"]).strip(),
        "is_admin": _flag_ativa(row.get("Is_Admin")),
    }


def render_login_orientador() -> bool:
    """
    Exibe a tela de login individual se não houver orientador autenticado.
    Retorna True quando autenticado (dados salvos em st.session_state).
    """
    if st.session_state.get("orientador_autenticado"):
        return True

    st.subheader("Acesso do Orientador")
    with st.form("form_login_orientador", clear_on_submit=False):
        email = st.text_input("E-mail institucional", placeholder="nome@ufsc.br")
        senha = st.text_input("Senha", type="password")
        entrar = st.form_submit_button("Entrar", use_container_width=True)

    if entrar:
        perfil = autenticar_orientador(email, senha)
        if perfil:
            st.session_state["orientador_autenticado"] = True
            st.session_state["orientador_id"] = perfil["orientador_id"]
            st.session_state["orientador_nome"] = perfil["orientador_nome"]
            st.session_state["orientador_email"] = perfil["orientador_email"]
            st.session_state["orientador_is_admin"] = perfil["is_admin"]
            st.rerun()
        else:
            st.error("E-mail ou senha inválidos, ou conta inativa.")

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
# 4. ISOLAMENTO ESTRITO 1-PARA-1 POR ORIENTADOR_ID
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
    """
    Filtra qualquer DataFrame para respeitar o isolamento 1-para-1:
    - Se houver coluna Orientador_ID, filtra diretamente por ela.
    - Caso contrário, se houver coluna Matricula, filtra pelo conjunto de matrículas da carteira.
    """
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
# 5. NOTIFICAÇÕES INDEPENDENTES POR PERFIL (SMTP SSL 465)
# ---------------------------------------------------------------------------
def get_contato_orientador_por_matricula(matricula: str) -> Optional[Dict[str, str]]:
    """
    Dada a matrícula do discente, descobre quem é o orientador responsável
    e retorna {'orientador_id', 'nome', 'email'}.
    """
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
# 6. SUPABASE STORAGE PRIVADO (BUCKET: anexos-orientandos)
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
    """
    Salva o arquivo no bucket privado do Supabase Storage sob:
      {orientador_id}/{matricula}/{YYYYMMDD_HHMMSS}_{nome_arquivo}
    Se [storage] não estiver configurado, usa pasta local como fallback.
    Retorna (sucesso, caminho_do_objeto_ou_erro).
    """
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
    """
    Baixa o arquivo do Supabase Storage (ou lê do disco local se for fallback).
    Retorna (bytes, nome_arquivo) ou None.
    """
    if not object_path or not str(object_path).strip():
        return None
    caminho = str(object_path).strip()

    # Fallback local restrito ao diretório base configurado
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
    """Renderiza botão de download autenticado sem expor URL pública."""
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
# 7. PAINEL ADMIN: CADASTRAR / GERENCIAR ORIENTADORES
# ---------------------------------------------------------------------------
def render_admin_orientadores() -> None:
    """Visível apenas para orientadores com Is_Admin = 'Sim'."""
    if not orientador_atual()["is_admin"]:
        return

    st.subheader("Gerenciar Orientadores")
    engine = get_engine()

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
                    ("Orientador_ID", "Nome", "Email", "Senha_Hash", "Ativo", "Is_Admin")
                VALUES
                    (:oid, :nome, :email, :senha_hash, 'Sim', :admin)
                ON CONFLICT ("Orientador_ID") DO UPDATE
                SET "Nome" = EXCLUDED."Nome",
                    "Email" = EXCLUDED."Email",
                    "Senha_Hash" = EXCLUDED."Senha_Hash",
                    "Ativo" = 'Sim',
                    "Is_Admin" = EXCLUDED."Is_Admin"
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
                    },
                )
            st.success(f"Orientador '{nome.strip()}' salvo com sucesso.")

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