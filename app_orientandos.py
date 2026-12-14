import base64
import hmac
import io
import os
import re
import smtplib
import unicodedata
from contextlib import contextmanager
from datetime import date, datetime, time, timedelta, timezone
from email.message import EmailMessage
from urllib.parse import quote
from xml.sax.saxutils import escape

import docx
import openpyxl
import pandas as pd
import streamlit as st
from dateutil.relativedelta import relativedelta
from lxml import etree
from pypdf import PdfReader

# ============================================================ CONFIGURAÇÃO


def _segredo(chave: str, env: str, padrao: str = "") -> str:
    """Lê de st.secrets, depois de variável de ambiente, depois do padrão."""
    try:
        valor = st.secrets.get(chave)
    except Exception:
        valor = None
    return valor or os.environ.get(env, padrao)


ARQUIVO_DB = "controle_orientandos.xlsx"
PASTA_PLANOS = "planos_trabalho"
SENHA_ORIENTADOR_PADRAO = "admin2026"
SENHA_ORIENTADOR = _segredo("SENHA_ORIENTADOR", "SENHA_ORIENTADOR", SENHA_ORIENTADOR_PADRAO)
EMAIL_ORIENTADOR_PADRAO = ""
CANDIDATOS_LOGO = [
    "Gemini_Generated_Image_v48pvuv48pvuv48p.jpg",
    "logo_orientandos.jpg",
    "logo_orientandos.png",
    "logo.jpg",
    "logo.png",
]


def _resolver_caminho_logo() -> str | None:
    base_dir = os.path.dirname(os.path.abspath(__file__))
    for nome in CANDIDATOS_LOGO:
        for caminho in (nome, os.path.join(base_dir, nome)):
            if os.path.isfile(caminho):
                return caminho
    return None


@st.cache_data(show_spinner=False)
def logo_como_data_uri() -> str | None:
    """Procura o ícone/logo da plataforma e o devolve embutido em base64."""
    caminho = _resolver_caminho_logo()
    if not caminho:
        return None
    mime = "image/png" if caminho.lower().endswith(".png") else "image/jpeg"
    with open(caminho, "rb") as f_img:
        return f"data:{mime};base64,{base64.b64encode(f_img.read()).decode('ascii')}"


_LOGO_PATH = _resolver_caminho_logo()
st.set_page_config(
    page_title="Portal Acadêmico · Pós-Graduação",
    page_icon=_LOGO_PATH if _LOGO_PATH else "🎓",
    layout="wide",
    initial_sidebar_state="auto",
)

_VERSAO_ST = tuple(int(n) for n in re.findall(r"\d+", st.__version__)[:2])
FULL = {"width": "stretch"} if _VERSAO_ST >= (1, 50) else {"use_container_width": True}

TOPICOS_ORIENTANDO = [
    "📋 Plano de Trabalho",
    "🗣️ Orientações e Avanços",
    "📚 Disciplinas e Créditos",
    "📝 Produção Científica e Técnica",
    "📌 Outras Atividades",
]

DESCRICOES_TOPICOS = {
    "📋 Plano de Trabalho": "Metas, etapas e cronograma",
    "🗣️ Orientações e Avanços": "Reuniões e entregas parciais",
    "📚 Disciplinas e Créditos": "Matrícula e aproveitamento",
    "📝 Produção Científica e Técnica": "Artigos, capítulos e eventos",
    "📌 Outras Atividades": "Estágio docência e extensões",
}

PENDENTE = {"Validacao_Status": "Pendente validação", "Origem_Registro": "Orientando"}
OFICIAL = {"Validacao_Status": "Aprovado", "Origem_Registro": "Orientador"}
STATUS_ATIVOS_VALIDACAO = ("Pendente validação", "Aprovado", "Modificações solicitadas")

COMANDOS = {
    "Visualizar Ficha de Orientando": "🔎",
    "Cadastrar Novo Orientando": "👤",
    "Registrar Prorrogação de Prazo": "⏳",
    "Catálogo de Disciplinas": "📖",
    "Lançar Disciplina / Créditos": "🎓",
    "Plano de Trabalho (Upload e Acompanhamento)": "📋",
    "Registrar Orientação / Avanços": "🗣️",
    "Registrar Produção Científica/Técnica": "📝",
    "Agendar / Atualizar Banca": "📅",
    "Registrar Atividade Realizada": "📌",
    "Editar Tabelas Diretamente": "📊",
}
COMANDOS_INICIAIS = list(COMANDOS)
MENU_ORIENTADOR = [
    "Início (Painel de Comandos)",
    "Validar Sugestões dos Orientandos",
    "Calendário e E-mail de Reuniões",
] + COMANDOS_INICIAIS

REGRAS_CREDITOS = {
    "Mestrado": {
        "total_minimo": 24.0,
        "Obrigatórias": 4.0,
        "Eletivas / Validação": 8.0,
        "Atividades Complementares": 2.0,
        "Trabalho de Conclusão": 6.0,
    },
    "Doutorado": {
        "total_minimo": 36.0,
        "Obrigatórias": 4.0,
        "Eletivas / Validação": 12.0,
        "Atividades Complementares": 4.0,
        "Trabalho de Conclusão": 12.0,
    },
}
CATEGORIAS_CREDITO = list(REGRAS_CREDITOS["Mestrado"])[1:]
STATUS_PLANO_VALIDOS = ["Não iniciado", "Em andamento", "Concluído", "Atrasado"]
FINALIDADES_PLANO = ["Acompanhamento Semestral", "Ingresso/Matrícula", "Bolsa/Pesquisa", "Estágio de Docência"]
ETAPAS_BANCA = ["Qualificação", "Defesa"]
RESULTADOS_BANCA = ["Agendada", "Aprovado", "Aprovado com reformulações", "Reprovado"]
VINCULOS_BANCA = ["Interno", "Externo", "Coorientador(a)"]

MAPA_TIPO_CREDITO = {
    "Obrigatória": "Obrigatórias",
    "Obrigatórias": "Obrigatórias",
    "Optativa": "Eletivas / Validação",
    "Optativas": "Eletivas / Validação",
    "Eletiva": "Eletivas / Validação",
    "Eletivas": "Eletivas / Validação",
    "Eletivas / Validação": "Eletivas / Validação",
    "Validação de Créditos": "Eletivas / Validação",
    "Comp. Científica": "Atividades Complementares",
    "Comp. Técnica": "Atividades Complementares",
    "Atividade Complementar": "Atividades Complementares",
    "Atividades Complementares": "Atividades Complementares",
    "Trabalho de Conclusão": "Trabalho de Conclusão",
    "Dissertação": "Trabalho de Conclusão",
    "Tese": "Trabalho de Conclusão",
}

ROTULOS_CAMPOS_PLANO = {
    "Titulo_Provisorio": "Título provisório",
    "ORCID": "ORCID",
    "PPG_Instituicao": "Programa de Pós-Graduação (PPG) / Instituição",
    "Area_Linha_Pesquisa": "Área de concentração e linha de pesquisa",
    "Orientador": "Orientador(a)",
    "Coorientador": "Coorientador(a)",
    "Bolsa_Financiamento": "Bolsa / Financiamento",
    "Finalidade_Plano": "Finalidade do plano",
    "Resumo": "Resumo",
    "Justificativa_Relevancia": "Justificativa e relevância",
    "Objetivo_Geral": "Objetivo geral",
    "Objetivos_Especificos": "Objetivos específicos",
    "Referencial_Teorico_Hipoteses": "Referencial teórico / Hipótese / Questões",
    "Metodologia": "Metodologia",
    "Aspectos_Eticos_Legais": "Aspectos éticos e legais",
    "Tipos_Formatos_Dados": "Tipos e formatos dos dados (FAIR)",
    "Repositorio_DOI": "Repositório confiável e identificador persistente (DOI)",
    "Metadados_Documentacao": "Metadados e documentação",
    "Licenciamento_Aberto": "Licenciamento aberto",
    "Prazo_Restricoes_LGPD": "Prazo de abertura, restrições e LGPD",
    "Atividades_Formativas": "Atividades formativas do curso",
    "Produtos_Resultados_Esperados": "Produtos e resultados esperados",
    "Cronograma_Semestres": "Cronograma de execução",
    "Referencias_Bibliograficas": "Referências bibliográficas",
    "Local_Data_Assinaturas": "Local, data e assinaturas",
    "Progresso_Pct": "Andamento geral (%)",
    "Status": "Status",
    "Observacoes": "Observações complementares",
}
CAMPOS_PLANO_ESTRUTURADO = list(ROTULOS_CAMPOS_PLANO)
CAMPOS_TEXTO_PLANO = [c for c in CAMPOS_PLANO_ESTRUTURADO if c not in ("Progresso_Pct", "Status")]

EXEMPLOS_PLANO = {c: "" for c in CAMPOS_PLANO_ESTRUTURADO} | {
    "ORCID": "0000-0000-0000-0000",
    "Bolsa_Financiamento": "Sem bolsa",
    "Finalidade_Plano": FINALIDADES_PLANO[0],
    "Licenciamento_Aberto": "CC BY 4.0",
    "Cronograma_Semestres": (
        "Etapa 1 (de 03/2026 até 08/2026): Revisão bibliográfica e delimitação metodológica\n"
        "Etapa 2 (de 09/2026 até 02/2027): Coleta e curadoria inicial dos dados"
    ),
    "Progresso_Pct": 0,
    "Status": "Não iniciado",
}

ESTRUTURA_ABAS = {
    "Orientandos": "Matricula Nome Email Nivel Ano_Entrada Meses_Prorrogacao Previsao_Conclusao Projeto Status".split(),
    "Disciplinas_Ofertadas": "Codigo Nome_Disciplina Tipo Creditos".split(),
    "Creditos": (
        "ID Matricula Codigo_Disciplina Tipo Atividade_Disciplina Creditos Semestre Situacao "
        "Validacao_Status Origem_Registro"
    ).split(),
    "Plano_Trabalho": [
        "ID",
        "Matricula",
        *CAMPOS_PLANO_ESTRUTURADO,
        "Arquivo_Anexo",
        "Validacao_Status",
        "Origem_Registro",
    ],
    "Producoes": (
        "ID Matricula Categoria Tipo_Veiculo Titulo Revista_Evento Status Ano Link_DOI "
        "Validacao_Status Origem_Registro"
    ).split(),
    "Bancas": (
        "ID Matricula Etapa Data Hora Local_Link Membro_1_Presidente Membro_2 Membro_3 "
        "Membro_4_Suplente Resultado"
    ).split(),
    "Orientacoes": (
        "ID Matricula Data Pauta_Avancos Orientacoes_Repassadas Proximos_Passos Prazo "
        "Validacao_Status Origem_Registro"
    ).split(),
    "Atividades": "ID Matricula Data Descricao_Atividade Horas_Creditos Validacao_Status Origem_Registro".split(),
    "Reunioes": (
        "ID Matricula Nome_Orientando Email_Orientando Email_Orientador Data_Reuniao Hora Local_Link "
        "Pauta Email_Enviado"
    ).split(),
}

MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

CSS_RESPONSIVO = """
<style>
@import url('https://fonts.googleapis.com/css2?family=PT+Sans:wght@400;700&family=Spline+Sans+Mono:wght@400;500;600&family=Yrsa:wght@600;700&display=swap');

:root {
    --purple: #4C2A85;
    --purple-dark: #260058;
    --purple-soft: #EBDCFF;
    --open-access: #E86A17;
    --open-access-soft: #FFEDE6;
    --teal: #0F766E;
    --teal-soft: #9CF2E8;
    --surface: #F8F7FC;
    --surface-card: #FFFFFF;
    --surface-subtle: #F1EEF9;
    --ink: #1E1B2E;
    --muted: #4A4551;
    --border: #E2DDF0;
    --border-strong: #7B7482;
    --success-bg: #E6F4EC;
    --success-fg: #0B462B;
    --font-display: 'Yrsa', Georgia, serif;
    --font-body: 'PT Sans', system-ui, sans-serif;
    --font-mono: 'Spline Sans Mono', monospace;
}

.stApp {
    background-color: var(--surface);
    color: var(--ink);
    font-family: var(--font-body);
}
.block-container {
    max-width: 1280px;
    padding-top: 1.5rem;
    padding-bottom: 2.5rem;
}
h1, h2, h3, .stitch-display {
    font-family: var(--font-display) !important;
    color: var(--ink);
}

/* Sidebar */
section[data-testid="stSidebar"] {
    background-color: var(--surface-card);
    border-right: 1px solid var(--border);
}
.sidebar-brand {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 12px;
    margin-bottom: 12px;
    border-radius: 12px;
    background: var(--surface-subtle);
    border: 1px solid var(--border);
    border-left: 4px solid var(--purple);
}
.sidebar-brand img {
    width: 48px;
    height: 48px;
    object-fit: contain;
    border-radius: 8px;
    background: var(--surface-card);
    padding: 2px;
    border: 1px solid var(--border);
    flex-shrink: 0;
}
.sidebar-brand-title {
    font-family: var(--font-display);
    font-weight: 700;
    font-size: 1.05rem;
    color: var(--purple);
    line-height: 1.15;
}
.sidebar-brand-sub {
    font-family: var(--font-body);
    font-size: 0.78rem;
    color: var(--muted);
    margin-top: 2px;
}

/* Cabeçalho / Banner unificado */
.stitch-header-card {
    background: var(--surface-card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 20px 24px;
    margin-bottom: 18px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 20px;
    flex-wrap: wrap;
}
.stitch-header-left {
    display: flex;
    align-items: center;
    gap: 16px;
}
.stitch-icon-box {
    width: 52px;
    height: 52px;
    border-radius: 10px;
    background: var(--surface-card);
    border: 1px solid var(--border);
    color: var(--purple);
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 1.5rem;
    padding: 4px;
    flex-shrink: 0;
}
.stitch-icon-box img {
    width: 100%;
    height: 100%;
    object-fit: contain;
    border-radius: 6px;
}
.stitch-h1 {
    font-family: var(--font-display) !important;
    font-size: 2.15rem;
    font-weight: 700;
    line-height: 1.1;
    letter-spacing: -0.35px;
    color: var(--purple);
    margin: 0 0 4px 0;
}
.stitch-subtitle {
    font-family: var(--font-body);
    font-size: 0.92rem;
    color: var(--muted);
    margin: 0;
}
.stitch-badge-pill {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 6px 14px;
    border-radius: 9999px;
    font-family: var(--font-body);
    font-size: 0.78rem;
    font-weight: 700;
    background: var(--purple-soft);
    color: var(--purple-dark);
    border: 1px solid rgba(76, 42, 133, 0.25);
}

/* Cartão de identificação do discente */
.stitch-student-card {
    background: var(--surface-card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 22px 24px;
    margin-bottom: 18px;
}
.stitch-student-top {
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 14px;
    flex-wrap: wrap;
    margin-bottom: 16px;
}
.stitch-student-name {
    font-family: var(--font-display) !important;
    font-size: 1.75rem;
    font-weight: 700;
    color: var(--ink);
    margin: 0 0 6px 0;
    line-height: 1.15;
}
.stitch-badges-row {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    align-items: center;
    margin-bottom: 6px;
}
.badge-teal {
    background: var(--teal-soft);
    color: #00201D;
    font-size: 0.76rem;
    font-weight: 700;
    padding: 3px 10px;
    border-radius: 9999px;
}
.badge-success {
    background: var(--success-bg);
    color: var(--success-fg);
    font-size: 0.76rem;
    font-weight: 700;
    padding: 3px 10px;
    border-radius: 9999px;
}
.badge-warning {
    background: var(--open-access-soft);
    color: #552000;
    border: 1px solid rgba(232, 106, 23, 0.45);
    font-size: 0.78rem;
    font-weight: 700;
    padding: 5px 12px;
    border-radius: 9999px;
}
.badge-purple {
    background: var(--purple-soft);
    color: var(--purple-dark);
    font-size: 0.76rem;
    font-weight: 700;
    padding: 3px 10px;
    border-radius: 9999px;
}
.stitch-meta-grid {
    display: grid;
    grid-template-columns: repeat(4, minmax(0, 1fr));
    gap: 16px;
    padding-top: 14px;
    border-top: 1px solid var(--border);
}
.stitch-meta-label {
    font-size: 0.76rem;
    font-weight: 700;
    color: var(--muted);
    display: block;
    margin-bottom: 2px;
}
.stitch-meta-val-mono {
    font-family: var(--font-mono);
    font-size: 0.86rem;
    font-weight: 600;
    color: var(--ink);
    font-variant-numeric: tabular-nums;
}
.stitch-meta-val {
    font-family: var(--font-body);
    font-size: 0.94rem;
    font-weight: 700;
    color: var(--ink);
}
.stitch-project-box {
    margin-top: 16px;
    background: var(--surface-subtle);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 12px 14px;
    font-size: 0.92rem;
    color: var(--ink);
}
.stitch-project-label {
    font-weight: 700;
    color: var(--teal);
    margin-right: 6px;
}

/* Agenda / Linha do Tempo estilo Google Agenda */
.agenda-event-card {
    background: var(--surface-card);
    border: 1px solid var(--border);
    border-left: 4px solid var(--purple);
    border-radius: 10px;
    padding: 12px 16px;
    margin-bottom: 10px;
}
.agenda-event-card.tipo-reuniao {
    border-left-color: var(--teal);
}
.agenda-event-card.tipo-banca {
    border-left-color: var(--purple);
}
.agenda-event-card.tipo-prazo {
    border-left-color: var(--open-access);
}
.agenda-event-top {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
    margin-bottom: 4px;
}
.agenda-when {
    font-family: var(--font-mono);
    font-size: 0.84rem;
    font-weight: 600;
    color: var(--purple-dark);
}
.agenda-title {
    font-size: 1rem;
    font-weight: 700;
    color: var(--ink);
    margin-bottom: 3px;
}
.agenda-meta {
    font-size: 0.86rem;
    color: var(--muted);
}

/* Painéis de acesso rápido */
[class*="st-key-painel_"] {
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 18px 20px;
    margin-bottom: 16px;
    background: var(--surface-card);
}
.topic-desc-row {
    display: flex;
    gap: 12px;
    margin-top: -4px;
    margin-bottom: 10px;
}
.topic-desc-card {
    font-size: 0.82rem;
    color: var(--muted);
    text-align: center;
    padding: 2px 4px;
}

/* Botões e métricas */
button[kind="primary"] {
    background-color: var(--open-access) !important;
    border-color: var(--open-access) !important;
    color: var(--ink) !important;
    font-family: var(--font-body) !important;
    font-weight: 700 !important;
    border-radius: 8px !important;
}
button[kind="primary"]:hover {
    background-color: #D45C0E !important;
    border-color: #D45C0E !important;
}
button[kind="secondary"] {
    background-color: var(--surface-card) !important;
    border-color: var(--border) !important;
    color: var(--ink) !important;
    font-family: var(--font-body) !important;
    font-weight: 700 !important;
    border-radius: 8px !important;
}
button[kind="secondary"]:hover {
    border-color: var(--teal) !important;
    background-color: rgba(15, 118, 110, 0.06) !important;
}
div[data-testid="stMetric"] {
    background: var(--surface-card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 14px 16px;
}
div[data-testid="stMetricLabel"] {
    font-family: var(--font-body) !important;
    font-weight: 700 !important;
    color: var(--muted) !important;
}
div[data-testid="stMetricValue"] {
    font-family: var(--font-mono) !important;
    font-variant-numeric: tabular-nums;
    color: var(--ink) !important;
}
div[data-testid="stDataFrame"] > div, div[data-testid="stDataEditor"] > div {
    overflow-x: auto !important;
}

@media (max-width: 768px) {
    .block-container {
        padding-left: 0.9rem !important;
        padding-right: 0.9rem !important;
        padding-top: 1rem !important;
    }
    .stitch-header-card, .stitch-student-card {
        padding: 16px;
    }
    .stitch-h1 {
        font-size: 1.65rem;
    }
    .stitch-meta-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
    }
    .topic-desc-row {
        flex-direction: column;
        gap: 4px;
    }
    h2 {
        font-size: 1.3rem !important;
    }
    h3 {
        font-size: 1.12rem !important;
    }
    div[data-testid="stHorizontalBlock"] {
        flex-direction: column !important;
        gap: 0.5rem !important;
    }
    div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
        width: 100% !important;
        flex: 1 1 100% !important;
        min-width: 100% !important;
    }
    div[data-testid="stMetricValue"] {
        font-size: 1.35rem !important;
    }
    button[kind="primary"], button[kind="secondary"], .stDownloadButton > button {
        width: 100% !important;
    }
}
</style>
"""

# ============================================================ IDENTIDADE VISUAL E ÍCONE


def renderizar_banner_apresentacao(titulo: str, subtitulo: str, badge: str = "Pós-Graduação"):
    logo_uri = logo_como_data_uri()
    icone_html = f'<img src="{logo_uri}" alt="Ícone da plataforma" />' if logo_uri else "🎓"
    st.markdown(
        f'<div class="stitch-header-card">'
        f'<div class="stitch-header-left">'
        f'<div class="stitch-icon-box">{icone_html}</div>'
        f'<div>'
        f'<h1 class="stitch-h1">{escape(titulo)}</h1>'
        f'<p class="stitch-subtitle">{escape(subtitulo)}</p>'
        f'</div>'
        f'</div>'
        f'<span class="stitch-badge-pill">● {escape(badge)}</span>'
        f'</div>',
        unsafe_allow_html=True,
    )


def renderizar_logo_sidebar():
    logo_uri = logo_como_data_uri()
    if logo_uri:
        st.sidebar.markdown(
            f'<div class="sidebar-brand"><img src="{logo_uri}" alt="Ícone da plataforma" /><div>'
            '<div class="sidebar-brand-title">Portal Acadêmico</div>'
            '<div class="sidebar-brand-sub">Pós-Graduação · Mestrado e Doutorado</div></div></div>',
            unsafe_allow_html=True,
        )
    else:
        st.sidebar.markdown("### 🎓 Portal Acadêmico")


# ============================================================ UTILITÁRIOS


def _txt(v) -> str:
    """Texto limpo; None e NaN viram string vazia (evita 'nan' na tela)."""
    return "" if v is None or pd.isna(v) else str(v).strip()


def _inteiro(v, padrao: int = 0) -> int:
    n = pd.to_numeric(v, errors="coerce")
    return padrao if pd.isna(n) else int(n)


def _bytes(obj) -> bytes:
    buf = io.BytesIO()
    obj.save(buf)
    return buf.getvalue()


def _chave_form(prefixo: str, mat: str) -> str:
    """Gera uma chave única por orientando e versão de limpeza para resetar campos ao trocar/salvar."""
    versao = st.session_state.get(f"_reset_{prefixo}_{mat}", 0)
    return f"{prefixo}_{mat}_{versao}"


def _resetar_form(prefixo: str, mat: str):
    """Incrementa a versão do formulário para que os widgets reabram zerados na próxima renderização."""
    chave = f"_reset_{prefixo}_{mat}"
    st.session_state[chave] = st.session_state.get(chave, 0) + 1


def _parsear_data_generica(texto: str) -> date | None:
    t = _txt(texto)
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        if t:
            try:
                return datetime.strptime(t, fmt).date()
            except ValueError:
                continue
    return None


def _parsear_data_banca(texto: str) -> date:
    return _parsear_data_generica(texto) or date.today()


def _parsear_hora_banca(texto: str) -> time:
    """Converte 'HH:MM' ou 'HH:MM:SS' para time; se vazio/inválido, retorna 14:00."""
    t = _txt(texto)
    for fmt in ("%H:%M", "%H:%M:%S"):
        if t:
            try:
                dt_h = datetime.strptime(t, fmt)
                return time(dt_h.hour, dt_h.minute)
            except ValueError:
                continue
    return time(14, 0)


def obter_regras_nivel(nivel: str) -> dict:
    return REGRAS_CREDITOS.get(str(nivel).strip(), REGRAS_CREDITOS["Mestrado"])


def normalizar_tipo_credito(tipo_val) -> str:
    return MAPA_TIPO_CREDITO.get(_txt(tipo_val), "Eletivas / Validação")


def normalizar_status_plano(val) -> str:
    s = _txt(val).lower()
    if "conclu" in s:
        return "Concluído"
    if "andamento" in s or "curso" in s:
        return "Em andamento"
    if "atras" in s:
        return "Atrasado"
    return "Não iniciado"


def normalizar_progresso_pct(val) -> int:
    num = pd.to_numeric(_txt(val).replace("%", ""), errors="coerce")
    return 0 if pd.isna(num) else int(max(0, min(100, round(float(num)))))


def nome_arquivo_seguro(nome_original: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]", "_", nome_original)


def proximo_id(df: pd.DataFrame) -> int:
    if df.empty or "ID" not in df.columns:
        return 1
    nums = pd.to_numeric(df["ID"], errors="coerce").dropna()
    return int(nums.max()) + 1 if not nums.empty else 1


def filtrar_matricula(df: pd.DataFrame, mat: str) -> pd.DataFrame:
    if df.empty or "Matricula" not in df.columns:
        return df
    alvo = str(mat).strip()
    return df[df["Matricula"].astype(str).str.strip() == alvo]


def _matricula_participa_evento(celula_mat: str, mat_alvo: str) -> bool:
    alvo = str(mat_alvo).strip()
    if not alvo:
        return False
    partes = [p.strip() for p in re.split(r"[,;]", _txt(celula_mat)) if p.strip()]
    return alvo in partes


def aprovados(df: pd.DataFrame) -> pd.DataFrame:
    """Registros oficiais (Aprovado, Oficial ou sem status)."""
    mascara = df["Validacao_Status"].map(lambda v: _txt(v) in ("", "Aprovado", "Oficial")).astype(bool)
    return df[mascara]


def limite_prorrogacao(nivel: str) -> int:
    return 24 if str(nivel).strip() == "Doutorado" else 12


def calcular_previsao_conclusao(ano_entrada: int, nivel: str, meses_prorrog: int = 0) -> tuple[str, int]:
    nivel = str(nivel).strip()
    prorrog = max(0, min(int(meses_prorrog or 0), limite_prorrogacao(nivel)))
    meses_base = 47 if nivel == "Doutorado" else 23
    fim = datetime(int(ano_entrada), 3, 1) + relativedelta(months=meses_base + prorrog)
    return fim.strftime("%m/%Y"), prorrog


# ============================================================ BANCO DE DADOS (POSTGRESQL OU XLSX)


def obter_database_url() -> str:
    return _segredo("DATABASE_URL", "DATABASE_URL").strip()


def usar_postgres() -> bool:
    return bool(obter_database_url())


def _q(nome: str) -> str:
    return '"' + nome.replace('"', '""') + '"'


def _tabela_pg(aba: str) -> str:
    return _q(f"orientandos_{aba.lower()}")


COL_ORDEM = _q("_ord")


@contextmanager
def _pg():
    import psycopg2

    conn = psycopg2.connect(obter_database_url(), connect_timeout=10)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


@st.cache_resource(show_spinner=False)
def _garantir_tabelas_pg(url: str):
    with _pg() as conn, conn.cursor() as cur:
        for aba, colunas in ESTRUTURA_ABAS.items():
            definicoes = [f"{_q(c)} TEXT" for c in colunas] + [f"{COL_ORDEM} INTEGER"]
            cur.execute(f"CREATE TABLE IF NOT EXISTS {_tabela_pg(aba)} ({', '.join(definicoes)})")
            cur.execute(f"ALTER TABLE {_tabela_pg(aba)} " + ", ".join(f"ADD COLUMN IF NOT EXISTS {d}" for d in definicoes))


def inicializar_banco():
    os.makedirs(PASTA_PLANOS, exist_ok=True)
    if usar_postgres():
        _garantir_tabelas_pg(obter_database_url())
    elif not os.path.exists(ARQUIVO_DB):
        with pd.ExcelWriter(ARQUIVO_DB, engine="openpyxl") as writer:
            for aba, colunas in ESTRUTURA_ABAS.items():
                pd.DataFrame(columns=colunas).to_excel(writer, sheet_name=aba, index=False)


def recalcular_previsoes(df: pd.DataFrame) -> pd.DataFrame:
    for idx, r in df.iterrows():
        ano = pd.to_numeric(r.get("Ano_Entrada"), errors="coerce")
        if pd.isna(ano):
            continue
        previsao, prorrog = calcular_previsao_conclusao(
            int(ano), r.get("Nivel", "Mestrado"), _inteiro(r.get("Meses_Prorrogacao"))
        )
        df.at[idx, "Ano_Entrada"] = int(ano)
        df.at[idx, "Meses_Prorrogacao"] = prorrog
        df.at[idx, "Previsao_Conclusao"] = previsao
    return df


def _normalizar_tipos(df: pd.DataFrame) -> pd.DataFrame:
    df["Tipo"] = df["Tipo"].apply(normalizar_tipo_credito)
    return df


NORMALIZADORES_ABA = {
    "Orientandos": recalcular_previsoes,
    "Creditos": _normalizar_tipos,
    "Disciplinas_Ofertadas": _normalizar_tipos,
}


def normalizar_aba(aba: str, df: pd.DataFrame) -> pd.DataFrame:
    return NORMALIZADORES_ABA[aba](df) if aba in NORMALIZADORES_ABA and not df.empty else df


COLUNAS_NUMERICAS = ("ID", "Ano_Entrada", "Meses_Prorrogacao", "Creditos", "Progresso_Pct", "Ano")


def _numerizar(df: pd.DataFrame) -> pd.DataFrame:
    for col in COLUNAS_NUMERICAS:
        if col in df.columns:
            num = pd.to_numeric(df[col], errors="coerce")
            df[col] = num.where(num.notna() | df[col].isna(), df[col])
    return df


def _padronizar_dados_carregados(brutos: dict) -> dict:
    padroes = {"Validacao_Status": "Aprovado", "Origem_Registro": "Orientador"}
    dados = {}
    for aba, colunas in ESTRUTURA_ABAS.items():
        df = brutos.get(aba)
        df = pd.DataFrame(columns=colunas) if df is None else df.copy()
        for col in colunas:
            if col not in df.columns:
                df[col] = padroes.get(col)
        df = _numerizar(df[colunas])
        if "Matricula" in df.columns:
            df["Matricula"] = df["Matricula"].fillna("").astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
        dados[aba] = normalizar_aba(aba, df)
    return dados


def _assinatura(df: pd.DataFrame, colunas: list[str]) -> int:
    texto = df.reindex(columns=colunas).astype(str)
    return int(pd.util.hash_pandas_object(texto, index=False).sum()) ^ len(texto)


def _para_texto(v) -> str:
    if pd.isna(v):
        return ""
    return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)


def _ler_postgres() -> dict:
    brutos = {}
    with _pg() as conn, conn.cursor() as cur:
        for aba, colunas in ESTRUTURA_ABAS.items():
            cur.execute(
                f"SELECT {', '.join(_q(c) for c in colunas)} FROM {_tabela_pg(aba)} "
                f"ORDER BY {COL_ORDEM} NULLS LAST"
            )
            linhas = cur.fetchall()
            brutos[aba] = (
                pd.DataFrame(linhas, columns=colunas).replace("", pd.NA)
                if linhas
                else pd.DataFrame(columns=colunas)
            )
    return brutos


def _ler_xlsx() -> dict:
    xls = pd.ExcelFile(ARQUIVO_DB)
    return {
        aba: pd.read_excel(xls, sheet_name=aba, dtype={"Matricula": str})
        for aba in ESTRUTURA_ABAS
        if aba in xls.sheet_names
    }


def carregar_dados() -> dict:
    inicializar_banco()
    dados = _padronizar_dados_carregados(_ler_postgres() if usar_postgres() else _ler_xlsx())
    if usar_postgres():
        st.session_state["_assinaturas_pg"] = {a: _assinatura(df, ESTRUTURA_ABAS[a]) for a, df in dados.items()}
    return dados


def salvar_dados(dados: dict):
    os.makedirs(PASTA_PLANOS, exist_ok=True)
    if not usar_postgres():
        with pd.ExcelWriter(ARQUIVO_DB, engine="openpyxl") as writer:
            for aba, df in dados.items():
                df.to_excel(writer, sheet_name=aba, index=False)
        return

    from psycopg2.extras import execute_values

    vazio = {aba: pd.DataFrame(columns=cols) for aba, cols in ESTRUTURA_ABAS.items()}
    tabelas = {aba: dados.get(aba, vazio[aba]) for aba in ESTRUTURA_ABAS}
    antigas = st.session_state.setdefault("_assinaturas_pg", {})
    novas = {aba: _assinatura(df, ESTRUTURA_ABAS[aba]) for aba, df in tabelas.items()}
    alteradas = [aba for aba in ESTRUTURA_ABAS if novas[aba] != antigas.get(aba)]
    if not alteradas:
        return

    with _pg() as conn, conn.cursor() as cur:
        for aba in alteradas:
            colunas = ESTRUTURA_ABAS[aba]
            cur.execute(f"DELETE FROM {_tabela_pg(aba)}")
            linhas = [
                (*(_para_texto(v) for v in row), pos)
                for pos, row in enumerate(tabelas[aba].reindex(columns=colunas).itertuples(index=False))
            ]
            if linhas:
                execute_values(
                    cur,
                    f"INSERT INTO {_tabela_pg(aba)} ({', '.join(_q(c) for c in colunas)}, {COL_ORDEM}) VALUES %s",
                    linhas,
                )
    antigas.update(novas)


def gerar_excel_bytes_de_dados(dados: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for aba, colunas in ESTRUTURA_ABAS.items():
            dados.get(aba, pd.DataFrame(columns=colunas)).to_excel(writer, sheet_name=aba, index=False)
    return buf.getvalue()


def adicionar_registros(dados: dict, aba: str, registros: list[dict]):
    base = proximo_id(dados[aba]) if "ID" in ESTRUTURA_ABAS[aba] else None
    linhas = [({"ID": base + i} if base is not None else {}) | r for i, r in enumerate(registros)]
    dados[aba] = pd.concat([dados[aba], pd.DataFrame(linhas)], ignore_index=True)
    salvar_dados(dados)


def registrar(dados: dict, aba: str, registro: dict, mensagem: str):
    adicionar_registros(dados, aba, [registro])
    st.success(mensagem)


def salvar_anexo_plano(arquivo, matricula: str) -> str:
    os.makedirs(PASTA_PLANOS, exist_ok=True)
    nome = f"{matricula}_{datetime.now():%Y%m%d_%H%M%S}_{nome_arquivo_seguro(arquivo.name)}"
    with open(os.path.join(PASTA_PLANOS, nome), "wb") as f_out:
        f_out.write(arquivo.getvalue())
    return nome


def calcular_resumo_creditos(nivel: str, df_aluno: pd.DataFrame) -> dict:
    regras = obter_regras_nivel(nivel)
    validos = aprovados(df_aluno)
    situacao = validos["Situacao"].astype(str).str.strip()
    cred = pd.to_numeric(validos["Creditos"], errors="coerce").fillna(0)
    concluido = situacao == "Concluído"

    total_minimo = float(regras["total_minimo"])
    total_vencido = float(cred[concluido].sum())
    total_falta = max(0.0, total_minimo - total_vencido)

    categorias, soma_faltas = {}, 0.0
    for cat in CATEGORIAS_CREDITO:
        venc = float(cred[concluido & (validos["Tipo"] == cat)].sum())
        falta = max(0.0, float(regras[cat]) - venc)
        soma_faltas += falta
        categorias[cat] = {"vencido": venc, "meta": float(regras[cat]), "falta": falta}

    return {
        "total_minimo": total_minimo,
        "total_vencido": total_vencido,
        "total_falta": total_falta,
        "total_em_curso": float(cred[situacao == "Em curso"].sum()),
        "faltam_adicionais_total": max(0.0, total_falta - soma_faltas),
        "categorias": categorias,
    }


def _parsear_item_banca(texto: str) -> dict:
    t = _txt(texto)
    if not t:
        return {"nome": "", "vinculo": VINCULOS_BANCA[0]}
    m_tag = re.match(r"^(.*?)\s*\[(Interno|Externo|Coorientador\(a\))\]\s*$", t, flags=re.IGNORECASE)
    if m_tag:
        v_raw = m_tag.group(2).lower()
        vinc = "Externo" if "extern" in v_raw else "Coorientador(a)" if "coorient" in v_raw else "Interno"
        return {"nome": m_tag.group(1).strip(), "vinculo": vinc}
    low = t.lower()
    if "extern" in low:
        vinc = "Externo"
    elif "coorient" in low:
        vinc = "Coorientador(a)"
    else:
        vinc = "Interno"
    return {"nome": t, "vinculo": vinc}


def _formatar_item_banca(nome: str, vinculo: str) -> str:
    n = nome.strip()
    if not n:
        return ""
    if re.search(r"\[(Interno|Externo|Coorientador\(a\))\]\s*$", n, flags=re.IGNORECASE):
        return n
    return f"{n} [{vinculo}]"


def _extrair_lista_membros_banca(row: pd.Series | None) -> tuple[list[dict], list[dict]]:
    if row is None:
        return (
            [{"nome": "", "vinculo": "Interno"}, {"nome": "", "vinculo": "Externo"}],
            [{"nome": "", "vinculo": "Interno"}],
        )

    titulares: list[dict] = []
    for col in ("Membro_2", "Membro_3"):
        bruto = _txt(row.get(col))
        if not bruto:
            continue
        for parte in [p.strip() for p in bruto.split("\n") if p.strip()]:
            titulares.append(_parsear_item_banca(parte))

    suplentes: list[dict] = []
    bruto_sup = _txt(row.get("Membro_4_Suplente"))
    if bruto_sup:
        partes_sup = [p.strip() for p in bruto_sup.split("\n") if p.strip()]
        if len(partes_sup) == 1 and " / " in partes_sup[0]:
            partes_sup = [p.strip() for p in partes_sup[0].split(" / ") if p.strip()]
        for parte in partes_sup:
            suplentes.append(_parsear_item_banca(parte))

    if not titulares:
        titulares = [{"nome": "", "vinculo": "Interno"}, {"nome": "", "vinculo": "Externo"}]
    if not suplentes:
        suplentes = [{"nome": "", "vinculo": "Interno"}]
    return titulares, suplentes


def _consolidar_lista_banca(itens: list[dict]) -> str:
    linhas = [_formatar_item_banca(it.get("nome", ""), it.get("vinculo", "Interno")) for it in itens]
    return "\n".join(x for x in linhas if x)


def obter_banca_etapa(df_bancas_aluno: pd.DataFrame, etapa: str) -> tuple[int | None, pd.Series | None]:
    if df_bancas_aluno.empty:
        return None, None
    etapa_norm = etapa.strip().lower()
    sub = df_bancas_aluno[df_bancas_aluno["Etapa"].astype(str).str.strip().str.lower() == etapa_norm]
    if sub.empty:
        return None, None
    campos_chave = ["Data", "Hora", "Local_Link", "Membro_1_Presidente", "Membro_2", "Membro_3", "Membro_4_Suplente"]
    melhor_idx = None
    melhor_score = (-1, -1)
    for pos, (idx, row) in enumerate(sub.iterrows()):
        preenchidos = sum(1 for c in campos_chave if _txt(row.get(c)))
        score = (preenchidos, pos)
        if score >= melhor_score:
            melhor_score = score
            melhor_idx = idx
    return melhor_idx, sub.loc[melhor_idx]


def salvar_banca_etapa(dados: dict, mat: str, registro: dict):
    df_aluno = filtrar_matricula(dados["Bancas"], mat)
    idx_existente, _ = obter_banca_etapa(df_aluno, registro["Etapa"])
    if idx_existente is not None:
        for col, val in registro.items():
            dados["Bancas"].at[idx_existente, col] = val
        salvar_dados(dados)
    else:
        adicionar_registros(dados, "Bancas", [{"Matricula": mat, **registro}])


# ============================================================ AGENDA UNIFICADA (ESTILO GOOGLE AGENDA)


def coletar_eventos_agenda(dados: dict, matricula_filtro: str | None = None) -> list[dict]:
    """Reúne reuniões, bancas e prazos de orientação em ordem cronológica."""
    alunos_df = dados.get("Orientandos", pd.DataFrame())
    mapa_nomes = {}
    if not alunos_df.empty:
        for _, r in alunos_df.iterrows():
            m = _txt(r.get("Matricula"))
            if m:
                mapa_nomes[m] = _txt(r.get("Nome")) or m

    eventos: list[dict] = []

    # 1. Reuniões
    df_reun = dados.get("Reunioes", pd.DataFrame())
    if not df_reun.empty:
        for idx, r in df_reun.iterrows():
            mat_cel = _txt(r.get("Matricula"))
            if matricula_filtro and not _matricula_participa_evento(mat_cel, matricula_filtro):
                continue
            dt_obj = _parsear_data_generica(r.get("Data_Reuniao"))
            hora_txt = _txt(r.get("Hora")) or "14:00"
            nome_exib = _txt(r.get("Nome_Orientando"))
            if matricula_filtro and matricula_filtro in mapa_nomes:
                nome_exib = mapa_nomes[matricula_filtro]
            pauta = _txt(r.get("Pauta"))
            local = _txt(r.get("Local_Link"))
            eventos.append({
                "id_unico": f"reun_{idx}",
                "categoria": "Reunião",
                "classe_css": "tipo-reuniao",
                "icone": "🗓️",
                "data_obj": dt_obj,
                "data_str": _txt(r.get("Data_Reuniao")) or "Sem data",
                "hora_str": hora_txt,
                "titulo": f"Reunião de Orientação — {nome_exib or mat_cel}",
                "subtitulo": pauta or "Acompanhamento de orientação",
                "local": local or "A combinar",
                "matricula": mat_cel,
                "orientando": nome_exib or mat_cel,
                "status_extra": _txt(r.get("Email_Enviado")),
            })

    # 2. Bancas (Qualificação e Defesa)
    df_ban = dados.get("Bancas", pd.DataFrame())
    if not df_ban.empty:
        for idx, r in df_ban.iterrows():
            mat_cel = _txt(r.get("Matricula"))
            if matricula_filtro and not _matricula_participa_evento(mat_cel, matricula_filtro):
                continue
            dt_obj = _parsear_data_generica(r.get("Data"))
            hora_txt = _txt(r.get("Hora")) or "14:00"
            etapa = _txt(r.get("Etapa")) or "Banca"
            nome_al = mapa_nomes.get(mat_cel, mat_cel or "Orientando")
            resultado = _txt(r.get("Resultado")) or "Agendada"
            presidente = _txt(r.get("Membro_1_Presidente"))
            detalhe = f"Situação: {resultado}" + (f" · Presidente: {presidente}" if presidente else "")
            eventos.append({
                "id_unico": f"banca_{idx}",
                "categoria": "Banca",
                "classe_css": "tipo-banca",
                "icone": "🎓",
                "data_obj": dt_obj,
                "data_str": _txt(r.get("Data")) or "A definir",
                "hora_str": hora_txt,
                "titulo": f"Banca de {etapa} — {nome_al}",
                "subtitulo": detalhe,
                "local": _txt(r.get("Local_Link")) or "A definir",
                "matricula": mat_cel,
                "orientando": nome_al,
                "status_extra": resultado,
            })

    # 3. Prazos registrados em Orientações
    df_ori = dados.get("Orientacoes", pd.DataFrame())
    if not df_ori.empty:
        for idx, r in df_ori.iterrows():
            prazo_txt = _txt(r.get("Prazo"))
            if not prazo_txt:
                continue
            mat_cel = _txt(r.get("Matricula"))
            if matricula_filtro and not _matricula_participa_evento(mat_cel, matricula_filtro):
                continue
            dt_obj = _parsear_data_generica(prazo_txt)
            nome_al = mapa_nomes.get(mat_cel, mat_cel or "Orientando")
            passos = _txt(r.get("Proximos_Passos")) or _txt(r.get("Pauta_Avancos")) or "Entrega prevista"
            eventos.append({
                "id_unico": f"prazo_{idx}",
                "categoria": "Prazo",
                "classe_css": "tipo-prazo",
                "icone": "⏳",
                "data_obj": dt_obj,
                "data_str": prazo_txt,
                "hora_str": "Prazo",
                "titulo": f"Prazo / Entrega — {nome_al}",
                "subtitulo": passos,
                "local": "Acompanhamento de orientação",
                "matricula": mat_cel,
                "orientando": nome_al,
                "status_extra": prazo_txt,
            })

    hoje = date.today()

    def _chave_ordenacao(ev: dict):
        d = ev["data_obj"]
        if d is None:
            return (2, date.max, ev["hora_str"])
        passado = 1 if d < hoje else 0
        return (passado, d, ev["hora_str"])

    eventos.sort(key=_chave_ordenacao)
    return eventos


def renderizar_agenda_eventos(
    dados: dict,
    escopo_key: str,
    matricula_fixa: str | None = None,
    titulo_secao: str = "📅 Agenda de Eventos Agendados",
    subtitulo_secao: str = "Próximas reuniões, bancas e prazos em ordem cronológica (com exportação .ics para seu calendário).",
):
    eventos = coletar_eventos_agenda(dados, matricula_filtro=matricula_fixa)
    hoje = date.today()

    with st.container(border=True):
        st.subheader(titulo_secao)
        st.caption(subtitulo_secao)

        if not eventos:
            st.info("Nenhum evento agendado ou prazo registrado até o momento.")
            return

        f1, f2, f3 = st.columns([1.4, 1.4, 2.2])
        periodo_filtro = f1.selectbox(
            "Período",
            ["Próximos e hoje", "Todos os eventos", "Concluídos / Passados"],
            key=f"ag_per_{escopo_key}",
        )
        tipo_filtro = f2.selectbox(
            "Tipo de evento",
            ["Todos", "Reunião", "Banca", "Prazo"],
            key=f"ag_tipo_{escopo_key}",
        )

        opcoes_aluno = ["Todos"]
        if not matricula_fixa:
            nomes_disp = sorted({ev["orientando"] for ev in eventos if ev["orientando"]})
            opcoes_aluno += nomes_disp
            aluno_filtro = f3.selectbox("Orientando", opcoes_aluno, key=f"ag_al_{escopo_key}")
        else:
            aluno_filtro = "Todos"
            f3.markdown(
                f"<div style='padding-top:26px;font-size:0.86rem;color:var(--muted);'>"
                f"Exibindo agenda de <b>{escape(eventos[0]['orientando'])}</b></div>",
                unsafe_allow_html=True,
            )

        filtrados = []
        for ev in eventos:
            d = ev["data_obj"]
            if periodo_filtro == "Próximos e hoje" and d is not None and d < hoje:
                continue
            if periodo_filtro == "Concluídos / Passados" and (d is None or d >= hoje):
                continue
            if tipo_filtro != "Todos" and ev["categoria"] != tipo_filtro:
                continue
            if aluno_filtro != "Todos" and ev["orientando"] != aluno_filtro:
                continue
            filtrados.append(ev)

        if not filtrados:
            st.info("Nenhum evento corresponde aos filtros selecionados.")
            return

        for ev in filtrados[:15]:
            dt_exib = ev["data_obj"] or hoje
            hora_ics = ev["hora_str"] if ":" in ev["hora_str"] else "09:00"
            ics_txt = gerar_ics_reuniao(ev["titulo"], dt_exib, hora_ics, ev["local"], ev["subtitulo"])

            c_card, c_ics = st.columns([4.2, 1.1])
            with c_card:
                when_txt = f"{ev['data_str']} · {ev['hora_str']}" if ev["hora_str"] != "Prazo" else f"Prazo: {ev['data_str']}"
                badge_cls = (
                    "badge-teal"
                    if ev["categoria"] == "Reunião"
                    else "badge-purple"
                    if ev["categoria"] == "Banca"
                    else "badge-warning"
                )
                st.markdown(
                    f'<div class="agenda-event-card {ev["classe_css"]}">'
                    f'<div class="agenda-event-top">'
                    f'<span class="agenda-when">{ev["icone"]} {escape(when_txt)}</span>'
                    f'<span class="{badge_cls}">{escape(ev["categoria"])}</span>'
                    f"</div>"
                    f'<div class="agenda-title">{escape(ev["titulo"])}</div>'
                    f'<div class="agenda-meta"><b>Local:</b> {escape(ev["local"])} · {escape(ev["subtitulo"])}</div>'
                    f"</div>",
                    unsafe_allow_html=True,
                )
            with c_ics:
                st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)
                st.download_button(
                    label="📆 .ics",
                    data=ics_txt.encode("utf-8"),
                    mime="text/calendar",
                    file_name=f"{ev['id_unico']}_{escopo_key}.ics",
                    key=f"dl_ag_{escopo_key}_{ev['id_unico']}",
                    **FULL,
                )

        if len(filtrados) > 15:
            st.caption(f"Mostrando os 15 eventos mais próximos de {len(filtrados)} encontrados.")


# ============================================================ PLANO DE TRABALHO: MODELOS E IMPORTAÇÃO


def _linhas_modelo() -> list[tuple]:
    return [(c, ROTULOS_CAMPOS_PLANO[c], EXEMPLOS_PLANO[c]) for c in CAMPOS_PLANO_ESTRUTURADO]


def gerar_modelo_excel_plano() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Plano_Trabalho"
    ws.append(["Campo", "Rotulo", "Valor"])
    for linha in _linhas_modelo():
        ws.append(list(linha))
    return _bytes(wb)


def gerar_modelo_docx_plano() -> bytes:
    doc = docx.Document()
    doc.add_heading("PLANO DE TRABALHO DE PÓS-GRADUAÇÃO (CIÊNCIA ABERTA / FAIR)", level=1)
    doc.add_paragraph("Preencha a coluna 'Valor' para cada campo do plano de trabalho e faça o upload no sistema.")
    tabela = doc.add_table(rows=1, cols=3)
    for cel, titulo in zip(tabela.rows[0].cells, ("Campo", "Seção / Item", "Valor")):
        cel.text = titulo
    for linha in _linhas_modelo():
        for cel, valor in zip(tabela.add_row().cells, linha):
            cel.text = str(valor)
    return _bytes(doc)


def gerar_modelo_rdf_plano() -> bytes:
    tags = "\n".join(f"    <pt:{c}>{escape(str(EXEMPLOS_PLANO[c]))}</pt:{c}>" for c in CAMPOS_PLANO_ESTRUTURADO)
    rdf = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        "<rdf:RDF\n"
        '    xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"\n'
        '    xmlns:pt="http://example.org/plano-trabalho-pos#">\n\n'
        '  <pt:PlanoTrabalho rdf:about="http://example.org/plano-trabalho-pos#plano-1">\n'
        f"{tags}\n  </pt:PlanoTrabalho>\n\n"
        "</rdf:RDF>\n"
    )
    return rdf.encode("utf-8")


def _slug(texto) -> str:
    t = unicodedata.normalize("NFKD", str(texto).strip().lower())
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "_", t).strip("_")


def _montar_mapa_chaves() -> dict:
    mapa = {}
    for campo, rotulo in ROTULOS_CAMPOS_PLANO.items():
        mapa[_slug(campo)] = mapa[_slug(rotulo)] = campo
    mapa.update({
        "titulo": "Titulo_Provisorio",
        "programa_de_pos_graduacao_ppg": "PPG_Instituicao",
        "coorientador_a_se_houver": "Coorientador",
        "bolsa_financiamento_agencia": "Bolsa_Financiamento",
        "referencial_teorico_hipotese": "Referencial_Teorico_Hipoteses",
        "aspectos_eticos_e_legais_se_aplicavel": "Aspectos_Eticos_Legais",
        "tipos_e_formatos_dos_dados": "Tipos_Formatos_Dados",
        "repositorio_confiavel_e_identificador_persistente": "Repositorio_DOI",
        "cronograma_de_execucao_semestres": "Cronograma_Semestres",
        "progresso": "Progresso_Pct",
    })
    return mapa


MAPA_CHAVES_PLANO = _montar_mapa_chaves()


def _normalizar_chave_campo(texto) -> str | None:
    return MAPA_CHAVES_PLANO.get(_slug(texto)) if texto else None


def _registro_vazio() -> dict:
    return {c: "" for c in CAMPOS_PLANO_ESTRUTURADO}


def _limpar_df_plano_estruturado(df_bruto: pd.DataFrame) -> pd.DataFrame:
    if df_bruto.empty:
        return pd.DataFrame(columns=CAMPOS_PLANO_ESTRUTURADO)
    df = df_bruto.reindex(columns=CAMPOS_PLANO_ESTRUTURADO).copy()
    df["Progresso_Pct"] = df["Progresso_Pct"].apply(normalizar_progresso_pct)
    df["Status"] = df["Status"].apply(normalizar_status_plano)
    for col in CAMPOS_TEXTO_PLANO:
        df[col] = df[col].fillna("").astype(str).str.strip()
    return df[(df[CAMPOS_TEXTO_PLANO] != "").any(axis=1)].reset_index(drop=True)


def _ler_plano_excel(raw: bytes):
    xls = pd.ExcelFile(io.BytesIO(raw))
    aba = "Plano_Trabalho" if "Plano_Trabalho" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(xls, sheet_name=aba)
    cols = {str(c).strip().lower(): c for c in reversed(df.columns)}
    if {"campo", "valor"} <= cols.keys():
        reg = _registro_vazio()
        for _, r in df.iterrows():
            chave = _normalizar_chave_campo(r.get(cols["campo"]))
            if chave:
                reg[chave] = _txt(r.get(cols["valor"]))
        df = pd.DataFrame([reg])
    return df, f"do Excel (aba '{aba}')"


def _ler_plano_docx(raw: bytes):
    doc = docx.Document(io.BytesIO(raw))
    reg = _registro_vazio()
    for tabela in doc.tables:
        for row in tabela.rows:
            celulas = [c.text.strip() for c in row.cells]
            if len(celulas) >= 2 and (chave := _normalizar_chave_campo(celulas[0])):
                reg[chave] = celulas[-1]
    for p in doc.paragraphs:
        if ":" in p.text:
            esq, dir_txt = p.text.strip().split(":", 1)
            chave = _normalizar_chave_campo(esq)
            if chave and not reg[chave]:
                reg[chave] = dir_txt.strip()
    return pd.DataFrame([reg]), "do documento Word (.docx)"


def _ler_plano_rdf(raw: bytes):
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    root = etree.fromstring(raw, parser)
    planos = []
    for elem in root.iter():
        if etree.QName(elem).localname.lower() in {"planotrabalho", "metaplano", "plano"}:
            reg = _registro_vazio()
            for filho in elem:
                if chave := _normalizar_chave_campo(etree.QName(filho).localname):
                    reg[chave] = (filho.text or "").strip()
            planos.append(reg)
    if not planos:
        reg = _registro_vazio()
        for elem in root.iter():
            if chave := _normalizar_chave_campo(etree.QName(elem).localname):
                reg[chave] = (elem.text or "").strip()
        planos.append(reg)
    return pd.DataFrame(planos), "do arquivo RDF"


def _ler_plano_pdf(raw: bytes):
    reader = PdfReader(io.BytesIO(raw))
    reg, atual = _registro_vazio(), None
    for pagina in reader.pages:
        for linha in (pagina.extract_text() or "").splitlines():
            linha = linha.strip()
            if not linha:
                continue
            if ":" in linha:
                esq, dir_txt = linha.split(":", 1)
                if chave := _normalizar_chave_campo(esq):
                    atual = chave
                    reg[atual] = dir_txt.strip()
                    continue
            if atual:
                reg[atual] = f"{reg[atual]}\n{linha}".strip()
    return pd.DataFrame([reg]), "do PDF"


LEITORES_PLANO = {
    (".xlsx", ".xls"): _ler_plano_excel,
    (".docx",): _ler_plano_docx,
    (".rdf", ".xml"): _ler_plano_rdf,
    (".pdf",): _ler_plano_pdf,
}


def extrair_itens_plano_arquivo(arquivo) -> tuple[pd.DataFrame, str]:
    vazio = pd.DataFrame(columns=CAMPOS_PLANO_ESTRUTURADO)
    nome = arquivo.name.lower()
    leitor = next((f for exts, f in LEITORES_PLANO.items() if nome.endswith(exts)), None)
    if leitor is None:
        return vazio, "Formato não suportado para leitura automática. Use .xlsx, .docx, .rdf ou .pdf."
    try:
        bruto, origem = leitor(arquivo.getvalue())
        df = _limpar_df_plano_estruturado(bruto)
        return df, f"Extraído(s) {len(df)} plano(s) {origem}."
    except Exception as exc:
        return vazio, f"Erro ao interpretar o arquivo: {exc}"


# ============================================================ E-MAIL E CALENDÁRIO


def gerar_ics_reuniao(titulo: str, data_dt: date, hora_str: str, local: str, descricao: str) -> str:
    try:
        partes = str(hora_str).strip().split(":")
        hh, mm = int(partes[0]), (int(partes[1]) if len(partes) > 1 else 0)
    except Exception:
        hh, mm = 14, 0
    inicio = datetime(data_dt.year, data_dt.month, data_dt.day, hh, mm)
    fim = inicio + timedelta(hours=1)
    desc = str(descricao).replace("\r\n", "\\n").replace("\n", "\\n")
    return (
        "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Gestao Orientandos//PT\r\nBEGIN:VEVENT\r\n"
        f"DTSTAMP:{datetime.now(timezone.utc):%Y%m%dT%H%M%SZ}\r\n"
        f"DTSTART:{inicio:%Y%m%dT%H%M00}\r\nDTEND:{fim:%Y%m%dT%H%M00}\r\n"
        f"SUMMARY:{titulo}\r\nLOCATION:{local}\r\nDESCRIPTION:{desc}\r\n"
        "END:VEVENT\r\nEND:VCALENDAR\r\n"
    )


def _obter_config_smtp() -> tuple[str, int, str, str, str]:
    try:
        cfg = dict(st.secrets.get("smtp", {}))
    except Exception:
        cfg = {}
    host = cfg.get("host") or os.environ.get("SMTP_HOST", "")
    port = int(cfg.get("port") or os.environ.get("SMTP_PORT", 587))
    user = cfg.get("user") or os.environ.get("SMTP_USER", "")
    senha = cfg.get("password") or os.environ.get("SMTP_PASS", "")
    remetente = cfg.get("from_email") or os.environ.get("SMTP_FROM", user)
    return host, port, user, senha, remetente


def enviar_email_smtp(
    destinatarios: list[str], assunto: str, corpo: str, bcc: list[str] | None = None
) -> tuple[bool, str]:
    host, port, user, senha, remetente = _obter_config_smtp()
    dest = [d.strip() for d in destinatarios if d and str(d).strip()]
    ocultos = [b.strip() for b in (bcc or []) if b and str(b).strip()]

    if not dest and not ocultos:
        return False, "Nenhum e-mail de destinatário informado."
    if not (host and user and senha and remetente):
        return (
            False,
            "SMTP não configurado em secrets/variáveis de ambiente. Use o link 'Abrir E-mail Pronto' ou configure SMTP.",
        )
    try:
        msg = EmailMessage()
        msg["Subject"] = assunto
        msg["From"] = remetente
        msg["To"] = ", ".join(dest) if dest else remetente
        if ocultos:
            msg["Bcc"] = ", ".join(ocultos)
        msg.set_content(corpo)
        with smtplib.SMTP(host, port, timeout=15) as server:
            server.starttls()
            server.login(user, senha)
            server.send_message(msg)
        return True, "E-mail enviado com sucesso!"
    except Exception as exc:
        return False, f"Falha ao enviar e-mail: {exc}"


def enviar_lote_personalizado_smtp(
    itens: list[tuple[str, str]],
    assunto: str,
    modelo_corpo: str,
    email_cc: str = "",
) -> tuple[int, list[str]]:
    host, port, user, senha, remetente = _obter_config_smtp()
    if not (host and user and senha and remetente):
        return 0, ["SMTP não configurado em secrets/variáveis de ambiente."]

    enviados = 0
    erros = []
    cc_limpo = email_cc.strip()
    try:
        with smtplib.SMTP(host, port, timeout=20) as server:
            server.starttls()
            server.login(user, senha)
            for nome, email_dest in itens:
                email_limpo = email_dest.strip()
                if not email_limpo:
                    erros.append(f"{nome}: sem e-mail cadastrado")
                    continue
                try:
                    msg = EmailMessage()
                    msg["Subject"] = assunto
                    msg["From"] = remetente
                    msg["To"] = email_limpo
                    if cc_limpo:
                        msg["Cc"] = cc_limpo
                    msg.set_content(modelo_corpo.replace("{nome}", nome))
                    server.send_message(msg)
                    enviados += 1
                except Exception as exc_item:
                    erros.append(f"{nome} ({email_limpo}): {exc_item}")
    except Exception as exc_conn:
        erros.append(f"Falha na conexão SMTP: {exc_conn}")
    return enviados, erros


# ============================================================ COMPONENTES: PLANO DE TRABALHO

MODELOS_PLANO = [
    ("📊 Modelo Excel (.xlsx)", gerar_modelo_excel_plano, "xlsx", MIME_XLSX),
    ("📄 Modelo Word (.docx)", gerar_modelo_docx_plano, "docx", MIME_DOCX),
    ("🕸️ Modelo RDF (.rdf)", gerar_modelo_rdf_plano, "rdf", "application/rdf+xml"),
]


def renderizar_downloads_modelos(prefixo_key: str):
    st.markdown("#### 📥 Baixar Modelos Estruturados do Plano de Trabalho")
    st.caption(
        "Modelos com identificação, resumo/justificativa, objetivos, metodologia, diretrizes FAIR/Ciência Aberta, "
        "cronograma, referências e assinaturas."
    )
    for col, (rotulo, gerar, ext, mime) in zip(st.columns(3), MODELOS_PLANO):
        col.download_button(
            label=rotulo,
            data=gerar(),
            file_name=f"modelo_plano_trabalho_pos.{ext}",
            mime=mime,
            key=f"dl_mod_{ext}_{prefixo_key}",
        )


def _plano_ja_existe_recentemente(dados: dict, mat: str, registro: dict) -> bool:
    df_pt = filtrar_matricula(dados.get("Plano_Trabalho", pd.DataFrame()), mat)
    if df_pt.empty:
        return False
    alvo = (
        _txt(registro.get("Titulo_Provisorio")).lower(),
        _txt(registro.get("Resumo")).lower(),
        _txt(registro.get("Objetivo_Geral")).lower(),
        _txt(registro.get("Cronograma_Semestres")).lower(),
    )
    for _, linha in df_pt.iloc[-5:].iterrows():
        existente = (
            _txt(linha.get("Titulo_Provisorio")).lower(),
            _txt(linha.get("Resumo")).lower(),
            _txt(linha.get("Objetivo_Geral")).lower(),
            _txt(linha.get("Cronograma_Semestres")).lower(),
        )
        if existente == alvo and _txt(linha.get("Validacao_Status")) in (*STATUS_ATIVOS_VALIDACAO, "Oficial", ""):
            return True
    return False


def bloco_importacao_plano_arquivo(dados: dict, mat: str, padrao: dict, prefixo_key: str):
    st.markdown("#### ⬆️ Upload de Plano Preenchido (Preenchimento Automático)")
    arquivo = st.file_uploader(
        "Envie o arquivo preenchido (.xlsx, .docx, .rdf ou .pdf)",
        type=["xlsx", "docx", "rdf", "pdf"],
        key=f"up_plano_auto_{prefixo_key}_{mat}",
    )
    if arquivo is None:
        return
    df_extraido, aviso = extrair_itens_plano_arquivo(arquivo)
    st.info(aviso)
    if df_extraido.empty:
        return

    st.caption(
        "Confira ou ajuste os campos reconhecidos abaixo antes de preencher automaticamente "
        "a seção do Plano de Trabalho:"
    )
    linha0 = df_extraido.iloc[0]
    df_vert = pd.DataFrame([
        {"Campo": c, "Seção / Item": ROTULOS_CAMPOS_PLANO[c], "Valor": _txt(linha0.get(c))}
        for c in CAMPOS_PLANO_ESTRUTURADO
    ])
    df_editado = st.data_editor(df_vert, hide_index=True, key=f"prev_plano_{prefixo_key}_{mat}", **FULL)

    if st.button("📥 Preencher Plano de Trabalho Automaticamente", key=f"btn_imp_plano_{prefixo_key}_{mat}"):
        reg = _registro_vazio()
        for _, r in df_editado.iterrows():
            chave = _normalizar_chave_campo(r.get("Campo")) or _normalizar_chave_campo(r.get("Seção / Item"))
            if chave:
                reg[chave] = _txt(r.get("Valor"))
        df_valido = _limpar_df_plano_estruturado(pd.DataFrame([reg]))
        if df_valido.empty:
            st.error("Preencha pelo menos um campo relevante do plano antes de importar.")
            return
        nome_salvo = salvar_anexo_plano(arquivo, mat)
        registros = [
            {"Matricula": mat, "Arquivo_Anexo": nome_salvo, **padrao, **{c: r[c] for c in CAMPOS_PLANO_ESTRUTURADO}}
            for _, r in df_valido.iterrows()
        ]
        if padrao.get("Validacao_Status") == "Pendente validação" and _plano_ja_existe_recentemente(
            dados, mat, registros[0]
        ):
            st.warning("Este plano de trabalho já foi enviado recentemente. Evitamos a duplicação.")
            return
        adicionar_registros(dados, "Plano_Trabalho", registros)
        st.success("Plano de trabalho preenchido e salvo automaticamente!")
        st.rerun()


SECOES_FICHA_PLANO = [
    (
        "**1. Identificação e Enquadramento**",
        [
            "ORCID",
            "PPG_Instituicao",
            "Area_Linha_Pesquisa",
            "Orientador",
            "Coorientador",
            "Bolsa_Financiamento",
            "Finalidade_Plano",
        ],
    ),
    (
        "**2. Resumo, Justificativa e Objetivos**",
        ["Resumo", "Justificativa_Relevancia", "Objetivo_Geral", "Objetivos_Especificos"],
    ),
    (
        "**3. Fundamentação Teórica, Metodologia e Ética**",
        ["Referencial_Teorico_Hipoteses", "Metodologia", "Aspectos_Eticos_Legais"],
    ),
    (
        "**4. Disponibilização de Dados e Ciência Aberta (FAIR)**",
        [
            "Tipos_Formatos_Dados",
            "Repositorio_DOI",
            "Metadados_Documentacao",
            "Licenciamento_Aberto",
            "Prazo_Restricoes_LGPD",
        ],
    ),
    (
        "**5. Atividades Complementares, Produtos, Cronograma, Referências e Assinaturas**",
        [
            "Atividades_Formativas",
            "Produtos_Resultados_Esperados",
            "Cronograma_Semestres",
            "Referencias_Bibliograficas",
            "Local_Data_Assinaturas",
            "Observacoes",
        ],
    ),
]


def _renderizar_ficha_plano_estruturado(item: pd.Series, mat: str, idx_key: str):
    titulo = _txt(item.get("Titulo_Provisorio")) or "Plano de Trabalho de Pós-Graduação"
    cab = (
        f"🎯 {titulo} — {_txt(item.get('Status')) or 'Não iniciado'} "
        f"({normalizar_progresso_pct(item.get('Progresso_Pct'))}%)"
    )
    if finalidade := _txt(item.get("Finalidade_Plano")):
        cab += f" | {finalidade}"
    cab += f" [{_txt(item.get('Validacao_Status')) or 'Aprovado'}]"

    with st.expander(cab, expanded=True):
        for cabecalho, campos in SECOES_FICHA_PLANO:
            st.markdown(cabecalho)
            for c in campos:
                val = _txt(item.get(c))
                if not val:
                    continue
                if c == "Cronograma_Semestres":
                    st.markdown("**Cronograma de execução:**")
                    for linha in val.splitlines():
                        if linha.strip():
                            st.markdown(f"  - {linha.strip()}")
                else:
                    st.markdown(f"- **{ROTULOS_CAMPOS_PLANO[c]}:** {val}")

        arq = _txt(item.get("Arquivo_Anexo"))
        caminho = os.path.join(PASTA_PLANOS, arq)
        if arq and os.path.exists(caminho):
            with open(caminho, "rb") as f_anexo:
                st.download_button(
                    label=f"📎 Baixar Arquivo Anexado ({arq})",
                    data=f_anexo.read(),
                    file_name=arq,
                    key=f"dl_pt_{mat}_{item.get('ID', '')}_{idx_key}_{arq}",
                )


def _consolidar_etapas_cronograma(etapas: list[dict]) -> str:
    linhas = []
    for i, e in enumerate(etapas, start=1):
        nome = (e.get("etapa") or f"Etapa {i}").strip()
        ini, fim, ativ = ((e.get(k) or "").strip() for k in ("inicio", "fim", "atividade"))
        if not (ini or fim or ativ):
            continue
        periodo = (
            f"de {ini} até {fim}"
            if ini and fim
            else f"a partir de {ini}"
            if ini
            else f"até {fim}"
            if fim
            else ""
        )
        cab = f"{nome} ({periodo})" if periodo else nome
        linhas.append(f"{cab}: {ativ}" if ativ else cab)
    return "\n".join(linhas)


def _bloco_cronograma_duplicavel(key_prefix: str, mat: str) -> str:
    form_id = _chave_form(key_prefix, mat)
    state_key = f"etapas_cron_{form_id}"
    etapas = st.session_state.setdefault(state_key, [{"etapa": "Etapa 1", "inicio": "", "fim": "", "atividade": ""}])

    st.markdown("#### 🗓️ Cronograma de Execução (Etapas Duplicáveis)")
    st.caption(
        "Preencha o período inicial e final de cada etapa, o que se pretende fazer e clique em "
        "**Duplicar / Adicionar Etapa** até registrar a última etapa."
    )

    c_add, c_rem = st.columns([1.5, 1.5])
    if c_add.button("➕ Duplicar / Adicionar Etapa", key=f"btn_add_etapa_{form_id}"):
        etapas.append({"etapa": f"Etapa {len(etapas) + 1}", "inicio": etapas[-1].get("fim", ""), "fim": "", "atividade": ""})
        st.rerun()
    if len(etapas) > 1 and c_rem.button("➖ Remover Última Etapa", key=f"btn_rem_etapa_{form_id}"):
        etapas.pop()
        st.rerun()

    for i, e in enumerate(etapas):
        sufixo = f"{form_id}_{i}"
        with st.container(border=True):
            c1, c2, c3 = st.columns([1.4, 1.1, 1.1])
            nome = c1.text_input("Etapa", value=e.get("etapa") or f"Etapa {i + 1}", key=f"et_nome_{sufixo}")
            ini = c2.text_input("De (mês/ano)", value=e.get("inicio", ""), placeholder="ex.: 03/2026", key=f"et_ini_{sufixo}")
            fim = c3.text_input("Até (mês/ano)", value=e.get("fim", ""), placeholder="ex.: 08/2026", key=f"et_fim_{sufixo}")
            ativ = st.text_area(
                "O que se pretende fazer nesta etapa",
                value=e.get("atividade", ""),
                placeholder="Descreva as atividades, entregas ou metas previstas para este período...",
                key=f"et_ativ_{sufixo}",
            )
            etapas[i] = {"etapa": nome, "inicio": ini, "fim": fim, "atividade": ativ}

    consolidado = _consolidar_etapas_cronograma(etapas)
    st.session_state[f"cron_consolidado_{form_id}"] = consolidado
    return consolidado


FORM_PLANO = [
    (
        "#### 1. Identificação",
        [
            [("Titulo_Provisorio", "in", "Título provisório*"), ("ORCID", "in", "ORCID")],
            [
                ("PPG_Instituicao", "in", "Programa de Pós-Graduação (PPG) / Instituição"),
                ("Area_Linha_Pesquisa", "in", "Área de concentração e linha de pesquisa"),
            ],
            [("Orientador", "in", "Orientador(a)"), ("Coorientador", "in", "Coorientador(a) (se houver)")],
            [
                ("Bolsa_Financiamento", "in", "Bolsa / Financiamento (Sem bolsa / Com bolsa — agência e vigência)"),
                ("Finalidade_Plano", "sel", "Finalidade do plano"),
            ],
        ],
    ),
    (
        "#### 2. Resumo, Justificativa e Objetivos",
        [
            [("Resumo", "ta", "Resumo (tema, problema/hipótese, abordagem metodológica e resultados esperados)")],
            [
                (
                    "Justificativa_Relevancia",
                    "ta",
                    "Justificativa e relevância (aplicação/revisão no mestrado; contribuição original no doutorado)",
                )
            ],
            [("Objetivo_Geral", "in", "Objetivo geral (iniciado por verbo no infinitivo)")],
            [("Objetivos_Especificos", "ta", "Objetivos específicos (etapas mensuráveis)")],
        ],
    ),
    (
        "#### 3. Fundamentação Teórica, Metodologia e Aspectos Éticos",
        [
            [("Referencial_Teorico_Hipoteses", "ta", "Referencial teórico / Hipótese / Questões norteadoras")],
            [("Metodologia", "ta", "Metodologia (delineamento, fontes/amostras, instrumentos, análise e validação)")],
            [
                (
                    "Aspectos_Eticos_Legais",
                    "ta",
                    "Aspectos éticos e legais (CEP, CEUA, SISGEN ou autorizações, se aplicável)",
                )
            ],
        ],
    ),
    (
        "#### 4. Disponibilização de Dados e Ciência Aberta (FAIR)",
        [
            [("Tipos_Formatos_Dados", "ta", "Tipos e formatos dos dados (ex.: .csv, .txt, .json, .tiff, .py, .R)")],
            [
                (
                    "Repositorio_DOI",
                    "in",
                    "Repositório confiável e identificador persistente / DOI (ex.: Zenodo, SciELO Data, Figshare, GitHub)",
                )
            ],
            [
                (
                    "Metadados_Documentacao",
                    "ta",
                    "Metadados e documentação (dicionário de variáveis, README.txt, padrões da área)",
                )
            ],
            [
                ("Licenciamento_Aberto", "in", "Licenciamento aberto (ex.: CC BY 4.0, MIT, GPL)"),
                ("Prazo_Restricoes_LGPD", "in", "Prazo de abertura, restrições e LGPD (Lei nº 13.709/2018)"),
            ],
        ],
    ),
    (
        "#### 5. Atividades Complementares, Produtos, Referências e Assinaturas",
        [
            [
                (
                    "Atividades_Formativas",
                    "ta",
                    "Atividades formativas do curso (créditos, proficiência, estágio docência, grupos/eventos)",
                )
            ],
            [
                (
                    "Produtos_Resultados_Esperados",
                    "ta",
                    "Produtos e resultados esperados (dissertação/tese, artigos/preprints, dados FAIR, software, relatórios)",
                )
            ],
            [("Referencias_Bibliograficas", "ta", "Referências bibliográficas")],
            [
                (
                    "Local_Data_Assinaturas",
                    "in",
                    "Local, data e assinaturas (Cidade/UF, DD de mês de AAAA; discente e orientador(a))",
                )
            ],
            [
                ("Progresso_Pct", "sl", "Andamento geral (%)"),
                ("Status", "sel", "Status"),
                ("Observacoes", "in", "Observações complementares"),
            ],
        ],
    ),
]
OPCOES_FORM_PLANO = {"Finalidade_Plano": FINALIDADES_PLANO, "Status": STATUS_PLANO_VALIDOS}


def _widget_plano(alvo, campo: str, tipo: str, rotulo: str, padrao: str):
    if tipo == "sel":
        return alvo.selectbox(rotulo, OPCOES_FORM_PLANO[campo])
    if tipo == "sl":
        return alvo.slider(rotulo, min_value=0, max_value=100, value=0, step=5)
    if tipo == "ta":
        return alvo.text_area(rotulo)
    return alvo.text_input(rotulo, value=padrao)


def _formulario_plano_estruturado(
    dados: dict,
    mat: str,
    aluno_ref: pd.Series,
    padrao: dict,
    rotulo_botao: str,
    key_prefix: str,
):
    form_id = _chave_form(f"pt_{key_prefix}", mat)
    valores_padrao = {
        "Titulo_Provisorio": _txt(aluno_ref.get("Projeto")),
        **{c: EXEMPLOS_PLANO[c] for c in ("ORCID", "Bolsa_Financiamento", "Licenciamento_Aberto")},
    }
    valores = {}
    with st.form(f"form_pt_estrut_{form_id}"):
        for titulo_secao, linhas in FORM_PLANO:
            st.markdown(titulo_secao)
            for linha in linhas:
                colunas = st.columns(len(linha)) if len(linha) > 1 else [st]
                for alvo, (campo, tipo, rotulo) in zip(colunas, linha):
                    valores[campo] = _widget_plano(alvo, campo, tipo, rotulo, valores_padrao.get(campo, ""))
        arquivo_up = st.file_uploader(
            "Anexar arquivo do Plano de Trabalho (PDF, DOCX, XLSX, RDF, TXT)",
            type=["pdf", "docx", "xlsx", "rdf", "txt"],
        )
        enviado = st.form_submit_button(rotulo_botao)

    cronograma = _bloco_cronograma_duplicavel(f"pt_{key_prefix}", mat)
    if not enviado:
        return

    cron_atual = (st.session_state.get(f"cron_consolidado_{form_id}") or cronograma).strip()
    if not any((valores["Titulo_Provisorio"].strip(), valores["Resumo"].strip(), valores["Objetivo_Geral"].strip(), cron_atual)):
        st.error("Preencha ao menos o Título provisório, Resumo, Objetivo geral ou uma etapa do Cronograma.")
        return

    registro = {c: (v.strip() if isinstance(v, str) else v) for c, v in valores.items()}
    registro["Progresso_Pct"] = int(registro["Progresso_Pct"])
    registro |= {
        "Matricula": mat,
        "Cronograma_Semestres": cron_atual,
        "Arquivo_Anexo": salvar_anexo_plano(arquivo_up, mat) if arquivo_up is not None else "",
        **padrao,
    }

    if padrao.get("Validacao_Status") == "Pendente validação" and _plano_ja_existe_recentemente(dados, mat, registro):
        st.warning("Já existe um plano de trabalho idêntico salvo para este orientando. Evitamos a duplicação.")
        return

    adicionar_registros(dados, "Plano_Trabalho", [registro])
    st.session_state.pop(f"etapas_cron_{form_id}", None)
    st.session_state.pop(f"cron_consolidado_{form_id}", None)
    _resetar_form(f"pt_{key_prefix}", mat)
    st.success("Plano de trabalho salvo com sucesso!")
    st.rerun()


# ============================================================ PAINEL DO ORIENTANDO (SUGESTÕES)


def _registrar_sugestao_sem_duplicar(
    dados: dict,
    aba: str,
    prefixo_form: str,
    mat: str,
    registro: dict,
    mensagem: str,
    campos_chave: tuple[str, ...],
):
    form_key = _chave_form(prefixo_form, mat)
    assinatura_envio = "|".join([
        aba,
        mat,
        form_key,
        *(_txt(registro.get(c)).lower() for c in campos_chave),
    ])

    chave_ultimo_hash = f"_ultimo_envio_hash_{aba}_{mat}"
    chave_ultimo_ts = f"_ultimo_envio_ts_{aba}_{mat}"
    agora = datetime.now().timestamp()

    if (
        st.session_state.get(chave_ultimo_hash) == assinatura_envio
        and (agora - st.session_state.get(chave_ultimo_ts, 0.0)) < 15.0
    ):
        st.warning("Este registro acabou de ser enviado. Evitamos a duplicação automática.")
        return

    df_existente = dados.get(aba, pd.DataFrame())
    if not df_existente.empty and "Matricula" in df_existente.columns:
        sub = filtrar_matricula(df_existente, mat)
        if not sub.empty and campos_chave:
            alvo = tuple(_txt(registro.get(c)).lower() for c in campos_chave)
            for _, linha in sub.iloc[-10:].iterrows():
                existente_tupla = tuple(_txt(linha.get(c)).lower() for c in campos_chave)
                status_linha = _txt(linha.get("Validacao_Status"))
                if existente_tupla == alvo and status_linha in STATUS_ATIVOS_VALIDACAO:
                    st.warning("Já existe um registro idêntico salvo para este orientando. Evitamos a duplicação.")
                    return

    registrar(dados, aba, registro, mensagem)
    st.session_state[chave_ultimo_hash] = assinatura_envio
    st.session_state[chave_ultimo_ts] = agora
    _resetar_form(prefixo_form, mat)


def _sug_plano(dados, mat, aluno):
    renderizar_downloads_modelos(f"aluno_{mat}")
    bloco_importacao_plano_arquivo(dados, mat, PENDENTE, f"aluno_{mat}")
    st.markdown("#### Ou preencher o formulário estruturado diretamente")
    _formulario_plano_estruturado(dados, mat, aluno, PENDENTE, "Enviar Plano de Trabalho para Validação", "aluno")


def _sug_orientacao(dados, mat, aluno):
    with st.form(_chave_form("sug_ori", mat)):
        data = st.date_input("Data", datetime.today()).strftime("%d/%m/%Y")
        avancos = st.text_area("Avanços realizados*")
        pontos = st.text_area("Pontos discutidos / Dúvidas para orientação")
        passos = st.text_area("Próximos passos propostos")
        prazo = st.text_input("Prazo estimado")
        if st.form_submit_button("Enviar Registro de Avanços"):
            if not avancos.strip():
                st.error("Descreva os avanços realizados.")
            else:
                _registrar_sugestao_sem_duplicar(
                    dados,
                    "Orientacoes",
                    "sug_ori",
                    mat,
                    {
                        "Matricula": mat,
                        "Data": data,
                        "Pauta_Avancos": avancos.strip(),
                        "Orientacoes_Repassadas": pontos.strip(),
                        "Proximos_Passos": passos.strip(),
                        "Prazo": prazo.strip(),
                        **PENDENTE,
                    },
                    "Registro enviado como 'Pendente validação'!",
                    ("Data", "Pauta_Avancos", "Orientacoes_Repassadas", "Proximos_Passos"),
                )


def _registro_credito(mat, codigo, tipo, descricao, creditos, semestre, situacao, padrao) -> dict:
    return {
        "Matricula": mat,
        "Codigo_Disciplina": codigo,
        "Tipo": tipo,
        "Atividade_Disciplina": descricao,
        "Creditos": float(creditos),
        "Semestre": semestre.strip(),
        "Situacao": situacao,
        **padrao,
    }


def _sug_credito(dados, mat, aluno):
    with st.form(_chave_form("sug_cred", mat)):
        tipo = st.selectbox("Categoria", CATEGORIAS_CREDITO)
        codigo = st.text_input("Código da Disciplina (opcional)")
        nome = st.text_input("Nome da Disciplina / Atividade*")
        qtd = st.number_input("Créditos*", min_value=0.5, step=0.5, value=4.0)
        semestre = st.text_input("Semestre (ex: 2026.2)")
        situacao = st.selectbox("Situação pretendida", ["Concluído", "Em curso"])
        if not dados["Disciplinas_Ofertadas"].empty:
            st.caption("Dica: confira os códigos e créditos do catálogo do programa com seu orientador.")
        if st.form_submit_button("Enviar Sugestão de Disciplina/Crédito"):
            if not nome.strip():
                st.error("Informe o nome da disciplina ou atividade.")
            else:
                _registrar_sugestao_sem_duplicar(
                    dados,
                    "Creditos",
                    "sug_cred",
                    mat,
                    _registro_credito(mat, codigo.strip().upper(), tipo, nome.strip(), qtd, semestre, situacao, PENDENTE),
                    "Sugestão de crédito enviada como 'Pendente validação'!",
                    ("Codigo_Disciplina", "Tipo", "Atividade_Disciplina", "Semestre", "Situacao"),
                )


def _sug_producao(dados, mat, aluno):
    with st.form(_chave_form("sug_prod", mat)):
        categoria = st.selectbox("Categoria", ["Científica", "Técnica"])
        tipo = st.text_input("Tipo (Artigo, Trabalho em Evento, Capítulo, Software...)*")
        titulo = st.text_input("Título*")
        veiculo = st.text_input("Periódico / Evento / Instituição*")
        status = st.selectbox("Status", ["Em elaboração", "Submetido", "Aceito", "Publicado"])
        ano = st.number_input("Ano", min_value=2020, max_value=2035, value=2026)
        doi = st.text_input("DOI ou Link")
        if st.form_submit_button("Enviar Sugestão de Produção"):
            if not titulo.strip() or not tipo.strip():
                st.error("Informe Tipo e Título da produção.")
            else:
                _registrar_sugestao_sem_duplicar(
                    dados,
                    "Producoes",
                    "sug_prod",
                    mat,
                    {
                        "Matricula": mat,
                        "Categoria": categoria,
                        "Tipo_Veiculo": tipo.strip(),
                        "Titulo": titulo.strip(),
                        "Revista_Evento": veiculo.strip(),
                        "Status": status,
                        "Ano": int(ano),
                        "Link_DOI": doi.strip(),
                        **PENDENTE,
                    },
                    "Produção enviada como 'Pendente validação'!",
                    ("Categoria", "Tipo_Veiculo", "Titulo", "Revista_Evento", "Ano"),
                )


def _sug_atividade(dados, mat, aluno):
    with st.form(_chave_form("sug_ativ", mat)):
        data = st.text_input("Data / Período*")
        descricao = st.text_area("Descrição da Atividade realizada*")
        horas = st.text_input("Carga Horária ou Créditos Equivalentes")
        if st.form_submit_button("Enviar Registro de Atividade"):
            if not descricao.strip():
                st.error("Descreva a atividade realizada.")
            else:
                _registrar_sugestao_sem_duplicar(
                    dados,
                    "Atividades",
                    "sug_ativ",
                    mat,
                    {
                        "Matricula": mat,
                        "Data": data.strip(),
                        "Descricao_Atividade": descricao.strip(),
                        "Horas_Creditos": horas.strip(),
                        **PENDENTE,
                    },
                    "Atividade enviada como 'Pendente validação'!",
                    ("Data", "Descricao_Atividade", "Horas_Creditos"),
                )


FORMULARIOS_ORIENTANDO = dict(
    zip(TOPICOS_ORIENTANDO, [_sug_plano, _sug_orientacao, _sug_credito, _sug_producao, _sug_atividade])
)


def renderizar_painel_rapido_orientando(mat: str):
    key_topico = f"topico_ativo_orientando_{mat}"
    st.session_state.setdefault(key_topico, TOPICOS_ORIENTANDO[0])

    with st.container(key=f"painel_orientando_{mat}"):
        st.subheader("Enviar Sugestão para Validação do Orientador")
        st.caption("Selecione um dos cinco tópicos abaixo para registrar uma proposta ou atualização acadêmica:")
        for indices in (range(3), range(3, 5)):
            cols = st.columns(len(indices))
            for col, idx in zip(cols, indices):
                topico = TOPICOS_ORIENTANDO[idx]
                ativo = st.session_state[key_topico] == topico
                if col.button(topico, key=f"btn_cmd_aluno_{mat}_{idx}", type="primary" if ativo else "secondary", **FULL):
                    st.session_state[key_topico] = topico
                    st.rerun()
            st.markdown(
                '<div class="topic-desc-row">'
                + "".join(
                    f'<div style="flex:1"><div class="topic-desc-card">{escape(DESCRICOES_TOPICOS[TOPICOS_ORIENTANDO[i]])}</div></div>'
                    for i in indices
                )
                + "</div>",
                unsafe_allow_html=True,
            )


def renderizar_formulario_orientando(dados: dict, mat: str, aluno: pd.Series):
    area = st.session_state.get(f"topico_ativo_orientando_{mat}", TOPICOS_ORIENTANDO[0])
    with st.container(border=True):
        c_tit, c_badge = st.columns([3, 1.4])
        c_tit.markdown(f"### ✉️ Formulário Ativo: {area}")
        c_badge.markdown(
            '<div style="text-align:right;padding-top:6px;">'
            '<span class="badge-warning">Envio sujeito à validação do orientador</span></div>',
            unsafe_allow_html=True,
        )
        FORMULARIOS_ORIENTANDO[area](dados, mat, aluno)


# ============================================================ FICHA DO ORIENTANDO


def _renderizar_aba_bancas(dados: dict, mat: str, permitir_edicao: bool):
    df_ban = filtrar_matricula(dados["Bancas"], mat)
    cols_banca = st.columns(2)
    for col, etapa in zip(cols_banca, ETAPAS_BANCA):
        with col, st.container(border=True):
            idx_ban, reg = obter_banca_etapa(df_ban, etapa)
            st.markdown(f"### 🎓 {etapa}")
            if reg is None:
                st.info(f"Nenhuma banca de **{etapa}** agendada até o momento.")
                continue

            b = reg.map(_txt)
            data_b = b["Data"] or "Data não definida"
            hora_b = f" às {b['Hora']}" if b["Hora"] else ""
            resultado_atual = b["Resultado"] if b["Resultado"] in RESULTADOS_BANCA else RESULTADOS_BANCA[0]

            titulares, suplentes = _extrair_lista_membros_banca(reg)
            titulares_preenchidos = [t for t in titulares if t["nome"]]
            suplentes_preenchidos = [s for s in suplentes if s["nome"]]

            st.markdown(f"**{etapa} — {data_b}{hora_b}**")
            st.markdown(f"**Local / Link:** {b['Local_Link'] or '—'} | **Situação:** `{resultado_atual}`")
            st.markdown(f"- **Presidente:** {b['Membro_1_Presidente'] or '—'}")
            if titulares_preenchidos:
                for i, tit in enumerate(titulares_preenchidos, start=2):
                    st.markdown(f"- **Membro {i} ({tit['vinculo']}):** {tit['nome']}")
            else:
                st.markdown("- **Membros Titulares:** —")

            if suplentes_preenchidos:
                for i, sup in enumerate(suplentes_preenchidos, start=1):
                    rotulo_sup = f"Suplente {i}" if len(suplentes_preenchidos) > 1 else "Suplente"
                    st.markdown(f"- **{rotulo_sup} ({sup['vinculo']}):** {sup['nome']}")
            else:
                st.markdown("- **Suplente(s):** —")

            if permitir_edicao and idx_ban is not None:
                c_sel, c_btn = st.columns([2, 1.3])
                novo_res = c_sel.selectbox(
                    "Alterar situação",
                    RESULTADOS_BANCA,
                    index=RESULTADOS_BANCA.index(resultado_atual),
                    key=f"ficha_res_banca_{mat}_{etapa}_{idx_ban}",
                )
                if c_btn.button("Atualizar", key=f"btn_upd_res_banca_{mat}_{etapa}_{idx_ban}", **FULL):
                    dados["Bancas"].at[idx_ban, "Resultado"] = novo_res
                    salvar_dados(dados)
                    st.success(f"Situação da {etapa} atualizada para '{novo_res}'.")
                    st.rerun()


def _renderizar_cartao_discente_stitch(aluno: pd.Series, nivel: str, ano, previsao: str, prorrog: int):
    entrada_txt = f"03/{int(ano)}" if pd.notna(ano) else "—"
    status_txt = _txt(aluno.get("Status")) or "Em andamento"
    prorrog_tag = f'<span class="badge-warning">Prorrogação: +{prorrog}m</span>' if prorrog > 0 else ""
    projeto_html = ""
    if projeto := _txt(aluno.get("Projeto")):
        projeto_html = (
            f'<div class="stitch-project-box">'
            f'<span class="stitch-project-label">Tema do Projeto:</span>'
            f"<span>{escape(projeto)}</span></div>"
        )

    st.markdown(
        f'<div class="stitch-student-card">'
        f'<div class="stitch-student-top">'
        f"<div>"
        f'<div class="stitch-badges-row">'
        f'<span class="stitch-student-name">{escape(_txt(aluno.get("Nome")))}</span>'
        f'<span class="badge-teal">{escape(nivel)}</span>'
        f'<span class="badge-success">{escape(status_txt)}</span>'
        f"{prorrog_tag}"
        f"</div>"
        f"</div>"
        f"</div>"
        f'<div class="stitch-meta-grid">'
        f'<div><span class="stitch-meta-label">Matrícula</span>'
        f'<span class="stitch-meta-val-mono">{escape(_txt(aluno.get("Matricula")))}</span></div>'
        f'<div><span class="stitch-meta-label">Mês / Ano de Entrada</span>'
        f'<span class="stitch-meta-val-mono">{escape(entrada_txt)}</span></div>'
        f'<div><span class="stitch-meta-label">Previsão de Conclusão</span>'
        f'<span class="stitch-meta-val-mono">{escape(previsao or "—")}</span></div>'
        f'<div><span class="stitch-meta-label">Situação Acadêmica</span>'
        f'<span class="stitch-meta-val">{escape(status_txt)}</span></div>'
        f"</div>"
        f"{projeto_html}"
        f"</div>",
        unsafe_allow_html=True,
    )


def exibir_painel_aluno(
    matricula,
    dados: dict,
    permitir_sugestao: bool = False,
    permitir_gestao_banca: bool = False,
    exibir_cabecalho_proprio: bool = True,
):
    mat = str(matricula).strip()
    match = filtrar_matricula(dados["Orientandos"], mat)
    if match.empty:
        st.warning("Orientando não encontrado.")
        return
    aluno = match.iloc[0]

    nivel = _txt(aluno.get("Nivel")) or "Mestrado"
    ano = aluno.get("Ano_Entrada")
    prorrog = _inteiro(aluno.get("Meses_Prorrogacao"))
    previsao = _txt(aluno.get("Previsao_Conclusao"))
    if not previsao and pd.notna(ano):
        previsao, prorrog = calcular_previsao_conclusao(int(ano), nivel, prorrog)

    if exibir_cabecalho_proprio:
        renderizar_banner_apresentacao(
            titulo="Portal do Orientando",
            subtitulo="Acompanhamento acadêmico do Programa de Pós-Graduação (Mestrado e Doutorado)",
            badge="Portal do Orientando",
        )
    _renderizar_cartao_discente_stitch(aluno, nivel, ano, previsao, prorrog)

    if permitir_sugestao:
        renderizar_agenda_eventos(
            dados,
            escopo_key=f"aluno_{mat}",
            matricula_fixa=mat,
            titulo_secao="📅 Minha Agenda de Reuniões, Bancas e Prazos",
            subtitulo_secao="Acompanhe seus compromissos agendados e baixe o arquivo .ics para sua agenda.",
        )
        renderizar_painel_rapido_orientando(mat)
        renderizar_formulario_orientando(dados, mat, aluno)
        st.divider()

    cred_aluno = filtrar_matricula(dados["Creditos"], mat)
    resumo = calcular_resumo_creditos(nivel, cred_aluno)

    st.subheader(f"Resumo de Créditos — {nivel}")
    st.caption("Acompanhamento da carga horária integralizada e dos requisitos por categoria do curso.")
    g1, g2, g3, g4 = st.columns(4)
    g1.metric("Créditos Vencidos", f"{resumo['total_vencido']:g} cr.")
    g2.metric(
        "Faltam p/ Carga Mínima",
        f"{resumo['total_falta']:g} cr.",
        delta=f"Mínimo: {resumo['total_minimo']:g} cr.",
        delta_color="off",
    )
    g3.metric("Créditos Em Curso", f"{resumo['total_em_curso']:g} cr.")
    g4.metric(
        "Extras p/ Fechar Total",
        f"{resumo['faltam_adicionais_total']:g} cr.",
        help="Créditos além dos mínimos de cada categoria necessários para atingir a carga mínima total do curso.",
    )

    st.markdown("#### Detalhamento por Categoria do Programa")
    for col, cat in zip(st.columns(4), CATEGORIAS_CREDITO):
        info = resumo["categorias"][cat]
        with col, st.container(border=True):
            st.markdown(f"**{cat}**")
            st.metric(
                label="Vencidos / Mínimo",
                value=f"{info['vencido']:g} / {info['meta']:g}",
                delta=f"Faltam: {info['falta']:g} cr.",
                delta_color="inverse" if info["falta"] > 0 else "normal",
            )

    st.subheader("Consulta de Registros Acadêmicos")
    st.caption("Histórico consolidado no sistema para acompanhamento do percurso acadêmico.")
    tabs = st.tabs([
        "📋 Plano de Trabalho",
        "🗣️ Orientações e Avanços",
        "📅 Bancas (Qualificação/Defesa)",
        "📚 Disciplinas e Créditos",
        "📝 Produção Científica e Técnica",
        "📌 Outras Atividades",
    ])

    with tabs[0]:
        df_pt = filtrar_matricula(dados["Plano_Trabalho"], mat)
        if df_pt.empty:
            st.write("Nenhum plano de trabalho cadastrado ainda.")
        else:
            oficiais = aprovados(df_pt)
            if not oficiais.empty:
                media = float(pd.to_numeric(oficiais["Progresso_Pct"], errors="coerce").fillna(0).mean())
                st.progress(
                    min(max(media / 100.0, 0.0), 1.0),
                    text=f"Progresso médio aprovado do plano: {media:.0f}%",
                )
            for idx, item in df_pt.iterrows():
                _renderizar_ficha_plano_estruturado(item, mat, f"aluno_{idx}")

    with tabs[1]:
        df_ori = filtrar_matricula(dados["Orientacoes"], mat)
        if df_ori.empty:
            st.write("Nenhum registro de orientação lançado.")
        for _, r in df_ori.iloc[::-1].iterrows():
            with st.expander(
                f"📅 {_txt(r['Data'])} — Prazo: {_txt(r['Prazo'])} "
                f"[{_txt(r.get('Validacao_Status')) or 'Aprovado'}]",
                expanded=True,
            ):
                st.markdown(f"**Avanços relatados:** {_txt(r['Pauta_Avancos'])}")
                st.markdown(f"**Orientações repassadas:** {_txt(r['Orientacoes_Repassadas'])}")
                st.markdown(f"**Próximos passos:** {_txt(r['Proximos_Passos'])}")

    with tabs[2]:
        _renderizar_aba_bancas(dados, mat, permitir_edicao=permitir_gestao_banca)

    for tab, aba in zip(tabs[3:], ("Creditos", "Producoes", "Atividades")):
        with tab:
            st.dataframe(filtrar_matricula(dados[aba], mat).drop(columns=["ID", "Matricula"]), **FULL)


# ============================================================ AÇÕES DO ORIENTADOR


def _contar_pendentes_total(dados: dict) -> int:
    total = 0
    for aba, _, _ in ABAS_VALIDACAO:
        df = dados.get(aba, pd.DataFrame())
        if not df.empty and "Validacao_Status" in df.columns:
            total += int((df["Validacao_Status"].astype(str).str.strip() == "Pendente validação").sum())
    return total


def _renderizar_resumo_operacional_orientador(dados: dict, alunos: pd.DataFrame):
    total_alunos = len(alunos)
    n_mestrado = int((alunos["Nivel"].astype(str).str.strip() == "Mestrado").sum()) if not alunos.empty else 0
    n_doutorado = int((alunos["Nivel"].astype(str).str.strip() == "Doutorado").sum()) if not alunos.empty else 0
    pendentes = _contar_pendentes_total(dados)
    reunioes = len(dados.get("Reunioes", pd.DataFrame()))
    df_bancas = dados.get("Bancas", pd.DataFrame())
    bancas_previstas = (
        int(df_bancas["Resultado"].astype(str).str.strip().str.lower().str.startswith("agend").sum())
        if not df_bancas.empty and "Resultado" in df_bancas.columns
        else len(df_bancas)
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Orientandos Ativos", f"{total_alunos}", delta=f"{n_mestrado} mest. · {n_doutorado} dout.", delta_color="off")
    c2.metric("Sugestões Pendentes", f"{pendentes}", delta="aguardando validação", delta_color="inverse" if pendentes else "off")
    c3.metric("Reuniões Agendadas", f"{reunioes}", delta="agenda & convites .ics", delta_color="off")
    c4.metric("Bancas Previstas", f"{bancas_previstas}", delta="qualificação e defesa", delta_color="off")


def selecionar_orientando(
    lista_alunos: dict,
    rotulo: str = "Orientando:",
    vazio: str = "Cadastre um orientando primeiro.",
    key=None,
):
    if not lista_alunos:
        st.info(vazio)
        return None
    return lista_alunos[st.selectbox(rotulo, list(lista_alunos), key=key)]


def _abrir_acao_orientador(cmd: str):
    if cmd not in MENU_ORIENTADOR:
        cmd = MENU_ORIENTADOR[0]
    st.session_state["autenticado_orientador"] = True
    st.session_state["modo_acesso"] = "Sou Orientador (Gestão)"
    st.session_state["acao_selecionada"] = cmd
    st.session_state["_sync_acao_orientador"] = cmd


def acao_inicio(dados, alunos, lista):
    renderizar_agenda_eventos(
        dados,
        escopo_key="orientador_home",
        matricula_fixa=None,
        titulo_secao="📅 Agenda Geral de Eventos Agendados",
        subtitulo_secao="Reuniões, bancas de qualificação/defesa e prazos de orientação em ordem cronológica.",
    )
    with st.container(key="painel_orientador"):
        st.subheader("🧭 Comandos de Gestão — Acesso Rápido")
        st.caption("Selecione uma ação abaixo para abrir diretamente a tarefa desejada.")
        for i in range(0, len(COMANDOS_INICIAIS), 2):
            for col, cmd in zip(st.columns(2), COMANDOS_INICIAIS[i : i + 2]):
                col.button(
                    f'{COMANDOS.get(cmd, "▶️")} {cmd}',
                    key=f"cmd_card_{i}_{cmd}",
                    on_click=_abrir_acao_orientador,
                    args=(cmd,),
                    **FULL,
                )


ABAS_VALIDACAO = [
    ("Plano_Trabalho", "Plano de Trabalho", "Envio/atualização de Plano de Trabalho"),
    ("Orientacoes", "Orientações e Avanços", "Registro de avanços e orientações"),
    ("Creditos", "Disciplinas e Créditos", "Lançamento de disciplina ou créditos"),
    ("Producoes", "Produção Científica e Técnica", "Registro de produção científica/técnica"),
    ("Atividades", "Outras Atividades", "Registro de atividade complementar/acadêmica"),
]

ROTULOS_CAMPOS_VALIDACAO = {
    **ROTULOS_CAMPOS_PLANO,
    "ID": "Código do registro",
    "Matricula": "Matrícula",
    "Arquivo_Anexo": "Arquivo anexado",
    "Data": "Data / Período",
    "Pauta_Avancos": "Avanços realizados",
    "Orientacoes_Repassadas": "Pontos discutidos / Recomendações",
    "Proximos_Passos": "Próximos passos",
    "Prazo": "Prazo",
    "Codigo_Disciplina": "Código da disciplina",
    "Tipo": "Categoria / Tipo",
    "Atividade_Disciplina": "Disciplina / Atividade",
    "Creditos": "Créditos",
    "Semestre": "Semestre",
    "Situacao": "Situação",
    "Categoria": "Categoria",
    "Tipo_Veiculo": "Tipo de produção",
    "Titulo": "Título",
    "Revista_Evento": "Periódico / Evento / Instituição",
    "Ano": "Ano",
    "Link_DOI": "DOI ou link",
    "Descricao_Atividade": "Descrição da atividade",
    "Horas_Creditos": "Carga horária / Créditos equivalentes",
}

CAMPOS_OCULTOS_VALIDACAO = {
    "ID",
    "Matricula",
    "Validacao_Status",
    "Origem_Registro",
    "Arquivo_Anexo",
}


def _resumo_sugestao_validacao(aba: str, r: pd.Series, acao_padrao: str) -> tuple[str, str]:
    if aba == "Plano_Trabalho":
        titulo = _txt(r.get("Titulo_Provisorio")) or "Sem título provisório"
        finalidade = _txt(r.get("Finalidade_Plano"))
        acao = f"{acao_padrao} ({finalidade})" if finalidade else acao_padrao
        return acao, titulo

    if aba == "Orientacoes":
        data = _txt(r.get("Data")) or "Sem data"
        avancos = _txt(r.get("Pauta_Avancos"))
        resumo = avancos[:140] + ("..." if len(avancos) > 140 else "")
        return f"{acao_padrao} ({data})", resumo or "Registro de orientação"

    if aba == "Creditos":
        nome = _txt(r.get("Atividade_Disciplina")) or "Disciplina/Atividade"
        cred = _txt(r.get("Creditos"))
        sem = _txt(r.get("Semestre"))
        detalhe = " · ".join(p for p in (f"{cred} cr." if cred else "", sem, _txt(r.get("Situacao"))) if p)
        return acao_padrao, f"{nome}" + (f" ({detalhe})" if detalhe else "")

    if aba == "Producoes":
        tipo = _txt(r.get("Tipo_Veiculo")) or _txt(r.get("Categoria")) or "Produção"
        titulo = _txt(r.get("Titulo")) or "Sem título"
        ano = _txt(r.get("Ano"))
        return f"{acao_padrao} — {tipo}", f"{titulo}" + (f" ({ano})" if ano else "")

    desc = _txt(r.get("Descricao_Atividade")) or "Atividade acadêmica"
    data = _txt(r.get("Data"))
    resumo = desc[:140] + ("..." if len(desc) > 140 else "")
    return f"{acao_padrao}" + (f" ({data})" if data else ""), resumo


def _renderizar_detalhes_sugestao(aba: str, r: pd.Series, mat: str, chave_base: str):
    for campo, valor in r.items():
        if campo in CAMPOS_OCULTOS_VALIDACAO:
            continue
        texto = _txt(valor)
        if not texto:
            continue
        rotulo = ROTULOS_CAMPOS_VALIDACAO.get(campo, campo.replace("_", " "))
        if campo == "Progresso_Pct":
            texto = f"{normalizar_progresso_pct(valor)}%"
        if "\n" in texto:
            st.markdown(f"**{rotulo}:**")
            for linha in texto.splitlines():
                if linha.strip():
                    st.markdown(f"- {linha.strip()}")
        else:
            st.markdown(f"**{rotulo}:** {texto}")

    arq = _txt(r.get("Arquivo_Anexo"))
    caminho = os.path.join(PASTA_PLANOS, arq)
    if arq and os.path.exists(caminho):
        with open(caminho, "rb") as f_anexo:
            st.download_button(
                label=f"📎 Baixar arquivo anexado ({arq})",
                data=f_anexo.read(),
                file_name=arq,
                key=f"dl_val_{mat}_{chave_base}_{arq}",
            )


def _coletar_pendencias_agrupadas(dados: dict, alunos: pd.DataFrame) -> dict[str, dict]:
    mapa_aluno = {}
    if not alunos.empty:
        for _, r_al in alunos.iterrows():
            m = _txt(r_al.get("Matricula"))
            if m:
                mapa_aluno[m] = {
                    "nome": _txt(r_al.get("Nome")) or f"Matrícula {m}",
                    "nivel": _txt(r_al.get("Nivel")),
                }

    agrupado: dict[str, dict] = {}
    for aba, rotulo_aba, acao_padrao in ABAS_VALIDACAO:
        df = dados.get(aba, pd.DataFrame())
        if df.empty or "Validacao_Status" not in df.columns:
            continue
        pend = df[df["Validacao_Status"].astype(str).str.strip() == "Pendente validação"]
        for idx, r in pend.iterrows():
            mat = _txt(r.get("Matricula")) or "sem_matricula"
            info_al = mapa_aluno.get(mat, {"nome": f"Orientando ({mat})", "nivel": ""})
            if mat not in agrupado:
                agrupado[mat] = {
                    "matricula": mat,
                    "nome": info_al["nome"],
                    "nivel": info_al["nivel"],
                    "itens": [],
                }
            acao_txt, resumo_txt = _resumo_sugestao_validacao(aba, r, acao_padrao)
            agrupado[mat]["itens"].append({
                "aba": aba,
                "rotulo_aba": rotulo_aba,
                "idx": idx,
                "row": r,
                "reg_id": _txt(r.get("ID")) or str(idx),
                "acao_txt": acao_txt,
                "resumo_txt": resumo_txt,
            })
    return agrupado


def acao_validar(dados, alunos, lista):
    st.subheader("✅ Central de Validação por Orientando")
    st.caption(
        "Cada caixa reúne as pendências de um orientando e abre cada solicitação em bloco expansível "
        "para análise e decisão rápida."
    )

    agrupado = _coletar_pendencias_agrupadas(dados, alunos)
    if not agrupado:
        st.info("Não há sugestões pendentes de validação no momento.")
        return

    nomes_disp = [f"{info['nome']} ({mat}) — {len(info['itens'])} pendência(s)" for mat, info in agrupado.items()]
    mapa_rotulo_mat = {f"{info['nome']} ({mat}) — {len(info['itens'])} pendência(s)": mat for mat, info in agrupado.items()}

    f1, f2 = st.columns([2.2, 1.2])
    filtro_al = f1.selectbox("Filtrar por orientando", ["Todos os orientandos"] + nomes_disp, key="val_filtro_aluno")
    expandir_padrao = f2.checkbox("Expandir solicitações por padrão", value=False, key="val_exp_padrao")

    mats_exibir = list(agrupado.keys()) if filtro_al == "Todos os orientandos" else [mapa_rotulo_mat[filtro_al]]

    for mat in mats_exibir:
        bloco = agrupado[mat]
        itens = bloco["itens"]
        contagem_tipos: dict[str, int] = {}
        for it in itens:
            contagem_tipos[it["rotulo_aba"]] = contagem_tipos.get(it["rotulo_aba"], 0) + 1
        resumo_tipos = " · ".join(f"{k}: {v}" for k, v in contagem_tipos.items())

        with st.container(border=True):
            c_info, c_all = st.columns([3.4, 1.3])
            nivel_txt = f" · <span class='badge-teal'>{escape(bloco['nivel'])}</span>" if bloco["nivel"] else ""
            c_info.markdown(
                f"<div style='display:flex;align-items:center;gap:8px;flex-wrap:wrap;'>"
                f"<span style='font-size:1.15rem;font-weight:700;color:var(--ink);'>{escape(bloco['nome'])}</span>"
                f"<span class='stitch-meta-val-mono'>Mat. {escape(mat)}</span>"
                f"{nivel_txt}"
                f"<span class='badge-warning'>{len(itens)} pendente(s)</span>"
                f"</div>"
                f"<div style='font-size:0.84rem;color:var(--muted);margin-top:4px;'>{escape(resumo_tipos)}</div>",
                unsafe_allow_html=True,
            )
            if c_all.button(
                f"✅ Aprovar todas ({len(itens)})",
                key=f"btn_ap_tudo_{mat}",
                **FULL,
            ):
                for it in itens:
                    dados[it["aba"]].at[it["idx"], "Validacao_Status"] = "Aprovado"
                salvar_dados(dados)
                st.success(f"Todas as {len(itens)} pendências de {bloco['nome']} foram aprovadas!")
                st.rerun()

            st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)

            for it in itens:
                aba = it["aba"]
                idx = it["idx"]
                r = it["row"]
                reg_id = it["reg_id"]
                chave_item = f"{aba}_{idx}_{reg_id}_{mat}"
                key_mod_aberta = f"abrir_mod_{chave_item}"

                titulo_exp = f"{it['rotulo_aba']} · {it['acao_txt']} — {it['resumo_txt']} (#{reg_id})"
                with st.expander(titulo_exp, expanded=expandir_padrao):
                    _renderizar_detalhes_sugestao(aba, r, mat, chave_item)
                    st.divider()

                    c_ap, c_mod, c_rj = st.columns(3)
                    if c_ap.button("✅ Aprovar", key=f"btn_ap_{chave_item}", type="primary", **FULL):
                        dados[aba].at[idx, "Validacao_Status"] = "Aprovado"
                        salvar_dados(dados)
                        st.success("Sugestão aprovada!")
                        st.rerun()

                    if c_mod.button("✏️ Solicitar modificações", key=f"btn_mod_{chave_item}", **FULL):
                        st.session_state[key_mod_aberta] = not st.session_state.get(key_mod_aberta, False)
                        st.rerun()

                    if c_rj.button("❌ Rejeitar", key=f"btn_rj_{chave_item}", **FULL):
                        dados[aba].at[idx, "Validacao_Status"] = "Rejeitado"
                        salvar_dados(dados)
                        st.warning("Sugestão rejeitada.")
                        st.rerun()

                    if st.session_state.get(key_mod_aberta, False):
                        with st.form(f"form_mod_{chave_item}"):
                            recomendacao = st.text_area(
                                "Recomendações para o orientando*",
                                placeholder="Escreva aqui o que precisa ser ajustado ou complementado...",
                            )
                            if st.form_submit_button("Enviar recomendação e marcar como 'Modificações solicitadas'"):
                                if not recomendacao.strip():
                                    st.error("Escreva suas recomendações antes de enviar.")
                                else:
                                    dados[aba].at[idx, "Validacao_Status"] = "Modificações solicitadas"
                                    if mat and mat != "sem_matricula":
                                        adicionar_registros(
                                            dados,
                                            "Orientacoes",
                                            [{
                                                "Matricula": mat,
                                                "Data": datetime.today().strftime("%d/%m/%Y"),
                                                "Pauta_Avancos": f"Solicitação de ajustes em: {it['acao_txt']} — {it['resumo_txt']}",
                                                "Orientacoes_Repassadas": recomendacao.strip(),
                                                "Proximos_Passos": "Realizar as modificações recomendadas e reenviar para validação.",
                                                "Prazo": "",
                                                **OFICIAL,
                                            }],
                                        )
                                    salvar_dados(dados)
                                    st.session_state[key_mod_aberta] = False
                                    st.info(
                                        "Status atualizado para 'Modificações solicitadas' e recomendação registrada."
                                    )
                                    st.rerun()


def acao_reunioes(dados, alunos, lista):
    st.subheader("🗓️ Calendário de Reuniões e Notificação por E-mail")
    if not lista:
        st.info("Cadastre um orientando primeiro.")
        return

    escopo = st.radio(
        "Destinatários da reunião ou comunicado:",
        ["Individual (1 orientando)", "Coletivo / Em Lote (vários ou todos os orientandos)"],
        horizontal=True,
        key="radio_escopo_reuniao",
    )

    if escopo.startswith("Individual"):
        mat = selecionar_orientando(lista, "Selecione o orientando:", key="sel_reuniao_ind")
        if mat is None:
            return
        aluno = filtrar_matricula(alunos, mat).iloc[0]

        with st.form(_chave_form("form_reuniao", mat)):
            c1, c2, c3 = st.columns(3)
            data_reun = c1.date_input("Data da Reunião*", date.today())
            hora = c2.text_input("Horário*", value="14:00")
            local = c3.text_input("Local / Link da Sala*", value="Google Meet / Sala CIN")
            e1, e2 = st.columns(2)
            email_dest = e1.text_input("E-mail do Orientando*", value=_txt(aluno.get("Email")))
            email_cc = e2.text_input("Seu E-mail (Cópia / Orientador)", value=EMAIL_ORIENTADOR_PADRAO)
            pauta = st.text_area("Pauta / Observações da Reunião*")
            enviar_agora = st.checkbox("Tentar enviar e-mail diretamente via SMTP ao salvar", value=False)

            if st.form_submit_button("Agendar Reunião"):
                if not pauta.strip():
                    st.error("Informe a pauta da reunião.")
                else:
                    data_str = data_reun.strftime("%d/%m/%Y")
                    status_envio = "Não enviado"
                    if enviar_agora:
                        ok, msg = enviar_email_smtp(
                            [email_dest, email_cc],
                            f"Reunião de Orientação — {aluno['Nome']} ({data_str} às {hora})",
                            f"Olá, {aluno['Nome']},\n\nFoi agendada uma reunião de orientação:\n"
                            f"- Data: {data_str}\n- Horário: {hora}\n- Local / Link: {local}\n"
                            f"- Pauta: {pauta.strip()}\n\nAtenciosamente,\nOrientação Acadêmica",
                        )
                        status_envio = "Enviado (SMTP)" if ok else "Pendente envio manual"
                        (st.success if ok else st.warning)(msg)
                    adicionar_registros(
                        dados,
                        "Reunioes",
                        [{
                            "Matricula": mat,
                            "Nome_Orientando": aluno["Nome"],
                            "Email_Orientando": email_dest.strip(),
                            "Email_Orientador": email_cc.strip(),
                            "Data_Reuniao": data_str,
                            "Hora": hora.strip(),
                            "Local_Link": local.strip(),
                            "Pauta": pauta.strip(),
                            "Email_Enviado": status_envio,
                        }],
                    )
                    _resetar_form("form_reuniao", mat)
                    st.success(f"Reunião agendada para {data_str} às {hora}!")
    else:
        st.markdown("#### 📣 Envio Coletivo / Em Lote")
        todos = st.checkbox("Enviar para todos os orientandos cadastrados", value=True, key="chk_todos_orientandos")
        rotulos_todos = list(lista.keys())
        if todos:
            selecionados = rotulos_todos
            st.caption(f"**{len(selecionados)} orientando(s)** selecionado(s) automaticamente.")
        else:
            selecionados = st.multiselect(
                "Escolha os orientandos destinatários:",
                rotulos_todos,
                default=rotulos_todos,
                key="ms_orientandos_lote",
            )

        alunos_alvo = []
        sem_email = []
        for rot in selecionados:
            m = lista[rot]
            row_al = filtrar_matricula(alunos, m).iloc[0]
            em = _txt(row_al.get("Email"))
            if em:
                alunos_alvo.append((m, _txt(row_al["Nome"]), em))
            else:
                sem_email.append(_txt(row_al["Nome"]))

        if sem_email:
            st.warning(f"Orientandos sem e-mail cadastrado (serão ignorados no envio): {', '.join(sem_email)}")

        with st.form(_chave_form("form_reuniao_lote", "todos")):
            c1, c2, c3 = st.columns(3)
            data_reun = c1.date_input("Data da Reunião / Prazo*", date.today())
            hora = c2.text_input("Horário*", value="14:00")
            local = c3.text_input("Local / Link da Sala*", value="Google Meet / Sala CIN")

            m1, m2 = st.columns(2)
            modo_disparo = m1.selectbox(
                "Modo de envio:",
                [
                    "Individual personalizado (um e-mail por orientando — usa {nome})",
                    "Cópia oculta (Bcc único — não expõe os e-mails entre os alunos)",
                ],
            )
            email_cc = m2.text_input("Seu E-mail (Cópia / Remetente principal)", value=EMAIL_ORIENTADOR_PADRAO)

            assunto_lote = st.text_input(
                "Assunto do E-mail*",
                value="Aviso / Reunião Coletiva de Orientação",
            )
            pauta_lote = st.text_area(
                "Mensagem / Pauta* (use {nome} para personalizar no modo individual)",
                value=(
                    "Olá, {nome},\n\n"
                    "Compartilho o agendamento / comunicado da orientação:\n"
                    "- Data: {data}\n"
                    "- Horário: {hora}\n"
                    "- Local / Link: {local}\n\n"
                    "Pauta / Detalhes:\n"
                ),
                height=170,
            )
            salvar_historico = st.checkbox("Registrar também no histórico de reuniões", value=True)
            enviar_lote_agora = st.checkbox("Disparar e-mails agora via SMTP", value=True)

            if st.form_submit_button("Processar Envio em Lote"):
                if not alunos_alvo:
                    st.error("Selecione ao menos um orientando com e-mail cadastrado.")
                elif not assunto_lote.strip() or not pauta_lote.strip():
                    st.error("Preencha o Assunto e a Mensagem / Pauta.")
                else:
                    data_str = data_reun.strftime("%d/%m/%Y")
                    texto_base = (
                        pauta_lote.strip()
                        .replace("{data}", data_str)
                        .replace("{hora}", hora.strip())
                        .replace("{local}", local.strip())
                    )
                    assunto_final = f"{assunto_lote.strip()} ({data_str} às {hora.strip()})"
                    status_envio = "Não enviado"

                    if enviar_lote_agora:
                        if modo_disparo.startswith("Individual"):
                            enviados, erros = enviar_lote_personalizado_smtp(
                                [(nome, em) for _, nome, em in alunos_alvo],
                                assunto_final,
                                texto_base,
                                email_cc=email_cc,
                            )
                            if enviados:
                                st.success(f"{enviados} e-mail(s) personalizado(s) enviado(s) com sucesso!")
                            if erros:
                                st.warning("Ocorrências no envio: " + "; ".join(erros))
                            status_envio = (
                                f"Enviado em lote ({enviados}/{len(alunos_alvo)})"
                                if enviados
                                else "Pendente envio manual"
                            )
                        else:
                            emails_bcc = [em for _, _, em in alunos_alvo]
                            corpo_bcc = texto_base.replace("{nome}", "Orientandos(as)")
                            ok, msg = enviar_email_smtp(
                                [email_cc] if email_cc.strip() else [],
                                assunto_final,
                                corpo_bcc,
                                bcc=emails_bcc,
                            )
                            (st.success if ok else st.warning)(msg)
                            status_envio = f"Enviado Bcc ({len(emails_bcc)})" if ok else "Pendente envio manual"

                    if salvar_historico:
                        mats_str = ", ".join(m for m, _, _ in alunos_alvo)
                        nomes_str = f"Coletivo ({len(alunos_alvo)}): " + ", ".join(n for _, n, _ in alunos_alvo)
                        emails_str = "; ".join(em for _, _, em in alunos_alvo)
                        adicionar_registros(
                            dados,
                            "Reunioes",
                            [{
                                "Matricula": mats_str,
                                "Nome_Orientando": nomes_str,
                                "Email_Orientando": emails_str,
                                "Email_Orientador": email_cc.strip(),
                                "Data_Reuniao": data_str,
                                "Hora": hora.strip(),
                                "Local_Link": local.strip(),
                                "Pauta": texto_base.replace("{nome}", "Orientando(a)"),
                                "Email_Enviado": status_envio,
                            }],
                        )
                        st.info("Registro salvo no histórico de reuniões.")

    st.markdown("### Reuniões Cadastradas, Calendário (.ics) e E-mail")
    df_reun = dados["Reunioes"]
    if df_reun.empty:
        st.info("Nenhuma reunião agendada ainda.")
    for idx, rn in df_reun.iloc[::-1].iterrows():
        dt_str = _txt(rn.get("Data_Reuniao"))
        dt_obj = _parsear_data_generica(dt_str) or date.today()
        hora_r = _txt(rn.get("Hora")) or "14:00"
        local_r, pauta_r = _txt(rn.get("Local_Link")), _txt(rn.get("Pauta"))
        dest_r, cc_r = _txt(rn.get("Email_Orientando")), _txt(rn.get("Email_Orientador"))
        nome_r = _txt(rn.get("Nome_Orientando"))
        eh_lote = ";" in dest_r or nome_r.startswith("Coletivo (")

        with st.expander(f"📅 {dt_str} às {hora_r} — {nome_r} ({_txt(rn.get('Email_Enviado'))})", expanded=True):
            st.markdown(f"**Local / Link:** {local_r}")
            st.markdown(f"**Pauta:** {pauta_r}")
            st.markdown(f"**E-mails:** `{dest_r}`" + (f" | CC: `{cc_r}`" if cc_r else ""))

            assunto = f"Reunião de Orientação ({dt_str} às {hora_r})"
            saudacao = "Olá a todos," if eh_lote else f"Olá {nome_r},"
            corpo_mailto = (
                f"{saudacao}\n\nReunião agendada para {dt_str} às {hora_r}.\n"
                f"Local/Link: {local_r}\nPauta: {pauta_r}\n"
            )

            if eh_lote:
                lista_bcc = [e.strip() for e in dest_r.split(";") if e.strip()]
                to_mailto = quote(cc_r) if cc_r else ""
                mailto = (
                    f"mailto:{to_mailto}?bcc={quote(','.join(lista_bcc))}"
                    f"&subject={quote(assunto)}&body={quote(corpo_mailto)}"
                )
            else:
                mailto = (
                    f"mailto:{quote(dest_r)}?subject={quote(assunto)}&body={quote(corpo_mailto)}"
                    + (f"&cc={quote(cc_r)}" if cc_r else "")
                )

            ics = gerar_ics_reuniao(f"Reunião - {nome_r or 'Orientando'}", dt_obj, hora_r, local_r, pauta_r)

            b1, b2, b3 = st.columns(3)
            b1.download_button(
                "📆 Baixar Evento (.ics)",
                data=ics.encode("utf-8"),
                mime="text/calendar",
                file_name=f"reuniao_{idx}.ics",
                key=f"ics_{idx}",
            )
            b2.markdown(f'<a href="{mailto}" target="_blank">✉️ Abrir E-mail Pronto</a>', unsafe_allow_html=True)
            rotulo_reenvio = "📤 Reenviar Bcc Agora (SMTP)" if eh_lote else "📤 Enviar E-mail Agora (SMTP)"
            if b3.button(rotulo_reenvio, key=f"send_smtp_{idx}"):
                if eh_lote:
                    lista_bcc = [e.strip() for e in dest_r.split(";") if e.strip()]
                    ok, msg = enviar_email_smtp(
                        [cc_r] if cc_r else [],
                        assunto,
                        f"Olá a todos,\n\nData: {dt_str}\nHora: {hora_r}\nLocal/Link: {local_r}\nPauta: {pauta_r}",
                        bcc=lista_bcc,
                    )
                    novo_status = f"Enviado Bcc ({len(lista_bcc)})"
                else:
                    ok, msg = enviar_email_smtp(
                        [dest_r, cc_r],
                        assunto,
                        f"Olá {nome_r},\n\nData: {dt_str}\nHora: {hora_r}\nLocal/Link: {local_r}\nPauta: {pauta_r}",
                    )
                    novo_status = "Enviado (SMTP)"
                if ok:
                    dados["Reunioes"].at[idx, "Email_Enviado"] = novo_status
                    salvar_dados(dados)
                    st.success(msg)
                    st.rerun()
                else:
                    st.warning(msg)


def acao_ficha(dados, alunos, lista):
    st.subheader("🔎 Consultar Situação Completa do Orientando")
    mat = selecionar_orientando(lista, "Selecione o orientando:", "Nenhum orientando cadastrado ainda.")
    if mat is not None:
        exibir_painel_aluno(
            mat,
            dados,
            permitir_sugestao=False,
            permitir_gestao_banca=True,
            exibir_cabecalho_proprio=False,
        )


def acao_cadastro(dados, alunos, lista):
    st.subheader("Cadastro Inicial do Orientando")
    st.caption(
        "Apenas Matrícula, Nome, E-mail, Nível e Ano de Entrada são obrigatórios. "
        "Ingresso sempre em março e conclusão padrão em fevereiro (2 anos Mestrado / 4 anos Doutorado)."
    )
    with st.form(_chave_form("form_aluno", "novo")):
        c1, c2, c3 = st.columns(3)
        mat, nome, email = c1.text_input("Matrícula*"), c2.text_input("Nome Completo*"), c3.text_input("E-mail*")
        c4, c5, c6 = st.columns(3)
        nivel = c4.selectbox("Nível*", ["Mestrado", "Doutorado"])
        ano = c5.number_input(
            "Ano de Entrada (Março)*", min_value=2015, max_value=2040, value=datetime.today().year, step=1
        )
        status = c6.selectbox("Status", ["Em andamento", "Qualificado", "Defendido", "Prorrogado", "Trancado"])
        projeto = st.text_area("Título / Tema do Projeto (opcional)")

        if st.form_submit_button("Salvar Orientando"):
            if not (mat.strip() and nome.strip() and email.strip()):
                st.error("Preencha Matrícula, Nome Completo e E-mail.")
            elif mat.strip() in alunos["Matricula"].astype(str).str.strip().values:
                st.error("Já existe um orientando cadastrado com essa matrícula.")
            else:
                previsao, _ = calcular_previsao_conclusao(int(ano), nivel, 0)
                adicionar_registros(
                    dados,
                    "Orientandos",
                    [{
                        "Matricula": mat.strip(),
                        "Nome": nome.strip(),
                        "Email": email.strip(),
                        "Nivel": nivel,
                        "Ano_Entrada": int(ano),
                        "Meses_Prorrogacao": 0,
                        "Previsao_Conclusao": previsao,
                        "Projeto": projeto.strip(),
                        "Status": status,
                    }],
                )
                _resetar_form("form_aluno", "novo")
                st.success(f"Orientando cadastrado! Previsão inicial de conclusão: {previsao}.")


def acao_prorrogacao(dados, alunos, lista):
    mat = selecionar_orientando(lista)
    if mat is None:
        return
    idx = alunos.index[alunos["Matricula"].astype(str).str.strip() == mat][0]
    atual = alunos.loc[idx]
    nivel = str(atual["Nivel"])
    ano = _inteiro(atual["Ano_Entrada"], datetime.today().year) or datetime.today().year
    prorrog = _inteiro(atual.get("Meses_Prorrogacao"))
    maximo = limite_prorrogacao(nivel)
    previsao_regular, _ = calcular_previsao_conclusao(ano, nivel, 0)

    st.info(
        f"**Nível:** {nivel} | **Entrada:** 03/{ano} | **Prazo regular (sem prorrogação):** {previsao_regular} | "
        f"**Limite máximo de prorrogação:** {maximo} meses"
    )
    with st.form(_chave_form("form_prorrog", mat)):
        meses = st.number_input(
            f"Total de meses de prorrogação solicitados/concedidos (0 a {maximo})",
            min_value=0,
            max_value=maximo,
            value=min(prorrog, maximo),
            step=1,
        )
        if st.form_submit_button("Atualizar Previsão de Conclusão"):
            nova, ok = calcular_previsao_conclusao(ano, nivel, int(meses))
            dados["Orientandos"].at[idx, "Meses_Prorrogacao"] = ok
            dados["Orientandos"].at[idx, "Previsao_Conclusao"] = nova
            salvar_dados(dados)
            st.success(f"Prorrogação salva ({ok} meses). Nova previsão de conclusão: {nova}.")


def acao_catalogo(dados, alunos, lista):
    st.subheader("Catálogo de Disciplinas Ofertadas")
    with st.form(_chave_form("form_disc_cat", "cat")):
        c1, c2, c3, c4 = st.columns([1.5, 3, 2, 1.2])
        codigo, nome = c1.text_input("Código*"), c2.text_input("Nome da Disciplina*")
        tipo = c3.selectbox("Tipo*", ["Obrigatórias", "Eletivas / Validação"])
        creditos = c4.number_input("Créditos*", min_value=0.5, step=0.5, value=4.0)
        if st.form_submit_button("Adicionar ao Catálogo"):
            if not (codigo.strip() and nome.strip()):
                st.error("Informe Código e Nome da Disciplina.")
            else:
                adicionar_registros(
                    dados,
                    "Disciplinas_Ofertadas",
                    [{
                        "Codigo": codigo.strip().upper(),
                        "Nome_Disciplina": nome.strip(),
                        "Tipo": tipo,
                        "Creditos": float(creditos),
                    }],
                )
                _resetar_form("form_disc_cat", "cat")
                st.success("Disciplina adicionada ao catálogo!")

    st.markdown("### Disciplinas Cadastradas")
    editado = st.data_editor(dados["Disciplinas_Ofertadas"], num_rows="dynamic", key="editor_catalogo_disc", **FULL)
    if st.button("Salvar Alterações do Catálogo"):
        dados["Disciplinas_Ofertadas"] = _normalizar_tipos(editado)
        salvar_dados(dados)
        st.success("Catálogo atualizado!")


def acao_creditos(dados, alunos, lista):
    mat = selecionar_orientando(lista)
    if mat is None:
        return
    aluno = filtrar_matricula(alunos, mat).iloc[0]
    regras = obter_regras_nivel(aluno["Nivel"])
    st.caption(
        f"Regras do **{aluno['Nivel']}** (mínimo {regras['total_minimo']:g} créditos): "
        f"Obrigatórias ≥ {regras['Obrigatórias']:g} | Eletivas / Validação ≥ {regras['Eletivas / Validação']:g} | "
        f"Atividades Complementares ≥ {regras['Atividades Complementares']:g} | "
        f"Trabalho de Conclusão = {regras['Trabalho de Conclusão']:g}."
    )

    catalogo = dados["Disciplinas_Ofertadas"]
    origem = st.radio(
        "Origem do lançamento:",
        [
            "Disciplina do Catálogo",
            "Créditos / Validação / Atividade Complementar / Trabalho de Conclusão",
        ],
        horizontal=True,
        key=f"radio_origem_cred_{mat}",
    )

    if origem == "Disciplina do Catálogo":
        if catalogo.empty:
            st.warning(
                "Nenhuma disciplina cadastrada no catálogo ainda. "
                "Cadastre em 'Catálogo de Disciplinas' ou use a segunda opção."
            )
            return
        opcoes = {
            f"[{r['Codigo']}] {r['Nome_Disciplina']} ({r['Tipo']} — {r['Creditos']} cr.)": idx
            for idx, r in catalogo.iterrows()
        }
        disc = catalogo.loc[opcoes[st.selectbox("Selecione a disciplina:", list(opcoes), key=f"sel_disc_{mat}")]]
        tipo = normalizar_tipo_credito(disc["Tipo"])
        with st.form(_chave_form("form_cred_cat", mat)):
            st.write(
                f"**Código:** `{disc['Codigo']}` | **Categoria:** `{tipo}` | "
                f"**Créditos da disciplina:** `{disc['Creditos']}`"
            )
            semestre = st.text_input("Semestre (ex: 2026.1)")
            situacao = st.selectbox("Situação", ["Em curso", "Concluído"])
            if st.form_submit_button("Registrar Disciplina para o Orientando"):
                registrar(
                    dados,
                    "Creditos",
                    _registro_credito(
                        mat, disc["Codigo"], tipo, disc["Nome_Disciplina"], disc["Creditos"], semestre, situacao, OFICIAL
                    ),
                    "Disciplina lançada na ficha do orientando!",
                )
                _resetar_form("form_cred_cat", mat)
    else:
        with st.form(_chave_form("form_cred_avulso", mat)):
            tipo = st.selectbox("Categoria do Crédito", CATEGORIAS_CREDITO)
            codigo = st.text_input("Código (opcional)")
            descricao = st.text_input(
                "Descrição (Disciplina, Validação, Atividade Complementar ou Trabalho de Conclusão)*"
            )
            qtd = st.number_input("Quantidade de Créditos*", min_value=0.5, step=0.5, value=2.0)
            semestre = st.text_input("Semestre (ex: 2026.1)")
            situacao = st.selectbox("Situação", ["Concluído", "Em curso"])
            if st.form_submit_button("Adicionar Crédito"):
                if not descricao.strip():
                    st.error("Informe a descrição do lançamento.")
                else:
                    registrar(
                        dados,
                        "Creditos",
                        _registro_credito(
                            mat, codigo.strip().upper(), tipo, descricao.strip(), qtd, semestre, situacao, OFICIAL
                        ),
                        "Crédito registrado!",
                    )
                    _resetar_form("form_cred_avulso", mat)


def acao_plano(dados, alunos, lista):
    mat = selecionar_orientando(lista)
    if mat is None:
        return
    aluno = filtrar_matricula(alunos, mat).iloc[0]

    renderizar_downloads_modelos(f"admin_{mat}")
    bloco_importacao_plano_arquivo(dados, mat, OFICIAL, f"admin_{mat}")
    st.divider()
    st.subheader("Novo Plano de Trabalho Estruturado")
    _formulario_plano_estruturado(dados, mat, aluno, OFICIAL, "Salvar Plano de Trabalho Estruturado", "admin")

    st.subheader("Planos Registrados e Acompanhamento")
    df_pt = filtrar_matricula(dados["Plano_Trabalho"], mat)
    if df_pt.empty:
        st.info("Ainda não há planos de trabalho registrados para este orientando.")
    for idx, item in df_pt.iterrows():
        pct_atual, status_atual = normalizar_progresso_pct(item.get("Progresso_Pct")), _txt(item["Status"])
        col_a, col_b, col_c = st.columns([3, 1.5, 1.5])
        col_a.markdown(f"**{_txt(item.get('Titulo_Provisorio')) or 'Plano de Trabalho'}** — *{status_atual}*")
        novo_pct = col_b.number_input(
            "%", min_value=0, max_value=100, value=pct_atual, step=5, key=f"pct_pt_{mat}_{item['ID']}_{idx}"
        )
        novo_status = col_c.selectbox(
            "Status",
            STATUS_PLANO_VALIDOS,
            key=f"st_pt_{mat}_{item['ID']}_{idx}",
            index=STATUS_PLANO_VALIDOS.index(status_atual) if status_atual in STATUS_PLANO_VALIDOS else 0,
        )
        if novo_pct != pct_atual or novo_status != status_atual:
            dados["Plano_Trabalho"].at[idx, "Progresso_Pct"] = int(novo_pct)
            dados["Plano_Trabalho"].at[idx, "Status"] = novo_status
            salvar_dados(dados)
            st.rerun()
        _renderizar_ficha_plano_estruturado(item, mat, f"admin_{idx}")
        st.divider()


def acao_orientacao(dados, alunos, lista):
    mat = selecionar_orientando(lista)
    if mat is None:
        return
    with st.form(_chave_form("form_ori", mat)):
        data = st.date_input("Data da Reunião", datetime.today()).strftime("%d/%m/%Y")
        avancos = st.text_area("Avanços apresentados pelo orientando")
        repasse = st.text_area("Orientações e feedbacks repassados")
        passos = st.text_area("Próximos passos / Entregas combinadas")
        prazo = st.text_input("Prazo para próxima entrega (ex: 20/12/2026)")
        if st.form_submit_button("Salvar Registro"):
            registrar(
                dados,
                "Orientacoes",
                {
                    "Matricula": mat,
                    "Data": data,
                    "Pauta_Avancos": avancos,
                    "Orientacoes_Repassadas": repasse,
                    "Proximos_Passos": passos,
                    "Prazo": prazo,
                    **OFICIAL,
                },
                "Orientação registrada!",
            )
            _resetar_form("form_ori", mat)


def acao_producao(dados, alunos, lista):
    mat = selecionar_orientando(lista)
    if mat is None:
        return
    with st.form(_chave_form("form_prod", mat)):
        categoria = st.selectbox("Categoria", ["Científica", "Técnica"])
        tipo = st.text_input("Tipo (Artigo, Trabalho em Evento, Capítulo, Software, Relatório Técnico...)")
        titulo = st.text_input("Título da Produção")
        veiculo = st.text_input("Periódico / Evento / Instituição")
        status = st.selectbox("Status", ["Em elaboração", "Submetido", "Aceito", "Publicado"])
        ano = st.number_input("Ano", min_value=2020, max_value=2035, value=2026)
        doi = st.text_input("DOI ou Link")
        if st.form_submit_button("Salvar Produção"):
            registrar(
                dados,
                "Producoes",
                {
                    "Matricula": mat,
                    "Categoria": categoria,
                    "Tipo_Veiculo": tipo,
                    "Titulo": titulo,
                    "Revista_Evento": veiculo,
                    "Status": status,
                    "Ano": ano,
                    "Link_DOI": doi,
                    **OFICIAL,
                },
                "Produção salva!",
            )
            _resetar_form("form_prod", mat)


def acao_banca(dados, alunos, lista):
    st.subheader("📅 Agendar / Atualizar Banca (Qualificação e Defesa)")
    mat = selecionar_orientando(lista)
    if mat is None:
        return

    df_ban_aluno = filtrar_matricula(dados["Bancas"], mat)
    st.markdown("#### Situação Atual das Bancas do Orientando")
    _renderizar_aba_bancas(dados, mat, permitir_edicao=True)
    st.divider()

    etapa = st.radio(
        "Selecione o cenário da banca para cadastrar ou editar:",
        ETAPAS_BANCA,
        horizontal=True,
        key=f"radio_etapa_banca_{mat}",
    )
    _, existente = obter_banca_etapa(df_ban_aluno, etapa)
    b_atual = existente.map(_txt) if existente is not None else pd.Series(dtype=str)
    res_atual = b_atual.get("Resultado", "")
    idx_res = RESULTADOS_BANCA.index(res_atual) if res_atual in RESULTADOS_BANCA else 0

    data_inicial = _parsear_data_banca(b_atual.get("Data", ""))
    hora_inicial = _parsear_hora_banca(b_atual.get("Hora", ""))

    titulares_iniciais, suplentes_iniciais = _extrair_lista_membros_banca(existente)
    key_tit = f"banca_titulares_{mat}_{etapa}"
    key_sup = f"banca_suplentes_{mat}_{etapa}"
    titulares_lista = st.session_state.setdefault(key_tit, titulares_iniciais)
    suplentes_lista = st.session_state.setdefault(key_sup, suplentes_iniciais)

    st.caption(f"Editando **{etapa}** deste orientando. Salvar atualiza o registro desta etapa sem duplicar entradas.")

    with st.form(f"form_banca_{mat}_{etapa}"):
        c1, c2, c3 = st.columns([1.2, 1.1, 2.2])
        data_escolhida = c1.date_input("Data da Banca", value=data_inicial, format="DD/MM/YYYY")
        hora_escolhida = c2.time_input("Hora da Banca", value=hora_inicial, step=timedelta(minutes=15))
        local = c3.text_input("Local ou Link da Sala Virtual", value=b_atual.get("Local_Link", ""))
        m1 = st.text_input("Presidente da Banca", value=b_atual.get("Membro_1_Presidente", ""))

        st.markdown("##### 👥 Membros Titulares da Banca")
        for i, item in enumerate(titulares_lista):
            col_nome, col_vinc = st.columns([3, 1.3])
            nome_t = col_nome.text_input(
                f"Membro Titular {i + 2} (Nome e Instituição)",
                value=item.get("nome", ""),
                key=f"banca_tit_nome_{mat}_{etapa}_{i}",
            )
            vinc_atual = item.get("vinculo") if item.get("vinculo") in VINCULOS_BANCA else VINCULOS_BANCA[0]
            vinc_t = col_vinc.selectbox(
                "Vínculo",
                VINCULOS_BANCA,
                index=VINCULOS_BANCA.index(vinc_atual),
                key=f"banca_tit_vinc_{mat}_{etapa}_{i}",
            )
            titulares_lista[i] = {"nome": nome_t, "vinculo": vinc_t}

        st.markdown("##### 🔄 Membros Suplentes")
        for i, item in enumerate(suplentes_lista):
            col_nome, col_vinc = st.columns([3, 1.3])
            nome_s = col_nome.text_input(
                f"Suplente {i + 1} (Nome e Instituição)",
                value=item.get("nome", ""),
                key=f"banca_sup_nome_{mat}_{etapa}_{i}",
            )
            vinc_atual = item.get("vinculo") if item.get("vinculo") in VINCULOS_BANCA else VINCULOS_BANCA[0]
            vinc_s = col_vinc.selectbox(
                "Vínculo",
                VINCULOS_BANCA,
                index=VINCULOS_BANCA.index(vinc_atual),
                key=f"banca_sup_vinc_{mat}_{etapa}_{i}",
            )
            suplentes_lista[i] = {"nome": nome_s, "vinculo": vinc_s}

        resultado = st.selectbox("Situação / Resultado", RESULTADOS_BANCA, index=idx_res)
        enviado = st.form_submit_button(f"Salvar Banca de {etapa}", type="primary")

    st.markdown("##### ➕ / ➖ Ajustar Quantidade de Membros e Suplentes")
    b1, b2, b3, b4 = st.columns(4)
    if b1.button("➕ Adicionar Membro Titular", key=f"btn_add_tit_{mat}_{etapa}", **FULL):
        titulares_lista.append({"nome": "", "vinculo": "Externo"})
        st.rerun()
    if len(titulares_lista) > 1 and b2.button("➖ Remover Último Titular", key=f"btn_rem_tit_{mat}_{etapa}", **FULL):
        titulares_lista.pop()
        st.rerun()
    if b3.button("➕ Adicionar Suplente", key=f"btn_add_sup_{mat}_{etapa}", **FULL):
        suplentes_lista.append({"nome": "", "vinculo": "Interno"})
        st.rerun()
    if len(suplentes_lista) > 1 and b4.button("➖ Remover Último Suplente", key=f"btn_rem_sup_{mat}_{etapa}", **FULL):
        suplentes_lista.pop()
        st.rerun()

    if enviado:
        titulares_validos = [t for t in titulares_lista if t.get("nome", "").strip()]
        m2_str = (
            _formatar_item_banca(titulares_validos[0]["nome"], titulares_validos[0]["vinculo"])
            if titulares_validos
            else ""
        )
        m3_str = _consolidar_lista_banca(titulares_validos[1:]) if len(titulares_validos) > 1 else ""
        m4_str = _consolidar_lista_banca(suplentes_lista)

        salvar_banca_etapa(
            dados,
            mat,
            {
                "Etapa": etapa,
                "Data": data_escolhida.strftime("%d/%m/%Y"),
                "Hora": hora_escolhida.strftime("%H:%M"),
                "Local_Link": local.strip(),
                "Membro_1_Presidente": m1.strip(),
                "Membro_2": m2_str,
                "Membro_3": m3_str,
                "Membro_4_Suplente": m4_str,
                "Resultado": resultado,
            },
        )
        st.session_state.pop(key_tit, None)
        st.session_state.pop(key_sup, None)
        st.success(f"Dados da banca de {etapa} salvos com sucesso!")
        st.rerun()


def acao_atividade(dados, alunos, lista):
    mat = selecionar_orientando(lista)
    if mat is None:
        return
    with st.form(_chave_form("form_ativ", mat)):
        data = st.text_input("Data / Período")
        descricao = st.text_area("Descrição da Atividade (Estágio docência, organização de evento, etc.)")
        horas = st.text_input("Carga Horária ou Créditos Equivalentes")
        if st.form_submit_button("Salvar Atividade"):
            registrar(
                dados,
                "Atividades",
                {
                    "Matricula": mat,
                    "Data": data,
                    "Descricao_Atividade": descricao,
                    "Horas_Creditos": horas,
                    **OFICIAL,
                },
                "Atividade registrada!",
            )
            _resetar_form("form_ativ", mat)


def acao_editar_tabelas(dados, alunos, lista):
    aba = st.selectbox("Selecione a aba para editar/excluir linhas:", list(ESTRUTURA_ABAS))
    editado = st.data_editor(dados[aba], num_rows="dynamic", **FULL)
    if st.button("Salvar Alterações na Tabela"):
        dados[aba] = normalizar_aba(aba, editado)
        salvar_dados(dados)
        st.success(f"Aba '{aba}' atualizada!")


ACOES_ORIENTADOR = {
    "Início (Painel de Comandos)": acao_inicio,
    "Validar Sugestões dos Orientandos": acao_validar,
    "Calendário e E-mail de Reuniões": acao_reunioes,
    "Visualizar Ficha de Orientando": acao_ficha,
    "Cadastrar Novo Orientando": acao_cadastro,
    "Registrar Prorrogação de Prazo": acao_prorrogacao,
    "Catálogo de Disciplinas": acao_catalogo,
    "Lançar Disciplina / Créditos": acao_creditos,
    "Plano de Trabalho (Upload e Acompanhamento)": acao_plano,
    "Registrar Orientação / Avanços": acao_orientacao,
    "Registrar Produção Científica/Técnica": acao_producao,
    "Agendar / Atualizar Banca": acao_banca,
    "Registrar Atividade Realizada": acao_atividade,
    "Editar Tabelas Diretamente": acao_editar_tabelas,
}


# ============================================================ PÁGINAS


def portal_orientando(dados: dict):
    renderizar_banner_apresentacao(
        titulo="Portal do Orientando",
        subtitulo="Acompanhamento acadêmico do Programa de Pós-Graduação (Mestrado e Doutorado)",
        badge="Acesso Discente",
    )
    with st.container(border=True):
        col1, col2, col3 = st.columns([1.4, 2.0, 1.2])
        mat_input = col1.text_input("Matrícula", placeholder="Ex.: 2024108942")
        email_input = col2.text_input("E-mail", placeholder="discente@ppg.edu.br")
        col3.markdown("<div style='height: 27px;'></div>", unsafe_allow_html=True)
        consultar_clicado = col3.button("🔍 Consultar Meus Dados", type="primary", **FULL)

        if consultar_clicado:
            mat_limpa = mat_input.strip()
            st.session_state["aluno_logado_mat"] = mat_limpa
            st.session_state["aluno_logado_email"] = email_input.lower().strip()
            st.session_state[f"topico_ativo_orientando_{mat_limpa}"] = TOPICOS_ORIENTANDO[0]

    mat = st.session_state.get("aluno_logado_mat", "")
    email = st.session_state.get("aluno_logado_email", "")
    if not (mat or email):
        renderizar_painel_rapido_orientando("visitante")
        st.info(
            "Informe sua **Matrícula** e **E-mail** acima e clique em **Consultar Meus Dados** "
            "para abrir o painel completo do orientando e seus eventos agendados."
        )
        return
    df = dados["Orientandos"]
    achou = df[
        (df["Matricula"].astype(str).str.strip() == mat)
        & (df["Email"].astype(str).str.lower().str.strip() == email)
    ]
    if achou.empty:
        st.error("Matrícula ou e-mail não encontrados. Verifique os dados com seu orientador.")
    else:
        exibir_painel_aluno(
            mat,
            dados,
            permitir_sugestao=True,
            permitir_gestao_banca=False,
            exibir_cabecalho_proprio=False,
        )


def painel_orientador(dados: dict):
    if not st.session_state.get("autenticado_orientador", False):
        renderizar_banner_apresentacao(
            titulo="Acesso do Orientador",
            subtitulo="Entre com sua senha para abrir o Painel de Gestão e gerenciar orientações.",
            badge="Gestão Acadêmica",
        )
        senha = st.text_input("Digite a senha do orientador", type="password", key="input_senha_orientador")
        if st.button("Entrar no Painel", type="primary", key="btn_entrar_orientador"):
            if hmac.compare_digest(senha.encode("utf-8"), SENHA_ORIENTADOR.strip().encode("utf-8")):
                st.session_state["autenticado_orientador"] = True
                st.session_state["modo_acesso"] = "Sou Orientador (Gestão)"
                acao_inicial = st.session_state.get("acao_selecionada", MENU_ORIENTADOR[0])
                if acao_inicial not in MENU_ORIENTADOR:
                    acao_inicial = MENU_ORIENTADOR[0]
                st.session_state["acao_selecionada"] = acao_inicial
                st.session_state["_sync_acao_orientador"] = acao_inicial
                st.rerun()
            else:
                st.error("Senha incorreta. Tente novamente.")
        st.stop()

    if st.sidebar.button("Sair do Modo Orientador", key="btn_sair_orientador"):
        st.session_state["autenticado_orientador"] = False
        st.session_state["acao_selecionada"] = MENU_ORIENTADOR[0]
        st.session_state["_sync_acao_orientador"] = MENU_ORIENTADOR[0]
        st.rerun()

    renderizar_banner_apresentacao(
        titulo="Painel do Orientador",
        subtitulo="Gestão acadêmica, validação de sugestões, planos de trabalho, créditos, bancas e reuniões",
        badge="Coordenação e Orientação",
    )

    alunos = dados["Orientandos"]
    _renderizar_resumo_operacional_orientador(dados, alunos)
    st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)

    sync_alvo = st.session_state.pop("_sync_acao_orientador", None)
    if sync_alvo in MENU_ORIENTADOR:
        st.session_state["selectbox_acao_orientador"] = sync_alvo

    if st.session_state.get("selectbox_acao_orientador") not in MENU_ORIENTADOR:
        st.session_state["selectbox_acao_orientador"] = st.session_state.get("acao_selecionada", MENU_ORIENTADOR[0])
        if st.session_state["selectbox_acao_orientador"] not in MENU_ORIENTADOR:
            st.session_state["selectbox_acao_orientador"] = MENU_ORIENTADOR[0]

    acao = st.sidebar.selectbox(
        "O que deseja fazer?",
        MENU_ORIENTADOR,
        key="selectbox_acao_orientador",
    )
    st.session_state["acao_selecionada"] = acao

    if acao != MENU_ORIENTADOR[0]:
        st.button(
            "⬅️ Voltar ao Painel de Comandos",
            key="btn_voltar_painel_inicial",
            on_click=_abrir_acao_orientador,
            args=(MENU_ORIENTADOR[0],),
        )

    lista = {f"{r['Nome']} ({r['Matricula']})": str(r["Matricula"]) for _, r in alunos.iterrows()}
    ACOES_ORIENTADOR[acao](dados, alunos, lista)

    st.sidebar.download_button(
        label="📥 Baixar Backup (.xlsx)",
        data=gerar_excel_bytes_de_dados(dados),
        file_name="controle_orientandos_backup.xlsx",
        mime=MIME_XLSX,
    )


# ============================================================ PONTO DE ENTRADA
st.markdown(CSS_RESPONSIVO, unsafe_allow_html=True)
try:
    _dados = carregar_dados()
except Exception as exc:
    st.error(f"Não foi possível acessar o banco de dados: {exc}")
    st.stop()

st.session_state.setdefault("autenticado_orientador", False)
st.session_state.setdefault("modo_acesso", "Sou Orientando (Consulta)")
st.session_state.setdefault("acao_selecionada", MENU_ORIENTADOR[0])

renderizar_logo_sidebar()
if usar_postgres():
    st.sidebar.success("☁️ Banco: Supabase (PostgreSQL) conectado")
else:
    st.sidebar.info("💾 Banco: Planilha Excel local")

modo = st.sidebar.radio(
    "Selecione o modo de acesso:",
    ["Sou Orientando (Consulta)", "Sou Orientador (Gestão)"],
    index=0 if st.session_state["modo_acesso"] == "Sou Orientando (Consulta)" else 1,
    key="radio_modo_acesso",
)
st.session_state["modo_acesso"] = modo

if modo == "Sou Orientando (Consulta)":
    portal_orientando(_dados)
else:
    painel_orientador(_dados)