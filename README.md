# Sistema de Gestão de Orientandos (Multi-Orientador)

Aplicação web em **Python + Streamlit** integrada ao **Supabase (PostgreSQL + Storage privado)** para gestão acadêmica de orientadores e orientandos no modelo estrito **1-para-1** (cada orientador visualiza e gerencia apenas a própria carteira de discentes).

Conta com autenticação própria (`PBKDF2-HMAC-SHA256`), auto-cadastro com aprovação administrativa, recuperação de senha via token único (`SHA-256`), notificações transacionais por e-mail via **SMTP SSL (porta 465)** e cabeçalho `Reply-To` dinâmico para manter a privacidade das conversas entre orientador e orientando.

---

## Principais Funcionalidades

* **Isolamento estrito 1-para-1:** cada orientador acessa exclusivamente os registros e anexos vinculados ao seu `Orientador_ID`.
* **Autenticação segura:** senhas armazenadas com `PBKDF2-HMAC-SHA256` (200.000 iterações e *salt* aleatório).
* **Auto-cadastro com aprovação:** novos orientadores solicitam acesso pela própria tela de login (entram como `Status_Cadastro = 'pendente'` e `Ativo = 'Não'`) e o administrador aprova ou rejeita pelo painel interno.
* **Recuperação de senha por token único:** geração de token temporário (`SHA-256` no banco, expiração configurável de 30 minutos e uso único), com suporte a link `?reset_token=...` na URL ou colagem manual.
* **E-mail transacional com `Reply-To` por perfil:** uma única conta SMTP (ex.: **Brevo**) realiza todos os disparos do sistema (cadastros, resets e mensagens entre orientador ↔ orientando). Ao clicar em *Responder*, o cliente de e-mail responde diretamente ao remetente real, sem passar pela caixa do administrador.
* **Armazenamento privado de anexos:** upload e download autenticado no bucket privado do **Supabase Storage** (com *fallback* local opcional para testes).

---

## Pré-requisitos

* Python **3.10+**
* Conta no [Supabase](https://supabase.com) (PostgreSQL + Storage)
* Conta SMTP transacional (recomendado: [Brevo](https://www.brevo.com), plano gratuito com 300 e-mails/dia)
* Conta no [Streamlit Community Cloud](https://share.streamlit.io) (opcional, para deploy gratuito)

---

## 1. Clonar e instalar localmente

```bash
git clone https://github.com/ebalvarez/gestao-orientandos.git
cd gestao-orientandos

python -m venv .venv
# Windows (PowerShell/Git Bash):
source .venv/Scripts/activate
# Linux/macOS:
# source .venv/bin/activate

pip install -r requirements.txt
```

> **Dependências principais utilizadas no módulo `multi_orientador_supabase.py`:** `streamlit`, `pandas`, `requests`, `sqlalchemy` e driver PostgreSQL `psycopg` (`psycopg[binary]`).

---

## 2. Configurar o Banco de Dados (Supabase SQL Editor)

Crie uma **nova aba** no **SQL Editor** do seu projeto Supabase e execute os scripts abaixo:

### 2.1. Colunas de aprovação na tabela de orientadores

```sql
ALTER TABLE public.orientandos_orientadores
    ADD COLUMN IF NOT EXISTS "Status_Cadastro" text NOT NULL DEFAULT 'aprovado',
    ADD COLUMN IF NOT EXISTS "Solicitado_Em" timestamptz DEFAULT now(),
    ADD COLUMN IF NOT EXISTS "Aprovado_Em" timestamptz,
    ADD COLUMN IF NOT EXISTS "Aprovado_Por" text;
```

> Certifique-se de que a tabela `public.orientandos_orientadores` possua também as colunas: `"Orientador_ID"`, `"Nome"`, `"Email"`, `"Senha_Hash"`, `"Ativo"` e `"Is_Admin"`, e que `public.orientandos_orientandos` relacione `"Matricula"` e `"Orientador_ID"`.

### 2.2. Tabela de tokens de recuperação de senha

```sql
CREATE TABLE IF NOT EXISTS public.password_reset_tokens (
    id bigserial PRIMARY KEY,
    orientador_id text NOT NULL REFERENCES public.orientandos_orientadores ("Orientador_ID") ON DELETE CASCADE,
    token_hash text NOT NULL UNIQUE,
    expires_at timestamptz NOT NULL,
    used_at timestamptz,
    created_at timestamptz NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_reset_tokens_orientador
    ON public.password_reset_tokens (orientador_id, expires_at);
```

### 2.3. Storage privado (opcional)

No Supabase, vá em **Storage** e crie um bucket **privado** chamado `anexos-orientandos`. Os arquivos são salvos no padrão:

```text
{orientador_id}/{matricula}/{YYYYMMDD_HHMMSS}_{nome_arquivo}
```

---

## 3. Configurar o E-mail (Brevo SMTP)

Servidores de nuvem (como o Streamlit Cloud) costumam ser bloqueados por relays SMTP universitários. Por isso, o sistema utiliza SMTP SSL externo (porta `465`).

1. Crie uma conta gratuita em <https://www.brevo.com>.
2. Em **Senders, Domains & Dedicated IPs → Senders**, adicione e confirme o e-mail que será usado como remetente técnico (`from_email`).
3. Em **SMTP & API → SMTP**, copie o **Login SMTP** (use em `user`) e gere uma **SMTP Key** (use em `password`).

> **Importante:** em `[smtp]`, `user` e `password` são o **Login SMTP** e a **SMTP Key** gerados no painel da Brevo — **não** a senha de acesso ao site.

---

## 4. Configurar os Secrets

### Localmente

Crie o arquivo `.streamlit/secrets.toml` (nunca faça commit deste arquivo no GitHub):

```toml
DATABASE_URL = "postgresql://usuario:senha@host:5432/postgres"
ADMIN_NOTIFY_EMAIL = "seu.email@instituicao.br"
APP_BASE_URL = "http://localhost:8501"

[smtp]
host = "smtp-relay.brevo.com"
port = 465
user = "SEU_LOGIN_SMTP_BREVO"
password = "SUA_SMTP_KEY_BREVO"
from_email = "remetente_verificado@seu_email.com"

[storage]
url = "https://SEU-PROJETO.supabase.co"
service_role_key = "SUA_SERVICE_ROLE_KEY"
bucket = "anexos-orientandos"
```

### No Streamlit Community Cloud

1. Faça *fork* ou *push* do repositório para o seu GitHub.
2. Crie o app no [Streamlit Community Cloud](https://share.streamlit.io).
3. Vá em **Settings → Secrets**, cole o mesmo conteúdo acima ajustando `APP_BASE_URL` para a URL pública do seu app (`https://seu-app.streamlit.app`).
4. Clique em **Save** e depois em **Reboot app**.

---

## 5. Executar localmente

```bash
streamlit run app_orientandos.py
```

*(Substitua `app_orientandos.py` pelo nome do arquivo principal de entrada do seu app, se for diferente.)*

---

## 6. Como personalizar para sua instituição

No início de `multi_orientador_supabase.py`, você pode ajustar rapidamente:

* **Domínios permitidos no auto-cadastro:**

  ```python
  ALLOWED_DOMAINS: Set[str] = {"ufsc.br", "posgrad.ufsc.br"}
  ```
* **Tempo de validade do token de recuperação de senha:**

  ```python
  RESET_TOKEN_TTL_MINUTES = 30
  ```
* **Iterações do hash PBKDF2:**

  ```python
  PBKDF2_ITERATIONS = 200_000
  ```

---

## Segurança

* **Nunca** versione `.streamlit/secrets.toml`, chaves `service_role_key` ou senhas SMTP no GitHub.
* As senhas dos usuários são salvas apenas como hash `PBKDF2-HMAC-SHA256`.
* Os tokens de recuperação de senha são armazenados apenas como hash `SHA-256` e invalidados após o primeiro uso ou expiração.
* O download de anexos é feito pelo backend autenticado, sem expor URLs públicas do bucket.

---

## Contribuição e Licença

Sinta-se à vontade para fazer *fork*, abrir *issues* ou enviar *pull requests* com melhorias.