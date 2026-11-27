import os
import re
import sys
import copy
import hmac
import json
import math
import time
import uuid
import base64
import hashlib
import secrets
import sqlite3
import datetime
import contextvars
from typing import List, Optional, Dict, Any
from fastapi import FastAPI, HTTPException, Body, Depends, Header, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, Response
from pydantic import BaseModel

# Caminhos do Projeto
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from ai_engine.monte_carlo import (
    executar_simulacao_monte_carlo,
    simular_impacto_ordem_monte_carlo,
    gerar_curva_s_eva,
    simular_what_if_estocastico,
)
try:
    from backend.ingestion_engine import (
        analisar_arquivos_brutos_pre_voo,
        analisar_pacote_multi_fonte_pre_voo,
        construir_baseline_completa_projeto,
        gerar_projeto_sandbox_sintetico,
        gerar_curva_s_dinamica_projeto,
    )
except ImportError:
    from ingestion_engine import (
        analisar_arquivos_brutos_pre_voo,
        analisar_pacote_multi_fonte_pre_voo,
        construir_baseline_completa_projeto,
        gerar_projeto_sandbox_sintetico,
        gerar_curva_s_dinamica_projeto,
    )

DB_DIR = os.path.join(BASE_DIR, "database")
BASELINE_JSON_PATH = os.path.join(DB_DIR, "baseline_consolidada_v1.json")
SQLITE_CLOUD_PATH = os.path.join(DB_DIR, "saas_lt_cloud.db")
FRONTEND_DIR = os.path.join(BASE_DIR, "frontend")

app = FastAPI(
    title="SaaS Autônomo LT 500 kV - UTE GNA II / SE Campos 2",
    description="Plataforma Multi-Tenant de Acompanhamento Tático e Inteligência Preditiva para Construção de Linhas de Transmissão",
    version="1.0.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ============================================================================
# INICIALIZAÇÃO DO BANCO TRANSACIONAL HÍBRIDO (PostgreSQL Neon.tech + Fallback SQLite)
# ============================================================================

ENV_FILE_PATH = os.path.join(BASE_DIR, ".env")
if os.path.exists(ENV_FILE_PATH):
    with open(ENV_FILE_PATH, "r", encoding="utf-8") as _ef:
        for _line in _ef:
            _line = _line.strip()
            if _line and not _line.startswith("#") and "=" in _line:
                _k, _v = _line.split("=", 1)
                os.environ.setdefault(_k.strip(), _v.strip())

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()

try:
    import psycopg2
    import psycopg2.extras
    HAS_PSYCOPG2 = True
except ImportError:
    HAS_PSYCOPG2 = False


class HybridCursor:
    """Wrapper transparente que converte placeholders '?' (SQLite) para '%s' (PostgreSQL/Neon)."""
    def __init__(self, raw_cursor, is_postgres: bool):
        self._cur = raw_cursor
        self._is_pg = is_postgres

    def _adapt_sql(self, sql: str) -> str:
        if self._is_pg:
            return sql.replace("?", "%s")
        return sql

    def execute(self, sql: str, params=None):
        q = self._adapt_sql(sql)
        if params is not None:
            return self._cur.execute(q, params)
        return self._cur.execute(q)

    def executemany(self, sql: str, seq_of_params):
        q = self._adapt_sql(sql)
        if self._is_pg:
            psycopg2.extras.execute_batch(self._cur, q, seq_of_params, page_size=100)
            return None
        return self._cur.executemany(q, seq_of_params)

    def fetchone(self):
        return self._cur.fetchone()

    def fetchall(self):
        return self._cur.fetchall()

    def close(self):
        return self._cur.close()


class HybridConnection:
    def __init__(self, raw_conn, is_postgres: bool):
        self._conn = raw_conn
        self._is_pg = is_postgres

    def cursor(self):
        if self._is_pg:
            return HybridCursor(self._conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor), True)
        return HybridCursor(self._conn.cursor(), False)

    def commit(self):
        return self._conn.commit()

    def close(self):
        return self._conn.close()


def _sanitize_pg_url(url: str) -> str:
    """Remove parâmetros incompatíveis com versões antigas do libpq no Linux/Render (ex: channel_binding=require)."""
    clean = url.strip().strip("'").strip('"')
    clean = clean.replace("&channel_binding=require", "").replace("?channel_binding=require&", "?").replace("?channel_binding=require", "")
    return clean


# ============================================================================
# SEGURANÇA MULTI-PROJETO (v2.2): JWT HS256 + HASH PBKDF2 + SCHEMA ISOLATION
# ============================================================================

JWT_SECRET = os.environ.get("JWT_SECRET", "preditivo-v2.2-jwt-secret-lt500kv-gna")
DEFAULT_GNA_PASSWORD = os.environ.get("DEFAULT_GNA_PASSWORD", "gna2026")
ADMIN_MASTER_PASSWORD = os.environ.get("ADMIN_MASTER_PASSWORD", "admin2026")
_SCHEMA_NAME_RE = re.compile(r"^[a-z][a-z0-9_]{0,62}$")
ACTIVE_SCHEMA_CTX: contextvars.ContextVar[str] = contextvars.ContextVar("active_schema_name", default="public")


def _validate_schema_name(schema_name: str) -> str:
    s = (schema_name or "public").strip().lower()
    if not _SCHEMA_NAME_RE.match(s):
        raise HTTPException(status_code=400, detail=f"Nome de schema inválido: {schema_name}")
    return s


def hash_password(password: str, salt: Optional[str] = None) -> str:
    s = salt or secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), s.encode("utf-8"), 120_000)
    return f"pbkdf2_sha256${s}${dk.hex()}"


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        alg, s, expected_hex = stored_hash.split("$", 2)
        if alg != "pbkdf2_sha256":
            return False
        candidate = hash_password(password, salt=s)
        return hmac.compare_digest(candidate, stored_hash)
    except Exception:
        return False


def _b64url_encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def _b64url_decode(segment: str) -> bytes:
    pad = "=" * (-len(segment) % 4)
    return base64.urlsafe_b64decode(segment + pad)


def create_jwt_token(payload: Dict[str, Any], expires_hours: int = 12) -> str:
    now = int(time.time())
    body = dict(payload)
    body["iat"] = now
    body["exp"] = now + (expires_hours * 3600)
    header_b64 = _b64url_encode(json.dumps({"alg": "HS256", "typ": "JWT"}, separators=(",", ":")).encode("utf-8"))
    payload_b64 = _b64url_encode(json.dumps(body, separators=(",", ":")).encode("utf-8"))
    signing_input = f"{header_b64}.{payload_b64}".encode("ascii")
    sig = hmac.new(JWT_SECRET.encode("utf-8"), signing_input, hashlib.sha256).digest()
    return f"{header_b64}.{payload_b64}.{_b64url_encode(sig)}"


def decode_jwt_token(token: str) -> Dict[str, Any]:
    try:
        parts = token.strip().split(".")
        if len(parts) != 3:
            raise ValueError("Formato JWT inválido")
        header_b64, payload_b64, sig_b64 = parts
        signing_input = f"{header_b64}.{payload_b64}".encode("ascii")
        expected_sig = hmac.new(JWT_SECRET.encode("utf-8"), signing_input, hashlib.sha256).digest()
        if not hmac.compare_digest(_b64url_encode(expected_sig), sig_b64):
            raise ValueError("Assinatura JWT inválida")
        payload = json.loads(_b64url_decode(payload_b64).decode("utf-8"))
        if int(payload.get("exp", 0)) < int(time.time()):
            raise ValueError("Token expirado")
        payload["schema_name"] = _validate_schema_name(payload.get("schema_name", "public"))
        return payload
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=401, detail=f"Token de autenticação inválido ou expirado: {e}")


def require_project_auth(
    authorization: Optional[str] = Header(default=None),
    token: Optional[str] = Query(default=None),
) -> Dict[str, Any]:
    raw_token = None
    if authorization and authorization.lower().startswith("bearer "):
        raw_token = authorization.split(" ", 1)[1].strip()
    elif token:
        raw_token = token.strip()
    if not raw_token:
        raise HTTPException(status_code=401, detail="Autenticação obrigatória. Faça login selecionando um projeto.")
    return decode_jwt_token(raw_token)


def require_admin_auth(project_ctx: Dict[str, Any] = Depends(require_project_auth)) -> Dict[str, Any]:
    role = str(project_ctx.get("role", "")).lower()
    if role not in ("admin", "master"):
        raise HTTPException(status_code=403, detail="Acesso restrito ao Gestor de Portfólio (perfil admin/Master).")
    return project_ctx


def get_db(schema_name: Optional[str] = None) -> HybridConnection:
    target_schema = _validate_schema_name(schema_name or ACTIVE_SCHEMA_CTX.get())
    db_url = _sanitize_pg_url(os.environ.get("DATABASE_URL", DATABASE_URL))
    if db_url and HAS_PSYCOPG2 and db_url.startswith(("postgres://", "postgresql://")):
        try:
            conn = psycopg2.connect(db_url, connect_timeout=8)
            hconn = HybridConnection(conn, is_postgres=True)
            cur = hconn.cursor()
            cur.execute(f"SET LOCAL search_path TO {target_schema}, public;")
            cur.close()
            return hconn
        except Exception as e:
            print(f"[WARN] Falha ao conectar no PostgreSQL remoto ({e}); ativando fallback SQLite local.")
    os.makedirs(DB_DIR, exist_ok=True)
    if target_schema != "public":
        schemas_dir = os.path.join(DB_DIR, "schemas")
        os.makedirs(schemas_dir, exist_ok=True)
        db_path = os.path.join(schemas_dir, f"{target_schema}.db")
    else:
        db_path = SQLITE_CLOUD_PATH
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    return HybridConnection(conn, is_postgres=False)


async def get_db_context(project_ctx: Dict[str, Any] = Depends(require_project_auth)):
    """
    Dependency de isolamento por schema PostgreSQL (v2.2):
    - Lê e valida o schema_name do token JWT.
    - Ativa o ContextVar e executa SET LOCAL search_path TO <schema_name>, public; dentro da transação.
    - Retorna automaticamente ao estado neutro ao término da requisição.
    """
    schema_name = _validate_schema_name(project_ctx.get("schema_name", "public"))
    ctx_token = ACTIVE_SCHEMA_CTX.set(schema_name)
    conn = get_db(schema_name=schema_name)
    try:
        yield {"conn": conn, "project": project_ctx, "schema_name": schema_name}
    finally:
        try:
            if conn._is_pg:
                conn._conn.rollback()
        except Exception:
            pass
        try:
            conn.close()
        except Exception:
            pass
        try:
            ACTIVE_SCHEMA_CTX.reset(ctx_token)
        except ValueError:
            ACTIVE_SCHEMA_CTX.set("public")


def init_cloud_db():
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS apontamentos_campo (
        id TEXT PRIMARY KEY,
        tenant_id TEXT NOT NULL,
        sqlite_local_id TEXT,
        codigo_projeto TEXT NOT NULL,
        sequencia INTEGER NOT NULL,
        fiscal_nome TEXT DEFAULT 'Fiscal de Campo - Equipe LT',
        etapa TEXT NOT NULL, -- FUNDACAO, MONTAGEM, LANCAMENTO
        status_reportado TEXT NOT NULL, -- NAO_INICIADO, EM_ANDAMENTO, CONCLUIDO
        checklist_json TEXT,
        latitude_coleta REAL,
        longitude_coleta REAL,
        distancia_torre_metros REAL,
        geofence_valido INTEGER DEFAULT 1,
        observacao_texto TEXT,
        transcricao_audio_ia TEXT,
        nivel_risco_ia TEXT, -- BAIXO, MEDIO, ALTO, CRITICO
        categoria_problema_ia TEXT, -- NENHUM, CLIMA, LOGISTICA_SUPRIMENTOS, FUNDIARIO_AMBIENTAL, TECNICO_GEOLOGIA, PRODUTIVIDADE_EQUIPE
        resumo_analise_ia TEXT,
        data_hora_coleta TEXT,
        data_hora_sincronizacao TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS status_torres (
        codigo_projeto TEXT PRIMARY KEY,
        sequencia INTEGER NOT NULL,
        status_fundacao TEXT DEFAULT 'NAO_INICIADO',
        status_montagem TEXT DEFAULT 'NAO_INICIADO',
        status_lancamento TEXT DEFAULT 'NAO_INICIADO',
        criticidade_ia TEXT DEFAULT 'VERDE', -- VERDE, AMARELO, VERMELHO
        ultimo_risco_categoria TEXT DEFAULT 'NENHUM',
        ultima_observacao TEXT DEFAULT '',
         torque_medio_instalacao_lbft REAL,
        updated_at TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS ordens_producao (
        id TEXT PRIMARY KEY,
        numero_ordem TEXT NOT NULL,
        frente_afetada TEXT NOT NULL,
        torres_afetadas_json TEXT,
        risco_detectado_pct REAL NOT NULL,
        limiar_baseline_pct REAL NOT NULL,
        motivo_desvio TEXT NOT NULL,
        acao_corretiva_recomendada TEXT NOT NULL,
        impacto_estimado_prazo_dias INTEGER,
        multa_contratual_evitada_brl REAL,
        status TEXT DEFAULT 'EMITIDA',
        created_at TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS revisoes_baseline (
        versao INTEGER PRIMARY KEY,
        titulo_revisao TEXT NOT NULL,
        motivo_revisao TEXT NOT NULL,
        status TEXT NOT NULL,
        limiar_risco_toleravel_pct REAL NOT NULL,
        nova_ordem_batalha_codigo TEXT,
        created_at TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS revisoes_ordem_batalha (
        versao INTEGER PRIMARY KEY,
        codigo_ordem TEXT NOT NULL,
        titulo TEXT NOT NULL,
        status TEXT NOT NULL,
        ponto_encontro_torre TEXT NOT NULL,
        frente3_ativa INTEGER DEFAULT 0,
        frente3_descricao TEXT DEFAULT '',
        equipes_fundacao INTEGER DEFAULT 4,
        equipes_montagem INTEGER DEFAULT 5,
        equipes_lancamento INTEGER DEFAULT 2,
        meta_fundacao_str TEXT DEFAULT '',
        meta_montagem_str TEXT DEFAULT '',
        meta_lancamento_str TEXT DEFAULT '',
        justificativa TEXT NOT NULL,
        created_at TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS governanca_apontamentos (
        apontamento_id TEXT PRIMARY KEY,
        status_governanca TEXT NOT NULL,
        observacao_gestor TEXT DEFAULT '',
        updated_at TEXT
    )
    """)

    # Popula dados iniciais se vazio
    with open(BASELINE_JSON_PATH, "r", encoding="utf-8") as f:
        bl_data = json.load(f)

    cur.execute("SELECT COUNT(*) as c FROM status_torres")
    if cur.fetchone()["c"] == 0:
        now_str = datetime.datetime.now().isoformat()
        batch_torres = [
            (est["codigo_projeto"], est["sequencia"], now_str)
            for est in bl_data["estruturas"]
        ]
        cur.executemany("""
            INSERT INTO status_torres (codigo_projeto, sequencia, status_fundacao, status_montagem, status_lancamento, criticidade_ia, updated_at)
            VALUES (?, ?, 'NAO_INICIADO', 'NAO_INICIADO', 'NAO_INICIADO', 'VERDE', ?)
        """, batch_torres)

    cur.execute("SELECT COUNT(*) as c FROM revisoes_baseline")
    if cur.fetchone()["c"] == 0:
        cur.execute("""
            INSERT INTO revisoes_baseline (versao, titulo_revisao, motivo_revisao, status, limiar_risco_toleravel_pct, nova_ordem_batalha_codigo, created_at)
            VALUES (1, 'Baseline V1 - R0D (06/09/2022) + Lista de Construção Rev.5', 'Carga Inicial do Projeto Executivo (84 Torres / 37,464 km)', 'ATIVA', 4.50, 'OB-001', ?)
        """, (datetime.datetime.now().isoformat(),))

    cur.execute("SELECT COUNT(*) as c FROM revisoes_ordem_batalha")
    if cur.fetchone()["c"] == 0:
        cur.execute("""
            INSERT INTO revisoes_ordem_batalha (
                versao, codigo_ordem, titulo, status, ponto_encontro_torre,
                frente3_ativa, frente3_descricao, equipes_fundacao, equipes_montagem, equipes_lancamento,
                meta_fundacao_str, meta_montagem_str, meta_lancamento_str, justificativa, created_at
            ) VALUES (
                1, 'OB-001', 'Plano de Ataque Estratégico Baseline R0D - LT 500 kV UTE GNA II / SE Campos 2',
                'VIGENTE', '18/1', 0, '', 4, 5, 2,
                '0,49 torres/dia (~3,44 torres/semana)', '0,70 torres/dia combinadas (Autop. + GNEL)', '0,28 km/dia (85 vãos / 37,46 km)',
                'Ordem de Batalha inicial gerada após validação cruzada da Baseline R0D e Lista de Construção Rev.5.', ?
            )
        """, (datetime.datetime.now().isoformat(),))

    # Catálogo Global Multi-Projeto (v2.2): public.projetos — sem alterar tabelas existentes em public
    if conn._is_pg:
        cur.execute("""
        CREATE TABLE IF NOT EXISTS public.projetos (
            id SERIAL PRIMARY KEY,
            project_slug VARCHAR(64) UNIQUE NOT NULL,
            nome_exibicao VARCHAR(160) NOT NULL,
            codigo_contrato VARCHAR(80),
            schema_name VARCHAR(64) UNIQUE NOT NULL,
            password_hash VARCHAR(255) NOT NULL,
            is_demo BOOLEAN DEFAULT FALSE,
            ativo BOOLEAN DEFAULT TRUE,
            indice_maturidade_base DOUBLE PRECISION DEFAULT 95.0,
            criado_em TIMESTAMP DEFAULT NOW()
        )
        """)
        cur.execute("ALTER TABLE public.projetos ADD COLUMN IF NOT EXISTS indice_maturidade_base DOUBLE PRECISION DEFAULT 95.0;")
        cur.execute("""
        INSERT INTO public.projetos (project_slug, nome_exibicao, codigo_contrato, schema_name, password_hash, is_demo, ativo, indice_maturidade_base)
        VALUES (?, ?, ?, ?, ?, TRUE, TRUE, 96.3)
        ON CONFLICT (project_slug) DO NOTHING
        """, (
            "gna-lt-500kv",
            "GNA — LT 500 kV (Base Demo & Referência)",
            "DEMO-GNA-R0D",
            "public",
            hash_password(DEFAULT_GNA_PASSWORD),
        ))
    else:
        cur.execute("""
        CREATE TABLE IF NOT EXISTS projetos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_slug TEXT UNIQUE NOT NULL,
            nome_exibicao TEXT NOT NULL,
            codigo_contrato TEXT,
            schema_name TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            is_demo INTEGER DEFAULT 0,
            ativo INTEGER DEFAULT 1,
            indice_maturidade_base REAL DEFAULT 95.0,
            criado_em TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """)
        try:
            cur.execute("ALTER TABLE projetos ADD COLUMN indice_maturidade_base REAL DEFAULT 95.0")
        except Exception:
            pass
        cur.execute("""
        INSERT OR IGNORE INTO projetos (project_slug, nome_exibicao, codigo_contrato, schema_name, password_hash, is_demo, ativo, indice_maturidade_base)
        VALUES (?, ?, ?, ?, ?, 1, 1, 96.3)
        """, (
            "gna-lt-500kv",
            "GNA — LT 500 kV (Base Demo & Referência)",
            "DEMO-GNA-R0D",
            "public",
            hash_password(DEFAULT_GNA_PASSWORD),
        ))

    conn.commit()
    conn.close()


# ============================================================================
# ENDPOINTS DE AUTENTICAÇÃO SELETIVA POR PROJETO (v2.2)
# ============================================================================

class LoginProjetoInput(BaseModel):
    project_slug: str
    password: str


@app.get("/api/auth/projetos-publicos")
def listar_projetos_publicos():
    """Lista apenas projetos ativos com metadados públicos (sem password_hash ou schema_name)."""
    conn = get_db(schema_name="public")
    cur = conn.cursor()
    tabela = "public.projetos" if conn._is_pg else "projetos"
    filtro = "ativo = TRUE" if conn._is_pg else "ativo = 1"
    cur.execute(f"""
        SELECT project_slug, nome_exibicao, codigo_contrato, is_demo, COALESCE(indice_maturidade_base, 95.0) AS indice_maturidade_base
        FROM {tabela}
        WHERE {filtro}
        ORDER BY is_demo DESC, id ASC
    """)
    rows = [
        {
            "project_slug": r["project_slug"],
            "nome_exibicao": r["nome_exibicao"],
            "codigo_contrato": r["codigo_contrato"] or "",
            "is_demo": bool(r["is_demo"]),
            "indice_maturidade_base": round(float(r["indice_maturidade_base"] or 95.0), 1),
        }
        for r in cur.fetchall()
    ]
    conn.close()
    return {"projetos": rows}


@app.post("/api/auth/login")
def autenticar_projeto(payload: LoginProjetoInput):
    """Autentica no projeto selecionado (senha do projeto ou ADMIN_MASTER_PASSWORD) e emite JWT HS256 (12h)."""
    slug = (payload.project_slug or "").strip().lower()
    pwd = payload.password or ""
    if not slug or not pwd:
        raise HTTPException(status_code=400, detail="Selecione o projeto e informe a senha de acesso.")

    conn = get_db(schema_name="public")
    cur = conn.cursor()
    tabela = "public.projetos" if conn._is_pg else "projetos"
    filtro = "ativo = TRUE" if conn._is_pg else "ativo = 1"
    cur.execute(f"""
        SELECT project_slug, nome_exibicao, codigo_contrato, schema_name, password_hash, is_demo, COALESCE(indice_maturidade_base, 95.0) AS indice_maturidade_base
        FROM {tabela}
        WHERE project_slug = ? AND {filtro}
    """, (slug,))
    proj = cur.fetchone()
    conn.close()

    if not proj:
        raise HTTPException(status_code=404, detail="Projeto não encontrado ou inativo.")

    role = None
    if hmac.compare_digest(pwd, ADMIN_MASTER_PASSWORD):
        role = "admin"
    elif verify_password(pwd, proj["password_hash"]):
        role = "GESTOR"
    elif bool(proj["is_demo"]) and hmac.compare_digest(pwd, DEFAULT_GNA_PASSWORD):
        role = "GESTOR"

    if not role:
        raise HTTPException(status_code=401, detail="Senha inválida para o projeto selecionado.")

    mat_idx = round(float(proj["indice_maturidade_base"] or 95.0), 1)
    token_claims = {
        "sub": proj["project_slug"],
        "nome_exibicao": proj["nome_exibicao"],
        "codigo_contrato": proj["codigo_contrato"] or "",
        "schema_name": _validate_schema_name(proj["schema_name"]),
        "is_demo": bool(proj["is_demo"]),
        "indice_maturidade_base": mat_idx,
        "role": role,
    }
    jwt_token = create_jwt_token(token_claims, expires_hours=12)
    return {
        "access_token": jwt_token,
        "token_type": "bearer",
        "expires_in": 43200,
        "projeto": {
            "sub": token_claims["sub"],
            "project_slug": token_claims["sub"],
            "nome_exibicao": token_claims["nome_exibicao"],
            "codigo_contrato": token_claims["codigo_contrato"],
            "is_demo": token_claims["is_demo"],
            "indice_maturidade_base": mat_idx,
            "role": token_claims["role"],
        }
    }


# ============================================================================
# FASE 2 v2.2 — PROVISIONAMENTO DE SCHEMAS ISOLADOS & INGESTÃO BRUTA INTELIGENTE
# ============================================================================

_PROJ_SCHEMA_RE = re.compile(r"^proj_[a-z0-9_]{2,58}$")
_TABELAS_OPERACIONAIS_CLONE = [
    "apontamentos_campo",
    "status_torres",
    "ordens_producao",
    "revisoes_baseline",
    "revisoes_ordem_batalha",
    "governanca_apontamentos",
]


def provisionar_schema_projeto(schema_name: str) -> Dict[str, Any]:
    """
    Provisiona um schema fisicamente isolado (proj_<slug>):
    - Valida rigorosamente ^[a-z0-9_]+$ com prefixo obrigatório 'proj_'.
    - Executa CREATE SCHEMA IF NOT EXISTS <schema_name>.
    - Clona a estrutura vazia (colunas, tipos, defaults, PKs/índices — ZERO dados do GNA)
      de todas as tabelas operacionais do public (exceto public.projetos).
    """
    s = (schema_name or "").strip().lower()
    if not _PROJ_SCHEMA_RE.match(s) or s == "public":
        raise HTTPException(
            status_code=400,
            detail=f"Schema inválido '{schema_name}'. Deve obedecer ^[a-z0-9_]+$ com prefixo obrigatório 'proj_'."
        )

    conn = get_db(schema_name="public")
    cur = conn.cursor()
    if conn._is_pg:
        cur.execute(f"CREATE SCHEMA IF NOT EXISTS {s};")
        for tbl in _TABELAS_OPERACIONAIS_CLONE:
            cur.execute(
                f"CREATE TABLE IF NOT EXISTS {s}.{tbl} "
                f"(LIKE public.{tbl} INCLUDING DEFAULTS INCLUDING CONSTRAINTS INCLUDING INDEXES);"
            )
        cur.execute(f"""
            CREATE TABLE IF NOT EXISTS {s}.projeto_baseline_json (
                id INTEGER PRIMARY KEY,
                baseline_json TEXT NOT NULL,
                updated_at TEXT
            );
        """)
        conn.commit()
        conn.close()
        return {"modo": "POSTGRESQL_SCHEMA", "schema_name": s, "tabelas_clonadas": len(_TABELAS_OPERACIONAIS_CLONE) + 1}

    conn.close()
    # Fallback SQLite local isolado por arquivo em database/schemas/<schema>.db
    s_conn = get_db(schema_name=s)
    s_cur = s_conn.cursor()
    s_cur.execute("""
    CREATE TABLE IF NOT EXISTS apontamentos_campo (
        id TEXT PRIMARY KEY, tenant_id TEXT NOT NULL, sqlite_local_id TEXT,
        codigo_projeto TEXT NOT NULL, sequencia INTEGER NOT NULL,
        fiscal_nome TEXT DEFAULT 'Fiscal de Campo', etapa TEXT NOT NULL,
        status_reportado TEXT NOT NULL, checklist_json TEXT,
        latitude_coleta REAL, longitude_coleta REAL, distancia_torre_metros REAL,
        geofence_valido INTEGER DEFAULT 1, observacao_texto TEXT, transcricao_audio_ia TEXT,
        nivel_risco_ia TEXT, categoria_problema_ia TEXT, resumo_analise_ia TEXT,
        data_hora_coleta TEXT, data_hora_sincronizacao TEXT
    )""")
    s_cur.execute("""
    CREATE TABLE IF NOT EXISTS status_torres (
        codigo_projeto TEXT PRIMARY KEY, sequencia INTEGER NOT NULL,
        status_fundacao TEXT DEFAULT 'NAO_INICIADO', status_montagem TEXT DEFAULT 'NAO_INICIADO',
        status_lancamento TEXT DEFAULT 'NAO_INICIADO', criticidade_ia TEXT DEFAULT 'VERDE',
        ultimo_risco_categoria TEXT DEFAULT 'NENHUM', ultima_observacao TEXT DEFAULT '',
        torque_medio_instalacao_lbft REAL, updated_at TEXT
    )""")
    s_cur.execute("""
    CREATE TABLE IF NOT EXISTS ordens_producao (
        id TEXT PRIMARY KEY, numero_ordem TEXT NOT NULL, frente_afetada TEXT NOT NULL,
        torres_afetadas_json TEXT, risco_detectado_pct REAL NOT NULL, limiar_baseline_pct REAL NOT NULL,
        motivo_desvio TEXT NOT NULL, acao_corretiva_recomendada TEXT NOT NULL,
        impacto_estimado_prazo_dias INTEGER, multa_contratual_evitada_brl REAL,
        status TEXT DEFAULT 'EMITIDA', created_at TEXT
    )""")
    s_cur.execute("""
    CREATE TABLE IF NOT EXISTS revisoes_baseline (
        versao INTEGER PRIMARY KEY, titulo_revisao TEXT NOT NULL, motivo_revisao TEXT NOT NULL,
        status TEXT NOT NULL, limiar_risco_toleravel_pct REAL NOT NULL,
        nova_ordem_batalha_codigo TEXT, created_at TEXT
    )""")
    s_cur.execute("""
    CREATE TABLE IF NOT EXISTS revisoes_ordem_batalha (
        versao INTEGER PRIMARY KEY, codigo_ordem TEXT NOT NULL, titulo TEXT NOT NULL,
        status TEXT NOT NULL, ponto_encontro_torre TEXT NOT NULL,
        frente3_ativa INTEGER DEFAULT 0, frente3_descricao TEXT DEFAULT '',
        equipes_fundacao INTEGER DEFAULT 4, equipes_montagem INTEGER DEFAULT 5,
        equipes_lancamento INTEGER DEFAULT 2, meta_fundacao_str TEXT DEFAULT '',
        meta_montagem_str TEXT DEFAULT '', meta_lancamento_str TEXT DEFAULT '',
        justificativa TEXT NOT NULL, created_at TEXT
    )""")
    s_cur.execute("""
    CREATE TABLE IF NOT EXISTS governanca_apontamentos (
        apontamento_id TEXT PRIMARY KEY, status_governanca TEXT NOT NULL,
        nota_gestor TEXT DEFAULT '', gestor_nome TEXT DEFAULT 'Gestor de Obra', updated_at TEXT
    )""")
    s_cur.execute("""
    CREATE TABLE IF NOT EXISTS projeto_baseline_json (
        id INTEGER PRIMARY KEY, baseline_json TEXT NOT NULL, updated_at TEXT
    )""")
    s_conn.commit()
    s_conn.close()
    return {"modo": "SQLITE_SCHEMA_ISOLADO", "schema_name": s, "tabelas_clonadas": len(_TABELAS_OPERACIONAIS_CLONE) + 1}


def executar_migracoes_multi_schema(sql_statements: List[str]) -> Dict[str, Any]:
    """
    Aplica evoluções estruturais idempotentes (IF NOT EXISTS) em laço sobre todos
    os schemas ativos cadastrados em public.projetos (governança para v2.3+).
    """
    conn_cat = get_db(schema_name="public")
    cur_cat = conn_cat.cursor()
    tabela = "public.projetos" if conn_cat._is_pg else "projetos"
    filtro = "ativo = TRUE" if conn_cat._is_pg else "ativo = 1"
    cur_cat.execute(f"SELECT project_slug, schema_name FROM {tabela} WHERE {filtro} ORDER BY id ASC")
    schemas = [(r["project_slug"], _validate_schema_name(r["schema_name"])) for r in cur_cat.fetchall()]
    conn_cat.close()

    relatorio = []
    for slug, sch in schemas:
        c = get_db(schema_name=sch)
        cur = c.cursor()
        aplicadas = 0
        for stmt in sql_statements:
            s_clean = (stmt or "").strip()
            if s_clean:
                cur.execute(s_clean)
                aplicadas += 1
        c.commit()
        c.close()
        relatorio.append({"project_slug": slug, "schema_name": sch, "statements_aplicados": aplicadas})
    return {"schemas_migrados": len(relatorio), "detalhes": relatorio}


def _popular_dados_iniciais_schema_projeto(
    schema_name: str,
    bl_data: Dict[str, Any],
    status_iniciais: Optional[List[tuple]] = None
):
    """Popula baseline_json, status_torres, revisoes_baseline e OB-001 estritamente dentro de SET LOCAL search_path TO <schema>, public."""
    now_iso = datetime.datetime.now().isoformat()
    conn = get_db(schema_name=schema_name)
    cur = conn.cursor()

    cur.execute("DELETE FROM projeto_baseline_json WHERE id = 1")
    cur.execute(
        "INSERT INTO projeto_baseline_json (id, baseline_json, updated_at) VALUES (1, ?, ?)",
        (json.dumps(bl_data, ensure_ascii=False), now_iso)
    )

    if schema_name != "public":
        cur.execute("DELETE FROM status_torres")
        cur.execute("DELETE FROM revisoes_baseline")
        cur.execute("DELETE FROM revisoes_ordem_batalha")

    st_map = {cod: (sf, sm, sl) for (cod, sf, sm, sl) in (status_iniciais or [])}
    batch_torres = []
    cods_seen = set()
    for idx_t, est in enumerate(bl_data.get("estruturas", []), start=1):
        cod_base = str(est.get("codigo_projeto") or f"T-{idx_t:03d}").strip()[:48]
        cod = cod_base
        suf = 2
        while cod.upper() in cods_seen:
            cod = f"{cod_base}-{suf}"[:48]
            suf += 1
        cods_seen.add(cod.upper())
        sf, sm, sl = st_map.get(cod, ("NAO_INICIADO", "NAO_INICIADO", "NAO_INICIADO"))
        seq_val = int(est.get("sequencia") or idx_t)
        batch_torres.append((cod, seq_val, sf, sm, sl, "VERDE", now_iso))

    if batch_torres:
        if conn._is_pg:
            cur.executemany("""
                INSERT INTO status_torres (codigo_projeto, sequencia, status_fundacao, status_montagem, status_lancamento, criticidade_ia, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT (codigo_projeto) DO UPDATE SET
                    sequencia = EXCLUDED.sequencia,
                    status_fundacao = EXCLUDED.status_fundacao,
                    status_montagem = EXCLUDED.status_montagem,
                    status_lancamento = EXCLUDED.status_lancamento,
                    updated_at = EXCLUDED.updated_at
            """, batch_torres)
        else:
            cur.executemany("""
                INSERT OR REPLACE INTO status_torres (codigo_projeto, sequencia, status_fundacao, status_montagem, status_lancamento, criticidade_ia, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, batch_torres)

    bm = bl_data.get("baseline_metadata", {})
    cur.execute("""
        INSERT INTO revisoes_baseline (versao, titulo_revisao, motivo_revisao, status, limiar_risco_toleravel_pct, nova_ordem_batalha_codigo, created_at)
        VALUES (1, ?, ?, 'ATIVA', ?, 'OB-001', ?)
    """, (
        bm.get("titulo_revisao", "Baseline V1"),
        bm.get("motivo_revisao", "Carga inicial"),
        float(bm.get("limiar_risco_toleravel_pct", 4.5)),
        now_iso
    ))

    ob = bl_data.get("ordem_batalha_inicial", {})
    cur.execute("""
        INSERT INTO revisoes_ordem_batalha (
            versao, codigo_ordem, titulo, status, ponto_encontro_torre,
            frente3_ativa, frente3_descricao, equipes_fundacao, equipes_montagem, equipes_lancamento,
            meta_fundacao_str, meta_montagem_str, meta_lancamento_str, justificativa, created_at
        ) VALUES (1, 'OB-001', ?, 'VIGENTE', ?, 0, '', 3, 4, 2, 'Meta paramétrica inicial', 'Meta paramétrica inicial', 'Meta paramétrica inicial', 'OB-001 gerada no provisionamento do projeto.', ?)
    """, (
        ob.get("titulo", "Ordem de Batalha Inicial OB-001"),
        ob.get("ponto_encontro_torre", "1/1"),
        now_iso
    ))

    conn.commit()
    conn.close()


class ArquivoBrutoItem(BaseModel):
    nome: str
    conteudo_b64: str


class AnalisarBrutoInput(BaseModel):
    nome_exibicao: str
    codigo_contrato: str = ""
    project_slug: str = ""
    senha_projeto: str = ""
    # Novo formato multi-fonte (aceita .mpp, .xml, .xlsx, .xls, .csv, .kmz, .kml, .pdf simultaneamente)
    arquivos: Optional[List[ArquivoBrutoItem]] = None
    # Retrocompatibilidade com formato anterior de 2 campos
    arquivo_mpp_nome: Optional[str] = None
    arquivo_mpp_b64: Optional[str] = None
    arquivo_lista_nome: Optional[str] = None
    arquivo_lista_b64: Optional[str] = None


class ConfirmarProjetoInput(BaseModel):
    nome_exibicao: str
    codigo_contrato: str
    project_slug: str
    senha_projeto: str
    data_inicio_bl: str
    data_fim_bl: str
    capex_brl: float
    indice_maturidade_base: float = 0.0
    pacotes_eap: List[Dict[str, Any]]
    estruturas: List[Dict[str, Any]]
    alertas_auditoria: Optional[List[Dict[str, Any]]] = []


class CriarSandboxInput(BaseModel):
    nome_exibicao: str = "LT 230 kV Sandbox Isolado (Teste v2.2)"
    codigo_contrato: str = "SBX-230KV-2026"
    project_slug: str = "sandbox-teste-230kv"
    senha_projeto: str = "sandbox2026"


class TrocarProjetoInput(BaseModel):
    project_slug: str


@app.post("/api/auth/trocar-projeto")
@app.post("/api/auth/switch-project")
def trocar_projeto_master(payload: TrocarProjetoInput, admin_ctx: Dict[str, Any] = Depends(require_admin_auth)):
    """Permite ao perfil admin (Master) alternar rapidamente entre projetos sem redigitar a senha master."""
    slug = (payload.project_slug or "").strip().lower()
    conn = get_db(schema_name="public")
    cur = conn.cursor()
    tabela = "public.projetos" if conn._is_pg else "projetos"
    filtro = "ativo = TRUE" if conn._is_pg else "ativo = 1"
    cur.execute(f"SELECT project_slug, nome_exibicao, codigo_contrato, schema_name, is_demo, COALESCE(indice_maturidade_base, 95.0) AS indice_maturidade_base FROM {tabela} WHERE project_slug = ? AND {filtro}", (slug,))
    proj = cur.fetchone()
    conn.close()
    if not proj:
        raise HTTPException(status_code=404, detail="Projeto não encontrado ou inativo.")
    mat_idx = round(float(proj["indice_maturidade_base"] or 95.0), 1)
    token_claims = {
        "sub": proj["project_slug"],
        "nome_exibicao": proj["nome_exibicao"],
        "codigo_contrato": proj["codigo_contrato"] or "",
        "schema_name": _validate_schema_name(proj["schema_name"]),
        "is_demo": bool(proj["is_demo"]),
        "indice_maturidade_base": mat_idx,
        "role": "admin",
    }
    return {
        "access_token": create_jwt_token(token_claims, expires_hours=12),
        "token_type": "bearer",
        "expires_in": 43200,
        "projeto": {
            "sub": token_claims["sub"],
            "project_slug": token_claims["sub"],
            "nome_exibicao": token_claims["nome_exibicao"],
            "codigo_contrato": token_claims["codigo_contrato"],
            "is_demo": token_claims["is_demo"],
            "indice_maturidade_base": mat_idx,
            "role": "admin",
        }
    }


@app.post("/api/admin/projetos/analisar-bruto")
def analisar_projeto_bruto_pre_voo(payload: AnalisarBrutoInput, admin_ctx: Dict[str, Any] = Depends(require_admin_auth)):
    """
    Etapa 1 (Dry-Run / Pré-Voo Multi-Fonte):
    Aceita múltiplos arquivos brutos simultâneos (.mpp, .xml, .xlsx, .xls, .csv, .kmz, .kml, .pdf),
    cruza e consolida todas as informações sem gravar no banco.
    """
    pacote_arquivos = []
    if payload.arquivos:
        for item in payload.arquivos:
            try:
                raw = base64.b64decode(item.conteudo_b64.split(",")[-1])
                pacote_arquivos.append((item.nome, raw))
            except Exception:
                raise HTTPException(status_code=400, detail=f"Arquivo '{item.nome}' inválido (base64 corrompido).")

    if payload.arquivo_mpp_b64 and payload.arquivo_mpp_nome:
        try:
            pacote_arquivos.append((payload.arquivo_mpp_nome, base64.b64decode(payload.arquivo_mpp_b64.split(",")[-1])))
        except Exception:
            raise HTTPException(status_code=400, detail="Arquivo .mpp/.xml inválido (base64 corrompido).")

    if payload.arquivo_lista_b64 and payload.arquivo_lista_nome:
        try:
            pacote_arquivos.append((payload.arquivo_lista_nome, base64.b64decode(payload.arquivo_lista_b64.split(",")[-1])))
        except Exception:
            raise HTTPException(status_code=400, detail="Planilha de Lista de Construção inválida.")

    if not pacote_arquivos:
        raise HTTPException(status_code=400, detail="Envie pelo menos um arquivo bruto (.mpp, .xml, .xlsx, .csv, .kmz, .kml ou .pdf).")

    return analisar_pacote_multi_fonte_pre_voo(
        nome_exibicao=payload.nome_exibicao,
        codigo_contrato=payload.codigo_contrato,
        project_slug=payload.project_slug,
        arquivos=pacote_arquivos,
    )


def _limpar_projeto_incompleto(slug: str, schema_name: str):
    """Rollback seguro de projeto/schema não-demo em caso de erro ou registro órfão (protege public e gna-lt-500kv)."""
    if not slug or slug == "gna-lt-500kv" or not schema_name or schema_name == "public":
        return
    if not _PROJ_SCHEMA_RE.match(schema_name):
        return
    try:
        conn_rb = get_db(schema_name="public")
        cur_rb = conn_rb.cursor()
        if conn_rb._is_pg:
            cur_rb.execute(f'DROP SCHEMA IF EXISTS "{schema_name}" CASCADE')
            cur_rb.execute("DELETE FROM public.projetos WHERE project_slug = ? AND is_demo = FALSE", (slug,))
        else:
            cur_rb.execute("DELETE FROM projetos WHERE project_slug = ? AND is_demo = 0", (slug,))
            db_path = _sqlite_path_for_schema(schema_name)
            if os.path.exists(db_path):
                try:
                    os.remove(db_path)
                except Exception:
                    pass
        conn_rb.commit()
        conn_rb.close()
    except Exception:
        pass


def _projeto_eh_orfao_ou_parcial(schema_name: str) -> bool:
    """Detecta se um registro em public.projetos está órfão (sem schema ou sem baseline_json gravada)."""
    if not schema_name or schema_name == "public" or not _PROJ_SCHEMA_RE.match(schema_name):
        return False
    conn_chk = get_db(schema_name="public")
    try:
        cur_chk = conn_chk.cursor()
        if conn_chk._is_pg:
            cur_chk.execute("SELECT 1 FROM information_schema.schemata WHERE schema_name = ?", (schema_name,))
            if not cur_chk.fetchone():
                return True
            cur_chk.execute(
                "SELECT 1 FROM information_schema.tables WHERE table_schema = ? AND table_name = 'projeto_baseline_json'",
                (schema_name,)
            )
            if not cur_chk.fetchone():
                return True
            cur_chk.execute(f'SELECT COUNT(*) AS qtd FROM "{schema_name}".projeto_baseline_json WHERE id = 1')
            row = cur_chk.fetchone()
            return (row["qtd"] if row else 0) == 0
        else:
            db_path = _sqlite_path_for_schema(schema_name)
            return not os.path.exists(db_path)
    except Exception:
        return True
    finally:
        conn_chk.close()


@app.post("/api/admin/projetos/confirmar")
def confirmar_e_provisionar_projeto(payload: ConfirmarProjetoInput, admin_ctx: Dict[str, Any] = Depends(require_admin_auth)):
    """Etapa 2: Registra em public.projetos, provisiona schema isolado proj_<slug> e popula baseline inicial com rollback atômico."""
    slug = re.sub(r"[^a-z0-9-]+", "-", (payload.project_slug or "").strip().lower()).strip("-")
    if not slug or slug == "gna-lt-500kv":
        raise HTTPException(status_code=400, detail="Slug inválido ou reservado.")
    schema_name = "proj_" + re.sub(r"[^a-z0-9]+", "_", slug).strip("_")[:52]
    if not _PROJ_SCHEMA_RE.match(schema_name):
        raise HTTPException(status_code=400, detail=f"Schema derivado inválido: {schema_name}")
    if len((payload.senha_projeto or "").strip()) < 4:
        raise HTTPException(status_code=400, detail="Informe uma senha de projeto com pelo menos 4 caracteres.")
    if not payload.pacotes_eap:
        raise HTTPException(
            status_code=400,
            detail="Cronograma exige exportação do MS Project em Formato XML (*.xml) ou Pasta de Trabalho do Excel (*.xlsx) (Arquivo > Salvar Como)."
        )

    conn_cat = get_db(schema_name="public")
    cur_cat = conn_cat.cursor()
    tabela = "public.projetos" if conn_cat._is_pg else "projetos"
    cur_cat.execute(f"SELECT id, project_slug, schema_name, is_demo FROM {tabela} WHERE project_slug = ? OR schema_name = ?", (slug, schema_name))
    existente = cur_cat.fetchone()
    if existente:
        is_demo_ex = bool(existente["is_demo"])
        sch_ex = existente["schema_name"]
        slug_ex = existente["project_slug"]
        conn_cat.close()
        if not is_demo_ex and sch_ex != "public" and _projeto_eh_orfao_ou_parcial(sch_ex):
            _limpar_projeto_incompleto(slug_ex, sch_ex)
        else:
            raise HTTPException(status_code=409, detail=f"Já existe um projeto cadastrado com slug '{slug}' ou schema '{schema_name}'. Exclua-o primeiro ou utilize outro slug.")
    else:
        conn_cat.close()

    try:
        bl_data = construir_baseline_completa_projeto(
            nome_exibicao=payload.nome_exibicao,
            codigo_contrato=payload.codigo_contrato,
            project_slug=slug,
            data_inicio_bl=payload.data_inicio_bl,
            data_fim_bl=payload.data_fim_bl,
            capex_brl=float(payload.capex_brl or 0.0),
            pacotes_eap=payload.pacotes_eap,
            estruturas=payload.estruturas,
            alertas_auditoria=payload.alertas_auditoria,
        )

        mat_val = round(max(0.0, min(100.0, float(payload.indice_maturidade_base or 0.0))), 1)
        conn_ins = get_db(schema_name="public")
        cur_ins = conn_ins.cursor()
        if conn_ins._is_pg:
            cur_ins.execute(
                "INSERT INTO public.projetos (project_slug, nome_exibicao, codigo_contrato, schema_name, password_hash, is_demo, ativo, indice_maturidade_base) VALUES (?, ?, ?, ?, ?, FALSE, TRUE, ?)",
                (slug, payload.nome_exibicao.strip(), payload.codigo_contrato.strip(), schema_name, hash_password(payload.senha_projeto.strip()), mat_val)
            )
        else:
            cur_ins.execute(
                "INSERT INTO projetos (project_slug, nome_exibicao, codigo_contrato, schema_name, password_hash, is_demo, ativo, indice_maturidade_base) VALUES (?, ?, ?, ?, ?, 0, 1, ?)",
                (slug, payload.nome_exibicao.strip(), payload.codigo_contrato.strip(), schema_name, hash_password(payload.senha_projeto.strip()), mat_val)
            )
        conn_ins.commit()
        conn_ins.close()

        prov = provisionar_schema_projeto(schema_name)
        _popular_dados_iniciais_schema_projeto(schema_name, bl_data)
    except HTTPException:
        _limpar_projeto_incompleto(slug, schema_name)
        raise
    except Exception as exc:
        _limpar_projeto_incompleto(slug, schema_name)
        raise HTTPException(
            status_code=500,
            detail=f"Falha ao provisionar projeto '{slug}' (rollback automático executado): {type(exc).__name__}: {exc}"
        )

    new_claims = {
        "sub": slug,
        "nome_exibicao": payload.nome_exibicao.strip(),
        "codigo_contrato": payload.codigo_contrato.strip(),
        "schema_name": schema_name,
        "is_demo": False,
        "indice_maturidade_base": mat_val,
        "role": "admin",
    }
    new_token = create_jwt_token(new_claims, expires_hours=12)

    return {
        "sucesso": True,
        "project_slug": slug,
        "schema_name": schema_name,
        "nome_exibicao": payload.nome_exibicao.strip(),
        "codigo_contrato": payload.codigo_contrato.strip(),
        "indice_maturidade_base": mat_val,
        "access_token": new_token,
        "token_type": "bearer",
        "projeto": {
            "sub": slug,
            "project_slug": slug,
            "nome_exibicao": payload.nome_exibicao.strip(),
            "codigo_contrato": payload.codigo_contrato.strip(),
            "is_demo": False,
            "indice_maturidade_base": mat_val,
            "role": "admin",
        },
        "provisionamento": prov,
    }


@app.post("/api/admin/projetos/criar-sandbox-teste")
def criar_projeto_sandbox_teste(payload: CriarSandboxInput = Body(default=CriarSandboxInput()), admin_ctx: Dict[str, Any] = Depends(require_admin_auth)):
    """Provisiona um projeto sintético isolado (30 torres, LT 230 kV) para validação de isolamento entre schemas."""
    slug = re.sub(r"[^a-z0-9-]+", "-", (payload.project_slug or "sandbox-teste-230kv").strip().lower()).strip("-")
    if slug == "gna-lt-500kv":
        raise HTTPException(status_code=403, detail="Slug reservado para a Base Demo GNA.")
    schema_name = "proj_" + re.sub(r"[^a-z0-9]+", "_", slug).strip("_")[:52]

    bl_data, status_iniciais = gerar_projeto_sandbox_sintetico(
        nome_exibicao=payload.nome_exibicao,
        codigo_contrato=payload.codigo_contrato,
        project_slug=slug,
    )

    conn_cat = get_db(schema_name="public")
    cur_cat = conn_cat.cursor()
    tabela = "public.projetos" if conn_cat._is_pg else "projetos"
    cur_cat.execute(f"SELECT id FROM {tabela} WHERE project_slug = ?", (slug,))
    if cur_cat.fetchone():
        conn_cat.close()
        raise HTTPException(status_code=409, detail=f"O sandbox '{slug}' já existe. Exclua-o antes de recriar ou use outro slug.")

    if conn_cat._is_pg:
        cur_cat.execute(
            "INSERT INTO public.projetos (project_slug, nome_exibicao, codigo_contrato, schema_name, password_hash, is_demo, ativo) VALUES (?, ?, ?, ?, ?, FALSE, TRUE)",
            (slug, payload.nome_exibicao, payload.codigo_contrato, schema_name, hash_password(payload.senha_projeto))
        )
    else:
        cur_cat.execute(
            "INSERT INTO projetos (project_slug, nome_exibicao, codigo_contrato, schema_name, password_hash, is_demo, ativo) VALUES (?, ?, ?, ?, ?, 0, 1)",
            (slug, payload.nome_exibicao, payload.codigo_contrato, schema_name, hash_password(payload.senha_projeto))
        )
    conn_cat.commit()
    conn_cat.close()

    prov = provisionar_schema_projeto(schema_name)
    _popular_dados_iniciais_schema_projeto(schema_name, bl_data, status_iniciais=status_iniciais)

    sbx_claims = {
        "sub": slug,
        "nome_exibicao": payload.nome_exibicao,
        "codigo_contrato": payload.codigo_contrato,
        "schema_name": schema_name,
        "is_demo": False,
        "indice_maturidade_base": 90.0,
        "role": "admin",
    }
    sbx_token = create_jwt_token(sbx_claims, expires_hours=12)

    return {
        "sucesso": True,
        "project_slug": slug,
        "schema_name": schema_name,
        "nome_exibicao": payload.nome_exibicao,
        "codigo_contrato": payload.codigo_contrato,
        "senha_acesso": payload.senha_projeto,
        "access_token": sbx_token,
        "token_type": "bearer",
        "projeto": {
            "sub": slug,
            "project_slug": slug,
            "nome_exibicao": payload.nome_exibicao,
            "codigo_contrato": payload.codigo_contrato,
            "is_demo": False,
            "indice_maturidade_base": 90.0,
            "role": "admin",
        },
        "provisionamento": prov,
    }


@app.post("/api/admin/projetos/{project_slug}/re-sincronizar")
def re_sincronizar_projeto_isolado(project_slug: str, payload: ConfirmarProjetoInput, admin_ctx: Dict[str, Any] = Depends(require_admin_auth)):
    """Re-sincroniza baseline, pacotes EAP e torres de um projeto já provisionado (bloqueia public e gna-lt-500kv)."""
    slug = re.sub(r"[^a-z0-9-]+", "-", (project_slug or "").strip().lower()).strip("-")
    if not slug or slug == "gna-lt-500kv":
        raise HTTPException(status_code=403, detail="A Base Demo GNA (schema public) é somente leitura e não pode ser re-sincronizada.")

    conn_cat = get_db(schema_name="public")
    cur_cat = conn_cat.cursor()
    tabela = "public.projetos" if conn_cat._is_pg else "projetos"
    cur_cat.execute(f"SELECT id, schema_name, is_demo FROM {tabela} WHERE project_slug = ?", (slug,))
    row = cur_cat.fetchone()
    if not row:
        conn_cat.close()
        raise HTTPException(status_code=404, detail=f"Projeto '{slug}' não encontrado.")
    if row["is_demo"] or row["schema_name"] == "public":
        conn_cat.close()
        raise HTTPException(status_code=403, detail="Schema public/demo protegido.")
    schema_name = _validate_schema_name(row["schema_name"])

    bl_data = construir_baseline_completa_projeto(
        nome_exibicao=payload.nome_exibicao.strip(),
        codigo_contrato=payload.codigo_contrato.strip(),
        project_slug=slug,
        data_inicio_bl=payload.data_inicio_bl,
        data_fim_bl=payload.data_fim_bl,
        capex_brl=float(payload.capex_brl),
        pacotes_eap=payload.pacotes_eap,
        estruturas=payload.estruturas,
        alertas_auditoria=payload.alertas_auditoria,
    )

    mat_val = round(max(0.0, min(100.0, float(payload.indice_maturidade_base or 0.0))), 1)
    cur_cat.execute(
        f"UPDATE {tabela} SET nome_exibicao = ?, codigo_contrato = ?, indice_maturidade_base = ? WHERE project_slug = ?",
        (payload.nome_exibicao.strip(), payload.codigo_contrato.strip(), mat_val, slug)
    )
    conn_cat.commit()
    conn_cat.close()

    _popular_dados_iniciais_schema_projeto(schema_name, bl_data)
    return {
        "sucesso": True,
        "project_slug": slug,
        "schema_name": schema_name,
        "total_torres": len(bl_data.get("estruturas", [])),
        "total_pacotes": len(bl_data.get("pacotes_vinculados", [])),
        "indice_maturidade_base": mat_val,
    }


@app.delete("/api/admin/projetos/{project_slug}")
def remover_projeto_isolado(project_slug: str, admin_ctx: Dict[str, Any] = Depends(require_admin_auth)):
    """Remove um projeto provisionado e executa DROP SCHEMA proj_... CASCADE, bloqueando public e gna-lt-500kv."""
    slug = (project_slug or "").strip().lower()
    if slug in ("gna-lt-500kv", "public") or not slug:
        raise HTTPException(status_code=403, detail="Operação bloqueada: a Base Demo GNA (schema public) é protegida e não pode ser removida.")

    conn_cat = get_db(schema_name="public")
    cur_cat = conn_cat.cursor()
    tabela = "public.projetos" if conn_cat._is_pg else "projetos"
    cur_cat.execute(f"SELECT project_slug, schema_name, is_demo FROM {tabela} WHERE project_slug = ?", (slug,))
    proj = cur_cat.fetchone()
    if not proj:
        conn_cat.close()
        raise HTTPException(status_code=404, detail=f"Projeto '{slug}' não encontrado.")

    schema_name = _validate_schema_name(proj["schema_name"])
    if schema_name == "public" or bool(proj["is_demo"]) or not _PROJ_SCHEMA_RE.match(schema_name):
        conn_cat.close()
        raise HTTPException(status_code=403, detail="Operação bloqueada: schema protegido (public / Base Demo).")

    if conn_cat._is_pg:
        cur_cat.execute(f"DROP SCHEMA IF EXISTS {schema_name} CASCADE;")
        cur_cat.execute("DELETE FROM public.projetos WHERE project_slug = ?", (slug,))
        conn_cat.commit()
        conn_cat.close()
    else:
        cur_cat.execute("DELETE FROM projetos WHERE project_slug = ?", (slug,))
        conn_cat.commit()
        conn_cat.close()
        db_path = os.path.join(DB_DIR, "schemas", f"{schema_name}.db")
        if os.path.exists(db_path):
            try:
                os.remove(db_path)
            except Exception:
                pass

    return {"sucesso": True, "project_slug_removido": slug, "schema_removido": schema_name}


@app.on_event("startup")
def on_startup_init_db():
    try:
        init_cloud_db()
    except Exception as e:
        print(f"[WARN] Erro ao inicializar banco no startup: {e}")

# ============================================================================
# FUNÇÕES MATEMÁTICAS GEODÉSICAS E MOTOR DE IA (NLP + PREDITIVO + ORDENS DE PRODUÇÃO)
# ============================================================================

def calcular_distancia_haversine_metros(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    R = 6371000.0
    phi1 = math.radians(lat1)
    phi2 = math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2.0) ** 2 + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2.0) ** 2
    return round(2.0 * R * math.atan2(math.sqrt(a), math.sqrt(1.0 - a)), 2)

def classificar_relatorio_campo_ia(texto: str, torre_info: dict, etapa: str, checklist: dict) -> dict:
    """
    Motor de IA (Gemini / Heurística Especialista de Engenharia de LT 500 kV):
    Analisa o texto/transcrição do fiscal, cruza com as características físicas da torre na Lista de Construção
    (ex: área alagável, estaca helicoidal SPT <= 30, travessia crítica) e retorna risco estruturado.
    """
    txt_up = (texto or "").upper()
    alagavel = torre_info.get("area_alagavel", False)
    travessia = torre_info.get("travessia_critica")
    tipo_est = torre_info.get("tipo_estrutura", "")

    nivel_risco = "BAIXO"
    categoria = "NENHUM"
    criticidade_torre = "VERDE"
    analise = "Execução dentro dos parâmetros nominais de projeto executivo."

    # 1. Verificação de Impenetrabilidade / Rocha / Matacão / SPT > 30 (Procedimento 06-PRO-00002 & Doc 40-MDE-00071)
    if any(w in txt_up for w in ["ROCHA", "MATACÃO", "MATACAO", "IMPENETRÁVEL", "IMPENETRAVEL", "SPT", "RECUSA", "TORQUE ALTO", "QUEBRA DE HÉLICE", "DESVIO ANGULAR"]):
        nivel_risco = "CRITICO"
        categoria = "TECNICO_GEOLOGIA"
        criticidade_torre = "VERMELHO"
        op2_bse = torre_info.get("opcao_2_contingencia_bse")
        nspt_perfil = torre_info.get("nspt_1a8m", [])
        bse_msg = f"Migrar imediatamente para a Opção 2 pré-dimensionada no doc. 40-MDE-00071: {op2_bse}." if op2_bse else "Atenção: Torre SEM Opção 2 (BSE-M) pré-dimensionada no doc. 40-MDE-00071; solicitar cálculo emergencial à Power Energie / Railec."
        analise = (
            f"ALERTA GEOTÉCNICO CRÍTICO na Torre {torre_info['codigo_projeto']} ({tipo_est}): Detectada impenetrabilidade/SPT > 30 "
            f"(Perfil NSPT 1-8m da sondagem: {nspt_perfil}, máx={torre_info.get('max_nspt_8m')} golpes) na cravação da estaca {torre_info['codigo_fundacao_pe']} "
            f"(prof. mín. {torre_info['profundidade_minima_estaca_m']}m na LLI Rev.5 vs {torre_info.get('prof_estaca_mde_rev0_m')}m na MDE Rev.0). {bse_msg}"
        )
    # 2. Verificação de Nível d'Água / Alagamento / Chuva Intensa (Nota 12.11.1)
    elif any(w in txt_up for w in ["ALAGADO", "ALAGAMENTO", "ÁGUA", "AGUA", "CHUVA", "ATOLAMENTO", "LAMA", "LENÇOL", "NA SUPERIOR", "INUNDAÇÃO"]):
        nivel_risco = "ALTO" if alagavel else "MEDIO"
        categoria = "CLIMA"
        criticidade_torre = "VERMELHO" if alagavel else "AMARELO"
        nota_alag = " (Torre mapeada na Nota 12.11.1 com exigência de Delta H >= 60cm)" if alagavel else ""
        analise = (
            f"RISCO HIDROGEOLÓGICO/CLIMÁTICO na Torre {torre_info['codigo_projeto']}{nota_alag}: Condição de alagamento/nível d'água elevado impactando "
            f"o acesso da retroescavadeira hidráulica. Verificar se a lâmina d'água ultrapassa o afloramento de 60cm previsto no projeto executivo."
        )
    # 3. Verificação Fundiária / Embargo / Travessia (Nota 12.2 / 12.3 / 12.4)
    elif any(w in txt_up for w in ["EMBARGO", "PROPRIETÁRIO", "PROPRIETARIO", "IMPEDIMENTO", "FUNDIÁRIO", "FUNDIARIO", "FAIXA", "BENFEITORIA", "FURNAS", "ENEL", "DER", "RODOVIA", "TRAVESSIA", "LICENÇA"]):
        nivel_risco = "CRITICO"
        categoria = "FUNDIARIO_AMBIENTAL"
        criticidade_torre = "VERMELHO"
        info_trav = f" vinculada à {travessia}" if travessia else ""
        analise = (
            f"BLOQUEIO FUNDIÁRIO / INTERFERÊNCIA DE TRAVESSIA na Torre {torre_info['codigo_projeto']}{info_trav}: "
            f"Frente retida por impedimento de acesso ou pendência de autorização de travessia (Nota 12.3). Risco imediato de ociosidade de equipe."
        )
    # 4. Verificação Logística / Atraso de Suprimentos (Aço, Estacas, Cabos, Isoladores)
    elif any(w in txt_up for w in ["FALTA", "ATRASO", "MATERIAL", "ESTACA", "TRELIÇA", "PARAFUSO", "BOBINA", "ISOLADOR", "GUINDASTE", "QUEBRA DE MÁQUINA", "RETROESCAVADEIRA"]):
        nivel_risco = "ALTO"
        categoria = "LOGISTICA_SUPRIMENTOS"
        criticidade_torre = "VERMELHO"
        analise = (
            f"GARGALO LOGÍSTICO / SUPRIMENTOS na Torre {torre_info['codigo_projeto']} ({tipo_est} - {torre_info['peso_aco_ton']} ton): "
            f"Indisponibilidade de componentes ou equipamento de cravação/içamento comprometendo o ritmo da Frente."
        )
    elif checklist and checklist.get("torque_obtido_lbft") and float(checklist.get("torque_obtido_lbft", 0)) < 4500:
        nivel_risco = "ALTO"
        categoria = "TECNICO_GEOLOGIA"
        criticidade_torre = "AMARELO"
        analise = (
            f"ATENÇÃO TÉCNICA (Protocolo Anexo I): Torque médio registrado ({checklist.get('torque_obtido_lbft')} lb.ft) nos últimos 30cm "
            f"abaixo da especificação mínima nominal. Necessário acoplar extensão lisa adicional na estaca {torre_info['codigo_fundacao_pe']}."
        )

    return {
        "nivel_risco_ia": nivel_risco,
        "categoria_problema_ia": categoria,
        "criticidade_torre": criticidade_torre,
        "resumo_analise_ia": analise
    }

# ============================================================================
# ROTAS DA API REST (GESTOR + FISCAL MOBILE + IA)
# ============================================================================

@app.get("/api/cockpit")
def obter_cockpit_gestor(db_ctx: Dict[str, Any] = Depends(get_db_context)):
    """Retorna todos os dados consolidados para o Cockpit do Gestor: Baseline, Torres Georreferenciadas, Avanço dos Pacotes, EVA (PV/EV/SPI) e Ordens."""
    schema_ativo = db_ctx.get("schema_name", "public")
    conn = get_db(schema_name=schema_ativo)
    cur = conn.cursor()

    if schema_ativo == "public":
        with open(BASELINE_JSON_PATH, "r", encoding="utf-8") as f:
            bl_data = json.load(f)
    else:
        cur.execute("SELECT baseline_json FROM projeto_baseline_json WHERE id = 1")
        row_bl = cur.fetchone()
        if not row_bl:
            conn.close()
            raise HTTPException(status_code=500, detail=f"Baseline não inicializada no schema {schema_ativo}.")
        bl_data = json.loads(row_bl["baseline_json"])

    # Mapear status atuais das torres
    cur.execute("SELECT * FROM status_torres")
    status_map = {row["codigo_projeto"]: dict(row) for row in cur.fetchall()}

    estruturas_enriquecidas = []
    concluidas_fund = 0
    concluidas_mont = 0
    concluidas_lanc = 0
    em_andamento_fund = 0
    em_andamento_mont = 0
    em_andamento_lanc = 0
    peso_montado_ton = 0.0
    alertas_vermelhos = 0
    alertas_amarelos = 0

    for est in bl_data["estruturas"]:
        st = status_map.get(est["codigo_projeto"], {})
        sf = st.get("status_fundacao", "NAO_INICIADO")
        sm = st.get("status_montagem", "NAO_INICIADO")
        sl = st.get("status_lancamento", "NAO_INICIADO")
        crit = st.get("criticidade_ia", "VERDE")

        if est["classificacao_mecanica"] != "PORTICO":
            if sf == "CONCLUIDO":
                concluidas_fund += 1
            elif sf == "EM_ANDAMENTO":
                em_andamento_fund += 1

            if sm == "CONCLUIDO":
                concluidas_mont += 1
                peso_montado_ton += est["peso_aco_ton"]
            elif sm == "EM_ANDAMENTO":
                em_andamento_mont += 1
                peso_montado_ton += est["peso_aco_ton"] * 0.4

            if sl == "CONCLUIDO":
                concluidas_lanc += 1
            elif sl == "EM_ANDAMENTO":
                em_andamento_lanc += 1

        if crit == "VERMELHO":
            alertas_vermelhos += 1
        elif crit == "AMARELO":
            alertas_amarelos += 1

        est_copy = dict(est)
        est_copy["status_fundacao"] = sf
        est_copy["status_montagem"] = sm
        est_copy["status_lancamento"] = sl
        est_copy["criticidade_ia"] = crit
        est_copy["ultimo_risco_categoria"] = st.get("ultimo_risco_categoria", "NENHUM")
        est_copy["ultima_observacao"] = st.get("ultima_observacao", "")
        est_copy["torque_medio_instalacao_lbft"] = st.get("torque_medio_instalacao_lbft")
        estruturas_enriquecidas.append(est_copy)

    # Recalcular Avanço Proporcional dos Pacotes Construtivos do MS Project (Regra Comentário 1)
    pacotes_calculados = []
    ev_total_brl = 0.0
    pv_total_brl = 0.0
    ev_por_etapa = {"FUNDACAO": 0.0, "MONTAGEM": 0.0, "LANCAMENTO": 0.0, "COMISSIONAMENTO": 0.0}
    pv_por_etapa = {"FUNDACAO": 0.0, "MONTAGEM": 0.0, "LANCAMENTO": 0.0, "COMISSIONAMENTO": 0.0}

    # 1ª Passada: Calcular todos os pacotes folha (atividades diretas de campo)
    for pac in bl_data["pacotes_vinculados"]:
        if pac.get("eh_resumo_eap", False):
            continue
        codigos = pac["codigos_torres"]
        etapa = pac["etapa_macro"]
        total_t = max(1, len(codigos))
        pontos = 0.0

        for cod in codigos:
            st = status_map.get(cod, {})
            if etapa == "FUNDACAO":
                status_etapa = st.get("status_fundacao", "NAO_INICIADO")
            elif etapa == "MONTAGEM":
                status_etapa = st.get("status_montagem", "NAO_INICIADO")
            elif etapa == "LANCAMENTO":
                status_etapa = st.get("status_lancamento", "NAO_INICIADO")
            else:
                # Comissionamento requer fundação, montagem e lançamento concluídos na torre
                sf_c = st.get("status_fundacao") == "CONCLUIDO"
                sm_c = st.get("status_montagem") == "CONCLUIDO"
                sl_c = st.get("status_lancamento") == "CONCLUIDO"
                status_etapa = "CONCLUIDO" if (sf_c and sm_c and sl_c) else ("EM_ANDAMENTO" if (sf_c and sm_c and st.get("status_lancamento") == "EM_ANDAMENTO") else "NAO_INICIADO")

            if status_etapa == "CONCLUIDO":
                pontos += 1.0
            elif status_etapa == "EM_ANDAMENTO":
                pontos += 0.50 if "PRE MONTAGEM" not in pac["nome_pacote"].upper() else 0.85

        avanco_pct = round((pontos / total_t) * 100.0, 2)
        pv_pac = pac["custo_planejado_pv_brl"]
        ev_pac = round(pv_pac * (avanco_pct / 100.0), 2)
        pv_total_brl += pv_pac
        ev_total_brl += ev_pac
        if etapa in ev_por_etapa:
            pv_por_etapa[etapa] += pv_pac
            ev_por_etapa[etapa] += ev_pac

        pac_copy = dict(pac)
        pac_copy["avanco_fisico_pct"] = avanco_pct
        pac_copy["valor_agregado_ev_brl"] = ev_pac
        pacotes_calculados.append(pac_copy)

    # 2ª Passada: Consolidar linhas Resumo da EAP (IDs 61, 62, 75, 82, 90)
    for pac in bl_data["pacotes_vinculados"]:
        if not pac.get("eh_resumo_eap", False):
            continue
        regra = pac.get("regra_vinculo_torres", "")
        if regra == "RESUMO_FUNDACAO":
            pv_res, ev_res = pv_por_etapa["FUNDACAO"], ev_por_etapa["FUNDACAO"]
        elif regra == "RESUMO_MONTAGEM":
            pv_res, ev_res = pv_por_etapa["MONTAGEM"], ev_por_etapa["MONTAGEM"]
        elif regra == "RESUMO_LANCAMENTO":
            pv_res, ev_res = pv_por_etapa["LANCAMENTO"], ev_por_etapa["LANCAMENTO"]
        elif regra == "RESUMO_COMISSIONAMENTO":
            pv_res, ev_res = pv_por_etapa["COMISSIONAMENTO"], ev_por_etapa["COMISSIONAMENTO"]
        else:
            # RESUMO_CONSTRUCAO (ID 61: soma Civil + Montagem + Lançamento)
            pv_res = pv_por_etapa["FUNDACAO"] + pv_por_etapa["MONTAGEM"] + pv_por_etapa["LANCAMENTO"]
            ev_res = ev_por_etapa["FUNDACAO"] + ev_por_etapa["MONTAGEM"] + ev_por_etapa["LANCAMENTO"]

        avanco_res = round((ev_res / max(1.0, pv_res)) * 100.0, 2)
        pac_copy = dict(pac)
        pac_copy["custo_planejado_pv_brl"] = round(pv_res, 2)
        pac_copy["avanco_fisico_pct"] = avanco_res
        pac_copy["valor_agregado_ev_brl"] = round(ev_res, 2)
        pacotes_calculados.append(pac_copy)

    pacotes_calculados.sort(key=lambda x: x["uid_ms_project"])

    # Cálculo de SPI, Avanço Global Ponderado e Risco de Prazo
    total_torres = bl_data["resumo_executivo"]["total_torres"] # 84
    avanco_fund_pct = round(((concluidas_fund + 0.4 * em_andamento_fund) / total_torres) * 100.0, 2)
    avanco_mont_pct = round(((concluidas_mont + 0.4 * em_andamento_mont) / total_torres) * 100.0, 2)
    avanco_lanc_pct = round(((concluidas_lanc + 0.4 * em_andamento_lanc) / total_torres) * 100.0, 2)

    avanco_fisico_global_pct = round((ev_total_brl / max(1.0, pv_total_brl)) * 100.0, 2)

    # Meta planejada de referência para simulação tática (ou proporcional aos apontamentos)
    cur.execute("SELECT COUNT(*) as c FROM apontamentos_campo")
    total_apontamentos = cur.fetchone()["c"]

    # Buscar últimos apontamentos e Ordens de Produção
    cur.execute("SELECT * FROM apontamentos_campo ORDER BY data_hora_sincronizacao DESC LIMIT 40")
    apontamentos_recentes = [dict(r) for r in cur.fetchall()]

    cur.execute("SELECT * FROM ordens_producao ORDER BY created_at DESC")
    ordens_producao_raw = [dict(r) for r in cur.fetchall()]

    cur.execute("SELECT * FROM revisoes_baseline ORDER BY versao DESC")
    revisoes = [dict(r) for r in cur.fetchall()]

    # Carregar revisões da Ordem de Batalha e status de governança dos apontamentos
    try:
        cur.execute("SELECT * FROM revisoes_ordem_batalha ORDER BY versao DESC")
        historico_obs = [dict(r) for r in cur.fetchall()]
    except Exception:
        historico_obs = []

    try:
        cur.execute("SELECT * FROM governanca_apontamentos")
        gov_map = {r["apontamento_id"]: dict(r) for r in cur.fetchall()}
    except Exception:
        gov_map = {}

    conn.close()

    # Enriquecer apontamentos_recentes com status de governança e calcular KPIs de Auditoria de Fiscalização
    envios_in_loco = 0
    envios_remotos = 0
    torres_inspecionadas_set = set()
    latencias_min = []
    for ap in apontamentos_recentes:
        g_info = gov_map.get(ap["id"], {})
        ap["status_governanca"] = g_info.get("status_governanca", "PENDENTE_REVISAO")
        ap["observacao_gestor"] = g_info.get("observacao_gestor", "")
        dist_m = float(ap.get("distancia_torre_metros") or 0.0)
        ap["conforme_geofence_50m"] = dist_m <= 50.0
        if dist_m <= 50.0:
            envios_in_loco += 1
        else:
            envios_remotos += 1
        torres_inspecionadas_set.add(ap.get("codigo_projeto"))
        try:
            dt_c = datetime.datetime.fromisoformat(ap.get("data_hora_coleta") or "")
            dt_s = datetime.datetime.fromisoformat(ap.get("data_hora_sincronizacao") or "")
            latencias_min.append(max(0.0, (dt_s - dt_c).total_seconds() / 60.0))
        except Exception:
            pass

    tot_aps_aud = len(apontamentos_recentes)
    auditoria_fiscalizacao = {
        "total_envios": total_apontamentos,
        "torres_inspecionadas_qtd": len(torres_inspecionadas_set),
        "envios_in_loco": envios_in_loco,
        "envios_remotos": envios_remotos,
        "conformidade_geofence_pct": round((envios_in_loco / max(1, tot_aps_aud)) * 100.0, 1) if tot_aps_aud > 0 else 100.0,
        "latencia_media_min": round(sum(latencias_min) / max(1, len(latencias_min)), 1) if latencias_min else 0.0,
        "homologados_qtd": sum(1 for a in apontamentos_recentes if a["status_governanca"] == "HOMOLOGADO"),
        "revistoria_qtd": sum(1 for a in apontamentos_recentes if a["status_governanca"] == "RE_VISTORIA_SOLICITADA")
    }

    # Aplicar a Ordem de Batalha vigente (se houver revisão OB-002+) dinamicamente sobre o objeto retornado
    ob_vigente = copy.deepcopy(bl_data["ordem_batalha_inicial"])
    if historico_obs and historico_obs[0]["versao"] > 1:
        ob_db = historico_obs[0]
        ob_vigente["codigo_ordem"] = ob_db["codigo_ordem"]
        ob_vigente["titulo"] = ob_db["titulo"]
        ob_vigente["status"] = ob_db["status"]
        ob_vigente["justificativa_limiar_ia"] = ob_db["justificativa"]
        torre_enc = ob_db["ponto_encontro_torre"]
        torres_only = [e for e in estruturas_enriquecidas if e["classificacao_mecanica"] != "PORTICO"]
        seq_enc = next((t["sequencia"] for t in torres_only if t["codigo_projeto"] == torre_enc), 43)
        t_f1 = [t for t in torres_only if t["sequencia"] <= seq_enc]
        t_f2 = [t for t in torres_only if t["sequencia"] > seq_enc]
        ob_vigente["frentes_trabalho"][0]["torre_final"] = f"{torre_enc} (Op. {seq_enc})"
        ob_vigente["frentes_trabalho"][0]["total_torres"] = len(t_f1)
        if t_f2:
            ob_vigente["frentes_trabalho"][1]["torre_final"] = f"{t_f2[0]['codigo_projeto']} (Op. {t_f2[0]['sequencia']})"
            ob_vigente["frentes_trabalho"][1]["total_torres"] = len(t_f2)
        if ob_db.get("frente3_ativa"):
            ob_vigente["frentes_trabalho"].append({
                "id_frente": "FRENTE_C_ESPECIAL",
                "nome": f"Frente 03 - Especial ({ob_db.get('frente3_descricao') or 'Travessias / BSE-M'})",
                "sentido_avanco": "Atuação Pontual Dedicada (Caminho Crítico)",
                "torre_inicial": "Pontos Críticos SPT>30 / Travessias",
                "torre_final": "Fechamento Caminho Crítico",
                "total_torres": 14,
                "composicao_estruturas": "Trechos SPT > 30 sem BSE-M + Travessias 345kV/138kV",
                "foco_critico": ob_db.get("frente3_descricao") or "Destravamento de pontos críticos da Linha de Balanço."
            })
        ob_vigente["dimensionamento_recursos"][0]["equipes_alocadas"] = f"{ob_db['equipes_fundacao']} Equipes de Cravação Mecanizada (Revisão {ob_db['codigo_ordem']})"
        ob_vigente["dimensionamento_recursos"][0]["meta_produtividade"] = ob_db["meta_fundacao_str"] or ob_vigente["dimensionamento_recursos"][0]["meta_produtividade"]
        ob_vigente["dimensionamento_recursos"][1]["equipes_alocadas"] = f"{ob_db['equipes_montagem']} Frentes de Montagem (Autop. + GNEL — {ob_db['codigo_ordem']})"
        ob_vigente["dimensionamento_recursos"][1]["meta_produtividade"] = ob_db["meta_montagem_str"] or ob_vigente["dimensionamento_recursos"][1]["meta_produtividade"]
        ob_vigente["dimensionamento_recursos"][2]["equipes_alocadas"] = f"{ob_db['equipes_lancamento']} Frentes de Lançamento & Grampeamento ({ob_db['codigo_ordem']})"
        ob_vigente["dimensionamento_recursos"][2]["meta_produtividade"] = ob_db["meta_lancamento_str"] or ob_vigente["dimensionamento_recursos"][2]["meta_produtividade"]

    # Enriquecer Ordens de Produção com Selo de Prioridade CPM (CRÍTICO Folga 0d / QUASE-CRÍTICO <= 5d / ABSORVÍVEL)
    est_by_cod = {e["codigo_projeto"]: e for e in estruturas_enriquecidas}
    ordens_producao = []
    for op in ordens_producao_raw:
        op_copy = dict(op)
        motivo_up = ((op.get("motivo_desvio") or "") + " " + (op.get("acao_corretiva_recomendada") or "")).upper()
        cod_t = None
        try:
            lista_t = json.loads(op.get("torres_afetadas_json") or "[]")
            cod_t = lista_t[0] if lista_t else None
        except Exception:
            cod_t = None
        torre_op = est_by_cod.get(cod_t, {})

        if "TRAVESSIA" in motivo_up and "LV" in motivo_up:
            folga_op, prio_cpm, rot_cpm = 5, "QUASE_CRITICO", "QUASE-CRÍTICO (Folga <= 5d)"
        elif "ACESSO" in motivo_up and "ALAG" not in motivo_up:
            folga_op, prio_cpm, rot_cpm = 3, "QUASE_CRITICO", "QUASE-CRÍTICO (Folga <= 5d)"
        elif "MONTAGEM" in motivo_up and torre_op.get("classificacao_mecanica") == "ESTAIADA":
            folga_op, prio_cpm, rot_cpm = 10, "ABSORVIVEL", "ABSORVÍVEL (Folga 10d)"
        elif "ATERRAMENTO" in motivo_up or "CERCA" in motivo_up:
            folga_op, prio_cpm, rot_cpm = 30, "ABSORVIVEL", "ABSORVÍVEL (Folga > 5d)"
        else:
            folga_op, prio_cpm, rot_cpm = 0, "CRITICO", "CRÍTICO (Folga 0d)"

        op_copy["folga_total_dias"] = folga_op
        op_copy["prioridade_cpm"] = prio_cpm
        op_copy["rotulo_cpm"] = rot_cpm
        ordens_producao.append(op_copy)

    limiar_ativo = revisoes[0]["limiar_risco_toleravel_pct"] if revisoes else 4.50

    # Executar Motor Estocástico de Monte Carlo v2.0 (Inercial vs Mitigado com OPs + Caminho Crítico CPM)
    mc_resultado = executar_simulacao_monte_carlo(
        estruturas=estruturas_enriquecidas,
        limiar_risco_pct=limiar_ativo,
        iteracoes=2000,
        prazo_construcao_planejado_dias=391.0,
        data_termino_baseline_str=bl_data["resumo_executivo"].get("data_termino_prevista", "2023-10-15"),
        ordens_producao=ordens_producao,
        pacotes_cronograma=pacotes_calculados
    )

    spi_p80 = mc_resultado["percentis"]["P80"]["spi_projetado"]
    desvio_p80_pct = mc_resultado["percentis"]["P80"]["desvio_prazo_pct"]
    meta_planejada_pct = round(min(100.0, avanco_fisico_global_pct / max(0.50, spi_p80)), 2) if avanco_fisico_global_pct > 0 else round(desvio_p80_pct, 2)

    if schema_ativo == "public":
        curva_s_data = gerar_curva_s_eva(
            pacotes_calculados=pacotes_calculados,
            mc_resultado=mc_resultado,
            avanco_global_pct=avanco_fisico_global_pct
        )
    else:
        curva_s_data = gerar_curva_s_dinamica_projeto(
            pacotes_calculados=pacotes_calculados,
            mc_resultado=mc_resultado,
            avanco_global_pct=avanco_fisico_global_pct,
            data_inicio_bl=bl_data["resumo_executivo"].get("data_inicio_obra", "2024-01-01"),
            data_fim_bl=bl_data["resumo_executivo"].get("data_termino_prevista", "2024-12-31"),
            capex_total_brl=float(bl_data["resumo_executivo"].get("preco_contratual_epc_brl") or pv_total_brl or 1.0),
        )

    # Quadro Resumo "Produtividade Baseline vs. Real por Disciplina" (para Aba 1 e Aba 2)
    tab_param = bl_data.get("tabela_produtividade_parametrica", [])
    concluidas_autop = sum(1 for e in estruturas_enriquecidas if e["classificacao_mecanica"] == "AUTOPORTANTE" and e["status_montagem"] == "CONCLUIDO")
    concluidas_est = sum(1 for e in estruturas_enriquecidas if e["classificacao_mecanica"] == "ESTAIADA" and e["status_montagem"] == "CONCLUIDO")
    km_lancados = round((concluidas_lanc / max(1, total_torres)) * bl_data["resumo_executivo"]["extensao_km"], 2)

    # Dias decorridos proporcionais no período de corte para estimar ritmo real de campo
    fator_ritmo_spi = spi_p80 if avanco_fisico_global_pct > 0 else 0.0
    produtividade_baseline_vs_real = [
        {
            "disciplina": "Fundações (Estacas Helicoidais)",
            "classificacao_cpm": "CRITICO",
            "folga_dias": 0,
            "meta_baseline_str": "3,44 torres/sem (0,49/dia)",
            "real_campo_str": f"{round(3.44 * max(0.0, (avanco_fund_pct / 68.0) * fator_ritmo_spi), 2)} torres/sem" if concluidas_fund > 0 else "0,00 torres/sem",
            "aderencia_pct": round(min(115.0, (avanco_fund_pct / 68.0) * fator_ritmo_spi * 100.0), 1) if concluidas_fund > 0 else 0.0,
            "executado_str": f"{concluidas_fund} / 84 torres ({avanco_fund_pct:.1f}%)"
        },
        {
            "disciplina": "Montagem Autoportantes (CPM)",
            "classificacao_cpm": "CRITICO",
            "folga_dias": 0,
            "meta_baseline_str": "2,98 torres/sem (14,94 ton/dia)",
            "real_campo_str": f"{round(2.98 * max(0.0, (avanco_mont_pct / 48.0) * fator_ritmo_spi), 2)} torres/sem" if concluidas_autop > 0 else "0,00 torres/sem",
            "aderencia_pct": round(min(115.0, (avanco_mont_pct / 48.0) * fator_ritmo_spi * 100.0), 1) if concluidas_autop > 0 else 0.0,
            "executado_str": f"{concluidas_autop} / 51 autop. ({round(peso_montado_ton, 1)} t)"
        },
        {
            "disciplina": "Montagem Estaiadas GNEL",
            "classificacao_cpm": "ABSORVIVEL",
            "folga_dias": 10,
            "meta_baseline_str": "1,93 torres/sem (3,21 ton/dia)",
            "real_campo_str": f"{round(1.93 * max(0.0, (concluidas_est / 14.0) * fator_ritmo_spi), 2)} torres/sem" if concluidas_est > 0 else "0,00 torres/sem",
            "aderencia_pct": round(min(115.0, (concluidas_est / 14.0) * fator_ritmo_spi * 100.0), 1) if concluidas_est > 0 else 0.0,
            "executado_str": f"{concluidas_est} / 33 GNEL"
        },
        {
            "disciplina": "Lançamento de Cabos & Jumpers",
            "classificacao_cpm": "CRITICO",
            "folga_dias": 0,
            "meta_baseline_str": "0,278 km/dia (4,35 torres/sem)",
            "real_campo_str": f"{round(0.278 * max(0.0, (avanco_lanc_pct / 20.0) * fator_ritmo_spi), 3)} km/dia" if concluidas_lanc > 0 else "0,000 km/dia",
            "aderencia_pct": round(min(115.0, (avanco_lanc_pct / 20.0) * fator_ritmo_spi * 100.0), 1) if concluidas_lanc > 0 else 0.0,
            "executado_str": f"{concluidas_lanc} / 84 torres ({km_lancados} km)"
        }
    ]

    return {
        "resumo_executivo": bl_data["resumo_executivo"],
        "baseline_ativa": revisoes[0] if revisoes else bl_data["baseline_metadata"],
        "historico_baselines": revisoes,
        "monte_carlo": mc_resultado,
        "curva_s": curva_s_data,
        "auditoria_consistencia_mpp": bl_data.get("auditoria_consistencia_mpp", {}),
        "tabela_produtividade_parametrica": tab_param,
        "produtividade_baseline_vs_real": produtividade_baseline_vs_real,
        "kpis_tempo_real": {
            "avanco_global_pct": avanco_fisico_global_pct,
            "meta_planejada_pct": meta_planejada_pct,
            "spi": spi_p80,
            "spi_p50": mc_resultado["percentis"]["P50"]["spi_projetado"],
            "spi_mitigado_p80": mc_resultado["cenario_mitigado"]["percentis"]["P80"]["spi_projetado"],
            "desvio_prazo_risco_pct": desvio_p80_pct,
            "desvio_p50_pct": mc_resultado["percentis"]["P50"]["desvio_prazo_pct"],
            "probabilidade_estouro_limiar_pct": mc_resultado["probabilidade_estouro_limiar_pct"],
            "limiar_risco_baseline_pct": limiar_ativo,
            "pv_planejado_total_brl": round(pv_total_brl, 2),
            "ev_agregado_atual_brl": round(ev_total_brl, 2),
            "var_multa_p80_brl": mc_resultado["percentis"]["P80"]["var_multa_contratual_brl"],
            "var_multa_cpm_p80_brl": mc_resultado["risco_caminho_critico_cpm"]["var_multa_cpm_p80_brl"],
            "torres_fundacao_concluidas": concluidas_fund,
            "torres_montagem_concluidas": concluidas_mont,
            "torres_lancamento_concluidas": concluidas_lanc,
            "avanco_fundacao_pct": avanco_fund_pct,
            "avanco_montagem_pct": avanco_mont_pct,
            "avanco_lancamento_pct": avanco_lanc_pct,
            "peso_aco_montado_ton": round(peso_montado_ton, 2),
            "alertas_vermelhos": alertas_vermelhos,
            "alertas_amarelos": alertas_amarelos,
            "total_apontamentos_sincronizados": total_apontamentos
        },
        "alertas_validacao_integridade": bl_data["alertas_validacao_integridade"],
        "ordem_batalha_vigente": ob_vigente,
        "historico_ordens_batalha": historico_obs,
        "auditoria_fiscalizacao": auditoria_fiscalizacao,
        "ordens_producao": ordens_producao,
        "pacotes_cronograma": pacotes_calculados,
        "todas_tarefas_cronograma": bl_data.get("todas_tarefas_cronograma", []),
        "estruturas": estruturas_enriquecidas,
        "apontamentos_recentes": apontamentos_recentes,
        "projeto_ativo": {
            "project_slug": db_ctx["project"].get("sub", "gna-lt-500kv"),
            "nome_exibicao": db_ctx["project"].get("nome_exibicao", "GNA — LT 500 kV (Base Demo & Referência)"),
            "codigo_contrato": db_ctx["project"].get("codigo_contrato", "DEMO-GNA-R0D"),
            "is_demo": bool(db_ctx["project"].get("is_demo", True)),
            "role": db_ctx["project"].get("role", "GESTOR")
        }
    }


class ApontamentoInput(BaseModel):
    sqlite_local_id: Optional[str] = None
    codigo_projeto: str
    fiscal_nome: Optional[str] = "Eng. Fiscal Campo - Equipe Açu"
    etapa: str # FUNDACAO, MONTAGEM, LANCAMENTO
    status_reportado: str # NAO_INICIADO, EM_ANDAMENTO, CONCLUIDO
    latitude_coleta: float
    longitude_coleta: float
    observacao_texto: Optional[str] = ""
    checklist: Optional[Dict[str, Any]] = {}
    ignorar_trava_geofence_teste: Optional[bool] = False


@app.post("/api/campo/sincronizar")
def sincronizar_apontamento_campo(payload: ApontamentoInput):
    """
    Recebe o pacote JSON vindo do Sync Engine Offline-First do aplicativo móvel do Fiscal:
    1. Valida a Cerca Geográfica (Geofencing <= 50m da coordenada UTM/WGS84 da Torre).
    2. Valida precedência construtiva (ex: impede Montagem sem Fundação concluída).
    3. Aciona o Motor de IA para classificar o risco textual/técnico.
    4. Recalcula o avanço proporcional dos Pacotes do MS Project e emite Ordem de Produção se Risco > Limiar da Baseline.
    """
    with open(BASELINE_JSON_PATH, "r", encoding="utf-8") as f:
        bl_data = json.load(f)

    torre = next((e for e in bl_data["estruturas"] if e["codigo_projeto"] == payload.codigo_projeto), None)
    if not torre:
        raise HTTPException(status_code=404, detail=f"Torre {payload.codigo_projeto} não encontrada na Lista de Construção.")

    dist_m = calcular_distancia_haversine_metros(
        torre["latitude"], torre["longitude"],
        payload.latitude_coleta, payload.longitude_coleta
    )
    geofence_ok = (dist_m <= 50.0) or bool(payload.ignorar_trava_geofence_teste)

    if not geofence_ok:
        raise HTTPException(
            status_code=400,
            detail=f"BLOQUEIO GEOFENCING: Coordenada de coleta está a {dist_m:.1f}m da Torre {payload.codigo_projeto} (Limite máximo = 50,0m)."
        )

    conn = get_db()
    cur = conn.cursor()

    # Verificar precedência construtiva
    cur.execute("SELECT * FROM status_torres WHERE codigo_projeto = ?", (payload.codigo_projeto,))
    st_atual = dict(cur.fetchone())

    if payload.etapa == "MONTAGEM" and payload.status_reportado in ("EM_ANDAMENTO", "CONCLUIDO"):
        if st_atual["status_fundacao"] != "CONCLUIDO":
            conn.close()
            raise HTTPException(
                status_code=400,
                detail=f"TRAVA DE ENGENHARIA ATIVA: Não é permitido iniciar/concluir MONTAGEM na Torre {payload.codigo_projeto} antes da conclusão e validação de torque/cura da FUNDAÇÃO ({torre['tipo_fundacao']})."
            )

    if payload.etapa == "LANCAMENTO" and payload.status_reportado in ("EM_ANDAMENTO", "CONCLUIDO"):
        if st_atual["status_montagem"] != "CONCLUIDO":
            conn.close()
            raise HTTPException(
                status_code=400,
                detail=f"TRAVA DE ENGENHARIA ATIVA: Não é permitido apontar LANÇAMENTO DE CABOS na Torre {payload.codigo_projeto} sem a estrutura metálica ({torre['tipo_estrutura']}) 100% montada e revisada."
            )

    # Executar análise de IA sobre o apontamento
    analise_ia = classificar_relatorio_campo_ia(
        payload.observacao_texto or "",
        torre,
        payload.etapa,
        payload.checklist or {}
    )

    apontamento_id = str(uuid.uuid4())
    now_iso = datetime.datetime.now().isoformat()

    cur.execute("""
        INSERT INTO apontamentos_campo (
            id, tenant_id, sqlite_local_id, codigo_projeto, sequencia, fiscal_nome,
            etapa, status_reportado, checklist_json, latitude_coleta, longitude_coleta,
            distancia_torre_metros, geofence_valido, observacao_texto, transcricao_audio_ia,
            nivel_risco_ia, categoria_problema_ia, resumo_analise_ia, data_hora_coleta, data_hora_sincronizacao
        ) VALUES (?, 'TENANT-GNA-ALUBAR', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        apontamento_id,
        payload.sqlite_local_id or f"SQLITE-{uuid.uuid4().hex[:8]}",
        payload.codigo_projeto,
        torre["sequencia"],
        payload.fiscal_nome,
        payload.etapa,
        payload.status_reportado,
        json.dumps(payload.checklist or {}, ensure_ascii=False),
        payload.latitude_coleta,
        payload.longitude_coleta,
        dist_m,
        1 if geofence_ok else 0,
        payload.observacao_texto or "",
        payload.observacao_texto or "",
        analise_ia["nivel_risco_ia"],
        analise_ia["categoria_problema_ia"],
        analise_ia["resumo_analise_ia"],
        now_iso,
        now_iso
    ))

    # Atualizar status da torre
    col_etapa = "status_fundacao" if payload.etapa == "FUNDACAO" else ("status_montagem" if payload.etapa == "MONTAGEM" else "status_lancamento")
    torque_val = (payload.checklist or {}).get("torque_obtido_lbft") or st_atual.get("torque_medio_instalacao_lbft")

    cur.execute(f"""
        UPDATE status_torres
        SET {col_etapa} = ?,
            criticidade_ia = ?,
            ultimo_risco_categoria = ?,
            ultima_observacao = ?,
            torque_medio_instalacao_lbft = ?,
            updated_at = ?
        WHERE codigo_projeto = ?
    """, (
        payload.status_reportado,
        analise_ia["criticidade_torre"],
        analise_ia["categoria_problema_ia"],
        payload.observacao_texto or analise_ia["resumo_analise_ia"],
        torque_val,
        now_iso,
        payload.codigo_projeto
    ))

    # Verificar se o risco/desvio dispara uma Ordem de Produção Tática (Regra Comentário 2)
    cur.execute("SELECT limiar_risco_toleravel_pct FROM revisoes_baseline ORDER BY versao DESC LIMIT 1")
    limiar_baseline = cur.fetchone()["limiar_risco_toleravel_pct"]

    ordem_emitida = None
    if analise_ia["nivel_risco_ia"] in ("ALTO", "CRITICO"):
        cur.execute("SELECT COUNT(*) as c FROM ordens_producao")
        num_seq = cur.fetchone()["c"] + 1
        numero_op = f"OP-{num_seq:03d}"

        mc_op = simular_impacto_ordem_monte_carlo(
            torre_info=torre,
            categoria_problema=analise_ia["categoria_problema_ia"],
            nivel_risco=analise_ia["nivel_risco_ia"],
            limiar_baseline_pct=limiar_baseline,
            iteracoes=1000
        )
        risco_calc = mc_op["risco_detectado_p80_pct"]
        impacto_dias = mc_op["impacto_p80_dias"]
        multa_evitada = mc_op["multa_evitada_p80_brl"]

        frente = "Frente 01 - Porto do Açu (SE GNA II -> V15)" if torre["sequencia"] <= 43 else "Frente 02 - Campos 2 (SE Campos 2 -> V16)"

        if analise_ia["categoria_problema_ia"] == "TECNICO_GEOLOGIA":
            acao_rec = (
                f"[Monte Carlo P50={mc_op['impacto_p50_dias']}d | P80={impacto_dias}d | P90={mc_op['impacto_p90_dias']}d] "
                f"1) Suspender cravação contínua na Torre {payload.codigo_projeto} ({torre['codigo_fundacao_pe']}) para evitar dano estrutural ao cabeçote hidráulico; "
                f"2) Deslocar imediatamente a Retroescavadeira #02 para a torre adjacente ({'série seguinte' if torre['sequencia'] < 84 else 'série anterior'}); "
                f"3) Emitir FVS de Redução de Comprimento por Impenetrabilidade (Item 4 do Proc. 06-PRO-00002) ou migrar fundação para opção BSE-M (Nota 10.3)."
            )
        elif analise_ia["categoria_problema_ia"] == "CLIMA":
            acao_rec = (
                f"[Monte Carlo P50={mc_op['impacto_p50_dias']}d | P80={impacto_dias}d | P90={mc_op['impacto_p90_dias']}d] "
                f"1) Instalar pranchões de madeira/estiva e bomba de esgotamento na praça da Torre {payload.codigo_projeto} (Área Alagável Nota 12.11.1); "
                f"2) Garantir afloramento mínimo Delta H >= 60cm; "
                f"3) Remanejar equipe de fundação temporariamente para o trecho seco de ancoragens até drenagem da cava."
            )
        elif analise_ia["categoria_problema_ia"] == "FUNDIARIO_AMBIENTAL":
            acao_rec = (
                f"[Monte Carlo P50={mc_op['impacto_p50_dias']}d | P80={impacto_dias}d | P90={mc_op['impacto_p90_dias']}d] "
                f"1) Acionar Gestão Fundiária/Concessionária para liberação de faixa ou janela de desligamento na {torre.get('travessia_critica') or 'propriedade'}; "
                f"2) Inverter sentido tático da subfrente saltando o vão bloqueado para preservar o ritmo de 0,49 torres/dia."
            )
        else:
            acao_rec = (
                f"[Monte Carlo P50={mc_op['impacto_p50_dias']}d | P80={impacto_dias}d | P90={mc_op['impacto_p90_dias']}d] "
                f"1) Remanejar 1 equipe suplementar da Frente 02 (estaiadas GNEL adiantadas) para cobrir o déficit na Torre {payload.codigo_projeto}; "
                f"2) Autorizar turno estendido de sábado nas atividades de {payload.etapa} pelos próximos {impacto_dias} dias."
            )

        op_id = str(uuid.uuid4())
        cur.execute("""
            INSERT INTO ordens_producao (
                id, numero_ordem, frente_afetada, torres_afetadas_json,
                risco_detectado_pct, limiar_baseline_pct, motivo_desvio,
                acao_corretiva_recomendada, impacto_estimado_prazo_dias,
                multa_contratual_evitada_brl, status, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'EMITIDA', ?)
        """, (
            op_id,
            numero_op,
            frente,
            json.dumps([payload.codigo_projeto]),
            risco_calc,
            limiar_baseline,
            analise_ia["resumo_analise_ia"],
            acao_rec,
            impacto_dias,
            multa_evitada,
            now_iso
        ))
        ordem_emitida = {
            "numero_ordem": numero_op,
            "frente_afetada": frente,
            "risco_detectado_pct": risco_calc,
            "acao_corretiva_recomendada": acao_rec,
            "multa_contratual_evitada_brl": multa_evitada
        }

    conn.commit()
    conn.close()

    return {
        "sucesso": True,
        "apontamento_id": apontamento_id,
        "distancia_torre_metros": dist_m,
        "geofence_valido": geofence_ok,
        "analise_ia": analise_ia,
        "ordem_producao_gerada": ordem_emitida
    }


@app.post("/api/simulacao/historico-35-torres")
def executar_simulacao_historica(cenario: str = Body("FASE_EXECUCAO_CRITICA", embed=True), db_ctx: Dict[str, Any] = Depends(get_db_context)):
    """
    O "Teste de Fogo" do Roadmap:
    Simula a evolução real da construção da LT 500 kV UTE GNA II - SE Campos 2 alimentando os apontamentos de campo
    históricos (fundações helicoidais concluídas, pré-montagem e montagem de autoportantes e estaiadas GNEL,
    e ocorrências reais de campo como alagamento na Baixada do Açu, impenetrabilidade SPT > 30 e travessia 345 kV Furnas).
    """
    with open(BASELINE_JSON_PATH, "r", encoding="utf-8") as f:
        bl_data = json.load(f)

    conn = get_db()
    cur = conn.cursor()

    now_iso = datetime.datetime.now().isoformat()

    if cenario == "RESET_BASELINE":
        cur.execute("DELETE FROM apontamentos_campo")
        cur.execute("DELETE FROM ordens_producao")
        cur.execute("""
            UPDATE status_torres
            SET status_fundacao = 'NAO_INICIADO',
                status_montagem = 'NAO_INICIADO',
                status_lancamento = 'NAO_INICIADO',
                criticidade_ia = 'VERDE',
                ultimo_risco_categoria = 'NENHUM',
                ultima_observacao = '',
                torque_medio_instalacao_lbft = NULL,
                updated_at = ?
        """, (now_iso,))
        conn.commit()
        conn.close()
        return {"sucesso": True, "mensagem": "Ambiente resetado para o Dia Zero da Baseline V1."}

    # Simular avanço histórico realista nas duas frentes (Frente A: 0/1 -> 17/2 [35+ torres] e Frente B: 37/2 -> 25/1)
    cur.execute("DELETE FROM apontamentos_campo")
    cur.execute("DELETE FROM ordens_producao")

    batch_updates = []
    for est in bl_data["estruturas"]:
        seq = est["sequencia"]
        cod = est["codigo_projeto"]
        if est["classificacao_mecanica"] == "PORTICO":
            batch_updates.append((
                "CONCLUIDO", "CONCLUIDO", "EM_ANDAMENTO",
                "VERDE", "NENHUM", "Pórtico de subestação liberado.", None, now_iso, cod
            ))
            continue

        # Frente 1 (Séries 0 a 17 -> 42 torres) e Frente 2 (Séries 37 a 26 -> 26 torres)
        sf, sm, sl, crit, cat, obs, torque = "NAO_INICIADO", "NAO_INICIADO", "NAO_INICIADO", "VERDE", "NENHUM", "Execução conforme procedimento executivo 06-PRO-00002.", None

        if 1 <= seq <= 35:
            sf = "CONCLUIDO"
            torque = 5850.0
            if seq <= 24:
                sm = "CONCLUIDO"
            elif seq <= 31:
                sm = "EM_ANDAMENTO"
            if seq <= 12:
                sl = "CONCLUIDO"
            elif seq <= 18:
                sl = "EM_ANDAMENTO"
        elif 36 <= seq <= 43:
            sf = "EM_ANDAMENTO"
            torque = 5100.0
        elif 65 <= seq <= 84:
            # Frente 2 avançando no sentido SE Campos 2 -> V16
            sf = "CONCLUIDO"
            torque = 5600.0
            if seq >= 72:
                sm = "CONCLUIDO"
            elif seq >= 67:
                sm = "EM_ANDAMENTO"
            if seq >= 78:
                sl = "EM_ANDAMENTO"

        batch_updates.append((sf, sm, sl, crit, cat, obs, torque, now_iso, cod))

    cur.executemany("""
        UPDATE status_torres
        SET status_fundacao = ?, status_montagem = ?, status_lancamento = ?,
            criticidade_ia = ?, ultimo_risco_categoria = ?, ultima_observacao = ?,
            torque_medio_instalacao_lbft = ?, updated_at = ?
        WHERE codigo_projeto = ?
    """, batch_updates)

    conn.commit()
    conn.close()

    # Inserir 4 ocorrências reais de campo que acionam o Motor de IA e geram Ordens de Produção Táticas
    eventos_reais = [
        ApontamentoInput(
            codigo_projeto="14/2",
            fiscal_nome="Carlos Mendes (Fiscal Fundação - Frente Açu)",
            etapa="FUNDACAO",
            status_reportado="EM_ANDAMENTO",
            latitude_coleta=-21.85569,
            longitude_coleta=-41.14661,
            ignorar_trava_geofence_teste=True,
            observacao_texto="Cravação da estaca helicoidal HEL-098 no Pé B paralisada por alagamento severo após chuva intensa na baixada. Nível d'água (NA) atingiu 75cm acima do terreno natural, superando o afloramento Delta H de 60cm da Nota 12.11.1. Retroescavadeira com risco de atolamento.",
            checklist={"torque_obtido_lbft": 4800, "profundidade_m": 5.2, "condicao_clima": "Chuva"}
        ),
        ApontamentoInput(
            codigo_projeto="7/1",
            fiscal_nome="Roberto Silva (Fiscal Eletromecânica - Frente Açu)",
            etapa="LANCAMENTO",
            status_reportado="EM_ANDAMENTO",
            latitude_coleta=-21.86405,
            longitude_coleta=-41.07685,
            ignorar_trava_geofence_teste=True,
            observacao_texto="Impedimento no lançamento de cabos condutores no vão da Torre 7/1 a 7/2 (Travessia 9 sobre LT 345kV Porto do Açu - Campos da Furnas C.D.). Aguardando liberação de janela de desligamento e validação dos pórticos de proteção.",
            checklist={"condicao_clima": "Bom"}
        ),
        ApontamentoInput(
            codigo_projeto="9/1",
            fiscal_nome="Carlos Mendes (Fiscal Fundação - Frente Açu)",
            etapa="FUNDACAO",
            status_reportado="EM_ANDAMENTO",
            latitude_coleta=-21.85510,
            longitude_coleta=-41.16075,
            ignorar_trava_geofence_teste=True,
            observacao_texto="Recusa de cravação por camada impenetrável com SPT > 30 (Sondagem MDE-00071 registra NSPT = 36 a 5,45m e NSPT = 56 a 7,45m) na instalação da estaca do mastro central HEL-091 da torre estaiada GNEL 9/1 (Travessia Rodovia RJ-240). Torque subiu abruptamente para o limite máximo do cabeçote redutor antes de atingir 6,0m.",
            checklist={"torque_obtido_lbft": 6900, "profundidade_m": 4.8, "condicao_clima": "Nublado"}
        ),
        ApontamentoInput(
            codigo_projeto="27/2",
            fiscal_nome="André Costa (Fiscal Campo - Frente Campos 2)",
            etapa="FUNDACAO",
            status_reportado="EM_ANDAMENTO",
            latitude_coleta=-21.85350,
            longitude_coleta=-41.26920,
            ignorar_trava_geofence_teste=True,
            observacao_texto="Atraso na entrega das extensões lisas de 16 polegadas das estacas HEL-098 para a Torre de Ancoragem 27/2 (Travessia Rodovia RJ-236). Equipe de cravação aguardando suprimento no trecho.",
            checklist={"torque_obtido_lbft": 5200, "profundidade_m": 4.0, "condicao_clima": "Bom"}
        )
    ]

    for ev in eventos_reais:
        sincronizar_apontamento_campo(ev)

    return {
        "sucesso": True,
        "mensagem": "Simulação Histórica (Frente Açu 35+ Torres + Frente Campos 2 + 4 Desvios Táticos Reais) processada pelo Motor de IA com sucesso!"
    }


class RevisaoBaselineInput(BaseModel):
    titulo_revisao: str
    motivo_revisao: str
    novo_limiar_risco_pct: float
    gerar_nova_ordem_batalha: bool = True


@app.post("/api/baseline/revisar")
def criar_revisao_baseline(payload: RevisaoBaselineInput, db_ctx: Dict[str, Any] = Depends(get_db_context)):
    """Permite ao Gestor registrar uma Revisão de Baseline (por aditivo contratual ou revisão de engenharia) e emitir nova Ordem de Batalha."""
    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT MAX(versao) as max_v FROM revisoes_baseline")
    nova_versao = (cur.fetchone()["max_v"] or 1) + 1

    cur.execute("UPDATE revisoes_baseline SET status = 'REVISADA'")
    cod_ob = f"OB-00{nova_versao}" if payload.gerar_nova_ordem_batalha else "OB-001 (Mantida)"

    cur.execute("""
        INSERT INTO revisoes_baseline (versao, titulo_revisao, motivo_revisao, status, limiar_risco_toleravel_pct, nova_ordem_batalha_codigo, created_at)
        VALUES (?, ?, ?, 'ATIVA', ?, ?, ?)
    """, (
        nova_versao,
        payload.titulo_revisao,
        payload.motivo_revisao,
        payload.novo_limiar_risco_pct,
        cod_ob,
        datetime.datetime.now().isoformat()
    ))

    conn.commit()
    conn.close()
    return {"sucesso": True, "versao": nova_versao, "nova_ordem_batalha": cod_ob}


@app.post("/api/ordens-producao/{ordem_id}/aprovar")
def aprovar_ordem_producao(ordem_id: str, db_ctx: Dict[str, Any] = Depends(get_db_context)):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("UPDATE ordens_producao SET status = 'APROVADA_GESTOR' WHERE id = ?", (ordem_id,))
    conn.commit()
    conn.close()
    return {"sucesso": True}


# ============================================================================
# LABORATÓRIO WHAT-IF (SANDBOX 100% VOLÁTIL — ZERO ESCRITA NO BANCO DE DADOS)
# ============================================================================

class BloqueioWhatIfInput(BaseModel):
    tipo: str = "EMBARGO_FUNDIARIO"  # EMBARGO_FUNDIARIO | EMBARGO_AMBIENTAL | SUPRIMENTOS | PROJETO
    # Campos de Embargo Fundiário / Ambiental (Faixa)
    torre_inicio: Optional[str] = "7/1"
    torre_fim: Optional[str] = "9/1"
    duracao_dias: int = 45
    estrategia: Optional[str] = "LEAPFROG"     # LEAPFROG | PARADA_TOTAL
    # Campos de Gate Externo (Suprimentos / Projeto Executivo — Excusable Delay)
    disciplina_retida: Optional[str] = "MONTAGEM"  # FUNDACAO | MONTAGEM | LANCAMENTO
    dias_retencao: Optional[int] = None
    parcela_retida_pct: Optional[float] = 50.0     # 25 | 50 | 75 | 100


class WhatIfSimulacaoInput(BaseModel):
    mult_fundacao_pct: float = 0.0
    mult_montagem_pct: float = 0.0
    mult_lancamento_pct: float = 0.0
    fator_paralelismo: float = 0.55
    fator_clima_pct: float = 0.0
    bloqueios: List[BloqueioWhatIfInput] = []
    custo_marginal_brl: float = 0.0


@app.post("/api/what-if/simular")
def simular_cenario_what_if(payload: WhatIfSimulacaoInput, db_ctx: Dict[str, Any] = Depends(get_db_context)):
    """
    Endpoint 100% STATELESS (Sandbox):
    - Lê o estado oficial atual em modo somente leitura (sem qualquer INSERT/UPDATE/DELETE).
    - Executa copy.deepcopy() obrigatório sobre estruturas, pacotes e Monte Carlo oficiais.
    - Roda 1.000 iterações de Monte Carlo sobre o clone em memória e descarta o clone ao responder.
    """
    estado_oficial = obter_cockpit_gestor(db_ctx=db_ctx)

    estruturas_clone = copy.deepcopy(estado_oficial["estruturas"])
    pacotes_clone = copy.deepcopy(estado_oficial["pacotes_cronograma"])
    mc_oficial_clone = copy.deepcopy(estado_oficial["monte_carlo"])
    avanco_oficial_pct = float(estado_oficial["kpis_tempo_real"]["avanco_global_pct"])
    dt_termino_bl = estado_oficial["resumo_executivo"].get("data_termino_prevista", "2023-10-15")

    resultado_wi = simular_what_if_estocastico(
        estruturas_clone=estruturas_clone,
        pacotes_clone=pacotes_clone,
        mc_inercial_oficial=mc_oficial_clone,
        avanco_global_pct=avanco_oficial_pct,
        mult_fundacao_pct=max(-40.0, min(60.0, payload.mult_fundacao_pct)),
        mult_montagem_pct=max(-40.0, min(60.0, payload.mult_montagem_pct)),
        mult_lancamento_pct=max(-40.0, min(60.0, payload.mult_lancamento_pct)),
        fator_paralelismo=max(0.30, min(1.00, payload.fator_paralelismo)),
        fator_clima_pct=max(-40.0, min(0.0, payload.fator_clima_pct)),
        bloqueios=[b.model_dump() for b in payload.bloqueios],
        custo_marginal_brl=max(0.0, payload.custo_marginal_brl),
        prazo_construcao_planejado_dias=391.0,
        data_termino_baseline_str=dt_termino_bl,
        iteracoes=1000
    )

    # Descarte explícito dos clones voláteis
    del estruturas_clone, pacotes_clone, mc_oficial_clone
    return resultado_wi


# ============================================================================
# GOVERNANÇA v2.0: REVISÃO DA ORDEM DE BATALHA & AUDITORIA DE FISCALIZAÇÃO
# ============================================================================

class RevisaoOrdemBatalhaInput(BaseModel):
    titulo: str
    ponto_encontro_torre: str = "18/1"
    frente3_ativa: bool = False
    frente3_descricao: str = ""
    equipes_fundacao: int = 4
    equipes_montagem: int = 5
    equipes_lancamento: int = 2
    meta_fundacao_str: str = "0,49 torres/dia (~3,44 torres/semana)"
    meta_montagem_str: str = "0,70 torres/dia combinadas (Autop. + GNEL)"
    meta_lancamento_str: str = "0,28 km/dia (85 vãos / 37,46 km)"
    justificativa: str


@app.post("/api/ordem-batalha/revisar")
def criar_revisao_ordem_batalha(payload: RevisaoOrdemBatalhaInput, db_ctx: Dict[str, Any] = Depends(get_db_context)):
    """Registra uma nova versão auditável da Ordem de Batalha (OB-002, OB-003...) e arquiva a anterior como SUBSTITUÍDA."""
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT MAX(versao) as max_v FROM revisoes_ordem_batalha")
    nova_v = (cur.fetchone()["max_v"] or 1) + 1
    novo_cod = f"OB-{nova_v:03d}"

    cur.execute("UPDATE revisoes_ordem_batalha SET status = 'SUBSTITUIDA'")
    cur.execute("""
        INSERT INTO revisoes_ordem_batalha (
            versao, codigo_ordem, titulo, status, ponto_encontro_torre,
            frente3_ativa, frente3_descricao, equipes_fundacao, equipes_montagem, equipes_lancamento,
            meta_fundacao_str, meta_montagem_str, meta_lancamento_str, justificativa, created_at
        ) VALUES (?, ?, ?, 'VIGENTE', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        nova_v, novo_cod, payload.titulo, payload.ponto_encontro_torre,
        1 if payload.frente3_ativa else 0, payload.frente3_descricao or "",
        payload.equipes_fundacao, payload.equipes_montagem, payload.equipes_lancamento,
        payload.meta_fundacao_str, payload.meta_montagem_str, payload.meta_lancamento_str,
        payload.justificativa, datetime.datetime.now().isoformat()
    ))
    conn.commit()
    conn.close()
    return {"sucesso": True, "versao": nova_v, "codigo_ordem": novo_cod}


@app.post("/api/ordem-batalha/restaurar-ob001")
def restaurar_ordem_batalha_inicial(db_ctx: Dict[str, Any] = Depends(get_db_context)):
    """Restaura a Ordem de Batalha original OB-001 como VIGENTE (limpando revisões de teste posteriores)."""
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM revisoes_ordem_batalha WHERE versao > 1")
    cur.execute("UPDATE revisoes_ordem_batalha SET status = 'VIGENTE' WHERE versao = 1")
    conn.commit()
    conn.close()
    return {"sucesso": True, "codigo_ordem": "OB-001"}


class GovernancaApontamentoInput(BaseModel):
    status_governanca: str  # HOMOLOGADO | RE_VISTORIA_SOLICITADA
    observacao_gestor: Optional[str] = ""


@app.post("/api/campo/apontamento/{apontamento_id}/governanca")
def registrar_governanca_apontamento(apontamento_id: str, payload: GovernancaApontamentoInput, db_ctx: Dict[str, Any] = Depends(get_db_context)):
    """Permite ao Gestor Homologar ou Solicitar Re-vistoria de um formulário enviado pelo fiscal."""
    conn = get_db()
    cur = conn.cursor()
    now_iso = datetime.datetime.now().isoformat()
    cur.execute("SELECT apontamento_id FROM governanca_apontamentos WHERE apontamento_id = ?", (apontamento_id,))
    existe = cur.fetchone()
    if existe:
        cur.execute("""
            UPDATE governanca_apontamentos
            SET status_governanca = ?, observacao_gestor = ?, updated_at = ?
            WHERE apontamento_id = ?
        """, (payload.status_governanca, payload.observacao_gestor or "", now_iso, apontamento_id))
    else:
        cur.execute("""
            INSERT INTO governanca_apontamentos (apontamento_id, status_governanca, observacao_gestor, updated_at)
            VALUES (?, ?, ?, ?)
        """, (apontamento_id, payload.status_governanca, payload.observacao_gestor or "", now_iso))
    conn.commit()
    conn.close()
    return {"sucesso": True, "apontamento_id": apontamento_id, "status_governanca": payload.status_governanca}


@app.get("/api/campo/log-csv")
def exportar_log_fiscalizacao_csv(db_ctx: Dict[str, Any] = Depends(get_db_context)):
    """Exporta o log auditável completo dos envios de campo dos fiscais em formato CSV (compatível com Excel)."""
    import csv
    import io

    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM apontamentos_campo ORDER BY data_hora_sincronizacao DESC")
    rows = [dict(r) for r in cur.fetchall()]
    try:
        cur.execute("SELECT * FROM governanca_apontamentos")
        gov_map = {r["apontamento_id"]: dict(r) for r in cur.fetchall()}
    except Exception:
        gov_map = {}
    conn.close()

    output = io.StringIO()
    writer = csv.writer(output, delimiter=";")
    writer.writerow([
        "Protocolo_Local", "Data_Coleta", "Data_Sincronizacao", "Fiscal",
        "Torre", "Etapa", "Status_Reportado", "Distancia_GPS_m",
        "Conformidade_Geofence_50m", "Torque_lbft", "Profundidade_m",
        "Nivel_Risco_IA", "Categoria_IA", "Status_Governanca_Gestor", "Observacao_Campo"
    ])
    for r in rows:
        chk = {}
        try:
            chk = json.loads(r.get("checklist_json") or "{}")
        except Exception:
            pass
        dist = float(r.get("distancia_torre_metros") or 0.0)
        gov_st = gov_map.get(r["id"], {}).get("status_governanca", "PENDENTE_REVISAO")
        writer.writerow([
            r.get("sqlite_local_id") or r.get("id"),
            r.get("data_hora_coleta") or "",
            r.get("data_hora_sincronizacao") or "",
            r.get("fiscal_nome") or "",
            r.get("codigo_projeto") or "",
            r.get("etapa") or "",
            r.get("status_reportado") or "",
            round(dist, 2),
            "IN_LOCO_OK" if dist <= 50.0 else "REMOTO_BYPASS",
            chk.get("torque_obtido_lbft", ""),
            chk.get("profundidade_m", ""),
            r.get("nivel_risco_ia") or "",
            r.get("categoria_problema_ia") or "",
            gov_st,
            (r.get("observacao_texto") or "").replace("\n", " ")
        ])

    csv_bytes = ("\ufeff" + output.getvalue()).encode("utf-8")
    return Response(
        content=csv_bytes,
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": 'attachment; filename="log_fiscalizacao_lt500kv.csv"'}
    )


# Servir o Frontend (Cockpit do Gestor + App Mobile PWA Offline-First do Fiscal)
@app.get("/")
def serve_index():
    return FileResponse(os.path.join(FRONTEND_DIR, "index.html"))


@app.get("/fiscal")
@app.get("/app")
def serve_fiscal_mobile_pwa():
    return FileResponse(os.path.join(FRONTEND_DIR, "fiscal.html"))


@app.get("/manifest.json")
def serve_pwa_manifest():
    return FileResponse(os.path.join(FRONTEND_DIR, "manifest.json"), media_type="application/manifest+json")


@app.get("/sw.js")
def serve_service_worker():
    return FileResponse(os.path.join(FRONTEND_DIR, "sw.js"), media_type="application/javascript")


@app.get("/icon-192.png")
def serve_icon_192():
    return FileResponse(os.path.join(FRONTEND_DIR, "icon-192.png"), media_type="image/png")


@app.get("/icon-512.png")
def serve_icon_512():
    return FileResponse(os.path.join(FRONTEND_DIR, "icon-512.png"), media_type="image/png")
