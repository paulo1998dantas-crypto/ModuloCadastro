import os
import secrets
import socket
import sys
import base64
import hashlib
import hmac
import json
import math
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, Form, Header, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse, Response
from fastapi.templating import Jinja2Templates
from werkzeug.security import check_password_hash

import bridge_store
import catalogo_regras_xlsx
import excel_bancos
import supabase_store
import supabase_suprimentos
import portal_sso
import cadastro_requests


HOST = os.environ.get("HOST", "127.0.0.1")
PORT = int(os.environ.get("PORT", "8001"))
app = FastAPI(title="Módulo de Cadastro")
SESSION_COOKIE = "cadastro_session"
SESSION_MAX_AGE_SECONDS = 12 * 60 * 60


def _request_workflow_csrf(request: Request) -> str:
    cookie = request.cookies.get(SESSION_COOKIE, "")
    return hmac.new(_session_secret(), ("cadastro-workflow|" + cookie).encode(), hashlib.sha256).hexdigest()


@app.get("/cadastros/solicitacoes", response_class=HTMLResponse)
async def registration_requests_page(request: Request):
    if not _read_session_payload(request):
        return RedirectResponse("/login?next=/cadastros/solicitacoes", status_code=303)
    return templates.TemplateResponse(request=request, name="cadastro_solicitacoes.html", context={
        "request": request, "can_write": _cadastro_write_allowed(request),
        "workflow_csrf": _request_workflow_csrf(request),
    })


@app.get("/api/cadastro/solicitacoes")
async def registration_requests_list(request: Request, q: str = "", status: str = "", page: int = 1):
    if not _read_session_payload(request):
        return JSONResponse({"error": "Sessão encerrada. Entre novamente."}, status_code=401)
    try:
        return cadastro_requests.listing(q, status, page)
    except cadastro_requests.WorkflowError as exc:
        return JSONResponse({"error": str(exc)}, status_code=exc.status)


@app.get("/api/cadastro/solicitacoes/notificacoes")
async def registration_requests_notifications(request: Request):
    if not _read_session_payload(request):
        return JSONResponse({"error": "Sessão encerrada. Entre novamente."}, status_code=401)
    try:
        return cadastro_requests.pending_count()
    except cadastro_requests.WorkflowError as exc:
        return JSONResponse({"error": str(exc)}, status_code=exc.status)


@app.get("/api/cadastro/solicitacoes/{request_id}")
async def registration_request_details(request: Request, request_id: str):
    if not _read_session_payload(request):
        return JSONResponse({"error": "Sessão encerrada. Entre novamente."}, status_code=401)
    try:
        return cadastro_requests.detail(request_id)
    except cadastro_requests.WorkflowError as exc:
        return JSONResponse({"error": str(exc)}, status_code=exc.status)


@app.post("/api/cadastro/solicitacoes/{request_id}/responder")
async def registration_request_response(request: Request, request_id: str):
    if not _cadastro_write_allowed(request):
        return JSONResponse({"error": "Somente ADMIN e ENGENHARIA podem atender solicitações."}, status_code=403)
    token = request.headers.get("X-Cadastro-CSRF", "")
    origin = request.headers.get("origin", "")
    if not _read_session_payload(request) or not token or not hmac.compare_digest(token, _request_workflow_csrf(request)):
        return JSONResponse({"error": "Formulário expirou. Entre novamente e atualize a tela."}, status_code=403)
    if origin and urllib.parse.urlsplit(origin).netloc != request.url.netloc:
        return JSONResponse({"error": "Origem não autorizada."}, status_code=403)
    try:
        data = await request.json()
        if not isinstance(data, dict):
            raise cadastro_requests.WorkflowError("Resposta inválida.")
        return cadastro_requests.respond(request_id, data, _audit_actor(request), _audit_actor_user_id(request))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return JSONResponse({"error": "Resposta inválida."}, status_code=400)
    except cadastro_requests.WorkflowError as exc:
        return JSONResponse({"error": str(exc)}, status_code=exc.status)


def _app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE_DIR = _app_dir()
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", BASE_DIR))


def _template_dir() -> Path:
    candidates = [
        BASE_DIR / "templates",
        BASE_DIR / "_internal" / "templates",
        RESOURCE_DIR / "templates",
        RESOURCE_DIR / "_internal" / "templates",
    ]
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return BASE_DIR / "_internal" / "templates"


templates = Jinja2Templates(directory=str(_template_dir()))


def _resource_file(name: str) -> Path:
    for base in (BASE_DIR, RESOURCE_DIR):
        candidate = base / name
        if candidate.exists():
            return candidate
    return BASE_DIR / name


XLSX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _xlsx_download(content: bytes, filename: str) -> Response:
    return Response(
        content=content,
        media_type=XLSX_MEDIA_TYPE,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


def _login_required() -> bool:
    value = os.environ.get("CADASTRO_REQUIRE_LOGIN")
    if value is not None:
        return value.strip().lower() not in {"0", "false", "nao", "não", "no"}
    return bridge_store.save_via_bridge()


def _persistence_required() -> bool:
    value = os.environ.get("CADASTRO_REQUIRE_PERSISTENCE")
    if value is not None:
        return value.strip().lower() not in {"0", "false", "nao", "não", "no"}
    return bridge_store.save_via_bridge()


def _persistence_ok() -> bool:
    if supabase_store.enabled():
        return True
    return bool(bridge_store.persistence_info().get("persistent"))


PASSWORD_HASH_ALGORITHM = "pbkdf2_sha256"
PASSWORD_HASH_ITERATIONS = 260000


def _env_auth_password() -> str:
    return (
        os.environ.get("CADASTRO_ADMIN_PASSWORD", "").strip()
        or os.environ.get("CADASTRO_BRIDGE_TOKEN", "").strip()
    )


def _shared_auth_enabled() -> bool:
    return os.environ.get("CADASTRO_AUTH_MODE", "").strip().lower() in {
        "shared",
        "supabase_users",
        "estoque",
    }


def _shared_rbac_enabled() -> bool:
    return os.environ.get("CADASTRO_SHARED_RBAC_ENABLED", "").strip().lower() in {
        "1",
        "true",
        "sim",
        "yes",
        "on",
    }


def _shared_auth_configured() -> bool:
    return bool(supabase_store.configured())


def _shared_user_lookup(username: str) -> dict[str, str | int | bool] | None:
    username = excel_bancos.clean_text(username)
    if not username or not _shared_auth_configured():
        return None
    selected_fields = "id,username,password_hash,role,active"
    if _shared_rbac_enabled() or portal_sso.enabled():
        selected_fields += ",auth_version"
    query = urllib.parse.urlencode(
        [
            ("select", selected_fields),
            ("username", f"eq.{username}"),
            ("limit", "1"),
        ]
    )
    url = f"{supabase_store._supabase_url()}/rest/v1/users?{query}"
    request = urllib.request.Request(url, headers=supabase_store._headers(), method="GET")
    try:
        with urllib.request.urlopen(request, timeout=20) as response:
            body = response.read().decode("utf-8")
            rows = json.loads(body) if body else []
            return rows[0] if rows else None
    except Exception:
        return None


def _shared_access_lookup(user_id: int) -> dict[str, object] | None:
    if not user_id or not _shared_auth_configured():
        return None
    url = f"{supabase_store._supabase_url()}/rest/v1/rpc/erp_get_user_access"
    request = urllib.request.Request(
        url,
        data=json.dumps({"p_user_id": int(user_id)}).encode("utf-8"),
        headers={**supabase_store._headers(), "Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=20) as response:
            body = response.read().decode("utf-8")
            value = json.loads(body) if body else {}
            if isinstance(value, list):
                value = value[0] if value else {}
            return value if isinstance(value, dict) and value else None
    except Exception:
        return None


def _cadastro_access_allowed(access: dict[str, object] | None) -> bool:
    if not access or not bool(access.get("active", False)):
        return False
    roles = {str(value).upper() for value in (access.get("roles") or [])}
    permissions = {str(value) for value in (access.get("permissions") or [])}
    return "ADMIN" in roles or "cadastro.access" in permissions


def _cadastro_role_codes(request: Request) -> set[str]:
    cached_roles = getattr(request.state, "cadastro_role_codes", None)
    if cached_roles is not None:
        return set(cached_roles)

    access = getattr(request.state, "erp_access", None)
    if isinstance(access, dict):
        roles = {str(value).strip().upper() for value in (access.get("roles") or [])}
    else:
        session = _read_session_payload(request)
        user = _shared_user_lookup(str(session.get("u") or ""))
        roles = {str(value).strip().upper() for value in ((user or {}).get("roles") or [])}
        role = str((user or {}).get("role") or "").strip().upper()
        if role:
            roles.add("ADMIN" if role == "ADM" else role)
        try:
            user_id = int((user or {}).get("id") or 0)
        except (TypeError, ValueError):
            user_id = 0
        # During the staged cutover, the Cadastro RBAC flag can remain off.
        # Read the shared effective role list so COMERCIAL also works as an
        # additional profile without changing the primary legacy role.
        shared_access = _shared_access_lookup(user_id) if user_id else None
        if shared_access and bool(shared_access.get("active", False)):
            roles.update(
                str(value).strip().upper()
                for value in (shared_access.get("roles") or [])
                if str(value).strip()
            )

    roles.discard("")
    request.state.cadastro_role_codes = roles
    return roles


def _cadastro_is_comercial(request: Request) -> bool:
    roles = _cadastro_role_codes(request)
    # If a user has multiple profiles, ADMIN/ENGENHARIA retain their existing
    # unrestricted maintenance access; COMERCIAL alone stays narrowly scoped.
    return "COMERCIAL" in roles and not ({"ADMIN", "ENGENHARIA"} & roles)


def _commercial_route_allowed(method: str, path: str) -> bool:
    method = str(method or "").upper()
    if method in {"GET", "HEAD"}:
        if path.startswith("/api/cadastro/solicitacoes"):
            return True
        return path in {
            "/cadastros",
            "/cadastros/auditoria",
            "/cadastros/solicitacoes",
            "/cadastros/exportar",
            "/suprimentos",
            "/suprimentos/pessoas/template",
            "/suprimentos/pessoas/exportar",
        }
    return method == "POST" and path in {
        "/suprimentos/pessoas",
        "/suprimentos/pessoas/excluir",
        "/suprimentos/pessoas/upload",
    }


def _cadastro_write_allowed(request: Request) -> bool:
    """Whether the signed-in profile may alter shared master data.

    ``cadastro.access`` grants consultation only. PCP may consult SKU, B.O.M.
    and supplier data while planning, but master-data maintenance remains with
    Engenharia and ADMIN.
    """
    access = getattr(request.state, "erp_access", None)
    if isinstance(access, dict):
        if not bool(access.get("active", False)):
            return False
        roles = {str(value).upper() for value in (access.get("roles") or [])}
        return bool({"ADMIN", "ENGENHARIA"} & roles)

    # Compatibility for the legacy shared-login bridge during the RBAC cutover.
    session = _read_session_payload(request)
    user = _shared_user_lookup(str(session.get("u") or ""))
    role = str((user or {}).get("role") or "").strip().upper()
    if role == "ADM":
        role = "ADMIN"
    return role in {"ADMIN", "ENGENHARIA"}


def _cadastro_delete_allowed(request: Request) -> bool:
    """Hard deletion is deliberately restricted to the ADMIN profile.

    Cadastro access also includes Engenharia, but catalog deletion affects the
    shared SKU master used by Estoque, Suprimentos and production. Therefore
    this action must never be inferred from the broader cadastro.access grant.
    """
    access = getattr(request.state, "erp_access", None)
    if isinstance(access, dict):
        if not bool(access.get("active", False)):
            return False
        roles = {str(value).upper() for value in (access.get("roles") or [])}
        return "ADMIN" in roles

    # Compatibility path while a deployment still uses the historical shared
    # login bridge without the RBAC RPC enabled.
    session = _read_session_payload(request)
    user = _shared_user_lookup(str(session.get("u") or ""))
    if not user or not bool(user.get("active", False)):
        return False
    role = str(user.get("role") or "").strip().upper()
    return role in {"ADMIN", "ADM"}


def _legacy_cadastro_access_allowed(user: dict[str, object] | None) -> bool:
    """Restrict the pre-RBAC bridge to its historical privileged profiles."""
    if not user or not bool(user.get("active", False)):
        return False
    role = str(user.get("role") or "").strip().upper()
    if role == "ADM":
        role = "ADMIN"
    allowed_roles = {"ADMIN", "ENGENHARIA", "PCP", "COMERCIAL"}
    if role in allowed_roles:
        return True
    try:
        user_id = int(user.get("id") or 0)
    except (TypeError, ValueError):
        user_id = 0
    access = _shared_access_lookup(user_id) if user_id else None
    roles = {str(value).strip().upper() for value in ((access or {}).get("roles") or [])}
    return bool(access and access.get("active") and roles & allowed_roles)


def _shared_rbac_schema_status() -> dict[str, object]:
    if not _shared_rbac_enabled():
        return {"enabled": False, "ready": False}
    if not _shared_auth_configured():
        return {"enabled": True, "ready": False}
    try:
        users_query = urllib.parse.urlencode(
            [("select", "auth_version"), ("limit", "1")]
        )
        users_request = urllib.request.Request(
            f"{supabase_store._supabase_url()}/rest/v1/users?{users_query}",
            headers=supabase_store._headers(),
            method="GET",
        )
        with urllib.request.urlopen(users_request, timeout=20) as response:
            response.read()

        rpc_request = urllib.request.Request(
            f"{supabase_store._supabase_url()}/rest/v1/rpc/erp_get_user_access",
            data=json.dumps({"p_user_id": 0}).encode("utf-8"),
            headers={**supabase_store._headers(), "Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(rpc_request, timeout=20) as response:
            response.read()
    except Exception:
        return {"enabled": True, "ready": False}
    return {"enabled": True, "ready": True}


def _authenticate_shared_user(username: str, password: str) -> dict[str, object] | None:
    user = _shared_user_lookup(username)
    if not user or not bool(user.get("active", True)):
        return None
    password_hash = str(user.get("password_hash") or "")
    if not password_hash:
        return None
    try:
        if not check_password_hash(password_hash, password):
            return None
    except Exception:
        return None
    if _shared_rbac_enabled():
        access = _shared_access_lookup(int(user.get("id") or 0))
        if not _cadastro_access_allowed(access):
            return None
        return {
            **user,
            "auth_version": int(access.get("auth_version") or 1),
            "roles": access.get("roles") or [],
            "permissions": access.get("permissions") or [],
        }
    return user if _legacy_cadastro_access_allowed(user) else None


def _verify_shared_login(username: str, password: str) -> bool:
    return bool(_authenticate_shared_user(username, password))


def _hash_password(password: str) -> str:
    salt = secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt,
        PASSWORD_HASH_ITERATIONS,
    )
    return "$".join(
        [
            PASSWORD_HASH_ALGORITHM,
            str(PASSWORD_HASH_ITERATIONS),
            _b64encode(salt),
            _b64encode(digest),
        ]
    )


def _verify_password_hash(password_hash: str, password: str) -> bool:
    try:
        algorithm, iterations_text, salt_text, digest_text = password_hash.split("$", 3)
        if algorithm != PASSWORD_HASH_ALGORITHM:
            return False
        expected = _b64decode(digest_text)
        digest = hashlib.pbkdf2_hmac(
            "sha256",
            password.encode("utf-8"),
            _b64decode(salt_text),
            int(iterations_text),
        )
    except Exception:
        return False
    return hmac.compare_digest(digest, expected)


def _auth_record() -> dict[str, str | bool]:
    if _shared_auth_enabled():
        return {
            "username": "",
            "source": "shared",
            "configured": _shared_auth_configured(),
            "updated_at": "",
        }
    stored = bridge_store.auth_config()
    if stored.get("username") and stored.get("password_hash"):
        return {
            "username": stored["username"],
            "password_hash": stored["password_hash"],
            "source": "store",
            "configured": True,
            "updated_at": stored.get("updated_at", ""),
        }
    env_password = _env_auth_password()
    return {
        "username": os.environ.get("CADASTRO_ADMIN_USER", "admin").strip() or "admin",
        "password": env_password,
        "source": "environment" if env_password else "missing",
        "configured": bool(env_password),
        "updated_at": "",
    }


def _auth_user() -> str:
    return str(_auth_record().get("username") or "")


def _auth_configured() -> bool:
    return bool(_auth_record().get("configured"))


def _verify_login(username: str, password: str) -> bool:
    if _shared_auth_enabled():
        return _verify_shared_login(username, password)
    record = _auth_record()
    if username != str(record.get("username") or ""):
        return False
    password_hash = str(record.get("password_hash") or "")
    if password_hash:
        return _verify_password_hash(password_hash, password)
    expected_password = str(record.get("password") or "")
    return bool(expected_password) and hmac.compare_digest(password, expected_password)


def _login_context(username: str, password: str) -> dict[str, object] | None:
    if _shared_auth_enabled():
        user = _authenticate_shared_user(username, password)
        if not user:
            return None
        return {
            "username": str(user.get("username") or username),
            "user_id": int(user.get("id") or 0),
            "auth_version": int(user.get("auth_version") or 1),
        }
    if not _verify_login(username, password):
        return None
    return {"username": username, "user_id": 0, "auth_version": 0}


def _auth_status() -> dict[str, str | bool]:
    record = _auth_record()
    source = str(record.get("source") or "missing")
    labels = {
        "store": "Arquivo persistente do app",
        "environment": "Variável de ambiente do servidor",
        "shared": "Tabela users compartilhada do ModuloEstoque",
        "missing": "Não configurado",
    }
    return {
        "username": str(record.get("username") or ""),
        "configured": bool(record.get("configured")),
        "source": source,
        "source_label": labels.get(source, source),
        "updated_at": str(record.get("updated_at") or ""),
        "editable": not _shared_auth_enabled(),
    }


def _save_admin_credentials(username: str, password: str, password_confirm: str) -> dict[str, str]:
    username = excel_bancos.clean_text(username)
    password = password.strip()
    password_confirm = password_confirm.strip()
    if not username:
        raise ValueError("Informe o usuário administrador.")
    if len(password) < 6:
        raise ValueError("A senha precisa ter pelo menos 6 caracteres.")
    if password != password_confirm:
        raise ValueError("A confirmação da senha não confere.")
    return bridge_store.save_auth_config(username, _hash_password(password))


def _session_secret() -> bytes:
    secret = (
        os.environ.get("CADASTRO_SESSION_SECRET", "").strip()
        or os.environ.get("CADASTRO_BRIDGE_TOKEN", "").strip()
        or "dev-local-session-secret"
    )
    return secret.encode("utf-8")


def _b64encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).decode("ascii").rstrip("=")


def _b64decode(data: str) -> bytes:
    padding = "=" * (-len(data) % 4)
    return base64.urlsafe_b64decode((data + padding).encode("ascii"))


def _sign_session(payload: str) -> str:
    return hmac.new(_session_secret(), payload.encode("utf-8"), hashlib.sha256).hexdigest()


def _make_session(username: str, user_id: int = 0, auth_version: int = 0) -> str:
    payload = {
        "u": username,
        "uid": int(user_id or 0),
        "av": int(auth_version or 0),
        "exp": int(time.time()) + SESSION_MAX_AGE_SECONDS,
    }
    encoded = _b64encode(json.dumps(payload, separators=(",", ":")).encode("utf-8"))
    return f"{encoded}.{_sign_session(encoded)}"


def _read_session_payload(request: Request) -> dict[str, object]:
    raw = request.cookies.get(SESSION_COOKIE, "")
    if "." not in raw:
        return {}
    encoded, signature = raw.rsplit(".", 1)
    if not hmac.compare_digest(_sign_session(encoded), signature):
        return {}
    try:
        payload = json.loads(_b64decode(encoded).decode("utf-8"))
    except Exception:
        return {}
    if int(payload.get("exp") or 0) < int(time.time()):
        return {}
    return payload if isinstance(payload, dict) else {}


def _read_session(request: Request) -> str:
    return str(_read_session_payload(request).get("u") or "")


def _audit_actor(request: Request) -> str:
    """Identify the signed-in operator for catalog audit events."""
    access = getattr(getattr(request, "state", None), "erp_access", None)
    if isinstance(access, dict):
        username = excel_bancos.clean_text(access.get("username"))
        if username:
            return username
    try:
        return _read_session(request) or "sistema:cadastro"
    except AttributeError:
        return "sistema:cadastro"


def _audit_actor_user_id(request: Request) -> int | None:
    """Return the shared-login user id when the request has one."""
    access = getattr(getattr(request, "state", None), "erp_access", None)
    candidate = access.get("user_id") if isinstance(access, dict) else None
    if candidate in (None, ""):
        try:
            candidate = _read_session_payload(request).get("uid")
        except AttributeError:
            candidate = None
    try:
        value = int(candidate or 0)
    except (TypeError, ValueError):
        return None
    return value if value > 0 else None


def _safe_next_path(value: str, default: str = "/cadastro/bancos") -> str:
    candidate = str(value or "").strip()
    parsed = urllib.parse.urlsplit(candidate)
    if (
        not candidate.startswith("/")
        or candidate.startswith("//")
        or parsed.scheme
        or parsed.netloc
    ):
        return default
    return candidate


def _is_public_path(path: str) -> bool:
    return (
        path in {"/login", "/logout", "/healthz", "/favicon.ico", "/_sso/consume"}
        or (path.startswith("/admin/setup") and not _shared_auth_enabled() and not _auth_configured())
        or path.startswith("/api/ponte/")
    )


@app.middleware("http")
async def require_login_middleware(request: Request, call_next):
    if not _login_required() or _is_public_path(request.url.path):
        return await call_next(request)
    session_payload = _read_session_payload(request)
    if session_payload:
        if _shared_auth_enabled() and _shared_rbac_enabled():
            access = _shared_access_lookup(int(session_payload.get("uid") or 0))
            access_is_current = (
                _cadastro_access_allowed(access)
                and int(access.get("auth_version") or 0)
                == int(session_payload.get("av") or 0)
                and str(access.get("username") or "").casefold()
                == str(session_payload.get("u") or "").casefold()
            )
            if not access_is_current:
                if request.url.path.startswith("/api/"):
                    return JSONResponse(
                        {"ok": False, "error": "Sessao revogada ou acesso nao autorizado."},
                        status_code=401,
                    )
                if portal_sso.enabled():
                    target = _safe_next_path(
                        request.url.path + (f"?{request.url.query}" if request.url.query else ""),
                        "/cadastro/bancos",
                    )
                    response = RedirectResponse(
                        url=portal_sso.portal_login_url("CADASTRO", target), status_code=303
                    )
                else:
                    response = RedirectResponse(
                        url=f"/login?erro={quote('Sessao revogada ou acesso nao autorizado.')}",
                        status_code=303,
                    )
                response.delete_cookie(SESSION_COOKIE)
                return response
            request.state.erp_access = access
        request.state.cadastro_can_write = _cadastro_write_allowed(request)
        request.state.cadastro_read_only = not request.state.cadastro_can_write
        request.state.cadastro_is_comercial = _cadastro_is_comercial(request)
        if request.state.cadastro_is_comercial and not _commercial_route_allowed(
            request.method, request.url.path
        ):
            if request.method.upper() in {"GET", "HEAD"}:
                return RedirectResponse(
                    url="/cadastros?erro="
                    + quote("Perfil COMERCIAL possui acesso limitado à consulta de cadastros e à gestão de pessoas."),
                    status_code=303,
                )
            return HTMLResponse(
                "Perfil COMERCIAL não possui acesso a esta operação.", status_code=403
            )
        if (
            request.state.cadastro_read_only
            and not request.state.cadastro_is_comercial
            and request.method.upper() == "GET"
        ):
            maintenance_paths = (
                "/cadastro/bancos",
                "/opcoes",
                "/layouts",
                "/suprimentos",
                "/admin",
                "/planilha",
                "/ponte",
            )
            is_registration_edit = (
                request.url.path.startswith("/cadastros/")
                and request.url.path.endswith("/editar")
            )
            if request.url.path in maintenance_paths or is_registration_edit:
                return RedirectResponse(
                    url="/cadastros?erro="
                    + quote("Perfil PCP possui acesso somente para consulta no Módulo Cadastro."),
                    status_code=303,
                )
        if (
            request.method.upper() in {"POST", "PUT", "PATCH", "DELETE"}
            and not request.state.cadastro_can_write
            and not (
                request.state.cadastro_is_comercial
                and _commercial_route_allowed(request.method, request.url.path)
            )
            and not request.url.path.startswith("/api/ponte/")
        ):
            message = (
                "Perfil COMERCIAL não possui acesso a esta operação."
                if request.state.cadastro_is_comercial
                else "Perfil PCP possui acesso somente para consulta no Módulo Cadastro."
            )
            if request.url.path.startswith("/api/"):
                return JSONResponse({"ok": False, "error": message}, status_code=403)
            return HTMLResponse(message, status_code=403)
        if (
            bridge_store.save_via_bridge()
            and _persistence_required()
            and request.method.upper() in {"POST", "PUT", "PATCH", "DELETE"}
            and request.url.path not in {"/login", "/logout"}
            and not request.url.path.startswith("/api/ponte/")
            and not _persistence_ok()
        ):
            message = "Persistência do Render não está ativa. Configure o Persistent Disk antes de salvar alterações."
            if request.url.path.startswith("/api/"):
                return JSONResponse({"ok": False, "error": message}, status_code=503)
            return HTMLResponse(message, status_code=503)
        return await call_next(request)
    if request.url.path.startswith("/api/"):
        return JSONResponse({"ok": False, "error": "Login obrigatório."}, status_code=401)
    next_url = _safe_next_path(
        request.url.path + (f"?{request.url.query}" if request.url.query else ""),
        "/cadastro/bancos",
    )
    if portal_sso.enabled():
        return RedirectResponse(url=portal_sso.portal_login_url("CADASTRO", next_url), status_code=303)
    return RedirectResponse(url=f"/login?next={next_url}", status_code=303)


def port_is_in_use() -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(0.2)
        return sock.connect_ex((HOST, PORT)) == 0


def _enrich_fields(fields, form_data=None):
    normalized = form_data or {}
    enriched = []
    for field in fields:
        selected_values = normalized.get(field["key"], [])
        selected_value = selected_values[0] if selected_values else ""
        enriched.append(
            {
                **field,
                "selected_values": selected_values,
                "selected_value": selected_value,
            }
        )
    return enriched


def _normalize_form_data(fields, form_data):
    values = {}
    for field in fields:
        selected = excel_bancos._serialize_field_values(field, form_data)
        values[field["key"]] = selected
    return values


def _form_first_value(form_data, key: str) -> str:
    if not form_data:
        return ""
    if isinstance(form_data, dict):
        value = form_data.get(key)
        if isinstance(value, list):
            return excel_bancos.clean_text(value[0] if value else "")
        return excel_bancos.clean_text(value)
    if hasattr(form_data, "getlist"):
        values = form_data.getlist(key)
        if values:
            return excel_bancos.clean_text(values[0])
    if hasattr(form_data, "get"):
        return excel_bancos.clean_text(form_data.get(key))
    return ""


def _sync_active_workbook(category_key: str) -> None:
    return None


def _supabase_mode() -> bool:
    return supabase_store.enabled()


def _workbook_display_path() -> str:
    if _supabase_mode():
        return supabase_store.display_target()
    if bridge_store.save_via_bridge():
        return "Modo online: cadastros serão gravados pela Ponte Local"
    return excel_bancos.template_path()


def _online_draft_payload(category_key: str, draft_payload: str, draft_id: str = "") -> dict:
    category = excel_bancos.selected_category(category_key)
    fields = excel_bancos.get_banco_fields(category["key"])
    groups = excel_bancos._draft_payload_groups(draft_payload)
    if not groups:
        raise ValueError("Rascunho vazio.")
    descriptions = excel_bancos.build_descriptions(fields, groups, category["key"])
    return bridge_store.save_draft(
        category["key"],
        category["label"],
        category.get("sheet_name") or category["label"],
        descriptions.get("primaria") or "",
        {"category": category["key"], "groups": groups},
        draft_id,
    )


def _render_cadastro_page(
    request: Request,
    categoria: str = "",
    sucesso: str = "",
    erro: str = "",
    form_data=None,
    draft_id: str = "",
    copy_source: dict | None = None,
    initial_groups: dict[str, list[str]] | None = None,
):
    active_draft = None
    online_mode = bridge_store.save_via_bridge()
    supabase_mode = _supabase_mode()
    if draft_id and form_data is None and supabase_mode:
        active_draft = supabase_store.get_draft(draft_id)
        if active_draft:
            categoria = active_draft["category_key"]
            form_data = active_draft["groups"]
    elif draft_id and form_data is None and online_mode:
        active_draft = bridge_store.get_draft(draft_id)
        if active_draft:
            categoria = active_draft["category_key"]
            form_data = active_draft["groups"]
    elif draft_id and form_data is None:
        active_draft = excel_bancos.get_registration_draft(draft_id)
        if active_draft:
            categoria = active_draft["category_key"]
            form_data = active_draft["groups"]
    elif draft_id and form_data is not None:
        groups = {}
        if hasattr(form_data, "multi_items"):
            for key, value in form_data.multi_items():
                groups.setdefault(excel_bancos.clean_text(key), []).append(excel_bancos.clean_text(value))
        active_draft = {"draft_id": draft_id, "groups": groups}
    selected_category = excel_bancos.selected_category(categoria)
    fields = excel_bancos.get_banco_fields(selected_category["key"])
    normalized_form = _normalize_form_data(fields, form_data) if form_data is not None else {}
    return templates.TemplateResponse(
        request=request,
        name="cadastro_bancos.html",
        context={
            "request": request,
            "categories": excel_bancos.list_categories(),
            "selected_category": selected_category,
            "fields": _enrich_fields(fields, normalized_form),
            "ordered_fields": _enrich_fields(
                excel_bancos.get_banco_fields_for_display(selected_category["key"]),
                normalized_form,
            ),
            "conditional_rules": excel_bancos.get_conditional_rules_for_form(selected_category["key"]),
            "workbook_path": _workbook_display_path(),
            "save_via_bridge": online_mode,
            "supabase_mode": supabase_mode,
            "pn_groups": excel_bancos.list_pn_groups(),
            "selected_group_code": excel_bancos._pn_group_code(
                _form_first_value(form_data, excel_bancos.PN_GROUP_FORM_KEY)
            ),
            "unit_options": supabase_store.unidade_options(),
            "selected_unit": supabase_store.normalize_unit(_form_first_value(form_data, "unidade")),
            "selected_bom_option": _form_first_value(form_data, excel_bancos.BOM_FORM_KEY),
            "sucesso": sucesso,
            "erro": erro,
            "form_data": normalized_form,
            "copy_source": copy_source,
            "initial_groups": initial_groups or {},
            "drafts": (
                supabase_store.list_drafts()
                if supabase_mode
                else bridge_store.list_drafts()
                if online_mode
                else excel_bancos.list_registration_drafts()
            ),
            "active_draft": active_draft or ({"draft_id": draft_id} if draft_id else None),
            "active_page": "cadastro",
        },
    )


def _render_opcoes_page(request: Request, categoria: str = "", sucesso: str = "", erro: str = ""):
    selected_category = excel_bancos.selected_category(categoria)
    return templates.TemplateResponse(
        request=request,
        name="opcoes.html",
        context={
            "request": request,
            "categories": excel_bancos.list_categories(),
            "selected_category": selected_category,
            "fields": excel_bancos.get_banco_fields(selected_category["key"]),
            "ordered_fields": excel_bancos.get_banco_fields_for_display(selected_category["key"]),
            "conditional_rules": excel_bancos.get_conditional_rules(selected_category["key"]),
            "pn_groups": excel_bancos.list_pn_groups(),
            "workbook_path": _workbook_display_path(),
            "save_via_bridge": bridge_store.save_via_bridge(),
            "supabase_mode": _supabase_mode(),
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "opcoes",
        },
    )


def _render_layouts_page(request: Request, sucesso: str = "", erro: str = ""):
    """Biblioteca privada de layouts PDF usados na emissão de O.S."""
    layouts = []
    if not _supabase_mode():
        erro = erro or "A Gestão de Layout requer o modo Supabase ativo."
    else:
        try:
            layouts = supabase_store.list_layouts()
        except Exception as exc:
            erro = erro or str(exc)
    return templates.TemplateResponse(
        request=request,
        name="layouts.html",
        context={
            "request": request,
            "layouts": layouts,
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "layouts",
        },
    )


@app.get("/", response_class=HTMLResponse)
async def home():
    if _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    return RedirectResponse(url="/cadastro/bancos", status_code=303)


@app.get("/layouts", response_class=HTMLResponse)
async def layouts_page(request: Request, sucesso: str = "", erro: str = ""):
    return _render_layouts_page(request, sucesso=sucesso, erro=erro)


@app.post("/layouts/{layout_id}/renomear")
async def rename_layout(layout_id: str, nome_exibicao: str = Form(...)):
    try:
        if not _supabase_mode():
            raise ValueError("A Gestão de Layout requer o modo Supabase ativo.")
        supabase_store.rename_layout(layout_id, nome_exibicao)
        return RedirectResponse(
            url=f"/layouts?sucesso={quote('Nome do layout atualizado.')}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(url=f"/layouts?erro={quote(str(exc))}", status_code=303)


@app.get("/layouts/{layout_id}/visualizar")
async def view_layout(layout_id: str):
    try:
        if not _supabase_mode():
            raise ValueError("A Gestão de Layout requer o modo Supabase ativo.")
        content, layout = supabase_store.download_layout(layout_id)
        filename = str(layout.get("nome_exibicao") or layout.get("nome_original") or "layout.pdf")
        return Response(
            content=content,
            media_type=str(layout.get("mime_type") or "application/pdf"),
            headers={
                "Content-Disposition": f"inline; filename*=UTF-8''{quote(filename)}",
                "Cache-Control": "private, no-store",
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.get("/login", response_class=HTMLResponse)
async def login_page(request: Request, next: str = "/cadastro/bancos", erro: str = "", sucesso: str = ""):
    if portal_sso.enabled():
        return RedirectResponse(
            url=portal_sso.portal_login_url("CADASTRO", _safe_next_path(next)), status_code=303
        )
    auth_status = _auth_status()
    return templates.TemplateResponse(
        request=request,
        name="login.html",
        context={
            "request": request,
            "erro": erro,
            "sucesso": sucesso,
            "next_url": _safe_next_path(next),
            "username": auth_status["username"],
            "auth_configured": auth_status["configured"],
            "setup_available": (not auth_status["configured"]) and (not _shared_auth_enabled()),
        },
    )


@app.post("/login")
async def login_post(
    request: Request,
    username: str = Form(...),
    password: str = Form(...),
    next_url: str = Form("/cadastro/bancos"),
):
    if portal_sso.enabled():
        return RedirectResponse(
            url=portal_sso.portal_login_url("CADASTRO", _safe_next_path(next_url)), status_code=303
        )
    auth_is_configured = _auth_configured()
    if not auth_is_configured:
        if _shared_auth_enabled():
            return RedirectResponse(url=f"/login?erro={quote('Login compartilhado não configurado.')}", status_code=303)
        return RedirectResponse(url="/admin/setup", status_code=303)
    context = _login_context(username, password)
    if not context:
        return RedirectResponse(url=f"/login?erro={quote('Usuário ou senha inválidos.')}", status_code=303)
    response = RedirectResponse(url=_safe_next_path(next_url), status_code=303)
    response.set_cookie(
        SESSION_COOKIE,
        _make_session(
            str(context["username"]),
            int(context["user_id"]),
            int(context["auth_version"]),
        ),
        max_age=SESSION_MAX_AGE_SECONDS,
        httponly=True,
        secure=request.url.scheme == "https",
        samesite="lax",
    )
    return response


@app.get("/_sso/consume")
async def portal_sso_consume(ticket: str, request: Request):
    """Exchange the Portal assertion for Cadastros' isolated session cookie."""
    if not portal_sso.enabled():
        return HTMLResponse("SSO central desativado.", status_code=404)
    if not _shared_auth_enabled():
        return HTMLResponse("Cadastros precisa usar autenticação compartilhada para o login central.", status_code=503)
    try:
        claims = portal_sso.consume_ticket(ticket, "CADASTRO")
        user = _shared_user_lookup(claims["username"])
        if (
            not user
            or int(user.get("id") or 0) != claims["uid"]
            or not bool(user.get("active", False))
            or int(user.get("auth_version") or 1) != claims["auth_version"]
        ):
            raise ValueError("Usuário sem sessão válida para este módulo.")
        if _shared_rbac_enabled():
            access = _shared_access_lookup(claims["uid"])
            if not _cadastro_access_allowed(access):
                return HTMLResponse("Este usuário não possui acesso a Cadastros.", status_code=403)
        elif not _legacy_cadastro_access_allowed(user):
            return HTMLResponse("Este usuário não possui acesso a Cadastros.", status_code=403)
        response = RedirectResponse(
            url=portal_sso.normalize_next(claims.get("next"), "/cadastro/bancos"),
            status_code=303,
        )
        response.set_cookie(
            SESSION_COOKIE,
            _make_session(claims["username"], claims["uid"], claims["auth_version"]),
            max_age=SESSION_MAX_AGE_SECONDS,
            httponly=True,
            secure=request.url.scheme == "https",
            samesite="lax",
        )
        response.headers["Cache-Control"] = "no-store"
        response.headers["Referrer-Policy"] = "no-referrer"
        return response
    except ValueError:
        return HTMLResponse("Não foi possível validar o acesso centralizado.", status_code=401)


@app.get("/logout")
async def logout():
    response = RedirectResponse(
        url=portal_sso.portal_logout_url() if portal_sso.enabled() else "/login",
        status_code=303,
    )
    response.delete_cookie(SESSION_COOKIE)
    return response


@app.get("/admin/setup", response_class=HTMLResponse)
async def admin_setup_page(request: Request, erro: str = ""):
    if _shared_auth_enabled():
        return RedirectResponse(url="/cadastros", status_code=303)
    if _auth_configured():
        return RedirectResponse(url="/admin", status_code=303)
    return templates.TemplateResponse(
        request=request,
        name="admin_setup.html",
        context={
            "request": request,
            "erro": erro,
            "username": _auth_user(),
        },
    )


@app.post("/admin/setup")
async def admin_setup_post(
    request: Request,
    username: str = Form(...),
    password: str = Form(...),
    password_confirm: str = Form(...),
):
    if _shared_auth_enabled():
        return RedirectResponse(url="/cadastros", status_code=303)
    if _auth_configured():
        return RedirectResponse(url="/admin", status_code=303)
    try:
        _save_admin_credentials(username, password, password_confirm)
        response = RedirectResponse(
            url=f"/login?sucesso={quote('Administrador configurado. Entre com a nova senha.')}",
            status_code=303,
        )
        response.delete_cookie(SESSION_COOKIE)
        return response
    except Exception as exc:
        return RedirectResponse(url=f"/admin/setup?erro={quote(str(exc))}", status_code=303)


@app.get("/admin", response_class=HTMLResponse)
async def admin_page(request: Request, sucesso: str = "", erro: str = ""):
    if _shared_auth_enabled():
        return RedirectResponse(url="/cadastros", status_code=303)
    return templates.TemplateResponse(
        request=request,
        name="admin.html",
        context={
            "request": request,
            "auth_status": _auth_status(),
            "save_via_bridge": bridge_store.save_via_bridge(),
            "bridge_status": bridge_store.status(limit=5),
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "admin",
        },
    )


@app.post("/admin/credenciais")
async def admin_credentials_post(
    username: str = Form(...),
    password: str = Form(...),
    password_confirm: str = Form(...),
):
    if _shared_auth_enabled():
        return RedirectResponse(url="/cadastros", status_code=303)
    try:
        _save_admin_credentials(username, password, password_confirm)
        response = RedirectResponse(
            url=f"/admin?sucesso={quote('Credenciais do administrador atualizadas. Entre novamente com a nova senha.')}",
            status_code=303,
        )
        response.delete_cookie(SESSION_COOKIE)
        return response
    except Exception as exc:
        return RedirectResponse(url=f"/admin?erro={quote(str(exc))}", status_code=303)


@app.get("/suprimentos", response_class=HTMLResponse)
async def suprimentos_page(
    request: Request,
    sucesso: str = "",
    erro: str = "",
    editar_pessoa: int = 0,
    editar_regra: str = "",
    editar_relacao: str = "",
):
    pessoa_edicao = {}
    regra_edicao = {}
    relacao_edicao = {}
    is_comercial = bool(getattr(request.state, "cadastro_is_comercial", False))
    try:
        pessoas = supabase_suprimentos.listar_pessoas()
        if editar_pessoa:
            pessoa_edicao = supabase_suprimentos.obter_pessoa(editar_pessoa) or {}
            if not pessoa_edicao:
                erro = erro or "Pessoa nao encontrada para edicao."
        if is_comercial:
            processos, regras, relacoes = {}, [], {}
        else:
            processos = supabase_suprimentos.listar_processos()
            regras = supabase_suprimentos.listar_regras()
            relacoes = supabase_suprimentos.listar_relacoes()
            if editar_regra:
                regra_edicao = next((regra for regra in regras if regra["id"] == editar_regra), {})
                if not regra_edicao:
                    erro = erro or "Regra não encontrada para edição."
            if editar_relacao:
                relacao_edicao = {
                    "item_codigo": editar_relacao,
                    "processos": relacoes.get(editar_relacao, []),
                }
                if not relacao_edicao["processos"]:
                    relacao_edicao = {}
                    erro = erro or "Relação não encontrada para edição."
    except Exception as exc:
        pessoas, processos, regras, relacoes = [], {}, [], {}
        erro = erro or str(exc)
    return templates.TemplateResponse(
        request=request,
        name="suprimentos.html",
        context={
            "request": request,
            "pessoas": pessoas,
            "pessoa_edicao": pessoa_edicao,
            "regra_edicao": regra_edicao,
            "relacao_edicao": relacao_edicao,
            "pessoa_criador": (
                supabase_suprimentos.identificador_cadastro(pessoa_edicao)
                if pessoa_edicao.get("id")
                else _audit_actor(request)
            ),
            "data_registro_atual": supabase_suprimentos.data_registro_atual(),
            "processos": processos,
            "regras": regras,
            "relacoes": relacoes,
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "suprimentos",
            "is_comercial": is_comercial,
            "can_manage_people": is_comercial or _cadastro_write_allowed(request),
        },
    )


def _cadastro_people_manage_allowed(request: Request) -> bool:
    return _cadastro_write_allowed(request) or _cadastro_is_comercial(request)


@app.post("/suprimentos/pessoas")
async def suprimentos_pessoas_post(request: Request):
    if not _cadastro_people_manage_allowed(request):
        return HTMLResponse("Sem permissão para manter cadastros de pessoas.", status_code=403)
    try:
        form = await request.form()
        campos = (
            "nome_fantasia", "razao_social", "cnpj_cpf", "rg", "ie",
            "logradouro", "logradouro_numero", "complemento", "bairro", "cidade",
            "pais", "cep", "uf", "telefone", "whatsapp", "celular", "email",
            "site", "vendedor_padrao", "tabela_preco", "observacoes",
            "data_nascimento_fundacao",
        )
        pessoa = {campo: str(form.get(campo, "") or "").strip() for campo in campos}
        for campo in ("pessoa_fisica", "cliente", "fornecedor", "colaborador", "transportadora"):
            pessoa[campo] = bool(form.get(campo))
        pessoa_id = int(str(form.get("pessoa_id", "0") or "0"))
        actor = _audit_actor(request)
        actor_user_id = _audit_actor_user_id(request)
        if pessoa_id:
            count = supabase_suprimentos.atualizar_pessoa(
                pessoa_id, pessoa, actor=actor, actor_user_id=actor_user_id
            )
            mensagem = f"{count} pessoa(s) atualizada(s)."
        else:
            count = supabase_suprimentos.salvar_pessoas(
                [pessoa], actor=actor, actor_user_id=actor_user_id
            )
            mensagem = f"{count} pessoa(s) salva(s)."
        return RedirectResponse(url=f"/suprimentos?sucesso={quote(mensagem)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.post("/suprimentos/pessoas/excluir")
async def suprimentos_pessoas_excluir(request: Request):
    if not _cadastro_people_manage_allowed(request):
        return HTMLResponse("Sem permissão para excluir cadastros de pessoas.", status_code=403)
    try:
        form = await request.form()
        pessoa_id = int(str(form.get("pessoa_id", "0") or "0"))
        count = supabase_suprimentos.excluir_pessoa(
            pessoa_id,
            actor=_audit_actor(request),
            actor_user_id=_audit_actor_user_id(request),
        )
        mensagem = f"{count} pessoa(s) excluída(s)." if count else "Pessoa não encontrada."
        return RedirectResponse(url=f"/suprimentos?sucesso={quote(mensagem)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.post("/suprimentos/pessoas/upload")
async def suprimentos_pessoas_upload(request: Request, arquivo_pessoas: UploadFile = File(...)):
    if not _cadastro_people_manage_allowed(request):
        return HTMLResponse("Sem permissão para importar cadastros de pessoas.", status_code=403)
    try:
        count = supabase_suprimentos.importar_pessoas_xlsx(
            await arquivo_pessoas.read(),
            actor=_audit_actor(request),
            actor_user_id=_audit_actor_user_id(request),
        )
        return RedirectResponse(url=f"/suprimentos?sucesso={quote(f'{count} pessoa(s) importada(s).')}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.get("/suprimentos/pessoas/template")
async def suprimentos_pessoas_template():
    return _xlsx_download(supabase_suprimentos.template_pessoas_xlsx(), "template_pessoas.xlsx")


@app.get("/suprimentos/pessoas/exportar")
async def suprimentos_pessoas_exportar(q: str = ""):
    return _xlsx_download(
        supabase_suprimentos.export_pessoas_xlsx(q), "pessoas_cadastradas.xlsx"
    )


@app.post("/suprimentos/processos/upload")
async def suprimentos_processos_upload(arquivo_processos: list[UploadFile] = File(...)):
    try:
        total = 0
        for arquivo in arquivo_processos:
            total += supabase_suprimentos.importar_processos_xlsx(
                await arquivo.read(),
                arquivo.filename or "",
            )
        return RedirectResponse(url=f"/suprimentos?sucesso={quote(f'{total} processo(s)/atividade(s) importado(s).')}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.get("/suprimentos/processos/template")
async def suprimentos_processos_template():
    return _xlsx_download(supabase_suprimentos.template_processos_xlsx(), "template_processos.xlsx")


@app.post("/suprimentos/regras")
async def suprimentos_regras_post(
    gatilho: str = Form(...),
    opcoes: str = Form(...),
    quantidade: str = Form("1"),
    quantidade_editavel: str = Form(""),
):
    try:
        regras = supabase_suprimentos.listar_regras()
        next_id = max([int("".join(ch for ch in regra["id"] if ch.isdigit()) or 0) for regra in regras] or [0]) + 1
        regras.append(
            {
                "id": f"regra-{next_id}",
                "gatilho": gatilho,
                "opcoes": [parte.strip() for parte in opcoes.replace("\n", ";").split(";") if parte.strip()],
                "quantidade": float((quantidade or "1").replace(",", ".")),
                "quantidade_editavel": bool(quantidade_editavel),
            }
        )
        count = supabase_suprimentos.salvar_regras(regras)
        return RedirectResponse(url=f"/suprimentos?sucesso={quote(f'{count} regra(s) salva(s).')}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.post("/suprimentos/regras/upload")
async def suprimentos_regras_upload(arquivo_regras: UploadFile = File(...)):
    try:
        count = supabase_suprimentos.importar_regras_xlsx(await arquivo_regras.read())
        return RedirectResponse(url=f"/suprimentos?sucesso={quote(f'{count} regra(s) persistida(s).')}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.get("/suprimentos/regras/template")
async def suprimentos_regras_template():
    return _xlsx_download(
        supabase_suprimentos.template_regras_xlsx(),
        "template_parametros_item_relacionado.xlsx",
    )


@app.post("/suprimentos/regras/excluir")
async def suprimentos_regras_excluir(rule_id: str = Form(...)):
    try:
        regras = [regra for regra in supabase_suprimentos.listar_regras() if regra["id"] != rule_id]
        supabase_suprimentos.salvar_regras(regras)
        return RedirectResponse(url=f"/suprimentos?sucesso={quote('Regra excluída.')}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.post("/suprimentos/regras/editar")
async def suprimentos_regras_editar(
    rule_id: str = Form(...),
    gatilho: str = Form(...),
    opcoes: str = Form(...),
    quantidade: str = Form("1"),
    quantidade_editavel: str = Form(""),
):
    try:
        quantidade_num = float(str(quantidade or "1").strip().replace(",", "."))
        if not math.isfinite(quantidade_num) or quantidade_num <= 0:
            raise ValueError("A quantidade deve ser maior que zero.")
        regra = {
            "gatilho": gatilho.strip(),
            "opcoes": [parte.strip() for parte in opcoes.replace("\n", ";").split(";") if parte.strip()],
            "quantidade": quantidade_num,
            "quantidade_editavel": bool(quantidade_editavel),
        }
        count = supabase_suprimentos.atualizar_regra(rule_id, regra)
        return RedirectResponse(
            url=f"/suprimentos?sucesso={quote(f'{count} regra(s) atualizada(s).')}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.post("/suprimentos/relacoes")
async def suprimentos_relacoes_post(item_codigo: str = Form(...), processos: str = Form(...)):
    try:
        relacoes = supabase_suprimentos.listar_relacoes()
        relacoes[item_codigo] = [parte.strip() for parte in processos.replace("\n", ";").split(";") if parte.strip()]
        count = supabase_suprimentos.salvar_relacoes(relacoes)
        return RedirectResponse(url=f"/suprimentos?sucesso={quote(f'{count} relação(ões) salva(s).')}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.post("/suprimentos/relacoes/upload")
async def suprimentos_relacoes_upload(arquivo_relacoes: UploadFile = File(...)):
    try:
        count = supabase_suprimentos.importar_relacoes_xlsx(await arquivo_relacoes.read())
        return RedirectResponse(url=f"/suprimentos?sucesso={quote(f'{count} relação(ões) persistida(s).')}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.get("/suprimentos/relacoes/template")
async def suprimentos_relacoes_template():
    return _xlsx_download(
        supabase_suprimentos.template_relacoes_xlsx(),
        "template_relacao_processo_item.xlsx",
    )


@app.post("/suprimentos/relacoes/excluir")
async def suprimentos_relacoes_excluir(item_codigo: str = Form(...)):
    try:
        relacoes = supabase_suprimentos.listar_relacoes()
        relacoes.pop(item_codigo, None)
        supabase_suprimentos.salvar_relacoes(relacoes)
        return RedirectResponse(url=f"/suprimentos?sucesso={quote('Relação excluída.')}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.post("/suprimentos/relacoes/editar")
async def suprimentos_relacoes_editar(
    item_codigo_anterior: str = Form(...),
    item_codigo: str = Form(...),
    processos: str = Form(...),
):
    try:
        lista_processos = [parte.strip() for parte in processos.replace("\n", ";").split(";") if parte.strip()]
        count = supabase_suprimentos.atualizar_relacao(
            item_codigo_anterior, item_codigo, lista_processos
        )
        return RedirectResponse(
            url=f"/suprimentos?sucesso={quote(f'{count} relação(ões) atualizada(s).')}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(url=f"/suprimentos?erro={quote(str(exc))}", status_code=303)


@app.head("/")
async def home_head():
    return Response(status_code=200)


@app.get("/healthz")
async def healthz():
    rbac_status = _shared_rbac_schema_status()
    payload = {
        "ok": True,
        "mode": supabase_store.save_mode() or bridge_store.save_mode(),
        "persistence": bridge_store.persistence_info(),
        "supabase": supabase_store.status(),
        "shared_rbac": rbac_status,
    }
    if (
        _shared_auth_enabled()
        and rbac_status["enabled"]
        and not rbac_status["ready"]
    ):
        payload["ok"] = False
        return JSONResponse(payload, status_code=503)
    return payload


@app.head("/healthz")
async def healthz_head():
    rbac_status = _shared_rbac_schema_status()
    ready = not (
        _shared_auth_enabled()
        and rbac_status["enabled"]
        and not rbac_status["ready"]
    )
    return Response(status_code=200 if ready else 503)


@app.get("/cadastro/bancos", response_class=HTMLResponse)
async def cadastro_bancos_page(
    request: Request,
    categoria: str = "",
    sucesso: str = "",
    erro: str = "",
    draft_id: str = "",
    copiar_de: str = "",
):
    copy_source = None
    initial_groups = None
    if copiar_de and not draft_id and _supabase_mode():
        try:
            copied = supabase_store.copy_registration_for_new(copiar_de)
            categoria = copied["category"]["key"]
            copy_source = copied["record"]
            initial_groups = copied["groups"]
        except Exception as exc:
            erro = str(exc)
    return _render_cadastro_page(
        request,
        categoria=categoria,
        sucesso=sucesso,
        erro=erro,
        draft_id=draft_id,
        copy_source=copy_source,
        initial_groups=initial_groups,
    )


@app.post("/cadastro/bancos", response_class=HTMLResponse)
async def cadastro_bancos_post(request: Request):
    form_data = await request.form()
    category_key = excel_bancos.clean_text(form_data.get("categoria"))
    draft_id = excel_bancos.clean_text(form_data.get("draft_id"))
    try:
        fields = excel_bancos.get_banco_fields(category_key)
        needs_bom = excel_bancos.requires_component_bom(fields, form_data)
        components = excel_bancos.parse_component_lines(form_data) if needs_bom else []
        bom_item_code = excel_bancos.clean_text(form_data.get("bom_item_codigo"))
        if needs_bom and not components:
            raise ValueError("O item foi definido com B.O.M. Inclua pelo menos um componente.")

        if _supabase_mode():
            result = supabase_store.save_registration(
                form_data,
                actor=_audit_actor(request),
                actor_user_id=_audit_actor_user_id(request),
            )
            if draft_id:
                try:
                    supabase_store.delete_draft(draft_id)
                except Exception:
                    pass
            if needs_bom:
                bom_item_code = result.get("sku") or bom_item_code
                supabase_store.save_bom(
                    bom_item_code,
                    result.get("descricao_primaria") or bom_item_code,
                    components,
                    category_key=result.get("category_key") or category_key,
                    category_label=result.get("category") or "",
                    registration_id=result.get("id"),
                    source="cadastro",
                    actor=_audit_actor(request),
                )
                message = f"Cadastro e B.O.M. salvos no Supabase. SKU: {result.get('sku') or '-'}."
            else:
                message = f"Cadastro salvo no Supabase. SKU: {result.get('sku') or '-'}."
            return RedirectResponse(
                url=f"/cadastro/bancos?categoria={quote(result['category_key'])}&sucesso={quote(message)}",
                status_code=303,
            )

        if bridge_store.save_via_bridge():
            if not bridge_store.token_configured():
                raise ValueError("Modo online ativo, mas CADASTRO_BRIDGE_TOKEN não foi configurado no Render.")
            job = bridge_store.enqueue_registration(form_data, category_key)
            if draft_id:
                try:
                    bridge_store.delete_draft(draft_id)
                except Exception:
                    pass
            message = (
                f"Cadastro enviado para a ponte local. Protocolo: {job['id']}. "
                "Quando a ponte estiver aberta no PC da produção, ela gravará na planilha local."
            )
            return RedirectResponse(
                url=f"/cadastro/bancos?categoria={quote(category_key)}&sucesso={quote(message)}",
                status_code=303,
            )

        result = excel_bancos.save_banco_registration(form_data)
        if draft_id:
            try:
                excel_bancos.delete_registration_draft(draft_id)
            except Exception:
                pass
        if needs_bom:
            bom_item_code = result.get("sku") or bom_item_code
            bom_path = excel_bancos.generate_bom_workbook(
                bom_item_code,
                result.get("descricao_primaria") or bom_item_code,
                components,
            )
            return FileResponse(
                bom_path,
                media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=bom_path.name,
            )
        message = f"Cadastro salvo na linha {result['row']}. SKU: {result.get('sku') or '-'}."
        return RedirectResponse(
            url=f"/cadastro/bancos?categoria={quote(result['category_key'])}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return _render_cadastro_page(request, categoria=category_key, erro=str(exc), form_data=form_data, draft_id=draft_id)


@app.post("/rascunhos/salvar")
async def rascunhos_salvar_post(
    category_key: str = Form(...),
    draft_payload: str = Form(...),
    draft_id: str = Form(""),
):
    try:
        if _supabase_mode():
            result = supabase_store.save_draft(category_key, draft_payload, draft_id)
        elif bridge_store.save_via_bridge():
            result = _online_draft_payload(category_key, draft_payload, draft_id)
        else:
            result = excel_bancos.save_registration_draft(category_key, draft_payload, draft_id)
        return JSONResponse({"ok": True, "draft": result})
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


@app.post("/rascunhos/excluir")
async def rascunhos_excluir_post(draft_id: str = Form(...), category_key: str = Form("")):
    try:
        if _supabase_mode():
            result = supabase_store.delete_draft(draft_id)
        elif bridge_store.save_via_bridge():
            result = bridge_store.delete_draft(draft_id)
        else:
            result = excel_bancos.delete_registration_draft(draft_id)
        message = f"Rascunho excluído: {result.get('category_label') or draft_id}."
        return RedirectResponse(
            url=f"/cadastro/bancos?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/cadastro/bancos?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/api/rascunhos/excluir")
async def api_rascunhos_excluir_post(draft_id: str = Form(...)):
    try:
        if _supabase_mode():
            result = supabase_store.delete_draft(draft_id)
        elif bridge_store.save_via_bridge():
            result = bridge_store.delete_draft(draft_id)
        else:
            result = excel_bancos.delete_registration_draft(draft_id)
        return JSONResponse({"ok": True, "draft": result})
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


@app.get("/api/produtos")
async def api_produtos(q: str = ""):
    if _supabase_mode():
        return {"items": supabase_store.search_products(q)}
    if bridge_store.save_via_bridge():
        return {"items": _search_bridge_products(q)}
    return {"items": excel_bancos.search_products(q)}


@app.get("/api/cadastro-bases")
async def api_cadastro_bases(q: str = "", categoria: str = "", limit: int = 25):
    if not _supabase_mode():
        return {"items": []}
    return {
        "items": supabase_store.search_registration_bases(
            q,
            category_key=categoria,
            limit=max(1, min(limit, 100)),
        )
    }


@app.get("/api/cadastro-bases/{registration_id}")
async def api_cadastro_base(registration_id: str):
    if not _supabase_mode():
        raise HTTPException(status_code=410, detail="Cópia de cadastro disponível apenas no modo Supabase.")
    try:
        copied = supabase_store.copy_registration_for_new(registration_id)
    except supabase_store.SupabaseStoreError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    source = copied["record"]
    return {
        "ok": True,
        "copy": {
            "id": source.get("id"),
            "sku": supabase_store.clean_text(source.get("sku")),
            "descricao": supabase_store.clean_text(source.get("descricao_primaria")),
            "categoria": supabase_store.clean_text(source.get("category_label")),
            "category_key": supabase_store.clean_text(source.get("category_key")),
            "groups": copied.get("groups") or {},
            "components_count": copied.get("components_count") or 0,
        },
    }


def _search_bridge_products(query: str, limit: int = 25):
    term = excel_bancos.clean_text(query)
    if len(term) < 1:
        return []
    normalized_term = excel_bancos.normalize_label(term)
    compact_term = normalized_term.replace(" ", "")
    matches = []
    for product in bridge_store.products():
        code = excel_bancos.clean_text(product.get("codigo"))
        description = excel_bancos.clean_text(product.get("descricao"))
        haystack = excel_bancos.normalize_label(f"{code} {description} {product.get('categoria')}")
        compact_haystack = haystack.replace(" ", "")
        if compact_term not in compact_haystack:
            continue
        score = 0
        if code.startswith(term):
            score -= 30
        if excel_bancos.normalize_label(description).startswith(normalized_term):
            score -= 15
        score += len(description)
        matches.append((score, product))
    matches.sort(key=lambda item: (item[0], item[1]["codigo"]))
    return [product for _, product in matches[:limit]]


_AUDIT_MISSING = object()
_AUDIT_FIELD_LABELS = {
    "ativo": "Status do cadastro",
    "bairro": "Bairro",
    "category_key": "Categoria",
    "category_label": "Categoria",
    "cep": "CEP",
    "categoria": "Categoria da pessoa",
    "cidade": "Cidade",
    "cnpj_cpf": "CNPJ/CPF",
    "codigo_identificador_unico": "Código identificador único",
    "codigo_municipio": "Código do município",
    "codigo_pais": "Código do país",
    "codigo_uf": "Código da UF",
    "colaborador": "Colaborador",
    "complemento": "Complemento",
    "cliente": "Cliente",
    "data_nascimento_fundacao": "Nascimento/fundação",
    "data_registro": "Data de registro",
    "descricao_primaria": "Descrição primária",
    "descricao_secundaria": "Descrição secundária",
    "sufixo": "Sufixo técnico",
    "unidade": "Unidade",
    "sku": "SKU",
    "previous_sku": "SKU anterior",
    "created_by": "Usuário criador",
    "created_by_user_id": "ID do usuário criador",
    "form_values": "Campos do formulário",
    "field_values": "Valores dos campos",
    "field_codes": "Códigos dos campos",
    "email": "E-mail",
    "fornecedor": "Fornecedor",
    "identificador_cadastro": "Usuário criador do cadastro",
    "ie": "Inscrição estadual",
    "limite_credito": "Limite de crédito",
    "logradouro": "Logradouro",
    "logradouro_numero": "Número",
    "nome_fantasia": "Nome fantasia",
    "observacoes": "Observações",
    "pais": "País",
    "periodicidade_venda_compra_dias": "Periodicidade compra/venda (dias)",
    "pessoa_fisica": "Pessoa física",
    "pessoa_grupo": "Grupo",
    "razao_social": "Razão social",
    "rg": "RG",
    "site": "Site",
    "tabela_preco": "Tabela de preço",
    "telefone": "Telefone",
    "transportadora": "Transportadora",
    "uf": "UF",
    "validation": "Validação",
    "valor_minimo_compra": "Valor mínimo de compra",
    "vendedor_padrao": "Vendedor padrão",
    "whatsapp": "WhatsApp",
    "celular": "Celular",
    "payload": "Dados adicionais/importados",
    "possui_bom": "Estrutura B.O.M.",
    "component_sku": "Componente",
    "component_descricao": "Descrição do componente",
    "quantidade": "Quantidade",
    "ordem": "Ordem",
}
_AUDIT_IGNORED_FIELDS = {
    "id",
    "created_at",
    "updated_at",
    "search_text",
    "caracteres_primario",
    "caracteres_secundario",
    "field_codes",
}


def _audit_field_label(key: str) -> str:
    text = str(key or "").strip()
    if text in _AUDIT_FIELD_LABELS:
        return _AUDIT_FIELD_LABELS[text]
    return text.replace("_", " ").strip().capitalize() or "Campo"


def _audit_value_display(value) -> str:
    if value is _AUDIT_MISSING or value is None or value == "":
        return "Não informado"
    if isinstance(value, bool):
        return "Sim" if value else "Não"
    if isinstance(value, list):
        if not value:
            return "Nenhum"
        return "\n".join(f"• {_audit_value_display(item)}" for item in value)
    if isinstance(value, dict):
        if not value:
            return "Nenhum"
        return "\n".join(
            f"{_audit_field_label(key)}: {_audit_value_display(item)}"
            for key, item in value.items()
        )
    return str(value)


def _audit_change_rows(event: dict) -> list[dict[str, str]]:
    """Build a human-friendly, recursive before/after diff for one event."""
    details = event.get("details") if isinstance(event, dict) else {}
    if not isinstance(details, dict):
        return []
    before = details.get("antes")
    after = details.get("depois")
    if not isinstance(before, dict):
        before = {}
    if not isinstance(after, dict):
        after = {}
    rows: list[dict[str, str]] = []

    def walk(before_value, after_value, path: list[str]):
        if before_value is not _AUDIT_MISSING and after_value is not _AUDIT_MISSING and before_value == after_value:
            return
        if path and path[-1] in _AUDIT_IGNORED_FIELDS:
            return
        if isinstance(before_value, dict) and (isinstance(after_value, dict) or after_value is None or after_value is _AUDIT_MISSING):
            before_map = before_value
            after_map = after_value if isinstance(after_value, dict) else {}
            for key in sorted(set(before_map) | set(after_map)):
                walk(before_map.get(key, _AUDIT_MISSING), after_map.get(key, _AUDIT_MISSING), [*path, str(key)])
            return
        if isinstance(after_value, dict) and (before_value is None or before_value is _AUDIT_MISSING):
            for key in sorted(after_value):
                walk(_AUDIT_MISSING, after_value[key], [*path, str(key)])
            return
        if not path:
            return
        rows.append(
            {
                "label": " › ".join(_audit_field_label(key) for key in path),
                "before": _audit_value_display(before_value),
                "after": _audit_value_display(after_value),
            }
        )

    walk(before, after, [])
    if rows:
        return rows

    # Older parameter events may only expose the shallow comparison map.
    changes = details.get("alteracoes")
    if isinstance(changes, dict):
        for key, change in changes.items():
            if key in _AUDIT_IGNORED_FIELDS or not isinstance(change, dict):
                continue
            rows.append(
                {
                    "label": _audit_field_label(key),
                    "before": _audit_value_display(change.get("antes", _AUDIT_MISSING)),
                    "after": _audit_value_display(change.get("depois", _AUDIT_MISSING)),
                }
            )
    return rows


def _audit_events_for_view(events: list[dict]) -> list[dict]:
    if not events:
        return []
    try:
        reversed_event_ids = supabase_store.list_reversed_audit_event_ids()
        reversal_state_available = True
    except Exception:
        reversed_event_ids = set()
        reversal_state_available = False
    result = []
    for event in events:
        event_id = excel_bancos.clean_text(event.get("id"))
        block_reason = supabase_store.audit_event_rollback_block_reason(event)
        already_reversed = event_id in reversed_event_ids
        is_rollback_event = excel_bancos.clean_text(event.get("action")).lower() == "estorno"
        if not block_reason and not reversal_state_available:
            block_reason = "Não foi possível confirmar se esta ocorrência já foi estornada."
        result.append(
            {
                **event,
                "change_rows": _audit_change_rows(event),
                "can_rollback": bool(
                    not block_reason and not already_reversed and reversal_state_available
                ),
                "already_reversed": already_reversed,
                "is_rollback_event": is_rollback_event,
                "rollback_block_reason": (
                    "Esta ocorrência já foi estornada."
                    if already_reversed
                    else block_reason
                ),
            }
        )
    return result


def _catalog_category_snapshot(category_key: str) -> dict:
    """Return a compact, immutable-friendly snapshot of one catalog category."""
    catalog = excel_bancos.load_catalog()
    category = next(
        (
            item
            for item in catalog.get("categories") or []
            if excel_bancos.clean_text(item.get("key")) == excel_bancos.clean_text(category_key)
        ),
        None,
    )
    if not isinstance(category, dict):
        return {
            "categoria": {
                "chave": excel_bancos.clean_text(category_key),
                "nome": "",
            },
            "campos": [],
            "regras": [],
        }
    return {
        "categoria": {
            "chave": excel_bancos.clean_text(category.get("key")),
            "nome": excel_bancos.clean_text(category.get("label")),
        },
        "campos": category.get("fields") or [],
        "regras": category.get("conditional_rules") or [],
    }


def _catalog_field_snapshot(category_key: str, field_key: str) -> dict:
    snapshot = _catalog_category_snapshot(category_key)
    field = next(
        (
            item
            for item in snapshot.get("campos") or []
            if excel_bancos.clean_text(item.get("key")) == excel_bancos.clean_text(field_key)
        ),
        None,
    )
    return {
        "categoria": snapshot.get("categoria") or {},
        "campo": field or {"key": excel_bancos.clean_text(field_key)},
        "opcoes": list((field or {}).get("options") or []),
    }


def _catalog_rule_snapshot(category_key: str, rule_keys: list[str] | None = None) -> dict:
    snapshot = _catalog_category_snapshot(category_key)
    rules = list(snapshot.get("regras") or [])
    normalized_keys = {
        excel_bancos.clean_text(value)
        for value in (rule_keys or [])
        if excel_bancos.clean_text(value)
    }
    if rule_keys is not None:
        rules = [
            rule
            for rule in rules
            if excel_bancos.clean_text(rule.get("key")) in normalized_keys
        ]
    return {
        "categoria": snapshot.get("categoria") or {},
        "regras": rules,
    }


def _catalog_group_snapshot(group_code: str = "") -> dict:
    catalog = excel_bancos.load_catalog()
    normalized_code = excel_bancos._pn_group_code(group_code)
    groups = list(catalog.get("pn_groups") or [])
    if normalized_code:
        groups = [
            group
            for group in groups
            if excel_bancos._pn_group_code(group.get("code")) == normalized_code
        ]
    return {"grupos": groups}


def _record_catalog_audit(
    request: Request,
    action: str,
    *,
    category_key: str = "",
    category_label: str = "",
    summary: str = "",
    before: dict | None = None,
    after: dict | None = None,
    metadata: dict | None = None,
) -> None:
    """Append configuration changes to the same immutable catalog timeline."""
    if not _supabase_mode():
        return
    before = before or {}
    after = after or {}
    category = (after.get("categoria") or before.get("categoria") or {}) if isinstance(after, dict) else {}
    resolved_key = excel_bancos.clean_text(category_key) or excel_bancos.clean_text(category.get("chave"))
    resolved_label = excel_bancos.clean_text(category_label) or excel_bancos.clean_text(category.get("nome"))
    try:
        supabase_store._record_audit_event(
            action,
            actor=_audit_actor(request),
            actor_user_id=_audit_actor_user_id(request),
            category_key=resolved_key,
            category_label=resolved_label,
            summary=summary,
            before=before,
            after=after,
            metadata=metadata,
        )
    except Exception as exc:
        # The catalog write has already completed. Do not make the operator
        # repeat a potentially destructive action when the audit endpoint is
        # temporarily unavailable; leave a server-side diagnostic instead.
        print(f"Falha ao registrar auditoria do catálogo ({action}): {exc}")


def _require_bridge_token(authorization: str = "") -> None:
    if _supabase_mode():
        raise HTTPException(status_code=410, detail="Ponte local desativada no modo Supabase.")
    if not bridge_store.verify_token(authorization):
        raise HTTPException(status_code=401, detail="Token da ponte inválido ou ausente.")


@app.get("/cadastros/equivalencias", response_class=HTMLResponse)
async def cadastro_equivalencias_page(
    request: Request,
    q: str = "",
    mostrar_inativos: str = "",
    sucesso: str = "",
    erro: str = "",
):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    include_inactive = excel_bancos.clean_text(mostrar_inativos) == "1"
    groups: list[dict] = []
    load_error = erro
    try:
        groups = supabase_store.list_equivalence_groups(
            query=q,
            include_inactive=include_inactive,
            limit=1000,
        )
    except Exception as exc:
        load_error = str(exc)
    return templates.TemplateResponse(
        request=request,
        name="cadastro_equivalencias.html",
        context={
            "request": request,
            "groups": groups,
            "q": q,
            "mostrar_inativos": "1" if include_inactive else "",
            "can_write": _cadastro_write_allowed(request),
            "workbook_path": _workbook_display_path(),
            "sucesso": sucesso,
            "erro": load_error,
            "active_page": "equivalencias",
        },
    )


@app.post("/cadastros/equivalencias/grupos")
async def cadastro_equivalencias_save_group(request: Request):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    if not _cadastro_write_allowed(request):
        return HTMLResponse("Somente ADMIN e ENGENHARIA podem manter itens alternativos.", status_code=403)
    form_data = await request.form()
    group_id = excel_bancos.clean_text(form_data.get("id"))
    try:
        group = supabase_store.save_equivalence_group(
            dict(form_data),
            actor=_audit_actor(request),
            actor_user_id=_audit_actor_user_id(request),
        )
        message = f"Grupo {group.get('codigo')} salvo."
        return RedirectResponse(
            url=f"/cadastros/equivalencias?sucesso={quote(message)}#{group.get('id')}",
            status_code=303,
        )
    except Exception as exc:
        target = f"#{group_id}" if group_id else ""
        return RedirectResponse(
            url=f"/cadastros/equivalencias?erro={quote(str(exc))}{target}",
            status_code=303,
        )


@app.post("/cadastros/equivalencias/grupos/{group_id}/membros")
async def cadastro_equivalencias_save_member(request: Request, group_id: str):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    if not _cadastro_write_allowed(request):
        return HTMLResponse("Somente ADMIN e ENGENHARIA podem manter itens alternativos.", status_code=403)
    form_data = await request.form()
    try:
        group = supabase_store.save_equivalence_member(
            group_id,
            dict(form_data),
            actor=_audit_actor(request),
            actor_user_id=_audit_actor_user_id(request),
        )
        return RedirectResponse(
            url=f"/cadastros/equivalencias?sucesso={quote(f'Código alternativo salvo em {group.get("codigo")}.')}#{group_id}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/cadastros/equivalencias?erro={quote(str(exc))}#{group_id}",
            status_code=303,
        )


@app.get("/api/equivalencias/{sku}")
async def cadastro_equivalencias_for_sku(sku: str):
    if not _supabase_mode():
        return {"groups": []}
    try:
        return {"groups": supabase_store.equivalence_options_for_sku(sku)}
    except Exception as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc


@app.get("/cadastros/auditoria", response_class=HTMLResponse)
async def cadastros_auditoria_page(
    request: Request,
    sku: str = "",
    acao: str = "",
    usuario: str = "",
    data_inicio: str = "",
    data_fim: str = "",
    sucesso: str = "",
    erro: str = "",
):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    events: list[dict] = []
    load_error = erro
    audit_users: list[str] = []
    try:
        events = supabase_store.list_audit_events(
            sku=sku,
            action=acao,
            actor=usuario,
            date_from=data_inicio,
            date_to=data_fim,
            limit=2000,
        )
        events = _audit_events_for_view(events)
    except Exception as exc:
        load_error = str(exc)
    try:
        audit_users = supabase_store.list_audit_users()
    except Exception:
        audit_users = []
    return templates.TemplateResponse(
        request=request,
        name="cadastro_auditoria.html",
        context={
            "request": request,
            "events": events,
            "audit_actions": supabase_store.AUDIT_ACTION_LABELS,
            "audit_users": audit_users,
            "sku": sku,
            "acao": acao,
            "usuario": usuario,
            "data_inicio": data_inicio,
            "data_fim": data_fim,
            "workbook_path": _workbook_display_path(),
            "supabase_mode": True,
            "sucesso": sucesso,
            "erro": load_error,
            "active_page": "auditoria",
            "can_write": bool(getattr(request.state, "cadastro_can_write", False)),
            "is_comercial": bool(getattr(request.state, "cadastro_is_comercial", False)),
        },
    )


@app.post("/cadastros/auditoria/{event_id}/estornar")
async def cadastros_auditoria_estornar(request: Request, event_id: int):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    if not _cadastro_write_allowed(request):
        return HTMLResponse(
            "Somente ADMIN e ENGENHARIA podem estornar alterações do cadastro.",
            status_code=403,
        )
    filters = {
        key: excel_bancos.clean_text(request.query_params.get(key))
        for key in ("sku", "acao", "usuario", "data_inicio", "data_fim")
    }
    try:
        result = supabase_store.rollback_registration_audit_event(
            event_id,
            actor=_audit_actor(request),
            actor_user_id=_audit_actor_user_id(request),
        )
        message = (
            f"Estorno concluído para {result['sku']}. "
            "Os valores anteriores foram restaurados e o estorno foi registrado na rastreabilidade."
        )
        filters["sucesso"] = message
    except Exception as exc:
        filters["erro"] = str(exc)
    query = urllib.parse.urlencode({key: value for key, value in filters.items() if value})
    return RedirectResponse(
        url=f"/cadastros/auditoria?{query}" if query else "/cadastros/auditoria",
        status_code=303,
    )


@app.get("/cadastros", response_class=HTMLResponse)
async def cadastros_page(
    request: Request,
    categoria: str = "",
    grupo: str = "",
    q: str = "",
    sem_unidade: str = "",
    mostrar_inativos: str = "",
    sucesso: str = "",
    erro: str = "",
):
    all_categories = supabase_store.all_categories_key(categoria)
    selected_category = (
        {"key": supabase_store.ALL_CATEGORIES_KEY, "label": "Todas as categorias"}
        if all_categories
        else excel_bancos.selected_category(categoria)
    )
    fields = [] if all_categories else excel_bancos.get_banco_fields_for_display(selected_category["key"])
    filters = {
        key[2:]: excel_bancos.clean_text(value)
        for key, value in request.query_params.items()
        if key.startswith("f_") and excel_bancos.clean_text(value)
    }
    items = []
    unit_pending_count = 0
    if _supabase_mode():
        only_missing_unit = excel_bancos.clean_text(sem_unidade) == "1"
        include_inactive = excel_bancos.clean_text(mostrar_inativos) == "1"
        items = supabase_store.list_registrations(
            selected_category["key"],
            query=q,
            filters=filters,
            group_code=grupo,
            missing_unit=only_missing_unit,
            include_inactive=include_inactive,
            limit=1000,
        )
        parameter_summary = supabase_store.item_parameter_summary()
        for item in items:
            item["item_parameter"] = parameter_summary.get(str(item.get("id")))
        unit_pending_count = supabase_store.count_registrations_without_unit(
            selected_category["key"],
            include_inactive=include_inactive,
        )
        inactive_count = supabase_store.count_inactive_registrations(selected_category["key"])
    else:
        only_missing_unit = False
        include_inactive = False
        inactive_count = 0
    nav_category = excel_bancos.selected_category("")
    return templates.TemplateResponse(
        request=request,
        name="cadastros.html",
        context={
            "request": request,
            "categories": excel_bancos.list_categories(),
            "pn_groups": excel_bancos.list_pn_groups(),
            "selected_category": selected_category,
            "nav_category_key": nav_category["key"],
            "all_categories": all_categories,
            "grupo": excel_bancos._pn_group_code(grupo),
            "fields": fields,
            "items": items,
            "q": q,
            "filters": filters,
            "sem_unidade": "1" if only_missing_unit else "",
            "mostrar_inativos": "1" if include_inactive else "",
            "unit_pending_count": unit_pending_count,
            "inactive_count": inactive_count,
            "workbook_path": _workbook_display_path(),
            "save_via_bridge": bridge_store.save_via_bridge(),
            "supabase_mode": _supabase_mode(),
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "cadastros",
            "can_delete_records": _cadastro_delete_allowed(request),
            "is_comercial": bool(getattr(request.state, "cadastro_is_comercial", False)),
        },
    )


@app.get("/cadastros/exportar")
async def cadastros_exportar(
    request: Request,
    categoria: str = "",
    grupo: str = "",
    q: str = "",
    sem_unidade: str = "",
    mostrar_inativos: str = "",
):
    if not _supabase_mode():
        raise HTTPException(status_code=400, detail="Exportação pela base está disponível no modo Supabase.")
    all_categories = supabase_store.all_categories_key(categoria)
    selected_category = (
        {"key": supabase_store.ALL_CATEGORIES_KEY, "label": "Todas as categorias"}
        if all_categories
        else excel_bancos.selected_category(categoria)
    )
    filters = {
        key[2:]: excel_bancos.clean_text(value)
        for key, value in request.query_params.items()
        if key.startswith("f_") and excel_bancos.clean_text(value)
    }
    output = supabase_store.export_registrations(
        selected_category["key"],
        query=q,
        filters=filters,
        group_code=grupo,
        missing_unit=excel_bancos.clean_text(sem_unidade) == "1",
        include_inactive=excel_bancos.clean_text(mostrar_inativos) == "1",
    )
    return FileResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=output.name,
    )


@app.get("/cadastros/{registration_id}/parametros", response_class=HTMLResponse)
async def cadastro_item_parametros_page(
    request: Request,
    registration_id: int,
    sucesso: str = "",
    erro: str = "",
):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    try:
        record = supabase_store.get_registration(registration_id)
        if not record:
            raise ValueError("Cadastro não encontrado.")
        parameter = supabase_store.get_item_parameter(registration_id) or {}
        average_cost = supabase_store.get_item_average_cost(record.get("sku") or "", limit=10)
        return templates.TemplateResponse(
            request=request,
            name="item_parametros.html",
            context={
                "request": request,
                "record": record,
                "parameter": parameter,
                "average_cost": average_cost,
                "can_write": bool(getattr(request.state, "cadastro_can_write", False)),
                "sucesso": sucesso,
                "erro": erro,
                "active_page": "cadastros",
            },
        )
    except Exception as exc:
        return RedirectResponse(url=f"/cadastros?erro={quote(str(exc))}", status_code=303)


@app.post("/cadastros/{registration_id}/parametros")
async def cadastro_item_parametros_save(request: Request, registration_id: int):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    if not _cadastro_write_allowed(request):
        return HTMLResponse(
            "Somente ADMIN e ENGENHARIA podem alterar parâmetros de item.",
            status_code=403,
        )
    form_data = await request.form()
    try:
        record = supabase_store.get_registration(registration_id)
        if not record:
            raise ValueError("Cadastro não encontrado.")
        supabase_store.save_item_parameter(
            record,
            dict(form_data),
            _audit_actor(request),
        )
        return RedirectResponse(
            url=(
                f"/cadastros/{registration_id}/parametros?sucesso="
                + quote("Parâmetros de lead time e custo salvos.")
            ),
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/cadastros/{registration_id}/parametros?erro={quote(str(exc))}",
            status_code=303,
        )


def _new_bom_view_model(parent_sku: str = "", registration: dict | None = None) -> dict:
    registration = registration or {}
    sku = excel_bancos.clean_text(registration.get("sku") or parent_sku)
    description = excel_bancos.clean_text(registration.get("descricao_primaria"))
    category_key = excel_bancos.clean_text(registration.get("category_key"))
    category_label = excel_bancos.clean_text(registration.get("category_label"))
    return {
        "id": "",
        "parent_sku": sku,
        "display_parent_sku": sku,
        "parent_descricao": description,
        "parent_category_key": category_key,
        "parent_category_label": category_label,
        "parent_active": registration.get("ativo", True),
        "components": [],
        "needs_review": False,
        "review_reasons": [],
    }


@app.get("/bom", response_class=HTMLResponse)
async def bom_page(
    request: Request,
    categoria: str = "",
    item_pai: str = "",
    item_filho: str = "",
    revisao: str = "",
    mostrar_inativos: str = "",
    sucesso: str = "",
    erro: str = "",
    pagina: int = 1,
):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastro/bancos", status_code=303)
    selected_category = excel_bancos.selected_category(categoria)
    include_inactive = excel_bancos.clean_text(mostrar_inativos) == "1"
    items = supabase_store.list_boms(
        category_key=selected_category["key"] if categoria else "",
        parent_query=item_pai,
        component_query=item_filho,
        include_inactive=include_inactive,
        limit=None,
    )
    review_count = sum(1 for item in items if item.get("needs_review"))
    if revisao:
        items = [item for item in items if item.get("needs_review")]
    page_size = 100
    total = len(items)
    pages = max(1, (total + page_size - 1) // page_size)
    page = min(max(1, pagina), pages)
    start = (page - 1) * page_size
    return templates.TemplateResponse(
        request=request,
        name="bom.html",
        context={
            "request": request,
            "categories": excel_bancos.list_categories(),
            "selected_category": selected_category,
            "items": items[start:start + page_size],
            "bom_total": total,
            "bom_start": start + 1 if total else 0,
            "bom_end": min(start + page_size, total),
            "bom_page": page,
            "bom_pages": pages,
            "bom_previous": request.url.include_query_params(pagina=page - 1) if page > 1 else None,
            "bom_next": request.url.include_query_params(pagina=page + 1) if page < pages else None,
            "item_pai": item_pai,
            "item_filho": item_filho,
            "revisao": revisao,
            "mostrar_inativos": "1" if include_inactive else "",
            "review_count": review_count,
            "workbook_path": _workbook_display_path(),
            "supabase_mode": True,
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "bom",
        },
    )


@app.get("/bom/novo", response_class=HTMLResponse)
async def bom_novo_page(
    request: Request,
    item_pai: str = "",
    sucesso: str = "",
    erro: str = "",
):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastro/bancos", status_code=303)

    parent_sku = excel_bancos.clean_text(item_pai)
    registration = supabase_store.get_registration_by_sku(parent_sku) if parent_sku else None
    if registration:
        existing = supabase_store.get_bom_by_parent(parent_sku)
        existing_id = ((existing or {}).get("header") or {}).get("id")
        if existing_id:
            return RedirectResponse(
                url=f"/bom/{existing_id}?sucesso={quote('Este item já possui uma B.O.M. cadastrada.')}",
                status_code=303,
            )

    bom = _new_bom_view_model(parent_sku, registration)
    if parent_sku and not registration and not erro:
        erro = "Item pai não encontrado nos cadastros. Informe um SKU já cadastrado."
    selected_category = excel_bancos.selected_category(
        excel_bancos.clean_text(bom.get("parent_category_key"))
    )
    return templates.TemplateResponse(
        request=request,
        name="bom_detalhe.html",
        context={
            "request": request,
            "categories": excel_bancos.list_categories(),
            "selected_category": selected_category,
            "bom": bom,
            "new_bom": True,
            "workbook_path": _workbook_display_path(),
            "supabase_mode": True,
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "bom",
        },
    )


@app.post("/bom/novo")
async def bom_novo_post(request: Request):
    if not _supabase_mode():
        raise HTTPException(status_code=400, detail="Criacao de B.O.M. disponivel apenas no modo Supabase.")
    form_data = await request.form()
    parent_sku = excel_bancos.clean_text(form_data.get("parent_sku"))
    try:
        if not parent_sku:
            raise ValueError("Informe o SKU do item pai.")
        registration = supabase_store.get_registration_by_sku(parent_sku)
        if not registration:
            raise ValueError("Item pai não encontrado nos cadastros. Informe um SKU já cadastrado.")
        existing = supabase_store.get_bom_by_parent(parent_sku)
        existing_id = ((existing or {}).get("header") or {}).get("id")
        if existing_id:
            raise ValueError("Este item já possui uma B.O.M. cadastrada. Abra a B.O.M. existente para editar.")

        components = excel_bancos.parse_component_lines(form_data, allow_incomplete=False)
        result = supabase_store.save_bom(
            parent_sku,
            excel_bancos.clean_text(registration.get("descricao_primaria")),
            components,
            category_key=excel_bancos.clean_text(registration.get("category_key")),
            category_label=excel_bancos.clean_text(registration.get("category_label")),
            registration_id=registration.get("id"),
            source="cadastro",
            allow_incomplete=False,
            actor=_audit_actor(request),
        )
        bom_id = ((result or {}).get("bom") or {}).get("id")
        if not bom_id:
            raise ValueError("Não foi possível identificar a B.O.M. criada.")
        message = f"B.O.M. criada para {parent_sku}: {result['components_count']} componente(s)."
        return RedirectResponse(url=f"/bom/{bom_id}?sucesso={quote(message)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(
            url=f"/bom/novo?item_pai={quote(parent_sku)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/bom/upload")
async def bom_upload(request: Request, arquivo_bom: UploadFile = File(...)):
    if not _supabase_mode():
        raise HTTPException(status_code=400, detail="Upload de B.O.M. disponivel apenas no modo Supabase.")
    try:
        content = await arquivo_bom.read()
        result = supabase_store.import_bom_workbook(
            content,
            arquivo_bom.filename or "",
            actor=_audit_actor(request),
        )
        message = f"B.O.M. importada: {result['parents']} item(ns) pai, {result['components']} componente(s), {result.get('review_parents', 0)} para revisao."
        return RedirectResponse(url=f"/bom?sucesso={quote(message)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/bom?erro={quote(str(exc))}", status_code=303)


@app.get("/bom/template")
async def bom_template():
    return _xlsx_download(supabase_store.template_bom_xlsx(), "template_bom.xlsx")


@app.post("/bom/copiar")
async def bom_copiar(
    request: Request,
    source_parent_sku: str = Form(...),
    target_parent_sku: str = Form(...),
):
    if not _supabase_mode():
        raise HTTPException(status_code=400, detail="Copia de B.O.M. disponivel apenas no modo Supabase.")
    try:
        result = supabase_store.copy_bom(
            source_parent_sku,
            target_parent_sku,
            actor=_audit_actor(request),
        )
        message = (
            f"B.O.M. copiada de {result['source_parent_sku']} para {result['target_parent_sku']}: "
            f"{result['components_count']} componente(s)."
        )
        return RedirectResponse(url=f"/bom?item_pai={quote(result['target_parent_sku'])}&sucesso={quote(message)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/bom?erro={quote(str(exc))}", status_code=303)


@app.get("/bom/exportar")
async def bom_exportar(
    categoria: str = "",
    item_pai: str = "",
    item_filho: str = "",
    mostrar_inativos: str = "",
    revisao: str = "",
):
    if not _supabase_mode():
        raise HTTPException(status_code=400, detail="Exportacao de B.O.M. disponivel apenas no modo Supabase.")
    selected_category = excel_bancos.selected_category(categoria) if categoria else {"key": ""}
    output = supabase_store.export_boms(
        category_key=selected_category["key"] if categoria else "",
        parent_query=item_pai,
        component_query=item_filho,
        include_inactive=excel_bancos.clean_text(mostrar_inativos) == "1",
        review_only=bool(revisao),
    )
    return FileResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=output.name,
    )


@app.get("/bom/{bom_id}", response_class=HTMLResponse)
async def bom_detalhe_page(request: Request, bom_id: int, sucesso: str = "", erro: str = ""):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastro/bancos", status_code=303)
    try:
        bom = supabase_store.get_bom(bom_id)
        selected_category = excel_bancos.selected_category(excel_bancos.clean_text(bom.get("parent_category_key")))
        return templates.TemplateResponse(
            request=request,
            name="bom_detalhe.html",
            context={
                "request": request,
                "categories": excel_bancos.list_categories(),
                "selected_category": selected_category,
                "bom": bom,
                "new_bom": False,
                "workbook_path": _workbook_display_path(),
                "supabase_mode": True,
                "sucesso": sucesso,
                "erro": erro,
                "active_page": "bom",
            },
        )
    except Exception as exc:
        return RedirectResponse(url=f"/bom?erro={quote(str(exc))}", status_code=303)


@app.post("/bom/{bom_id}", response_class=HTMLResponse)
async def bom_detalhe_post(request: Request, bom_id: int):
    form_data = await request.form()
    try:
        components = excel_bancos.parse_component_lines(form_data, allow_incomplete=True)
        result = supabase_store.update_bom(
            bom_id,
            excel_bancos.clean_text(form_data.get("parent_descricao")),
            components,
            parent_sku=excel_bancos.clean_text(form_data.get("parent_sku")),
            actor=_audit_actor(request),
        )
        message = f"B.O.M. atualizada: {result.get('parent_sku') or bom_id}."
        return RedirectResponse(url=f"/bom/{bom_id}?sucesso={quote(message)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/bom/{bom_id}?erro={quote(str(exc))}", status_code=303)


@app.post("/bom/{bom_id}/excluir")
async def bom_excluir(request: Request, bom_id: int):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastro/bancos", status_code=303)
    try:
        result = supabase_store.delete_bom(bom_id, actor=_audit_actor(request))
        message = f"B.O.M. excluida: {result.get('parent_sku') or bom_id}."
        return RedirectResponse(url=f"/bom?sucesso={quote(message)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/bom?erro={quote(str(exc))}", status_code=303)


@app.get("/cadastros/{registration_id}/editar", response_class=HTMLResponse)
async def cadastro_editar_page(
    request: Request,
    registration_id: int,
    categoria: str = "",
    sucesso: str = "",
    erro: str = "",
):
    if not _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    try:
        editable = supabase_store.editable_registration(registration_id, target_category_key=categoria)
        fields = editable["fields"]
        groups = editable["groups"]
        category = {"key": editable["category"]["key"], "label": editable["category"]["label"]}
        return templates.TemplateResponse(
            request=request,
            name="editar_cadastro.html",
            context={
                "request": request,
                "record": editable["record"],
                "categories": excel_bancos.list_categories(),
                "pn_groups": excel_bancos.list_pn_groups(),
                "selected_category": category,
                "source_category": editable["source_category"],
                "selected_group_code": editable["current_group_code"],
                "fields": _enrich_fields(fields, groups),
                "ordered_fields": _enrich_fields(excel_bancos.get_banco_fields_for_display(category["key"]), groups),
                "conditional_rules": excel_bancos.get_conditional_rules_for_form(category["key"]),
                "workbook_path": _workbook_display_path(),
                "supabase_mode": True,
                "unit_options": supabase_store.unidade_options(),
                "sucesso": sucesso,
                "erro": erro,
                "active_page": "cadastros",
            },
        )
    except Exception as exc:
        return RedirectResponse(url=f"/cadastros?erro={quote(str(exc))}", status_code=303)


@app.post("/cadastros/{registration_id}/editar", response_class=HTMLResponse)
async def cadastro_editar_post(request: Request, registration_id: int):
    form_data = await request.form()
    try:
        result = supabase_store.update_registration(
            registration_id,
            form_data,
            actor=_audit_actor(request),
            actor_user_id=_audit_actor_user_id(request),
        )
        if result.get("migrated"):
            if result.get("bom_references_replaced"):
                bom_message = (
                    f"B.O.M.: {result.get('bom_headers', 0)} estrutura(s) e "
                    f"{result.get('bom_components', 0)} referencia(s) atualizadas."
                )
            else:
                bom_message = "As B.O.M. existentes foram preservadas com o codigo anterior."
            message = (
                f"Estrutura corrigida: {result.get('previous_sku')} foi inativado e substituido por "
                f"{result.get('sku')}. {bom_message}"
            )
        else:
            message = f"Cadastro atualizado. SKU: {result.get('sku') or '-'}."
        return RedirectResponse(
            url=f"/cadastros?categoria={quote(result.get('category_key') or '')}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        category_query = quote(excel_bancos.clean_text(form_data.get("categoria")))
        return RedirectResponse(
            url=f"/cadastros/{registration_id}/editar?categoria={category_query}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/cadastros/{registration_id}/excluir")
async def cadastro_excluir(request: Request, registration_id: int, categoria: str = Form("")):
    """Remove an unused catalog record through the atomic shared-database RPC."""
    category_query = quote(excel_bancos.clean_text(categoria))
    base_url = f"/cadastros?categoria={category_query}" if category_query else "/cadastros"
    if not _supabase_mode():
        return RedirectResponse(
            url=f"{base_url}&erro={quote('Exclusao definitiva disponivel apenas no modo Supabase.')}",
            status_code=303,
        )
    if not _cadastro_delete_allowed(request):
        return RedirectResponse(
            url=f"{base_url}&erro={quote('Somente o perfil ADMIN pode excluir cadastros.')}",
            status_code=303,
        )
    try:
        result = supabase_store.delete_registration(
            registration_id,
            actor=_audit_actor(request),
            actor_user_id=_audit_actor_user_id(request),
        )
        if result.get("deleted"):
            message = f"Cadastro {result.get('sku') or registration_id} excluido definitivamente."
            return RedirectResponse(url=f"{base_url}&sucesso={quote(message)}", status_code=303)
        blockers = result.get("blockers") or []
        detail = "; ".join(str(item) for item in blockers) or "existem vinculos operacionais"
        message = f"Cadastro nao excluido: {detail}. Use a inativacao para preservar o historico."
        return RedirectResponse(url=f"{base_url}&erro={quote(message)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"{base_url}&erro={quote(str(exc))}", status_code=303)


@app.get("/ponte", response_class=HTMLResponse)
async def ponte_page(request: Request, sucesso: str = "", erro: str = ""):
    if _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    return templates.TemplateResponse(
        request=request,
        name="ponte.html",
        context={
            "request": request,
            "status": bridge_store.status(),
            "save_via_bridge": bridge_store.save_via_bridge(),
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "ponte",
        },
    )


@app.get("/ponte/download")
async def ponte_download():
    if _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    return FileResponse(
        _resource_file("local_bridge.py"),
        media_type="text/x-python",
        filename="ponte_local_modulo_cadastro.py",
    )


@app.get("/ponte/download-bat")
async def ponte_download_bat():
    if _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    return FileResponse(
        _resource_file("iniciar_ponte_local.bat"),
        media_type="application/x-bat",
        filename="iniciar_ponte_local.bat",
    )


@app.get("/api/ponte/status")
async def api_ponte_status():
    public_status = bridge_store.status(limit=10)
    public_status["store_path"] = "" if bridge_store.save_via_bridge() else public_status.get("store_path", "")
    return public_status


@app.post("/api/ponte/heartbeat")
async def api_ponte_heartbeat(request: Request, authorization: str = Header("")):
    _require_bridge_token(authorization)
    payload = await request.json()
    return {"ok": True, "bridge": bridge_store.heartbeat(payload if isinstance(payload, dict) else {})}


@app.get("/api/ponte/jobs/next")
async def api_ponte_jobs_next(authorization: str = Header("")):
    _require_bridge_token(authorization)
    job = bridge_store.next_job()
    return {"ok": True, "job": job}


@app.post("/api/ponte/jobs/{job_id}/complete")
async def api_ponte_jobs_complete(job_id: str, request: Request, authorization: str = Header("")):
    _require_bridge_token(authorization)
    payload = await request.json()
    result = payload.get("result") if isinstance(payload, dict) else {}
    return {"ok": True, "job": bridge_store.complete_job(job_id, result or {})}


@app.post("/api/ponte/jobs/{job_id}/fail")
async def api_ponte_jobs_fail(job_id: str, request: Request, authorization: str = Header("")):
    _require_bridge_token(authorization)
    payload = await request.json()
    error = payload.get("error") if isinstance(payload, dict) else "Erro não informado."
    retry = bool(payload.get("retry", True)) if isinstance(payload, dict) else True
    return {"ok": True, "job": bridge_store.fail_job(job_id, error, retry)}


@app.post("/api/ponte/produtos")
async def api_ponte_produtos(request: Request, authorization: str = Header("")):
    _require_bridge_token(authorization)
    payload = await request.json()
    products = payload.get("products") if isinstance(payload, dict) else []
    if not isinstance(products, list):
        products = []
    return {"ok": True, "catalog": bridge_store.replace_products(products)}


@app.get("/opcoes", response_class=HTMLResponse)
async def opcoes_page(request: Request, categoria: str = "", sucesso: str = "", erro: str = ""):
    return _render_opcoes_page(request, categoria=categoria, sucesso=sucesso, erro=erro)


def _catalogo_regras_download():
    content = catalogo_regras_xlsx.export_catalog_workbook()
    timestamp = time.strftime("%Y%m%d_%H%M")
    return _xlsx_download(content, f"Catalogo_Campos_Opcoes_Regras_{timestamp}.xlsx")


@app.get("/opcoes/catalogo-template.xlsx")
async def opcoes_catalogo_template_exportar():
    return _catalogo_regras_download()


@app.get("/opcoes/catalogo-regras.xlsx")
async def opcoes_catalogo_regras_exportar():
    """Compatibility URL for previously distributed catalog workbooks."""
    return _catalogo_regras_download()


@app.post("/opcoes/catalogo-regras/importar")
async def opcoes_catalogo_regras_importar(
    request: Request,
    category_key: str = Form(""),
    arquivo_catalogo: UploadFile = File(...),
):
    try:
        filename = Path(arquivo_catalogo.filename or "").name.strip()
        if not filename.lower().endswith(".xlsx"):
            raise ValueError("Envie o catálogo no formato XLSX.")
        content = await arquivo_catalogo.read()
        if not content:
            raise ValueError("O arquivo enviado está vazio.")
        if len(content) > 8 * 1024 * 1024:
            raise ValueError("O catálogo excede o limite de 8 MB.")
        before = _catalog_category_snapshot(category_key) if excel_bancos.clean_text(category_key) else {}
        result = catalogo_regras_xlsx.import_catalog_workbook(content)
        after = _catalog_category_snapshot(category_key) if excel_bancos.clean_text(category_key) else {}
        _record_catalog_audit(
            request,
            "catalogo_importacao",
            category_key=category_key,
            summary=(
                "Catálogo de campos, opções e regras importado por arquivo XLSX. "
                f"{result['fields_inserted']} campo(s), {result['rules_inserted']} regra(s) incluído(s)."
            ),
            before=before,
            after=after,
            metadata={"entidade": "catalogo", "arquivo": filename, "resultado": result},
        )
        message = (
            "Catálogo atualizado: "
            f"{result['fields_inserted']} campo(s) incluído(s), "
            f"{result['fields_updated']} atualizado(s), "
            f"{result['rules_inserted']} regra(s) incluída(s) e "
            f"{result['rules_updated']} atualizada(s)."
        )
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/opcoes/cadastros/atualizar-descricoes")
async def opcoes_atualizar_descricoes(category_key: str = Form(...)):
    try:
        if not _supabase_mode():
            raise ValueError("O refresh de descrições requer o modo Supabase ativo.")
        result = supabase_store.refresh_registration_descriptions(category_key)
        message = (
            f"Descrições atualizadas em {result['category_label']}: "
            f"{result['updated']} cadastro(s) recalculado(s)."
        )
        if result.get("removed_values"):
            message += (
                f" {result['removed_values']} valor(es) fora do catálogo foram removidos "
                f"de {result['affected']} cadastro(s)."
            )
        if result["skipped"]:
            message += f" {result['skipped']} cadastro(s) sem dados de campos foram preservados sem alteração."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(result['category_key'])}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.get("/opcoes/cadastros/campos-tecnicos-template.xlsx")
async def opcoes_campos_tecnicos_template(category_key: str):
    try:
        if not _supabase_mode():
            raise ValueError("O template de campos técnicos requer o modo Supabase ativo.")
        category = excel_bancos.selected_category(category_key)
        content = supabase_store.technical_fields_reconciliation_template(category["key"])
        safe_name = excel_bancos.normalize_label(category["label"]).replace(" ", "_")
        return _xlsx_download(content, f"Campos_Tecnicos_{safe_name}.xlsx")
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/opcoes/cadastros/reconciliar-campos-tecnicos")
async def opcoes_reconciliar_campos_tecnicos(
    category_key: str = Form(...),
    arquivo_campos_tecnicos: UploadFile = File(...),
):
    try:
        if not _supabase_mode():
            raise ValueError("A atualização controlada requer o modo Supabase ativo.")
        filename = Path(arquivo_campos_tecnicos.filename or "").name.strip()
        if not filename.lower().endswith(".xlsx"):
            raise ValueError("Envie o template de campos técnicos no formato XLSX.")
        result = supabase_store.reconcile_technical_fields_workbook(
            category_key,
            await arquivo_campos_tecnicos.read(),
            actor="cadastro:opcoes",
        )
        message = (
            f"Atualização controlada concluída em {result['category_label']}: "
            f"{result['updated']} de {result['total']} cadastro(s) ativo(s) tiveram os campos e descrições atualizados."
        )
        if result.get("options_added"):
            message += f" {result['options_added']} opção(ões) nova(s) foram incluídas no catálogo da categoria."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(result['category_key'])}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/opcoes/revestimentos/reconciliar")
async def opcoes_reconciliar_revestimentos(
    category_key: str = Form("cat_18_revestimento"),
    arquivo_revestimento: UploadFile = File(...),
):
    """Import only the supplied active Revestimento catalogue after full validation."""
    try:
        if not _supabase_mode():
            raise ValueError("A atualização controlada requer o modo Supabase ativo.")
        if category_key != "cat_18_revestimento":
            raise ValueError("Esta rotina é exclusiva para a categoria 18 - REVESTIMENTO.")
        filename = Path(arquivo_revestimento.filename or "").name.strip()
        if not filename.lower().endswith(".xlsx"):
            raise ValueError("Envie a planilha de Revestimento no formato XLSX.")
        result = supabase_store.reconcile_revestimento_workbook(
            await arquivo_revestimento.read(),
            actor="cadastro:opcoes",
        )
        message = (
            f"Atualização controlada concluída: {result['updated']} de "
            f"{result['total']} Revestimento(s) ativo(s) tiveram os campos e descrições atualizados."
        )
        if result.get("options_added"):
            message += f" {result['options_added']} opção(ões) nova(s) foram incluídas no catálogo da categoria."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(result['category_key'])}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/opcoes")
async def opcoes_post(
    request: Request,
    category_key: str = Form(...),
    field_key: str = Form(...),
    option_value: str = Form(...),
):
    try:
        option_values = [value for value in option_value.splitlines() if excel_bancos.clean_text(value)]
        before = _catalog_field_snapshot(category_key, field_key)
        result = excel_bancos.add_field_options(category_key, field_key, option_values)
        after = _catalog_field_snapshot(category_key, field_key)
        _record_catalog_audit(
            request,
            "opcao_criacao",
            category_key=category_key,
            summary=f"{result['count']} opção(ões) criada(s) no campo {result['field']}.",
            before={
                "categoria": before.get("categoria"),
                "campo": before.get("campo"),
                "opcoes_criadas": [],
            },
            after={
                "categoria": after.get("categoria"),
                "campo": after.get("campo"),
                "opcoes_criadas": result.get("options") or [],
            },
            metadata={"entidade": "opcao", "field_key": field_key},
        )
        message = f"{result['count']} opção(ões) adicionada(s) em {result['field']}."
        if request.headers.get("x-requested-with") == "XMLHttpRequest":
            return JSONResponse({"ok": True, "message": message, "result": result})
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        if request.headers.get("x-requested-with") == "XMLHttpRequest":
            return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/opcoes/editar")
async def opcoes_editar_post(
    request: Request,
    category_key: str = Form(...),
    field_key: str = Form(...),
    option_row: int = Form(...),
    option_value: str = Form(...),
):
    try:
        before = _catalog_field_snapshot(category_key, field_key)
        result = excel_bancos.update_field_option(category_key, field_key, option_row, option_value)
        after = _catalog_field_snapshot(category_key, field_key)
        before_option = (
            (before.get("opcoes") or [])[option_row - 1]
            if 0 < option_row <= len(before.get("opcoes") or [])
            else ""
        )
        _record_catalog_audit(
            request,
            "opcao_alteracao",
            category_key=category_key,
            summary=f"Opção do campo {result['field']} alterada.",
            before={
                "categoria": before.get("categoria"),
                "campo": before.get("campo"),
                "opcao": before_option,
                "linha": option_row,
            },
            after={
                "categoria": after.get("categoria"),
                "campo": after.get("campo"),
                "opcao": result.get("option"),
                "linha": option_row,
            },
            metadata={"entidade": "opcao", "field_key": field_key, "option_row": option_row},
        )
        message = f"Opção atualizada: {result['option']}."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/opcoes/salvar-lote")
async def opcoes_salvar_lote_post(
    request: Request,
    category_key: str = Form(...),
    field_key: str = Form(...),
    option_row: list[int] = Form(...),
    option_value: list[str] = Form(...),
    delete_option_row: list[int] | None = Form(None),
):
    try:
        before = _catalog_field_snapshot(category_key, field_key)
        result = excel_bancos.update_field_options(
            category_key,
            field_key,
            option_row,
            option_value,
            delete_row_values=delete_option_row or [],
        )
        after = _catalog_field_snapshot(category_key, field_key)
        if result.get("updated") or result.get("deleted"):
            _record_catalog_audit(
                request,
                "opcao_exclusao" if result.get("deleted") and not result.get("updated") else "opcao_alteracao",
                category_key=category_key,
                summary=(
                    f"Opções revisadas no campo {result['field']}: "
                    f"{result['count']} alteração(ões) e {result['deleted_count']} exclusão(ões)."
                ),
                before={
                    "categoria": before.get("categoria"),
                    "campo": before.get("campo"),
                    "opcoes": before.get("opcoes") or [],
                },
                after={
                    "categoria": after.get("categoria"),
                    "campo": after.get("campo"),
                    "opcoes": after.get("opcoes") or [],
                    "opcoes_excluidas": result.get("deleted") or [],
                },
                metadata={"entidade": "opcao", "field_key": field_key},
            )
        deferred_deletion = None
        if result.get("deleted") and _supabase_mode():
            deferred_deletion = supabase_store.audit_catalog_option_deletion_pending_refresh(
                category_key,
                field_key,
                result["deleted"],
            )
        result["deferred_deletion"] = deferred_deletion
        message = (
            f"{result['count']} opção(ões) revisada(s) e "
            f"{result['deleted_count']} excluída(s) em {result['field']}."
        )
        if result.get("deleted"):
            message += " Os campos técnicos existentes foram preservados; use o Refresh da categoria para remover as opções excluídas e recalcular as descrições."
        if request.headers.get("x-requested-with") == "XMLHttpRequest":
            return JSONResponse({"ok": True, "message": message, "result": result})
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        if request.headers.get("x-requested-with") == "XMLHttpRequest":
            return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/opcoes/excluir")
async def opcoes_excluir_post(
    request: Request,
    category_key: str = Form(...),
    field_key: str = Form(...),
    option_row: int = Form(...),
):
    try:
        before = _catalog_field_snapshot(category_key, field_key)
        result = excel_bancos.delete_field_option(category_key, field_key, option_row)
        after = _catalog_field_snapshot(category_key, field_key)
        _record_catalog_audit(
            request,
            "opcao_exclusao",
            category_key=category_key,
            summary=f"Opção excluída do campo {result['field']}.",
            before={
                "categoria": before.get("categoria"),
                "campo": before.get("campo"),
                "opcao": result.get("option"),
                "linha": option_row,
            },
            after={
                "categoria": after.get("categoria"),
                "campo": after.get("campo"),
                "opcao": None,
                "linha": option_row,
            },
            metadata={"entidade": "opcao", "field_key": field_key, "option_row": option_row},
        )
        deferred_deletion = None
        if _supabase_mode():
            deferred_deletion = supabase_store.audit_catalog_option_deletion_pending_refresh(
                category_key,
                field_key,
                [result["option"]],
            )
        message = f"Opção excluída: {result['option']}."
        if deferred_deletion is not None:
            message += " Os campos técnicos existentes foram preservados; use o Refresh da categoria para remover a opção excluída e recalcular as descrições."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/campos/reordenar")
async def campos_reordenar_post(
    request: Request,
    category_key: str = Form(...),
    scope: str = Form(...),
    ordered_field_keys: list[str] = Form(...),
):
    try:
        before = _catalog_category_snapshot(category_key)
        result = excel_bancos.reorder_fields_by_description(category_key, scope, ordered_field_keys)
        after = _catalog_category_snapshot(category_key)
        _record_catalog_audit(
            request,
            "campo_reordenacao",
            category_key=category_key,
            summary=f"Ordem dos campos {result['scope']} atualizada em {result['category']}.",
            before={"categoria": before.get("categoria"), "campos": before.get("campos") or []},
            after={"categoria": after.get("categoria"), "campos": after.get("campos") or []},
            metadata={"entidade": "campo", "scope": scope},
        )
        message = f"Ordem atualizada em {result['scope']}."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/regras/adicionar")
async def regras_adicionar_post(
    request: Request,
    category_key: str = Form(...),
    rule_key: str = Form(""),
    source_type: str = Form("field"),
    source_field_key: str = Form(""),
    source_value: list[str] = Form(...),
    target_field_key: list[str] = Form([]),
    target_field_label: str = Form(""),
    target_field_scope: str = Form("secundaria"),
    action: str = Form("hide"),
    target_option_values: list[str] = Form([]),
):
    try:
        before = _catalog_rule_snapshot(category_key, [rule_key] if excel_bancos.clean_text(rule_key) else [])
        result = excel_bancos.add_conditional_rules(
            category_key,
            source_field_key,
            source_value,
            target_field_key,
            target_field_label,
            action,
            rule_key,
            source_type,
            target_option_values,
        )
        selected_target_keys = [
            excel_bancos.clean_text(value)
            for value in target_field_key
            if excel_bancos.clean_text(value)
        ]
        if action != "hide_option" and not selected_target_keys and excel_bancos.clean_text(target_field_label):
            catalog = excel_bancos.load_catalog()
            category = next((item for item in catalog["categories"] if item["key"] == category_key), None)
            if category is not None:
                for rule in category.get("conditional_rules") or []:
                    if rule.get("key") == result["rule"]["key"]:
                        if excel_bancos.clean_text(target_field_label):
                            rule["target_field_label"] = excel_bancos.clean_text(target_field_label)
                        rule["target_field_scope"] = excel_bancos.clean_text(target_field_scope) or "secundaria"
                        excel_bancos.save_catalog(catalog)
                        break
        result_rule_keys = [
            excel_bancos.clean_text(rule.get("key"))
            for rule in result.get("rules") or [result["rule"]]
            if excel_bancos.clean_text(rule.get("key"))
        ]
        after = _catalog_rule_snapshot(category_key, result_rule_keys)
        saved_count = len(result.get("rules") or [result["rule"]])
        _record_catalog_audit(
            request,
            "regra_alteracao" if excel_bancos.clean_text(rule_key) else "regra_criacao",
            category_key=category_key,
            summary=(
                "Regra condicional alterada."
                if excel_bancos.clean_text(rule_key)
                else f"{saved_count} regra(s) condicional(is) criada(s)."
            ),
            before=before,
            after=after,
            metadata={
                "entidade": "regra_condicional",
                "rule_key": excel_bancos.clean_text(rule_key),
                "rule_keys": result_rule_keys,
            },
        )
        message = (
            "Regra condicional salva."
            if saved_count == 1
            else f"{saved_count} regras condicionais salvas."
        )
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/regras/excluir")
async def regras_excluir_post(
    request: Request,
    category_key: str = Form(...),
    rule_key: str = Form(...),
):
    try:
        before = _catalog_rule_snapshot(category_key, [rule_key])
        excel_bancos.delete_conditional_rule(category_key, rule_key)
        after = _catalog_rule_snapshot(category_key, [rule_key])
        _record_catalog_audit(
            request,
            "regra_exclusao",
            category_key=category_key,
            summary="Regra condicional excluída.",
            before=before,
            after=after,
            metadata={"entidade": "regra_condicional", "rule_key": rule_key},
        )
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote('Regra condicional excluída.')}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/categorias/adicionar")
async def categorias_adicionar_post(request: Request, category_label: str = Form(...)):
    try:
        before = {"categorias": excel_bancos.list_categories()}
        result = excel_bancos.add_category(category_label)
        after = _catalog_category_snapshot(result["category_key"])
        _record_catalog_audit(
            request,
            "categoria_criacao",
            category_key=result["category_key"],
            category_label=result["category"],
            summary=f"Categoria {result['category']} criada.",
            before=before,
            after=after,
            metadata={"entidade": "categoria"},
        )
        message = f"Categoria criada: {result['category']}."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(result['category_key'])}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(url=f"/opcoes?erro={quote(str(exc))}", status_code=303)


@app.post("/categorias/editar")
async def categorias_editar_post(
    request: Request,
    category_key: str = Form(...),
    category_label: str = Form(...),
):
    try:
        before = _catalog_category_snapshot(category_key)
        result = excel_bancos.update_category(category_key, category_label)
        after = _catalog_category_snapshot(result["category_key"])
        _record_catalog_audit(
            request,
            "categoria_alteracao",
            category_key=result["category_key"],
            category_label=result["category"],
            summary=f"Categoria {result['category']} alterada.",
            before=before,
            after=after,
            metadata={"entidade": "categoria"},
        )
        message = f"Categoria atualizada: {result['category']}."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(result['category_key'])}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/categorias/excluir")
async def categorias_excluir_post(request: Request, category_key: str = Form(...)):
    try:
        before = _catalog_category_snapshot(category_key)
        result = excel_bancos.delete_category(category_key)
        after = _catalog_category_snapshot(category_key)
        _record_catalog_audit(
            request,
            "categoria_exclusao",
            category_key=category_key,
            category_label=(before.get("categoria") or {}).get("nome", ""),
            summary=f"Categoria {result['category']} excluída.",
            before=before,
            after=after,
            metadata={"entidade": "categoria"},
        )
        message = f"Categoria excluída: {result['category']}."
        active_category = excel_bancos.selected_category("")
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(active_category['key'])}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/grupos/adicionar")
async def grupos_adicionar_post(
    request: Request,
    category_key: str = Form(""),
    group_code: str = Form(...),
    group_label: str = Form(...),
    group_prefixes: str = Form(""),
):
    try:
        before = _catalog_group_snapshot()
        result = excel_bancos.add_pn_group(group_code, group_label, group_prefixes)
        after = _catalog_group_snapshot(result["code"])
        _record_catalog_audit(
            request,
            "grupo_criacao",
            category_key=category_key,
            summary=f"Grupo {result['code']} - {result['label']} criado.",
            before=before,
            after=after,
            metadata={"entidade": "grupo_sku", "group_code": result["code"]},
        )
        message = f"Grupo criado: {result['code']} - {result['label']}."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/grupos/editar")
async def grupos_editar_post(
    request: Request,
    category_key: str = Form(""),
    group_code: str = Form(...),
    group_label: str = Form(...),
    group_prefixes: str = Form(""),
):
    try:
        before = _catalog_group_snapshot(group_code)
        result = excel_bancos.update_pn_group(group_code, group_label, group_prefixes)
        after = _catalog_group_snapshot(result["code"])
        _record_catalog_audit(
            request,
            "grupo_alteracao",
            category_key=category_key,
            summary=f"Grupo {result['code']} - {result['label']} alterado.",
            before=before,
            after=after,
            metadata={"entidade": "grupo_sku", "group_code": result["code"]},
        )
        message = f"Grupo atualizado: {result['code']} - {result['label']}."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/campos/adicionar")
async def campos_adicionar_post(
    request: Request,
    category_key: str = Form(...),
    field_label: str = Form(...),
    field_scope: str = Form(...),
    field_selection_mode: str = Form(...),
    field_required: str = Form("sim"),
):
    try:
        before = _catalog_category_snapshot(category_key)
        result = excel_bancos.add_field(
            category_key,
            field_label,
            field_scope,
            field_selection_mode,
            field_required,
        )
        after = _catalog_category_snapshot(category_key)
        _record_catalog_audit(
            request,
            "campo_criacao",
            category_key=category_key,
            summary=f"Campo técnico {result['field']} criado.",
            before={"categoria": before.get("categoria"), "campos": before.get("campos") or []},
            after={"categoria": after.get("categoria"), "campos": after.get("campos") or []},
            metadata={"entidade": "campo", "field_label": result["field"]},
        )
        message = f"Campo criado: {result['field']}."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/campos/editar")
async def campos_editar_post(
    request: Request,
    category_key: str = Form(...),
    field_key: str = Form(...),
    field_label: str = Form(...),
    field_scope: str = Form(...),
    field_selection_mode: str = Form(...),
    field_required: str = Form("sim"),
):
    try:
        before = _catalog_field_snapshot(category_key, field_key)
        result = excel_bancos.update_field(
            category_key,
            field_key,
            field_label,
            field_scope,
            field_selection_mode,
            field_required,
        )
        after = _catalog_field_snapshot(category_key, field_key)
        _record_catalog_audit(
            request,
            "campo_alteracao",
            category_key=category_key,
            summary=f"Campo técnico {result['field']} alterado.",
            before=before,
            after=after,
            metadata={"entidade": "campo", "field_key": field_key},
        )
        message = f"Campo atualizado: {result['field']}."
        if request.headers.get("x-requested-with") == "XMLHttpRequest":
            return JSONResponse({"ok": True, "message": message, "result": result})
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        if request.headers.get("x-requested-with") == "XMLHttpRequest":
            return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.post("/campos/excluir")
async def campos_excluir_post(
    request: Request,
    category_key: str = Form(...),
    field_key: str = Form(...),
):
    try:
        before = _catalog_field_snapshot(category_key, field_key)
        result = excel_bancos.delete_field(category_key, field_key)
        after = _catalog_field_snapshot(category_key, field_key)
        _record_catalog_audit(
            request,
            "campo_exclusao",
            category_key=category_key,
            summary=f"Campo técnico {result['field']} excluído.",
            before=before,
            after=after,
            metadata={"entidade": "campo", "field_key": field_key},
        )
        message = f"Campo excluído: {result['field']}."
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&sucesso={quote(message)}",
            status_code=303,
        )
    except Exception as exc:
        return RedirectResponse(
            url=f"/opcoes?categoria={quote(category_key)}&erro={quote(str(exc))}",
            status_code=303,
        )


@app.get("/planilha", response_class=HTMLResponse)
async def planilha_page(request: Request, sucesso: str = "", erro: str = ""):
    if _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    return templates.TemplateResponse(
        request=request,
        name="planilha.html",
        context={
            "request": request,
            "workbooks": [] if bridge_store.save_via_bridge() else excel_bancos.list_workbooks(),
            "folders": [] if bridge_store.save_via_bridge() else excel_bancos.list_folders(),
            "workbook_path": _workbook_display_path(),
            "save_via_bridge": bridge_store.save_via_bridge(),
            "bridge_status": bridge_store.status(limit=5),
            "app_config": bridge_store.app_config(),
            "sucesso": sucesso,
            "erro": erro,
            "active_page": "planilha",
        },
    )


@app.post("/planilha")
async def planilha_post(
    workbook_select: str = Form(""),
    manual_workbook_path: str = Form(""),
    folder_select: str = Form(""),
    manual_folder_path: str = Form(""),
    workbook_name: str = Form(""),
    master_workbook_path: str = Form(""),
    master_workbook_url: str = Form(""),
):
    if _supabase_mode():
        return RedirectResponse(url="/cadastros", status_code=303)
    try:
        if bridge_store.save_via_bridge():
            config = bridge_store.save_app_config(master_workbook_path, master_workbook_url)
            message = "Planilha-mãe definida para o modo online."
            if config.get("master_workbook_path"):
                message += f" Caminho: {config['master_workbook_path']}"
            return RedirectResponse(url=f"/planilha?sucesso={quote(message)}", status_code=303)

        selected_workbook = excel_bancos.clean_text(manual_workbook_path) or excel_bancos.clean_text(workbook_select)
        selected_folder = excel_bancos.clean_text(manual_folder_path) or excel_bancos.clean_text(folder_select)

        if selected_workbook:
            path = excel_bancos.set_active_workbook(selected_workbook)
            message = f"Planilha existente definida: {path.name}"
        elif selected_folder:
            path = excel_bancos.set_active_workbook_from_folder(selected_folder, workbook_name)
            message = f"Planilha criada/definida: {path.name}"
        else:
            raise ValueError("Selecione uma planilha existente ou uma pasta para criar a planilha.")

        return RedirectResponse(url=f"/planilha?sucesso={quote(message)}", status_code=303)
    except Exception as exc:
        return RedirectResponse(url=f"/planilha?erro={quote(str(exc))}", status_code=303)


if __name__ == "__main__":
    if port_is_in_use():
        print(
            f"O Módulo de Cadastro já está aberto em http://{HOST}:{PORT}. "
            "Feche o servidor anterior se quiser iniciar novamente."
        )
    else:
        import uvicorn

        uvicorn.run("main:app", host=HOST, port=PORT, reload=False)
