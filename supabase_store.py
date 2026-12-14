import json
import hashlib
import os
import re
import tempfile
import urllib.error
import urllib.parse
import urllib.request
import uuid
from decimal import Decimal, InvalidOperation
from io import BytesIO
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

import excel_bancos
import revestimento_reconciliation
import technical_fields_reconciliation
from xlsx_templates import build_import_template


REGISTRATIONS_TABLE = "cadastro_registros"
DRAFTS_TABLE = "cadastro_rascunhos"
BOM_HEADERS_TABLE = "cadastro_bom_cabecalhos"
BOM_COMPONENTS_TABLE = "cadastro_bom_componentes"
LAYOUTS_TABLE = "layout_arquivos"
ITEM_PARAMETERS_TABLE = "cadastro_item_parametros"
AUDIT_TABLE = "cadastro_auditoria"
EQUIVALENCE_GROUPS_TABLE = "cadastro_grupos_equivalencia"
EQUIVALENCE_MEMBERS_TABLE = "cadastro_equivalencia_membros"
DOCUMENTOS_TABLE = "suprimentos_documentos"
LAYOUTS_BUCKET = "os-layouts"
EXPORT_DIR = Path(tempfile.gettempdir()) / "modulo-cadastro-exports"
ALL_CATEGORIES_KEY = "__all__"
REVIEW_PARENT_PREFIX = "REVISAO-"
DUPLICATE_PARENT_SEPARATOR = "__BOM__"
UNIT_OPTIONS = ["pc", "un", "cj", "ch", "br", "m", "mm"]
SKU_MIGRATION_FORM_KEY = "_sku_migration"
PREVIOUS_SKU_FORM_KEY = "_sku_anterior"
CANONICAL_SKU_GROUPS = {"10", "20", "30"}
AUDIT_ACTION_LABELS = {
    "pessoa_criacao": "Criação de pessoa (Suprimentos)",
    "pessoa_alteracao": "Alteração de pessoa (Suprimentos)",
    "pessoa_exclusao": "Exclusão de pessoa (Suprimentos)",
    "criacao": "Criação de cadastro",
    "alteracao": "Alteração de cadastro",
    "inativacao": "Inativação de cadastro",
    "reativacao": "Reativação de cadastro",
    "migracao_sku": "Migração de SKU",
    "exclusao": "Exclusão de cadastro",
    "estorno": "Estorno de alteração",
    "bom_criacao": "Criação de B.O.M.",
    "bom_alteracao": "Alteração de B.O.M.",
    "bom_exclusao": "Exclusão de B.O.M.",
    "parametro_criacao": "Criação de parâmetros",
    "parametro_alteracao": "Alteração de parâmetros",
    "parametro_exclusao": "Exclusão de parâmetros",
    "parametros_custo": "Carga de preço standard",
    "equivalencia_grupo_criacao": "Criação de grupo de alternativos",
    "equivalencia_grupo_alteracao": "Alteração de grupo de alternativos",
    "equivalencia_grupo_inativacao": "Inativação de grupo de alternativos",
    "equivalencia_grupo_reativacao": "Reativação de grupo de alternativos",
    "equivalencia_membro_criacao": "Inclusão de código alternativo",
    "equivalencia_membro_alteracao": "Alteração de código alternativo",
    "equivalencia_membro_inativacao": "Inativação de código alternativo",
    "equivalencia_membro_reativacao": "Reativação de código alternativo",
    "opcao_criacao": "Criação de opção",
    "opcao_alteracao": "Alteração de opção",
    "opcao_exclusao": "Exclusão de opção",
    "regra_criacao": "Criação de regra condicional",
    "regra_alteracao": "Alteração de regra condicional",
    "regra_exclusao": "Exclusão de regra condicional",
    "campo_criacao": "Criação de campo técnico",
    "campo_alteracao": "Alteração de campo técnico",
    "campo_exclusao": "Exclusão de campo técnico",
    "campo_reordenacao": "Reordenação de campo técnico",
    "categoria_criacao": "Criação de categoria",
    "categoria_alteracao": "Alteração de categoria",
    "categoria_exclusao": "Exclusão de categoria",
    "grupo_criacao": "Criação de grupo de SKU",
    "grupo_alteracao": "Alteração de grupo de SKU",
    "catalogo_importacao": "Importação de catálogo de opções e regras",
}


class SupabaseStoreError(RuntimeError):
    pass


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    # Compatibilidade com uploads legados que serializaram uma lista vazia
    # como texto. Esse valor não é uma opção do catálogo.
    return "" if text in {"[]", "[ ]"} else text


def normalize_unit(value: Any) -> str:
    return clean_text(value).lower()


def _sku_group_code(value: Any) -> str:
    """Return the canonical structural group encoded in a standard SKU."""
    sku = clean_text(value)
    prefix = sku[:2]
    return prefix if prefix in CANONICAL_SKU_GROUPS else ""


def unidade_options() -> list[str]:
    return list(UNIT_OPTIONS)


def status_to_active(value: Any, default: bool = True) -> bool:
    text = clean_text(value).upper()
    if not text:
        return default
    return text not in {
        "0",
        "FALSE",
        "NAO",
        "NÃO",
        "NO",
        "OFF",
        "INATIVO",
        "INATIVA",
        "INATIVADO",
        "INATIVADA",
        "DESATIVADO",
        "DESATIVADA",
        "CANCELADO",
        "CANCELADA",
        "OBSOLETO",
        "OBSOLETA",
        "BLOQUEADO",
        "BLOQUEADA",
    }


def save_mode() -> str:
    return clean_text(os.environ.get("CADASTRO_SAVE_MODE")).lower()


def enabled() -> bool:
    return save_mode() in {"supabase", "postgres", "database", "banco"}


def configured() -> bool:
    return bool(_supabase_url() and _service_key())


def status() -> dict[str, Any]:
    return {
        "enabled": enabled(),
        "configured": configured(),
        "url": _supabase_url(),
        "tables": [
            REGISTRATIONS_TABLE,
            DRAFTS_TABLE,
            BOM_HEADERS_TABLE,
            BOM_COMPONENTS_TABLE,
            LAYOUTS_TABLE,
            ITEM_PARAMETERS_TABLE,
            AUDIT_TABLE,
            EQUIVALENCE_GROUPS_TABLE,
            EQUIVALENCE_MEMBERS_TABLE,
        ],
    }


def display_target() -> str:
    if not enabled():
        return ""
    if _supabase_url():
        return f"Modo Supabase: {_supabase_url()} ({REGISTRATIONS_TABLE})"
    return "Modo Supabase: configure SUPABASE_URL e SUPABASE_SERVICE_ROLE_KEY"


def _supabase_url() -> str:
    raw = clean_text(os.environ.get("SUPABASE_URL")) or clean_text(os.environ.get("CADASTRO_SUPABASE_URL"))
    return raw.rstrip("/")


def _service_key() -> str:
    return (
        clean_text(os.environ.get("SUPABASE_SERVICE_ROLE_KEY"))
        or clean_text(os.environ.get("CADASTRO_SUPABASE_SERVICE_ROLE_KEY"))
    )


def _ensure_configured() -> None:
    if not enabled():
        raise SupabaseStoreError("Modo Supabase não está ativo.")
    if not _supabase_url():
        raise SupabaseStoreError("Configure SUPABASE_URL no Render.")
    if not _service_key():
        raise SupabaseStoreError("Configure SUPABASE_SERVICE_ROLE_KEY no Render.")


def _headers(prefer: str = "") -> dict[str, str]:
    key = _service_key()
    headers = {
        "apikey": key,
        "Authorization": f"Bearer {key}",
        "Content-Type": "application/json",
    }
    if prefer:
        headers["Prefer"] = prefer
    return headers


def _request(
    method: str,
    table: str,
    query: list[tuple[str, str]] | None = None,
    payload: Any = None,
    prefer: str = "",
) -> Any:
    _ensure_configured()
    query_string = urllib.parse.urlencode(query or [])
    url = f"{_supabase_url()}/rest/v1/{table}"
    if query_string:
        url = f"{url}?{query_string}"
    data = None
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    request = urllib.request.Request(url, data=data, headers=_headers(prefer), method=method)
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            body = response.read().decode("utf-8")
            return json.loads(body) if body else None
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="replace")
        raise SupabaseStoreError(f"Erro Supabase {exc.code}: {body}") from exc
    except urllib.error.URLError as exc:
        raise SupabaseStoreError(f"Não foi possível conectar ao Supabase: {exc}") from exc


def _audit_json(value: Any) -> Any:
    """Return a JSON-safe copy for immutable audit snapshots."""
    try:
        return json.loads(json.dumps(value, ensure_ascii=False, default=str))
    except (TypeError, ValueError):
        return clean_text(value)


def _audit_snapshot(value: Any) -> dict[str, Any]:
    if not isinstance(value, dict):
        return {}
    return _audit_json(value)


def _audit_diff(before: dict[str, Any], after: dict[str, Any]) -> dict[str, dict[str, Any]]:
    changes: dict[str, dict[str, Any]] = {}
    for key in sorted(set(before) | set(after)):
        old_value = before.get(key)
        new_value = after.get(key)
        if old_value != new_value:
            changes[key] = {"antes": _audit_json(old_value), "depois": _audit_json(new_value)}
    return changes


_AUDIT_ROLLBACK_ACTIONS = {"alteracao", "inativacao", "reativacao"}
_AUDIT_ROLLBACK_IGNORED_FIELDS = {
    "id",
    "created_at",
    "updated_at",
    "created_by",
    "created_by_user_id",
}
_AUDIT_ROLLBACK_REGISTRATION_FIELDS = {
    "category_label",
    "sheet",
    "descricao_primaria",
    "descricao_secundaria",
    "sufixo",
    "unidade",
    "ativo",
    "caracteres_primario",
    "caracteres_secundario",
    "form_values",
    "field_values",
    "field_codes",
    "search_text",
}


def audit_event_rollback_block_reason(event: dict[str, Any]) -> str:
    """Explain why an audit event cannot safely restore a catalog registration."""
    action = clean_text(event.get("action")).lower()
    if action not in _AUDIT_ROLLBACK_ACTIONS:
        return "Este tipo de evento não pode ser estornado por esta ação."
    if not clean_text(event.get("registration_id")):
        return "O evento não está vinculado a um cadastro específico."

    details = event.get("details") if isinstance(event.get("details"), dict) else {}
    before = details.get("antes")
    after = details.get("depois")
    if not isinstance(before, dict) or not isinstance(after, dict):
        return "O evento não possui os estados completos de antes e depois."

    context = details.get("contexto") if isinstance(details.get("contexto"), dict) else {}
    if context.get("origem") == "sincronizacao_bom":
        return "Este evento sincroniza o indicador derivado da B.O.M.; reverta a própria B.O.M."
    if context.get("replacement_sku"):
        return "Este evento faz parte de uma migração de SKU, que exige reversão conjunta."
    if before.get("sku") != after.get("sku") or before.get("category_key") != after.get("category_key"):
        return "O evento altera SKU ou categoria e exige reversão conjunta da migração."
    for snapshot in (before, after):
        form_values = snapshot.get("form_values")
        if isinstance(form_values, dict) and form_values.get(SKU_MIGRATION_FORM_KEY):
            return "O cadastro está vinculado a uma migração de SKU."

    changed_fields = set(_audit_diff(before, after)) - _AUDIT_ROLLBACK_IGNORED_FIELDS
    if not changed_fields:
        return "O evento não contém campos do cadastro que possam ser restaurados."
    unsupported_fields = changed_fields - _AUDIT_ROLLBACK_REGISTRATION_FIELDS
    if unsupported_fields:
        return "O evento contém campos que não podem ser restaurados com segurança."
    if any(field not in before or field not in after for field in changed_fields):
        return "O evento não contém snapshots completos dos campos alterados."
    return ""


def _record_audit_event(
    action: str,
    *,
    actor: str = "",
    actor_user_id: int | str | None = None,
    registration_id: int | str | None = None,
    sku: str = "",
    previous_sku: str = "",
    category_key: str = "",
    category_label: str = "",
    summary: str = "",
    before: dict[str, Any] | None = None,
    after: dict[str, Any] | None = None,
    metadata: dict[str, Any] | None = None,
) -> None:
    """Persist one immutable, human-readable catalog audit event."""
    before_snapshot = _audit_snapshot(before or {})
    after_snapshot = _audit_snapshot(after or {})
    details: dict[str, Any] = {
        "antes": before_snapshot or None,
        "depois": after_snapshot or None,
        "alteracoes": _audit_diff(before_snapshot, after_snapshot),
    }
    if metadata:
        details["contexto"] = _audit_json(metadata)
    payload = {
        "registration_id": int(registration_id) if registration_id not in (None, "") else None,
        "actor_user_id": _optional_positive_int(actor_user_id),
        "sku": clean_text(sku),
        "previous_sku": clean_text(previous_sku),
        "category_key": clean_text(category_key),
        "category_label": clean_text(category_label),
        "action": clean_text(action).lower() or "alteracao",
        "actor": clean_text(actor) or "sistema",
        "summary": clean_text(summary),
        "details": details,
    }
    _request("POST", AUDIT_TABLE, payload=payload, prefer="return=minimal")


def _audit_date_value(value: str, *, end: bool = False) -> str:
    text = clean_text(value)
    if not text:
        return ""
    try:
        parsed = datetime.strptime(text, "%Y-%m-%d").replace(tzinfo=timezone.utc)
    except ValueError:
        return ""
    if end:
        parsed = parsed.replace(hour=0, minute=0, second=0, microsecond=0)
        parsed = parsed + timedelta(days=1)
    return parsed.isoformat().replace("+00:00", "Z")


EXTERNAL_TIME_FIELDS = (
    "fornecimento_dias",
    "transporte_dias",
    "recebimento_dias",
    "inspecao_recebimento_dias",
    "estocagem_dias",
    "expedicao_dias",
    "montagem_kit_dias",
)
INTERNAL_TIME_FIELDS = (
    "setup_dias",
    "producao_dias",
    "liberacao_dias",
)
ITEM_PARAMETER_EXPORT_FIELDS = (
    "origem_fabricacao",
    "unidade_tempo",
    *EXTERNAL_TIME_FIELDS,
    *INTERNAL_TIME_FIELDS,
    "preco_compra",
    "updated_at",
)


def _nonnegative_decimal(
    value: Any,
    label: str,
    *,
    nullable: bool = False,
    places: str = "0.001",
) -> str | None:
    raw = clean_text(value).replace("R$", "").replace(" ", "")
    if nullable and not raw:
        return None
    if not raw:
        raw = "0"
    if "," in raw and "." in raw:
        raw = raw.replace(".", "").replace(",", ".")
    else:
        raw = raw.replace(",", ".")
    try:
        number = Decimal(raw)
    except (InvalidOperation, ValueError) as exc:
        raise SupabaseStoreError(f"{label}: informe um número válido.") from exc
    if not number.is_finite() or number < 0:
        raise SupabaseStoreError(f"{label}: informe um valor maior ou igual a zero.")
    return format(number.quantize(Decimal(places)), "f")


def get_item_parameter(registration_id: int | str) -> dict[str, Any] | None:
    rows = _request(
        "GET",
        ITEM_PARAMETERS_TABLE,
        [
            ("select", "*"),
            ("registration_id", f"eq.{clean_text(registration_id)}"),
            ("limit", "1"),
        ],
    ) or []
    return rows[0] if rows else None


def item_parameter_summary() -> dict[str, dict[str, Any]]:
    """Return a compact map without making one request per catalog row.

    The empty fallback keeps the catalog usable while the additive migration is
    being staged, but the parameter screen itself still reports a missing table.
    """
    try:
        rows = _request_all(
            ITEM_PARAMETERS_TABLE,
            [("select", "registration_id,sku,origem_fabricacao,source_hash,updated_at")],
        )
    except SupabaseStoreError as exc:
        if "cadastro_item_parametros" in str(exc) and (
            "PGRST205" in str(exc) or "does not exist" in str(exc)
        ):
            return {}
        raise
    return {clean_text(row.get("registration_id")): row for row in rows}


def item_parameters_for_export() -> dict[str, dict[str, Any]]:
    """Obtém todos os parâmetros em uma única leitura para a exportação geral."""
    try:
        rows = _request_all(
            ITEM_PARAMETERS_TABLE,
            [("select", ",".join(("registration_id", "sku", *ITEM_PARAMETER_EXPORT_FIELDS)))],
            limit=10000,
        )
    except SupabaseStoreError as exc:
        if "cadastro_item_parametros" in str(exc) and (
            "PGRST205" in str(exc) or "does not exist" in str(exc)
        ):
            return {}
        raise
    return {clean_text(row.get("registration_id")): row for row in rows}


def _decimal_value(value: Any) -> Decimal | None:
    if value is None or clean_text(value) == "":
        return None
    try:
        parsed = Decimal(str(value))
    except (InvalidOperation, ValueError):
        return None
    return parsed if parsed.is_finite() else None


def item_average_costs_for_export(skus: list[str], limit_per_sku: int = 10) -> dict[str, dict[str, Any]]:
    """Calcula a mesma média ponderada do cartão de parâmetros em lote.

    A consulta lê somente recebimentos físicos confirmados. Fazer o cálculo em
    lote evita uma chamada RPC por SKU na exportação de todas as categorias.
    """
    requested_skus = {clean_text(sku).upper() for sku in skus if clean_text(sku)}
    if not requested_skus:
        return {}

    receipts = _request_all(
        "erp_goods_receipts",
        [("select", "id,data_recebimento,created_at"), ("status", "eq.CONFIRMADO")],
        limit=100000,
    )
    receipt_dates = {
        clean_text(receipt.get("id")): (
            clean_text(receipt.get("data_recebimento")),
            clean_text(receipt.get("created_at")),
        )
        for receipt in receipts
        if clean_text(receipt.get("id"))
    }
    if not receipt_dates:
        return {}

    lines = _request_all(
        "erp_goods_receipt_lines",
        [
            ("select", "id,goods_receipt_id,sku_codigo,valor_unitario_real,quantidade_aprovada"),
            ("quantidade_aprovada", "gt.0"),
            ("valor_unitario_real", "gt.0"),
        ],
        limit=100000,
    )
    grouped: dict[str, list[tuple[str, str, str, Decimal, Decimal]]] = {}
    for line in lines:
        sku = clean_text(line.get("sku_codigo")).upper()
        receipt_id = clean_text(line.get("goods_receipt_id"))
        if sku not in requested_skus or receipt_id not in receipt_dates:
            continue
        price = _decimal_value(line.get("valor_unitario_real"))
        quantity = _decimal_value(line.get("quantidade_aprovada"))
        if price is None or quantity is None or price <= 0 or quantity <= 0:
            continue
        receipt_date, created_at = receipt_dates[receipt_id]
        grouped.setdefault(sku, []).append(
            (receipt_date, created_at, clean_text(line.get("id")), price, quantity)
        )

    result: dict[str, dict[str, Any]] = {}
    bounded_limit = max(1, min(int(limit_per_sku), 100))
    for sku, entries in grouped.items():
        recent = sorted(entries, key=lambda item: item[:3], reverse=True)[:bounded_limit]
        total_quantity = sum((item[4] for item in recent), Decimal("0"))
        if total_quantity <= 0:
            continue
        average = (sum((item[3] * item[4] for item in recent), Decimal("0")) / total_quantity).quantize(Decimal("0.0001"))
        result[sku] = {
            "preco_medio": float(average),
            "quantidade_total": float(total_quantity),
            "entradas_consideradas": len(recent),
            "ultima_entrada": max(item[0] or item[1] for item in recent),
        }
    return result


def all_export_technical_fields(rows: list[dict[str, Any]]) -> list[dict[str, str]]:
    """Retorna uma coluna por chave técnica, incluindo campos de toda categoria."""
    fields_by_key: dict[str, dict[str, str]] = {}
    catalog = excel_bancos.load_catalog()
    for category in catalog.get("categories") or []:
        category_key = clean_text(category.get("key"))
        if not category_key or category_key == excel_bancos.LEGACY_CJ_BCO_CATEGORY_KEY:
            continue
        for field in excel_bancos.get_banco_fields_for_display(category_key):
            field_key = clean_text(field.get("key"))
            if field_key and field_key not in fields_by_key:
                fields_by_key[field_key] = {
                    "key": field_key,
                    "label": clean_text(field.get("label")) or field_key,
                }
    # Preserva valores legados que existem nos registros, mesmo se o campo foi
    # removido posteriormente do catálogo. Assim, a exportação geral não perde
    # nenhuma informação técnica histórica.
    for row in rows:
        values = row.get("field_values") if isinstance(row.get("field_values"), dict) else {}
        for field_key in values:
            key = clean_text(field_key)
            if key and key not in fields_by_key:
                fields_by_key[key] = {"key": key, "label": key.replace("_", " ").upper()}
    return sorted(fields_by_key.values(), key=lambda field: excel_bancos.normalize_label(field["label"]))


def get_item_average_cost(sku: str, limit: int = 10) -> dict[str, Any]:
    result = _request(
        "POST",
        "rpc/cadastro_calcular_preco_medio",
        payload={"p_sku": clean_text(sku), "p_limite": max(1, min(int(limit), 100))},
    )
    if isinstance(result, list):
        result = result[0] if result else {}
    return result if isinstance(result, dict) else {}


def save_item_parameter(
    registration: dict[str, Any],
    values: dict[str, Any],
    actor: str,
    *,
    source_type: str = "MANUAL",
    source_file: str = "",
    source_sheet: str = "",
    source_row: int | None = None,
    source_hash: str = "",
) -> dict[str, Any]:
    origin = clean_text(values.get("origem_fabricacao")).upper()
    if not origin and clean_text(values.get("preco_compra")):
        # Price-only entries must not invent manufacturing origin or lead time,
        # nor clear existing times when the caller changes just the cost.
        current = get_item_parameter(registration["id"])
        payload = {
            "preco_compra": _nonnegative_decimal(values.get("preco_compra"), "Preço standard", nullable=True, places="0.0001"),
            "updated_by": clean_text(actor) or "sistema:cadastro",
        }
        if current:
            rows = _request("PATCH", ITEM_PARAMETERS_TABLE,
                            [("registration_id", f"eq.{int(registration['id'])}")],
                            payload=payload, prefer="return=representation") or []
        else:
            payload.update(registration_id=int(registration["id"]), sku=clean_text(registration.get("sku")),
                           origem_fabricacao=None, source_type=clean_text(source_type).upper() or "MANUAL",
                           source_file=clean_text(source_file), source_sheet=clean_text(source_sheet),
                           source_row=int(source_row) if source_row else None, source_hash=clean_text(source_hash))
            rows = _request("POST", ITEM_PARAMETERS_TABLE, payload=payload, prefer="return=representation") or []
        return rows[0] if rows else payload
    if origin not in {"INTERNA", "EXTERNA"}:
        raise SupabaseStoreError("Selecione fabricação INTERNA ou EXTERNA.")

    payload: dict[str, Any] = {
        "registration_id": int(registration["id"]),
        "sku": clean_text(registration.get("sku")),
        "origem_fabricacao": origin,
        "unidade_tempo": "DIA_UTIL",
        "updated_by": clean_text(actor) or "sistema:cadastro",
        "source_type": clean_text(source_type).upper() or "MANUAL",
        "source_file": clean_text(source_file),
        "source_sheet": clean_text(source_sheet),
        "source_row": int(source_row) if source_row else None,
        "source_hash": clean_text(source_hash),
    }
    labels = {
        "fornecimento_dias": "Fornecimento",
        "transporte_dias": "Transporte",
        "recebimento_dias": "Recebimento",
        "inspecao_recebimento_dias": "Inspeção de recebimento",
        "estocagem_dias": "Estocagem",
        "expedicao_dias": "Tempo de expedição",
        "montagem_kit_dias": "Tempo de montagem do kit",
        "setup_dias": "Setup",
        "producao_dias": "Produção",
        "liberacao_dias": "Liberação",
    }
    active_fields = EXTERNAL_TIME_FIELDS if origin == "EXTERNA" else INTERNAL_TIME_FIELDS
    inactive_fields = INTERNAL_TIME_FIELDS if origin == "EXTERNA" else EXTERNAL_TIME_FIELDS
    for field in active_fields:
        payload[field] = _nonnegative_decimal(values.get(field), labels[field])
    for field in inactive_fields:
        payload[field] = "0.000"
    payload["preco_compra"] = (
        _nonnegative_decimal(
            values.get("preco_compra"),
            "Preço de compra",
            nullable=True,
            places="0.0001",
        )
    )

    rows = _request(
        "POST",
        ITEM_PARAMETERS_TABLE,
        [("on_conflict", "registration_id")],
        payload=payload,
        prefer="resolution=merge-duplicates,return=representation",
    ) or []
    return rows[0] if rows else payload


def _reassign_item_parameter(
    old_registration_id: int | str,
    new_registration_id: int | str,
    new_sku: str,
    actor: str = "",
) -> bool:
    try:
        rows = _request(
            "PATCH",
            ITEM_PARAMETERS_TABLE,
            [("registration_id", f"eq.{clean_text(old_registration_id)}")],
            payload={
                "registration_id": int(new_registration_id),
                "sku": clean_text(new_sku),
                **({"updated_by": clean_text(actor)} if clean_text(actor) else {}),
            },
            prefer="return=representation",
        ) or []
    except SupabaseStoreError as exc:
        # The catalog migration must remain backward-compatible while this
        # additive table is being staged in production.
        if "cadastro_item_parametros" in str(exc) and (
            "PGRST205" in str(exc) or "does not exist" in str(exc)
        ):
            return False
        raise
    return bool(rows)


def _storage_request(path: str) -> tuple[bytes, dict[str, str]]:
    """Baixa um PDF privado da biblioteca de layouts pelo backend."""
    _ensure_configured()
    object_path = urllib.parse.quote(path.lstrip("/"), safe="/")
    request = urllib.request.Request(
        f"{_supabase_url()}/storage/v1/object/{LAYOUTS_BUCKET}/{object_path}",
        headers=_headers(),
        method="GET",
    )
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            return response.read(), dict(response.headers.items())
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="replace")
        raise SupabaseStoreError(f"Erro ao baixar layout {exc.code}: {body}") from exc
    except urllib.error.URLError as exc:
        raise SupabaseStoreError(f"Não foi possível baixar o layout: {exc}") from exc


def list_layouts() -> list[dict[str, Any]]:
    """Lista layouts e a quantidade de O.S. que os referencia."""
    layouts = _request_all(
        LAYOUTS_TABLE,
        [("select", "id,nome_original,nome_exibicao,mime_type,tamanho_bytes,criado_por,created_at,updated_at")],
    )
    documentos = _request_all(
        DOCUMENTOS_TABLE,
        [("select", "layout_arquivo_id"), ("layout_arquivo_id", "not.is.null")],
    )
    usos: dict[str, int] = {}
    for documento in documentos:
        layout_id = clean_text(documento.get("layout_arquivo_id"))
        if layout_id:
            usos[layout_id] = usos.get(layout_id, 0) + 1
    for layout in layouts:
        layout["uso_os"] = usos.get(clean_text(layout.get("id")), 0)
    return sorted(layouts, key=lambda item: clean_text(item.get("updated_at")), reverse=True)


def get_layout(layout_id: str) -> dict[str, Any] | None:
    rows = _request(
        "GET",
        LAYOUTS_TABLE,
        [
            ("select", "id,storage_bucket,storage_path,nome_original,nome_exibicao,mime_type,tamanho_bytes"),
            ("id", f"eq.{clean_text(layout_id)}"),
            ("limit", "1"),
        ],
    ) or []
    return rows[0] if rows else None


def rename_layout(layout_id: str, nome_exibicao: str) -> dict[str, Any]:
    nome = clean_text(nome_exibicao)
    if not nome:
        raise SupabaseStoreError("Informe um nome para o layout.")
    rows = _request(
        "PATCH",
        LAYOUTS_TABLE,
        [("id", f"eq.{clean_text(layout_id)}")],
        {"nome_exibicao": nome},
        prefer="return=representation",
    ) or []
    if not rows:
        raise SupabaseStoreError("Layout não encontrado.")
    return rows[0]


def download_layout(layout_id: str) -> tuple[bytes, dict[str, Any]]:
    layout = get_layout(layout_id)
    if not layout:
        raise SupabaseStoreError("Layout não encontrado.")
    if clean_text(layout.get("storage_bucket")) != LAYOUTS_BUCKET:
        raise SupabaseStoreError("O layout informado não pertence à biblioteca de O.S.")
    storage_path = clean_text(layout.get("storage_path"))
    if not storage_path:
        raise SupabaseStoreError("O layout não possui arquivo armazenado.")
    content, _response_headers = _storage_request(storage_path)
    return content, layout


def _request_all(table: str, params: list[tuple[str, str]], limit: int | None = 10000) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    page_size = 1000
    while limit is None or len(rows) < limit:
        batch = _request(
            "GET",
            table,
            [
                *params,
                ("limit", str(page_size if limit is None else min(page_size, limit - len(rows)))),
                ("offset", str(len(rows))),
            ],
        ) or []
        rows.extend(batch)
        if len(batch) < page_size:
            break
    return rows


def _request_all_in(
    table: str, params: list[tuple[str, str]], column: str, values: list[Any],
) -> list[dict[str, Any]]:
    """Keep PostgREST URLs small and paginate every batch without losing rows."""
    codes = list(dict.fromkeys(clean_text(value) for value in values if clean_text(value)))
    rows: list[dict[str, Any]] = []
    for start in range(0, len(codes), 100):
        rows.extend(_request_all(
            table, [*params, (column, _in_filter(codes[start:start + 100]))], limit=None,
        ))
    return rows


def _is_missing_column_error(exc: Exception, column: str) -> bool:
    text = str(exc).lower()
    column = column.lower()
    return column in text and (
        "does not exist" in text
        or "could not find" in text
        or "schema cache" in text
        or "pgrst204" in text
    )


def _without_filter(params: list[tuple[str, str]], key: str) -> list[tuple[str, str]]:
    return [(param_key, value) for param_key, value in params if param_key != key]


def _category(category_key: str) -> dict[str, Any]:
    catalog = excel_bancos.load_catalog()
    return excel_bancos._find_category(catalog, category_key)


def _sheet_name(category: dict[str, Any]) -> str:
    return excel_bancos._safe_sheet_title(category.get("sheet_name") or category.get("label") or "Categoria")


def _initial_sku(code_prefix: str) -> str:
    return f"{code_prefix}0001"


def _next_sku(category: dict[str, Any], fields: list[dict[str, Any]], form_data: Any) -> str:
    code_prefix = excel_bancos.pn_code_prefix(category, fields, form_data)
    rows = _request(
        "GET",
        REGISTRATIONS_TABLE,
        [
            ("select", "sku"),
            ("category_key", f"eq.{category['key']}"),
            ("sku", f"like.{code_prefix}%"),
            ("order", "sku.desc"),
            ("limit", "1"),
        ],
    )
    last_code = ""
    if rows:
        last_code = clean_text(rows[0].get("sku"))
    if not last_code or not last_code.isdigit():
        return _initial_sku(code_prefix)
    return str(int(last_code) + 1).zfill(len(last_code))


def _field_groups(fields: list[dict[str, Any]], form_data: Any) -> dict[str, list[str]]:
    groups: dict[str, list[str]] = {}
    is_bank_category = any(field.get("key") == "cj_layout" for field in fields)
    group_code = excel_bancos.pn_group_code(fields, form_data)
    if is_bank_category and excel_bancos.is_banco_conjunto(form_data):
        group_code = excel_bancos.CONJUNTO_BANCO_GROUP_CODE
    if group_code:
        groups[excel_bancos.PN_GROUP_FORM_KEY] = [group_code]
    for field in fields:
        values = excel_bancos._serialize_field_values(field, form_data)
        if is_bank_category and field.get("key") == "pre_fixo" and group_code == excel_bancos.CONJUNTO_BANCO_GROUP_CODE:
            values = ["8- CJ"]
        groups[field["key"]] = values
    return groups


def _field_values(fields: list[dict[str, Any]], groups: dict[str, list[str]]) -> dict[str, str]:
    values: dict[str, str] = {}
    for field in fields:
        selected = groups.get(field["key"]) or []
        values[field["key"]] = excel_bancos._format_field_saved_value(field, selected) if selected else ""
    return values


def _field_codes(fields: list[dict[str, Any]], groups: dict[str, list[str]]) -> dict[str, str]:
    codes: dict[str, str] = {}
    for field in fields:
        if field["key"] == "cj_layout":
            codes[field["key"]] = ""
            continue
        selected = groups.get(field["key"]) or []
        field_codes = [excel_bancos.option_code(value) for value in selected if excel_bancos.option_code(value)]
        codes[field["key"]] = " | ".join(field_codes)
    return codes


def _search_text(*parts: Any) -> str:
    return excel_bancos.normalize_label(" ".join(clean_text(part) for part in parts if clean_text(part)))


def _catalog_search_filter(term: str, sku_column: str) -> tuple[str, str]:
    text_filter = f"ilike.*{term}*"
    if term.isascii() and term.isdecimal():
        # Older records can have the description, but not the SKU, in search_text.
        # Keep the text match too so existing searches with numeric terms still work.
        return ("or", f"({sku_column}.eq.{term},search_text.{text_filter})")
    return ("search_text", text_filter)


def _is_missing_bom_code(value: Any) -> bool:
    text = clean_text(value)
    normalized = excel_bancos.normalize_label(text)
    return not text or text == "0" or normalized in {"N D", "ND", "N A"} or text.upper() == "#N/A"


def _review_parent_key(seed: str) -> str:
    digest = hashlib.sha1(clean_text(seed).encode("utf-8")).hexdigest()[:12].upper()
    return f"{REVIEW_PARENT_PREFIX}{digest}"


def _duplicate_parent_key(parent_sku: str, seed: str) -> str:
    digest = hashlib.sha1(clean_text(seed).encode("utf-8")).hexdigest()[:10].upper()
    return f"{clean_text(parent_sku)}{DUPLICATE_PARENT_SEPARATOR}{digest}"


def _base_parent_sku(parent_sku: str) -> str:
    text = clean_text(parent_sku)
    if DUPLICATE_PARENT_SEPARATOR in text:
        return text.split(DUPLICATE_PARENT_SEPARATOR, 1)[0]
    return text


def _optional_positive_int(value: Any) -> int | None:
    try:
        parsed = int(value or 0)
    except (TypeError, ValueError):
        return None
    return parsed if parsed > 0 else None


def _source_with_review(source: str, reasons: list[str]) -> str:
    base = clean_text(source) or "cadastro"
    cleaned = list(dict.fromkeys(clean_text(reason) for reason in reasons if clean_text(reason)))
    if not cleaned:
        return base
    return f"{base}|needs_review:{','.join(cleaned)}"


def _review_reasons(source: str) -> list[str]:
    marker = "needs_review:"
    text = clean_text(source)
    if marker not in text:
        return []
    return [part.strip() for part in text.split(marker, 1)[1].split("|", 1)[0].split(",") if part.strip()]


def _review_reason_label(reason: str) -> str:
    labels = {
        "parent_code": "Item pai sem codigo",
        "component_code": "Item filho sem codigo",
        "component_inactive": "Item filho inativo no cadastro",
        "quantity_default": "Quantidade ajustada para 1",
        "empty_component": "Linha de componente incompleta",
        "duplicate_parent": "Item pai duplicado no diretorio",
    }
    return labels.get(clean_text(reason), clean_text(reason))


def _display_bom_code(value: Any) -> str:
    text = clean_text(value)
    if DUPLICATE_PARENT_SEPARATOR in text:
        return _base_parent_sku(text)
    if text.startswith(REVIEW_PARENT_PREFIX) or _is_missing_bom_code(text):
        return ""
    return text


def _full_description(row: dict[str, Any]) -> str:
    return clean_text(row.get("descricao_primaria"))


def _catalog_data_by_sku(skus: list[Any]) -> dict[str, dict[str, Any]]:
    codes = list(dict.fromkeys(clean_text(sku) for sku in skus if clean_text(sku)))
    if not codes:
        return {}
    rows = _request_all_in(
        REGISTRATIONS_TABLE,
        [
            ("select", "sku,descricao_primaria,unidade,ativo"),
            ("order", "sku.asc"),
        ],
        "sku", codes,
    )
    catalog_data: dict[str, dict[str, Any]] = {}
    for row in rows:
        sku = clean_text(row.get("sku"))
        if not sku:
            continue
        candidate = {
            "descricao_primaria": clean_text(row.get("descricao_primaria")),
            "unidade": normalize_unit(row.get("unidade")),
            "ativo": row.get("ativo") is not False,
        }
        current = catalog_data.get(sku)
        if current is None or (candidate["ativo"] and not current.get("ativo", True)):
            catalog_data[sku] = candidate
    return catalog_data


def _registration_description_identity(
    primaria: Any,
    secundaria: Any,
    unidade: Any = "",
) -> tuple[str, str, str]:
    """Normalize the product identity shown in the registration screen.

    ``sufixo`` is intentionally not part of this identity: it can be produced
    by technical serialization (for example, ``N/A`` versus blank) without
    changing the product description presented to the user.
    """
    return (
        excel_bancos.normalize_option_label(primaria),
        excel_bancos.normalize_option_label(secundaria),
        normalize_unit(unidade),
    )


def _find_duplicate_registration(
    category_key: str,
    primaria: str,
    secundaria: str,
    sufixo: str = "",
    unidade: str = "",
    exclude_id: int | str | None = None,
    field_values: dict[str, Any] | None = None,
    include_inactive: bool = False,
) -> dict[str, Any] | None:
    """Find an existing registration with the same displayed identity.

    The generated SKU is intentionally different for every new registration,
    so checking the SKU alone does not prevent the same product from being
    registered twice. The comparison is scoped to the category and ignores
    formatting differences while preserving the content of parenthesized
    options.
    """
    del sufixo
    identity = _registration_description_identity(primaria, secundaria, unidade)
    field_identity = excel_bancos._duplicate_field_identity(field_values or {})
    if not any(identity) and not field_identity:
        return None
    query = [
        ("select", "id,sku,descricao_primaria,descricao_secundaria,sufixo,unidade,field_values,form_values"),
        ("category_key", f"eq.{clean_text(category_key)}"),
    ]
    if not include_inactive:
        query.append(("ativo", "is.true"))
    try:
        rows = _request_all(REGISTRATIONS_TABLE, query, limit=10000)
    except SupabaseStoreError as exc:
        if include_inactive or not _is_missing_column_error(exc, "ativo"):
            raise
        rows = _request_all(REGISTRATIONS_TABLE, [param for param in query if param[0] != "ativo"], limit=10000)
    excluded = clean_text(exclude_id)
    for row in rows:
        if excluded and clean_text(row.get("id")) == excluded:
            continue
        candidate_field_identity = excel_bancos._duplicate_field_identity(
            row.get("field_values") if isinstance(row.get("field_values"), dict) else row.get("form_values") or {}
        )
        if field_identity and candidate_field_identity:
            if (
                candidate_field_identity == field_identity
                and normalize_unit(row.get("unidade")) == normalize_unit(unidade)
            ):
                return row
            continue
        candidate_identity = _registration_description_identity(
            row.get("descricao_primaria"),
            row.get("descricao_secundaria"),
            row.get("unidade"),
        )
        if candidate_identity == identity:
            return row
    return None


def _duplicate_exists(
    category_key: str,
    primaria: str,
    secundaria: str,
    exclude_id: int | str | None = None,
    *,
    sufixo: str = "",
    unidade: str = "",
    field_values: dict[str, Any] | None = None,
    include_inactive: bool = False,
) -> bool:
    """Compatibility hook for callers that only need a boolean result."""
    return _find_duplicate_registration(
        category_key,
        primaria,
        secundaria,
        sufixo=sufixo,
        unidade=unidade,
        field_values=field_values,
        exclude_id=exclude_id,
        include_inactive=include_inactive,
    ) is not None


def _duplicate_registration_error(row: dict[str, Any]) -> SupabaseStoreError:
    sku = clean_text(row.get("sku")) or "já existente"
    return SupabaseStoreError(
        f"Cadastro duplicado: a mesma composição já está cadastrada no SKU {sku}."
    )


def _registration_payload(
    category: dict[str, Any],
    fields: list[dict[str, Any]],
    form_data: Any,
    sku: str,
    default_active: bool,
) -> tuple[dict[str, Any], dict[str, str], bool]:
    if category["key"] == excel_bancos.DEFAULT_CATEGORY_KEY:
        excel_bancos._validate_banco_dependencies(fields, form_data)
        excel_bancos._validate_visible_field_requirements(fields, category["key"], form_data)
    excel_bancos._validate_hidden_option_values(fields, category["key"], form_data)

    descriptions = excel_bancos.build_descriptions(fields, form_data, category["key"])
    groups = _field_groups(fields, form_data)
    field_values = _field_values(fields, groups)
    field_codes = _field_codes(fields, groups)
    unidade = normalize_unit(form_data.get("unidade"))
    ativo = status_to_active(form_data.get("ativo"), default=default_active)
    possui_bom = excel_bancos.requires_component_bom(fields, form_data)
    groups[excel_bancos.BOM_FORM_KEY] = possui_bom
    payload = {
        "category_key": category["key"],
        "category_label": category["label"],
        "sheet": _sheet_name(category),
        "sku": sku,
        "descricao_primaria": descriptions["primaria"],
        "descricao_secundaria": descriptions["secundaria"],
        "sufixo": descriptions.get("sufixo") or "",
        "unidade": unidade,
        "ativo": ativo,
        "caracteres_primario": len(descriptions["primaria"]),
        "caracteres_secundario": len(descriptions["secundaria"]),
        "form_values": groups,
        "field_values": field_values,
        "field_codes": field_codes,
        "search_text": _search_text(
            sku,
            category["label"],
            descriptions["primaria"],
            descriptions["secundaria"],
            unidade,
            " ".join(field_values.values()),
        ),
    }
    return payload, descriptions, possui_bom


def save_registration(
    form_data: Any,
    actor: str = "",
    actor_user_id: int | str | None = None,
) -> dict[str, Any]:
    category_key = clean_text(form_data.get("categoria"))
    category = _category(category_key)
    fields = excel_bancos.get_banco_fields(category["key"])
    sku = _next_sku(category, fields, form_data)
    payload, descriptions, possui_bom = _registration_payload(category, fields, form_data, sku, True)
    duplicate = _find_duplicate_registration(
        category["key"],
        payload.get("descricao_primaria"),
        payload.get("descricao_secundaria"),
        sufixo=payload.get("sufixo"),
        unidade=payload.get("unidade"),
        field_values=payload.get("field_values"),
        include_inactive=False,
    )
    if duplicate:
        raise _duplicate_registration_error(duplicate)
    creation_actor = clean_text(actor) or "sistema:cadastro"
    creation_actor_user_id = _optional_positive_int(actor_user_id)
    payload["created_by"] = creation_actor
    payload["created_by_user_id"] = creation_actor_user_id
    unidade = clean_text(payload.get("unidade"))
    ativo = bool(payload.get("ativo"))
    rows = _request("POST", REGISTRATIONS_TABLE, payload=payload, prefer="return=representation")
    row = rows[0] if rows else payload
    if clean_text(actor):
        _record_audit_event(
            "criacao",
            actor=creation_actor,
            actor_user_id=creation_actor_user_id,
            registration_id=row.get("id"),
            sku=row.get("sku") or sku,
            category_key=category["key"],
            category_label=category["label"],
            summary=f"Cadastro criado para o SKU {row.get('sku') or sku}.",
            after=row,
        )
    return {
        "id": row.get("id"),
        "row": row.get("id") or "-",
        "category": category["label"],
        "category_key": category["key"],
        "sheet": _sheet_name(category),
        "descricao_primaria": descriptions["primaria"],
        "descricao_secundaria": descriptions["secundaria"],
        "unidade": unidade,
        "ativo": ativo,
        "possui_bom": possui_bom,
        "created_by": creation_actor,
        "created_by_user_id": creation_actor_user_id,
        "sku": sku,
        "path": display_target(),
    }


def _registration_upsert_identity(
    row: dict[str, Any],
    category: dict[str, Any],
) -> dict[str, Any]:
    """Complete the required identity columns for a safe bulk upsert.

    PostgreSQL validates NOT NULL columns before resolving an INSERT conflict.
    Therefore a partial payload containing only ``id`` and descriptive fields
    cannot be sent as an upsert: it would be rejected as a new row with a null
    category/SKU before reaching ``ON CONFLICT``.
    """
    return {
        "id": row.get("id"),
        "category_key": category["key"],
        "category_label": category["label"],
        "sheet": _sheet_name(category),
        "sku": clean_text(row.get("sku")),
        "unidade": normalize_unit(row.get("unidade")),
        "ativo": status_to_active(row.get("ativo"), default=True),
    }


def _description_refresh_payload(
    row: dict[str, Any],
    category: dict[str, Any],
    fields: list[dict[str, Any]],
) -> dict[str, Any] | None:
    """Rebuild only the descriptive projection of a persisted registration."""
    registration_id = row.get("id")
    original_groups = row.get("form_values")
    if registration_id in {None, ""} or not isinstance(original_groups, dict):
        return None

    canonical_group = _sku_group_code(row.get("sku"))
    source_groups = dict(original_groups)
    if canonical_group:
        source_groups[excel_bancos.PN_GROUP_FORM_KEY] = [canonical_group]
    normalized_groups = _field_groups(fields, source_groups)
    # Preserve markers not controlled by catalog fields, such as B.O.M. and
    # migration metadata. A description refresh must never erase them.
    refreshed_groups = {**original_groups, **normalized_groups}
    if canonical_group:
        refreshed_groups[excel_bancos.PN_GROUP_FORM_KEY] = [canonical_group]
    descriptions = excel_bancos.build_descriptions(fields, refreshed_groups, category["key"])
    field_values = _field_values(fields, normalized_groups)
    field_codes = _field_codes(fields, normalized_groups)
    sku = clean_text(row.get("sku"))
    unidade = normalize_unit(row.get("unidade"))
    return {
        **_registration_upsert_identity(row, category),
        "descricao_primaria": descriptions["primaria"],
        "descricao_secundaria": descriptions["secundaria"],
        "sufixo": descriptions.get("sufixo") or "",
        "caracteres_primario": len(descriptions["primaria"]),
        "caracteres_secundario": len(descriptions["secundaria"]),
        "form_values": refreshed_groups,
        "field_values": field_values,
        "field_codes": field_codes,
        "search_text": _search_text(
            sku,
            category["label"],
            descriptions["primaria"],
            descriptions["secundaria"],
            unidade,
            " ".join(field_values.values()),
        ),
    }


def _catalog_compatible_values(
    raw_value: Any,
    allowed_options: list[str],
) -> tuple[list[str], list[str], bool]:
    """Canonicalize values that still belong to a closed option catalogue.

    Matching the textual identity has priority. A numeric option code is used
    only when it identifies exactly one current option, which prevents a stale
    value from being silently redirected to an ambiguous catalogue entry.
    """
    if isinstance(raw_value, list):
        raw_values = raw_value
    elif raw_value is None or raw_value == "":
        raw_values = []
    else:
        raw_values = [raw_value]

    canonical_options: list[str] = []
    seen_options: set[str] = set()
    for raw_option in allowed_options:
        option = excel_bancos.normalize_option_text(raw_option)
        if option and option not in seen_options:
            canonical_options.append(option)
            seen_options.add(option)

    options_by_identity: dict[str, list[str]] = {}
    options_by_code: dict[str, list[str]] = {}
    for option in canonical_options:
        identity = excel_bancos.option_identity(option)
        code = excel_bancos.option_code(option)
        if identity:
            options_by_identity.setdefault(identity, []).append(option)
        if code:
            options_by_code.setdefault(code, []).append(option)

    kept: list[str] = []
    removed: list[str] = []
    seen_kept: set[str] = set()
    canonicalized = False
    for raw_item in raw_values:
        item = excel_bancos.normalize_option_text(raw_item)
        if not item:
            continue
        identity = excel_bancos.option_identity(item)
        code = excel_bancos.option_code(item)
        identity_matches = options_by_identity.get(identity, [])
        canonical = identity_matches[0] if identity_matches else None
        if canonical is None and code:
            code_matches = options_by_code.get(code, [])
            if len(code_matches) == 1:
                canonical = code_matches[0]
        if canonical is None:
            removed.append(item)
            continue
        canonical_identity = excel_bancos.option_identity(canonical)
        if canonical_identity not in seen_kept:
            kept.append(canonical)
            seen_kept.add(canonical_identity)
        if canonical != item:
            canonicalized = True
    return kept, removed, canonicalized


def _groups_with_catalog_compatible_values(
    fields: list[dict[str, Any]],
    original_groups: dict[str, Any],
) -> tuple[dict[str, Any], dict[str, list[str]], int]:
    """Remove orphan values from catalogue-controlled technical fields.

    Free-text fields and metadata outside the category field catalogue are
    deliberately preserved. Fields without configured options are also left
    untouched because they may be legacy/open fields not yet classified.
    """
    refreshed_groups = dict(original_groups)
    removed_by_field: dict[str, list[str]] = {}
    canonicalized_fields = 0
    for field in fields:
        field_key = clean_text(field.get("key"))
        if not field_key or field_key not in original_groups or field.get("free_text"):
            continue
        allowed_options = [
            clean_text(option)
            for option in [
                *(field.get("options") or []),
                *(field.get("conjunto_only_options") or []),
            ]
            if clean_text(option)
        ]
        if not allowed_options:
            continue
        kept, removed, canonicalized = _catalog_compatible_values(
            original_groups.get(field_key),
            allowed_options,
        )
        if removed or canonicalized:
            refreshed_groups[field_key] = kept
        if removed:
            removed_by_field[field_key] = removed
        if canonicalized:
            canonicalized_fields += 1
    return refreshed_groups, removed_by_field, canonicalized_fields


def refresh_registration_descriptions(
    category_key: str,
    actor: str = "cadastro:opcoes",
) -> dict[str, Any]:
    """Apply current rules and closed catalogue values to one category."""
    category = _category(clean_text(category_key))
    fields = excel_bancos.get_banco_fields(category["key"])
    rows = _request_all(
        REGISTRATIONS_TABLE,
        [("select", "id,sku,unidade,ativo,form_values"), ("category_key", f"eq.{category['key']}")],
    )
    payloads: list[dict[str, Any]] = []
    skipped: list[str] = []
    affected_skus: list[str] = []
    removed_values = 0
    canonicalized_fields = 0
    removed_by_field: dict[str, int] = {}
    for row in rows:
        original_groups = row.get("form_values")
        if not isinstance(original_groups, dict):
            skipped.append(clean_text(row.get("sku")) or str(row.get("id") or "sem identificador"))
            continue
        compatible_groups, removed, canonicalized = _groups_with_catalog_compatible_values(
            fields,
            original_groups,
        )
        if removed:
            affected_skus.append(clean_text(row.get("sku")) or str(row.get("id") or "sem identificador"))
            for field_key, values in removed.items():
                removed_values += len(values)
                removed_by_field[field_key] = removed_by_field.get(field_key, 0) + len(values)
        canonicalized_fields += canonicalized
        payload = _description_refresh_payload(
            {**row, "form_values": compatible_groups},
            category,
            fields,
        )
        if payload is None:
            skipped.append(clean_text(row.get("sku")) or str(row.get("id") or "sem identificador"))
        else:
            payloads.append(payload)

    for start in range(0, len(payloads), 200):
        _request(
            "POST",
            REGISTRATIONS_TABLE,
            payload=payloads[start : start + 200],
            prefer="resolution=merge-duplicates,return=minimal",
        )
    if payloads:
        try:
            _request(
                "POST",
                "erp_audit_events",
                payload={
                    "entity_type": "CADASTRO_CATEGORIA",
                    "entity_id": None,
                    "action": "REFRESH_DESCRICOES_E_CATALOGO",
                    "actor": clean_text(actor) or "cadastro:opcoes",
                    "origin": "CADASTRO",
                    "before_data": {
                        "categoria": category["key"],
                        "cadastros": len(rows),
                    },
                    "after_data": {
                        "cadastros_recalculados": len(payloads),
                        "cadastros_com_valores_orfaos": len(affected_skus),
                        "valores_orfaos_removidos": removed_values,
                        "valores_canonicalizados": canonicalized_fields,
                        "removidos_por_campo": removed_by_field,
                        "skus_afetados": affected_skus[:100],
                    },
                    "reason": "Refresh da categoria com reconciliacao do catalogo fechado de opcoes.",
                },
                prefer="return=minimal",
            )
        except Exception:
            pass
    return {
        "category_key": category["key"],
        "category_label": category["label"],
        "total": len(rows),
        "updated": len(payloads),
        "affected": len(affected_skus),
        "removed_values": removed_values,
        "canonicalized_fields": canonicalized_fields,
        "removed_by_field": removed_by_field,
        "affected_skus": affected_skus[:100],
        "skipped": len(skipped),
        "skipped_identifiers": skipped[:25],
    }


def audit_catalog_option_deletion_pending_refresh(
    category_key: str,
    field_key: str,
    deleted_options: list[str],
    actor: str = "cadastro:opcoes",
) -> dict[str, Any]:
    """Registra a exclusão do catálogo sem tocar nos cadastros existentes.

    A remoção efetiva dos valores órfãos dos campos técnicos é deliberadamente
    feita somente pelo Refresh da categoria. Separar as duas ações evita que
    uma exclusão de opção deixe a categoria parcialmente recalculada caso a
    conexão seja interrompida no meio da operação.
    """
    category = _category(clean_text(category_key))
    deleted = [clean_text(option) for option in deleted_options if clean_text(option)]
    if not deleted:
        return {
            "category_key": category["key"],
            "field_key": clean_text(field_key),
            "deleted_count": 0,
            "audit_recorded": False,
        }

    audit_recorded = False
    try:
        _request(
            "POST",
            "erp_audit_events",
            payload={
                "entity_type": "CADASTRO_OPCAO",
                "entity_id": None,
                "action": "EXCLUSAO_CATALOGO_PENDENTE_REFRESH",
                "actor": clean_text(actor) or "cadastro:opcoes",
                "origin": "CADASTRO",
                "before_data": {
                    "categoria": category["key"],
                    "campo": clean_text(field_key),
                    "opcoes_excluidas": deleted,
                },
                "after_data": {
                    "campos_tecnicos_preservados": True,
                    "refresh_categoria_pendente": True,
                },
                "reason": "Opção removida apenas do catálogo; o Refresh da categoria fará a limpeza técnica e a recomposição das descrições.",
            },
            prefer="return=minimal",
        )
        audit_recorded = True
    except Exception:
        # A exclusão do catálogo já foi concluída. A indisponibilidade da
        # auditoria não deve induzir o usuário a repetir uma ação destrutiva.
        pass

    return {
        "category_key": category["key"],
        "field_key": clean_text(field_key),
        "deleted_count": len(deleted),
        "audit_recorded": audit_recorded,
    }


def _values_without_deleted_options(
    raw_value: Any,
    remaining_options: list[str],
    deleted_options: list[str],
) -> tuple[list[str], list[str]]:
    """Remove somente valores identificados pelas opcoes excluidas.

    O codigo numerico da opcao e sua identidade textual sao considerados para
    alcancar registros legados. Valores desconhecidos e que nao correspondem a
    uma exclusao permanecem preservados para nao apagar informacao historica.
    """
    if isinstance(raw_value, list):
        raw_values = raw_value
    elif raw_value is None or raw_value == "":
        raw_values = []
    else:
        raw_values = [raw_value]

    remaining_by_identity = {
        excel_bancos.option_identity(option): option
        for option in remaining_options
        if excel_bancos.option_identity(option)
    }
    remaining_by_code = {
        excel_bancos.option_code(option): option
        for option in remaining_options
        if excel_bancos.option_code(option)
    }
    deleted_identities = {
        excel_bancos.option_identity(option)
        for option in deleted_options
        if excel_bancos.option_identity(option)
    }
    deleted_codes = {
        excel_bancos.option_code(option)
        for option in deleted_options
        if excel_bancos.option_code(option)
    }

    kept: list[str] = []
    removed: list[str] = []
    kept_identities: set[str] = set()
    for raw_item in raw_values:
        item = excel_bancos.normalize_option_text(raw_item)
        if not item:
            continue
        identity = excel_bancos.option_identity(item)
        code = excel_bancos.option_code(item)
        canonical = remaining_by_identity.get(identity)
        if canonical is None and code:
            canonical = remaining_by_code.get(code)
        if canonical is not None:
            canonical_identity = excel_bancos.option_identity(canonical)
            if canonical_identity not in kept_identities:
                kept.append(canonical)
                kept_identities.add(canonical_identity)
            continue
        if identity in deleted_identities or (code and code in deleted_codes):
            removed.append(item)
            continue
        if identity not in kept_identities:
            kept.append(item)
            kept_identities.add(identity)
    return kept, removed


def reconcile_deleted_field_options(
    category_key: str,
    field_key: str,
    deleted_options: list[str],
    actor: str = "cadastro:opcoes",
) -> dict[str, Any]:
    """Retira opcoes excluidas dos cadastros e recompõe suas descricoes.

    A operacao e idempotente: uma nova execucao nao remove valores adicionais.
    Todos os cadastros da categoria, inclusive inativos, sao recalculados para
    que uma futura reativacao nao restaure a especificacao excluida.
    """
    category = _category(clean_text(category_key))
    fields = excel_bancos.get_banco_fields(category["key"])
    field = next((item for item in fields if item.get("key") == clean_text(field_key)), None)
    if field is None:
        raise SupabaseStoreError("Campo da opcao excluida nao foi encontrado na categoria.")

    deleted = [clean_text(option) for option in deleted_options if clean_text(option)]
    if not deleted:
        return {
            "category_key": category["key"],
            "field_key": field["key"],
            "total": 0,
            "recalculated": 0,
            "affected": 0,
            "removed_values": 0,
            "skipped": 0,
        }

    remaining_options = [
        clean_text(option)
        for option in [
            *(field.get("options") or []),
            *(field.get("conjunto_only_options") or []),
        ]
        if clean_text(option)
    ]
    rows = _request_all(
        REGISTRATIONS_TABLE,
        [("select", "id,sku,unidade,ativo,form_values"), ("category_key", f"eq.{category['key']}")],
    )
    payloads: list[dict[str, Any]] = []
    affected_skus: list[str] = []
    removed_values = 0
    skipped: list[str] = []
    for row in rows:
        original_groups = row.get("form_values")
        if not isinstance(original_groups, dict):
            skipped.append(clean_text(row.get("sku")) or str(row.get("id") or "sem identificador"))
            continue
        refreshed_groups = dict(original_groups)
        kept, removed = _values_without_deleted_options(
            original_groups.get(field["key"]),
            remaining_options,
            deleted,
        )
        if removed:
            refreshed_groups[field["key"]] = kept
            affected_skus.append(clean_text(row.get("sku")) or str(row.get("id") or "sem identificador"))
            removed_values += len(removed)
        payload = _description_refresh_payload(
            {**row, "form_values": refreshed_groups},
            category,
            fields,
        )
        if payload is not None:
            payloads.append(payload)

    for start in range(0, len(payloads), 200):
        _request(
            "POST",
            REGISTRATIONS_TABLE,
            payload=payloads[start : start + 200],
            prefer="resolution=merge-duplicates,return=minimal",
        )

    try:
        _request(
            "POST",
            "erp_audit_events",
            payload={
                "entity_type": "CADASTRO_OPCAO",
                "entity_id": None,
                "action": "EXCLUSAO_COM_RECONCILIACAO",
                "actor": clean_text(actor) or "cadastro:opcoes",
                "origin": "CADASTRO",
                "before_data": {
                    "categoria": category["key"],
                    "campo": field["key"],
                    "opcoes_excluidas": deleted,
                },
                "after_data": {
                    "cadastros_recalculados": len(payloads),
                    "cadastros_afetados": len(affected_skus),
                    "valores_removidos": removed_values,
                    "skus_afetados": affected_skus[:100],
                },
                "reason": "Opcao excluida do catalogo e removida dos campos tecnicos existentes.",
            },
            prefer="return=minimal",
        )
    except Exception:
        # A reconciliacao principal ja foi persistida. A indisponibilidade da
        # tabela de auditoria nao deve induzir uma repeticao cega da exclusao.
        pass

    return {
        "category_key": category["key"],
        "category_label": category["label"],
        "field_key": field["key"],
        "field_label": field.get("label") or field["key"],
        "total": len(rows),
        "recalculated": len(payloads),
        "affected": len(affected_skus),
        "removed_values": removed_values,
        "affected_skus": affected_skus[:100],
        "skipped": len(skipped),
        "skipped_identifiers": skipped[:25],
    }


def _revestimento_reconciliation_payload(
    row: dict[str, Any],
    category: dict[str, Any],
    fields: list[dict[str, Any]],
    form_data: dict[str, list[str]],
) -> dict[str, Any]:
    """Build a safe update for a Revestimento record imported from XLSX.

    The workbook owns only the structured catalogue fields. Operational
    markers kept in form_values (such as possui_bom and migration metadata)
    are deliberately preserved here.
    """
    payload = _description_refresh_payload(
        {**row, "form_values": form_data},
        category,
        fields,
    )
    if payload is None:
        raise SupabaseStoreError("Cadastro de Revestimento sem identificador válido.")

    original = row.get("form_values") if isinstance(row.get("form_values"), dict) else {}
    normalized = _field_groups(fields, form_data)
    payload["form_values"] = {**original, **normalized}
    descriptions = excel_bancos.build_descriptions(fields, payload["form_values"], category["key"])
    payload.update(
        {
            "descricao_primaria": descriptions["primaria"],
            "descricao_secundaria": descriptions["secundaria"],
            "sufixo": descriptions.get("sufixo") or "",
            "caracteres_primario": len(descriptions["primaria"]),
            "caracteres_secundario": len(descriptions["secundaria"]),
            "field_values": _field_values(fields, normalized),
            "field_codes": _field_codes(fields, normalized),
        }
    )
    payload["search_text"] = _search_text(
        clean_text(row.get("sku")),
        category["label"],
        payload["descricao_primaria"],
        payload["descricao_secundaria"],
        normalize_unit(row.get("unidade")),
        " ".join(payload["field_values"].values()),
    )
    return payload


def reconcile_revestimento_workbook(content: bytes, actor: str = "cadastro:opcoes") -> dict[str, Any]:
    """Apply a fully validated update for active 18 - REVESTIMENTO records.

    This deliberately has no support for partial imports: the workbook must
    contain exactly the active SKU set in production before any row is saved.
    """
    category = _category(revestimento_reconciliation.CATEGORY_KEY)
    fields = excel_bancos.get_banco_fields(category["key"])
    active_rows = _request_all(
        REGISTRATIONS_TABLE,
        [
            (
                "select",
                "id,sku,unidade,ativo,form_values,descricao_primaria,descricao_secundaria,field_values,field_codes",
            ),
            ("category_key", f"eq.{category['key']}"),
            ("ativo", "eq.true"),
        ],
    )
    # Validate SKU coverage and every field against an in-memory version of
    # the catalogue first. This prevents a catalogue extension from being
    # saved if the workbook itself is incomplete or points to an invalid SKU.
    pending_options = revestimento_reconciliation.missing_field_options(content, fields)
    preview_fields = revestimento_reconciliation.fields_with_pending_options(fields, pending_options)
    revestimento_reconciliation.prepare_reconciliation(
        content,
        preview_fields,
        active_rows,
        lambda row, groups: _revestimento_reconciliation_payload(row, category, preview_fields, groups),
    )

    added_options = excel_bancos.add_category_field_options(category["key"], pending_options)
    # Fetch the canonical, saved options (including their generated codes)
    # before composing fields/descriptions that will be persisted per SKU.
    fields = excel_bancos.get_banco_fields(category["key"])
    reconciliation = revestimento_reconciliation.prepare_reconciliation(
        content,
        fields,
        active_rows,
        lambda row, groups: _revestimento_reconciliation_payload(row, category, fields, groups),
    )
    for start in range(0, len(reconciliation["payloads"]), 200):
        _request(
            "POST",
            REGISTRATIONS_TABLE,
            payload=reconciliation["payloads"][start : start + 200],
            prefer="resolution=merge-duplicates,return=minimal",
        )

    audit_payload = {
        "entity_type": "CADASTRO_REVESTIMENTO",
        "entity_id": None,
        "action": "RECONCILIACAO_CONTROLADA",
        "actor": clean_text(actor) or "cadastro:opcoes",
        "origin": "CADASTRO",
        "before_data": {"ativos": reconciliation["total"]},
        "after_data": {
            "atualizados": reconciliation["changed"],
            "skus_alterados": reconciliation["changed_skus"][:100],
            "opcoes_incluidas": added_options,
        },
        "reason": "Atualização controlada dos campos de Revestimento por arquivo XLSX.",
    }
    try:
        _request("POST", "erp_audit_events", payload=audit_payload, prefer="return=minimal")
    except Exception:
        # The update has already committed; avoid reporting it as a failure and
        # inviting a blind re-run. The changed registrations preserve their own
        # updated_at history, and the import remains safe to re-execute.
        pass

    return {
        "category_key": category["key"],
        "category_label": category["label"],
        "total": reconciliation["total"],
        "updated": reconciliation["changed"],
        "options_added": sum(len(values) for values in added_options.values()),
    }


def _technical_fields_reconciliation_payload(
    row: dict[str, Any],
    category: dict[str, Any],
    fields: list[dict[str, Any]],
    form_data: dict[str, list[str]],
) -> dict[str, Any]:
    """Persist only technical form fields and the derived description projection."""
    original = row.get("form_values") if isinstance(row.get("form_values"), dict) else {}
    normalized = _field_groups(fields, form_data)
    # The generic importer owns all technical catalogue fields. Keep metadata
    # outside the field catalogue (B.O.M., migrations and operational links).
    protected_identity_keys = {
        excel_bancos.PN_GROUP_FORM_KEY,
        "pn_grupo_codigo",
        "grupo",
        "grupo_codigo",
        "category_key",
        "categoria",
        "categoria_codigo",
    }
    technical_keys = {
        field["key"]
        for field in fields
        if field["key"] not in protected_identity_keys
    }
    preserved = {key: value for key, value in original.items() if key not in technical_keys}
    technical_values = {
        key: value
        for key, value in normalized.items()
        if key not in protected_identity_keys
    }
    groups = {**preserved, **technical_values}
    canonical_group = _sku_group_code(row.get("sku"))
    if canonical_group:
        groups[excel_bancos.PN_GROUP_FORM_KEY] = [canonical_group]
    elif excel_bancos.PN_GROUP_FORM_KEY in original:
        groups[excel_bancos.PN_GROUP_FORM_KEY] = original[excel_bancos.PN_GROUP_FORM_KEY]
    descriptions = excel_bancos.build_descriptions(fields, groups, category["key"])
    sku = clean_text(row.get("sku"))
    unidade = normalize_unit(row.get("unidade"))
    field_values = _field_values(fields, normalized)
    return {
        **_registration_upsert_identity(row, category),
        "descricao_primaria": descriptions["primaria"],
        "descricao_secundaria": descriptions["secundaria"],
        "sufixo": descriptions.get("sufixo") or "",
        "caracteres_primario": len(descriptions["primaria"]),
        "caracteres_secundario": len(descriptions["secundaria"]),
        "form_values": groups,
        "field_values": field_values,
        "field_codes": _field_codes(fields, normalized),
        "search_text": _search_text(
            sku,
            category["label"],
            descriptions["primaria"],
            descriptions["secundaria"],
            unidade,
            " ".join(field_values.values()),
        ),
    }


def technical_fields_reconciliation_template(category_key: str) -> bytes:
    """Return an exact, category-specific technical-fields workbook template."""
    category = _category(clean_text(category_key))
    fields = excel_bancos.get_banco_fields(category["key"])
    active_rows = _request_all(
        REGISTRATIONS_TABLE,
        [
            ("select", "id,sku,form_values"),
            ("category_key", f"eq.{category['key']}"),
            ("ativo", "eq.true"),
        ],
    )
    return technical_fields_reconciliation.build_template(category, fields, active_rows)


def reconcile_technical_fields_workbook(
    category_key: str,
    content: bytes,
    actor: str = "cadastro:opcoes",
) -> dict[str, Any]:
    """Safely apply a complete technical-field snapshot to one category.

    The catalogue is closed for controlled technical-field uploads. Known
    aliases are canonicalized; every unknown option rejects the complete file
    before any registration is written. New options must first be reviewed and
    created explicitly in the Options screen.
    """
    category = _category(clean_text(category_key))
    fields = excel_bancos.get_banco_fields(category["key"])
    active_rows = _request_all(
        REGISTRATIONS_TABLE,
        [
            ("select", "id,sku,unidade,ativo,form_values,descricao_primaria,descricao_secundaria,field_values,field_codes"),
            ("category_key", f"eq.{category['key']}"),
            ("ativo", "eq.true"),
        ],
    )
    technical_fields_reconciliation.missing_field_options(content, category, fields)
    reconciliation = technical_fields_reconciliation.prepare_reconciliation(
        content,
        category,
        fields,
        active_rows,
        lambda row, groups: _technical_fields_reconciliation_payload(row, category, fields, groups),
    )
    for start in range(0, len(reconciliation["payloads"]), 200):
        _request(
            "POST",
            REGISTRATIONS_TABLE,
            payload=reconciliation["payloads"][start : start + 200],
            prefer="resolution=merge-duplicates,return=minimal",
        )
    try:
        _request(
            "POST",
            "erp_audit_events",
            payload={
                "entity_type": "CADASTRO_CAMPOS_TECNICOS",
                "entity_id": None,
                "action": "RECONCILIACAO_CONTROLADA",
                "actor": clean_text(actor) or "cadastro:opcoes",
                "origin": "CADASTRO",
                "before_data": {"ativos": reconciliation["total"], "categoria": category["key"]},
                "after_data": {
                    "atualizados": reconciliation["changed"],
                    "skus_alterados": reconciliation["changed_skus"][:100],
                    "opcoes_incluidas": {},
                },
                "reason": "Atualização controlada dos campos técnicos por arquivo XLSX.",
            },
            prefer="return=minimal",
        )
    except Exception:
        pass
    return {
        "category_key": category["key"],
        "category_label": category["label"],
        "total": reconciliation["total"],
        "updated": reconciliation["changed"],
        "options_added": 0,
    }


def _draft_groups(payload_json: str | dict[str, Any]) -> dict[str, list[str]]:
    return excel_bancos._draft_payload_groups(payload_json)


def save_draft(category_key: str, draft_payload: str, draft_id: str = "") -> dict[str, Any]:
    category = _category(category_key)
    fields = excel_bancos.get_banco_fields(category["key"])
    groups = _draft_groups(draft_payload)
    if not groups:
        raise SupabaseStoreError("Rascunho vazio.")
    descriptions = excel_bancos.build_descriptions(fields, groups, category["key"])
    draft_id = clean_text(draft_id) or uuid.uuid4().hex[:12]
    payload = {
        "draft_id": draft_id,
        "category_key": category["key"],
        "category_label": category["label"],
        "sheet": _sheet_name(category),
        "descricao_primaria": descriptions.get("primaria") or "(sem descrição primária)",
        "payload": {"category": category["key"], "groups": groups},
    }
    existing = _request("GET", DRAFTS_TABLE, [("select", "draft_id"), ("draft_id", f"eq.{draft_id}"), ("limit", "1")])
    if existing:
        rows = _request(
            "PATCH",
            DRAFTS_TABLE,
            [("draft_id", f"eq.{draft_id}")],
            payload=payload,
            prefer="return=representation",
        )
    else:
        rows = _request("POST", DRAFTS_TABLE, payload=payload, prefer="return=representation")
    row = rows[0] if rows else payload
    return _draft_summary(row)


def _draft_summary(row: dict[str, Any]) -> dict[str, Any]:
    return {
        "draft_id": clean_text(row.get("draft_id")),
        "category_key": clean_text(row.get("category_key")),
        "category_label": clean_text(row.get("category_label")),
        "sheet": clean_text(row.get("sheet")),
        "saved_at": clean_text(row.get("updated_at") or row.get("created_at")),
        "descricao_primaria": clean_text(row.get("descricao_primaria")),
    }


def list_drafts() -> list[dict[str, Any]]:
    rows = _request("GET", DRAFTS_TABLE, [("select", "*"), ("order", "updated_at.desc")]) or []
    return [_draft_summary(row) for row in rows]


def get_draft(draft_id: str) -> dict[str, Any] | None:
    rows = _request("GET", DRAFTS_TABLE, [("select", "*"), ("draft_id", f"eq.{clean_text(draft_id)}"), ("limit", "1")])
    if not rows:
        return None
    row = rows[0]
    payload = row.get("payload") if isinstance(row.get("payload"), dict) else {}
    return {
        **_draft_summary(row),
        "groups": _draft_groups(payload),
    }


def delete_draft(draft_id: str) -> dict[str, Any]:
    existing = get_draft(draft_id)
    if not existing:
        raise SupabaseStoreError("Rascunho não encontrado.")
    _request("DELETE", DRAFTS_TABLE, [("draft_id", f"eq.{clean_text(draft_id)}")])
    return existing


def delete_registration(
    registration_id: int | str,
    actor: str = "",
    actor_user_id: int | str | None = None,
) -> dict[str, Any]:
    """Request an atomic, integrity-checked catalog deletion from PostgreSQL.

    The RPC intentionally returns blockers instead of attempting to remove
    operational history. The service-role key remains server-side in this
    module; browsers never receive direct access to the RPC.
    """
    try:
        normalized_id = int(registration_id)
    except (TypeError, ValueError) as exc:
        raise SupabaseStoreError("Identificador de cadastro invalido.") from exc
    if normalized_id <= 0:
        raise SupabaseStoreError("Identificador de cadastro invalido.")
    result = _request(
        "POST",
        "rpc/erp_delete_catalog_sku",
        payload={"p_registration_id": normalized_id},
    )
    if isinstance(result, list):
        result = result[0] if result else {}
    if not isinstance(result, dict):
        raise SupabaseStoreError("Resposta invalida ao excluir cadastro.")
    if result.get("deleted") and clean_text(actor):
        _record_audit_event(
            "exclusao",
            actor=actor,
            actor_user_id=actor_user_id,
            registration_id=normalized_id,
            sku=result.get("sku"),
            category_key=result.get("category_key"),
            category_label=result.get("category_label"),
            summary=f"Cadastro {result.get('sku') or normalized_id} excluído definitivamente.",
            before=result,
        )
    return result


def _safe_filter_value(value: str, field_key: str = "") -> str:
    sanitized = clean_text(value).replace("*", "")
    if clean_text(field_key) == "cj_layout":
        # O layout e armazenado com virgulas (por exemplo, ``3,2,3``).
        # Remover a virgula aqui fazia a consulta procurar ``3 2 3`` e
        # retornar zero linhas mesmo com o cadastro corretamente estruturado.
        if sanitized.startswith("(") and sanitized.endswith(")"):
            sanitized = sanitized[1:-1].strip()
        sanitized = re.sub(r"\s*[,;]\s*", ",", sanitized)
    return sanitized


def _registration_ids_for_creator(actor: str) -> set[str]:
    """Find registrations created by an operator for audit filtering."""
    safe_actor = _safe_filter_value(actor)
    if not safe_actor:
        return set()
    try:
        rows = _request_all(
            REGISTRATIONS_TABLE,
            [("select", "id"), ("created_by", f"ilike.*{safe_actor}*")],
            limit=10000,
        )
    except SupabaseStoreError as exc:
        if _is_missing_column_error(exc, "created_by"):
            return set()
        raise
    return {clean_text(row.get("id")) for row in rows if clean_text(row.get("id"))}


def list_audit_events(
    sku: str = "",
    action: str = "",
    actor: str = "",
    date_from: str = "",
    date_to: str = "",
    limit: int = 1000,
) -> list[dict[str, Any]]:
    """Return one chronological audit feed for catalog, B.O.M. and parameters."""
    requested_action = clean_text(action).lower()
    parameter_actions = {
        "parametro_criacao": "INSERT",
        "parametro_alteracao": "UPDATE",
        "parametro_exclusao": "DELETE",
    }
    rows: list[dict[str, Any]] = []
    safe_sku = _safe_filter_value(sku)
    safe_actor = _safe_filter_value(actor)
    creator_registration_ids = _registration_ids_for_creator(safe_actor) if safe_actor else set()
    start_value = _audit_date_value(date_from)
    end_value = _audit_date_value(date_to, end=True)

    if requested_action not in parameter_actions:
        params: list[tuple[str, str]] = [
            (
                "select",
                "id,registration_id,sku,previous_sku,category_key,category_label,action,actor,actor_user_id,summary,details,created_at",
            ),
            ("order", "created_at.desc,id.desc"),
        ]
        if requested_action:
            params.append(("action", f"eq.{requested_action}"))
        if safe_actor and not creator_registration_ids:
            params.append(("actor", f"ilike.*{safe_actor}*"))
        if start_value:
            params.append(("created_at", f"gte.{start_value}"))
        if end_value:
            params.append(("created_at", f"lt.{end_value}"))
        rows.extend(_request_all(AUDIT_TABLE, params, limit=max(1, min(int(limit) * 2, 5000))))

    if not requested_action or requested_action in parameter_actions:
        parameter_params: list[tuple[str, str]] = [
            (
                "select",
                "id,registration_id,sku,action,actor,before_data,after_data,changed_at",
            ),
            ("order", "changed_at.desc,id.desc"),
        ]
        if requested_action in parameter_actions:
            parameter_params.append(("action", f"eq.{parameter_actions[requested_action]}"))
        if safe_actor and not creator_registration_ids:
            parameter_params.append(("actor", f"ilike.*{safe_actor}*"))
        if start_value:
            parameter_params.append(("changed_at", f"gte.{start_value}"))
        if end_value:
            parameter_params.append(("changed_at", f"lt.{end_value}"))
        parameter_rows = _request_all(
            "cadastro_item_parametros_historico",
            parameter_params,
            limit=max(1, min(int(limit) * 2, 5000)),
        )
        parameter_action_labels = {
            "INSERT": "parametro_criacao",
            "UPDATE": "parametro_alteracao",
            "DELETE": "parametro_exclusao",
        }
        for parameter_row in parameter_rows:
            parameter_action = clean_text(parameter_row.get("action")).upper()
            rows.append(
                {
                    "id": f"parametro-{parameter_row.get('id')}",
                    "registration_id": parameter_row.get("registration_id"),
                    "sku": clean_text(parameter_row.get("sku")),
                    "previous_sku": "",
                    "category_key": "",
                    "category_label": "",
                    "action": parameter_action_labels.get(parameter_action, "parametro_alteracao"),
                    "actor": clean_text(parameter_row.get("actor")) or "sistema",
                    "actor_user_id": parameter_row.get("actor_user_id"),
                    "summary": f"Parâmetros de lead time e custo: {parameter_action.lower()}.",
                    "details": {
                        "antes": parameter_row.get("before_data"),
                        "depois": parameter_row.get("after_data"),
                    },
                    "created_at": parameter_row.get("changed_at"),
                }
            )

    if safe_actor and creator_registration_ids:
        normalized_actor = safe_actor.casefold()
        rows = [
            row
            for row in rows
            if normalized_actor in clean_text(row.get("actor")).casefold()
            or clean_text(row.get("registration_id")) in creator_registration_ids
        ]

    if safe_sku:
        normalized_sku = safe_sku.casefold()
        rows = [
            row
            for row in rows
            if normalized_sku in clean_text(row.get("sku")).casefold()
            or normalized_sku in clean_text(row.get("previous_sku")).casefold()
            or (
                clean_text(row.get("category_key")) == "suprimentos_pessoas"
                and (
                    normalized_sku in clean_text(row.get("summary")).casefold()
                    or normalized_sku
                    in json.dumps(row.get("details") or {}, ensure_ascii=False, default=str).casefold()
                )
            )
        ]
    rows.sort(key=lambda row: (clean_text(row.get("created_at")), clean_text(row.get("id"))), reverse=True)
    return rows[: max(1, min(int(limit), 5000))]


def list_audit_users() -> list[str]:
    """Return active shared-login usernames for the audit filter."""
    try:
        rows = _request(
            "GET",
            "users",
            [("select", "username"), ("active", "is.true"), ("order", "username.asc"), ("limit", "500")],
        ) or []
    except SupabaseStoreError:
        return []
    return sorted({clean_text(row.get("username")) for row in rows if clean_text(row.get("username"))}, key=str.casefold)


def list_reversed_audit_event_ids(limit: int = 5000) -> set[str]:
    """Return source event IDs already compensated by an immutable estorno event."""
    rows = _request_all(
        AUDIT_TABLE,
        [
            ("select", "details"),
            ("action", "eq.estorno"),
            ("order", "created_at.desc"),
        ],
        limit=max(1, min(int(limit), 10000)),
    )
    result: set[str] = set()
    for row in rows:
        details = row.get("details") if isinstance(row.get("details"), dict) else {}
        context = details.get("contexto") if isinstance(details.get("contexto"), dict) else {}
        source_event_id = clean_text(context.get("evento_origem"))
        if source_event_id:
            result.add(source_event_id)
    return result


def all_categories_key(value: str) -> bool:
    return clean_text(value).lower() in {ALL_CATEGORIES_KEY, "all", "todas", "todos", "*"}


def _group_label_map() -> dict[str, str]:
    return {group["code"]: group["label"] for group in excel_bancos.list_pn_groups()}


def _row_group_code(row: dict[str, Any]) -> str:
    canonical_group = _sku_group_code(row.get("sku"))
    if canonical_group:
        return canonical_group
    form_values = row.get("form_values") if isinstance(row.get("form_values"), dict) else {}
    value = form_values.get(excel_bancos.PN_GROUP_FORM_KEY)
    if isinstance(value, list):
        for item in value:
            code = excel_bancos._pn_group_code(item)
            if code:
                return code
    else:
        code = excel_bancos._pn_group_code(value)
        if code:
            return code
    sku = clean_text(row.get("sku"))
    return sku[:2] if len(sku) >= 2 and sku[:2].isdigit() else ""


def _stored_bom_preference(row: dict[str, Any]) -> bool | None:
    form_values = row.get("form_values") if isinstance(row.get("form_values"), dict) else {}
    if excel_bancos.BOM_FORM_KEY not in form_values:
        # Registros de Veiculo P.B. anteriores ao campo explicito sempre representam
        # transformacoes que podem receber uma estrutura de produto.
        if clean_text(row.get("category_key")) == "cat_34_veiculo_p_b":
            return True
        return None
    value = form_values.get(excel_bancos.BOM_FORM_KEY)
    if isinstance(value, list):
        value = value[0] if value else ""
    if isinstance(value, bool):
        return value
    return status_to_active(value, default=False)


def _enrich_registration_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    labels = _group_label_map()
    for row in rows:
        code = _row_group_code(row)
        row["grupo_codigo"] = code
        row["grupo_label"] = labels.get(code, "")
        row["possui_bom"] = _stored_bom_preference(row)
    return rows


def list_registrations(
    category_key: str = "",
    query: str = "",
    filters: dict[str, str] | None = None,
    group_code: str = "",
    missing_unit: bool = False,
    include_inactive: bool = False,
    limit: int = 250,
    offset: int = 0,
) -> list[dict[str, Any]]:
    category_value = clean_text(category_key)
    all_categories = all_categories_key(category_value)
    selected = "" if all_categories else _category(category_value)["key"] if category_value else excel_bancos.selected_category("")["key"]
    requested_limit = max(1, min(limit, 10000))
    requested_offset = max(0, offset)
    params: list[tuple[str, str]] = [
        ("select", "*"),
        ("order", "category_label.asc,sku.asc" if all_categories else "sku.asc"),
    ]
    if selected:
        params.append(("category_key", f"eq.{selected}"))
    if not include_inactive:
        params.append(("ativo", "is.true"))
    term = _search_text(query)
    if term:
        params.append(_catalog_search_filter(term, "sku"))
    selected_group = excel_bancos._pn_group_code(group_code)
    if selected_group:
        params.append(("sku", f"like.{selected_group}%"))
    if missing_unit:
        params.append(("unidade", "eq."))
    for key, value in (filters or {}).items():
        value = _safe_filter_value(value, key)
        if key and value:
            params.append((f"field_values->>{key}", f"ilike.*{value}*"))
    fallback_without_active = False
    if requested_limit <= 1000:
        try:
            rows = _request(
                "GET",
                REGISTRATIONS_TABLE,
                [*params, ("limit", str(requested_limit)), ("offset", str(requested_offset))],
            ) or []
            return _enrich_registration_rows(rows)
        except SupabaseStoreError as exc:
            if include_inactive or not _is_missing_column_error(exc, "ativo"):
                raise
            fallback_without_active = True
            fallback_params = _without_filter(params, "ativo")
            rows = _request(
                "GET",
                REGISTRATIONS_TABLE,
                [*fallback_params, ("limit", str(requested_limit)), ("offset", str(requested_offset))],
            ) or []
            for row in rows:
                row.setdefault("ativo", True)
            return _enrich_registration_rows(rows)

    rows: list[dict[str, Any]] = []
    page_size = 1000
    while len(rows) < requested_limit:
        try:
            batch = _request(
                "GET",
                REGISTRATIONS_TABLE,
                [
                    *params,
                    ("limit", str(min(page_size, requested_limit - len(rows)))),
                    ("offset", str(requested_offset + len(rows))),
                ],
            ) or []
        except SupabaseStoreError as exc:
            if include_inactive or fallback_without_active or not _is_missing_column_error(exc, "ativo"):
                raise
            fallback_without_active = True
            params = _without_filter(params, "ativo")
            continue
        if fallback_without_active:
            for row in batch:
                row.setdefault("ativo", True)
        rows.extend(batch)
        if len(batch) < page_size:
            break
    return _enrich_registration_rows(rows)


def count_registrations_without_unit(category_key: str = "", include_inactive: bool = False) -> int:
    category_value = clean_text(category_key)
    all_categories = all_categories_key(category_value)
    selected = "" if all_categories else _category(category_value)["key"] if category_value else excel_bancos.selected_category("")["key"]
    params: list[tuple[str, str]] = [
        ("select", "id"),
        ("unidade", "eq."),
        ("limit", "10000"),
    ]
    if selected:
        params.append(("category_key", f"eq.{selected}"))
    if not include_inactive:
        params.append(("ativo", "is.true"))
    try:
        rows = _request("GET", REGISTRATIONS_TABLE, params) or []
    except SupabaseStoreError as exc:
        if include_inactive or not _is_missing_column_error(exc, "ativo"):
            raise
        rows = _request("GET", REGISTRATIONS_TABLE, _without_filter(params, "ativo")) or []
    return len(rows)


def count_inactive_registrations(category_key: str = "") -> int:
    category_value = clean_text(category_key)
    all_categories = all_categories_key(category_value)
    selected = "" if all_categories else _category(category_value)["key"] if category_value else excel_bancos.selected_category("")["key"]
    params: list[tuple[str, str]] = [
        ("select", "id"),
        ("ativo", "is.false"),
        ("limit", "10000"),
    ]
    if selected:
        params.append(("category_key", f"eq.{selected}"))
    try:
        rows = _request("GET", REGISTRATIONS_TABLE, params) or []
    except SupabaseStoreError as exc:
        if not _is_missing_column_error(exc, "ativo"):
            raise
        return 0
    return len(rows)


def get_registration(registration_id: int | str) -> dict[str, Any] | None:
    rows = _request(
        "GET",
        REGISTRATIONS_TABLE,
        [
            ("select", "*"),
            ("id", f"eq.{clean_text(registration_id)}"),
            ("limit", "1"),
        ],
    )
    return rows[0] if rows else None


def rollback_registration_audit_event(
    audit_event_id: int | str,
    actor: str = "",
    actor_user_id: int | str | None = None,
) -> dict[str, Any]:
    """Restore fields changed by one catalog event and record the reversal.

    The immutable source event is never deleted. Only simple registration
    edits and activation changes are eligible; SKU migrations, B.O.M. syncs,
    and events with incomplete snapshots are deliberately blocked.
    """
    try:
        normalized_event_id = int(audit_event_id)
    except (TypeError, ValueError) as exc:
        raise SupabaseStoreError("Identificador do evento inválido.") from exc
    if normalized_event_id <= 0:
        raise SupabaseStoreError("Identificador do evento inválido.")

    event_rows = _request(
        "GET",
        AUDIT_TABLE,
        [
            ("select", "*"),
            ("id", f"eq.{normalized_event_id}"),
            ("limit", "1"),
        ],
    ) or []
    if not event_rows:
        raise SupabaseStoreError("Evento de rastreabilidade não encontrado.")
    event = event_rows[0]
    block_reason = audit_event_rollback_block_reason(event)
    if block_reason:
        raise SupabaseStoreError(block_reason)

    registration_id = clean_text(event.get("registration_id"))
    before = event["details"]["antes"]
    after = event["details"]["depois"]
    current = get_registration(registration_id)
    if not current:
        raise SupabaseStoreError("O cadastro vinculado ao evento não existe mais.")
    if clean_text(current.get("sku")) != clean_text(after.get("sku")):
        raise SupabaseStoreError(
            "O SKU atual diverge do evento. Reversão bloqueada para proteger alterações posteriores."
        )

    changed_fields = sorted(
        set(_audit_diff(before, after)) - _AUDIT_ROLLBACK_IGNORED_FIELDS
    )
    for field in changed_fields:
        if current.get(field) != after.get(field):
            raise SupabaseStoreError(
                "Este cadastro recebeu outra alteração depois desta ocorrência. "
                "Estorne primeiro as alterações posteriores para evitar sobrescrever dados."
            )

    rollback_payload = {field: before[field] for field in changed_fields}
    restored_view = {**current, **rollback_payload}
    identity_fields = {
        "descricao_primaria",
        "descricao_secundaria",
        "unidade",
        "form_values",
        "field_values",
    }
    if restored_view.get("ativo", True) and (
        identity_fields.intersection(changed_fields) or "ativo" in changed_fields
    ):
        duplicate = _find_duplicate_registration(
            clean_text(restored_view.get("category_key")),
            clean_text(restored_view.get("descricao_primaria")),
            clean_text(restored_view.get("descricao_secundaria")),
            sufixo=clean_text(restored_view.get("sufixo")),
            unidade=clean_text(restored_view.get("unidade")),
            field_values=(
                restored_view.get("field_values")
                if isinstance(restored_view.get("field_values"), dict)
                else restored_view.get("form_values") or {}
            ),
            include_inactive=False,
            exclude_id=registration_id,
        )
        if duplicate:
            raise SupabaseStoreError(
                "Estorno bloqueado: restaurar os valores anteriores criaria duplicidade "
                f"com o SKU {clean_text(duplicate.get('sku')) or 'já cadastrado'}."
            )

    filters = [("id", f"eq.{registration_id}")]
    if clean_text(current.get("updated_at")):
        filters.append(("updated_at", f"eq.{current['updated_at']}"))
    restored_rows = _request(
        "PATCH",
        REGISTRATIONS_TABLE,
        filters,
        payload=rollback_payload,
        prefer="return=representation",
    ) or []
    if not restored_rows:
        raise SupabaseStoreError(
            "O cadastro mudou durante o estorno. Atualize a rastreabilidade e tente novamente."
        )
    restored = restored_rows[0]

    try:
        _record_audit_event(
            "estorno",
            actor=clean_text(actor) or "sistema:estorno",
            actor_user_id=actor_user_id,
            registration_id=registration_id,
            sku=clean_text(restored.get("sku") or current.get("sku")),
            category_key=clean_text(restored.get("category_key") or current.get("category_key")),
            category_label=clean_text(restored.get("category_label") or current.get("category_label")),
            summary=(
                f"Estorno da ocorrência #{normalized_event_id}: valores anteriores restaurados "
                f"para o SKU {clean_text(restored.get('sku') or current.get('sku'))}."
            ),
            before=current,
            after=restored,
            metadata={
                "evento_origem": str(normalized_event_id),
                "acao_origem": clean_text(event.get("action")),
                "campos_restaurados": changed_fields,
            },
        )
    except Exception as audit_error:
        compensation_filters = [("id", f"eq.{registration_id}")]
        if clean_text(restored.get("updated_at")):
            compensation_filters.append(("updated_at", f"eq.{restored['updated_at']}"))
        try:
            compensated_rows = _request(
                "PATCH",
                REGISTRATIONS_TABLE,
                compensation_filters,
                payload={field: current.get(field) for field in changed_fields},
                prefer="return=representation",
            ) or []
            if not compensated_rows:
                raise SupabaseStoreError("A atualização compensatória não encontrou o cadastro esperado.")
        except Exception as compensation_error:
            raise SupabaseStoreError(
                "A atualização do estorno foi aplicada, mas falhou o registro na auditoria "
                "e a reversão automática da tentativa não foi confirmada. Verifique o SKU "
                f"{clean_text(current.get('sku'))}: "
                f"{compensation_error}"
            ) from audit_error
        raise SupabaseStoreError(
            "O estorno foi cancelado porque não foi possível registrar a nova ocorrência "
            "na rastreabilidade. O cadastro permaneceu como estava antes da tentativa."
        ) from audit_error

    return {
        "event_id": normalized_event_id,
        "registration_id": registration_id,
        "sku": clean_text(restored.get("sku") or current.get("sku")),
        "restored_fields": changed_fields,
    }


def _groups_from_record(fields: list[dict[str, Any]], record: dict[str, Any]) -> dict[str, list[str]]:
    form_values = record.get("form_values") if isinstance(record.get("form_values"), dict) else {}
    field_values = record.get("field_values") if isinstance(record.get("field_values"), dict) else {}
    groups: dict[str, list[str]] = {}
    for field in fields:
        field_key = field["key"]
        raw = form_values.get(field_key)
        legacy_key = excel_bancos.CONJUNTO_BANCO_LEGACY_FIELD_ALIASES.get(field_key)
        if (raw is None or raw == [] or raw == "") and legacy_key:
            raw = form_values.get(legacy_key)
        if isinstance(raw, list) and raw:
            values = [clean_text(value) for value in raw if clean_text(value)]
            if field_key == "pre_fixo" and any(excel_bancos.option_identity(value) == "CJ" for value in values):
                values = ["8- CJ"]
            groups[field_key] = values
            continue
        if clean_text(raw):
            value = clean_text(raw)
            if field_key == "pre_fixo" and excel_bancos.option_identity(value) == "CJ":
                value = "8- CJ"
            groups[field_key] = [value]
            continue
        saved = clean_text(field_values.get(field_key))
        if not saved and legacy_key:
            saved = clean_text(field_values.get(legacy_key))
        if saved:
            values = [value.strip() for value in saved.split("|") if value.strip()]
            if field_key == "pre_fixo" and any(excel_bancos.option_identity(value) == "CJ" for value in values):
                values = ["8- CJ"]
            groups[field_key] = values
    return groups


def editable_registration(registration_id: int | str, target_category_key: str = "") -> dict[str, Any]:
    record = get_registration(registration_id)
    if not record:
        raise SupabaseStoreError("Cadastro não encontrado.")
    source_category = _category(clean_text(record.get("category_key")))
    category = _category(clean_text(target_category_key)) if clean_text(target_category_key) else source_category
    possui_bom = _stored_bom_preference(record)
    if possui_bom is None:
        possui_bom = bool(_bom_header_by_parent(clean_text(record.get("sku"))))
    form_values = record.get("form_values") if isinstance(record.get("form_values"), dict) else {}
    migration = form_values.get(SKU_MIGRATION_FORM_KEY) if isinstance(form_values.get(SKU_MIGRATION_FORM_KEY), dict) else {}
    record = {
        **record,
        "possui_bom": possui_bom,
        "replacement_sku": clean_text(migration.get("replacement_sku")),
        "replacement_id": migration.get("replacement_id"),
    }
    fields = excel_bancos.get_banco_fields(category["key"])
    groups = _groups_from_record(fields, record)
    return {
        "record": record,
        "category": category,
        "source_category": source_category,
        "current_group_code": _row_group_code(record),
        "fields": fields,
        "groups": groups,
    }


def copy_registration_for_new(registration_id: int | str) -> dict[str, Any]:
    """Prepare an existing registration to be used as a new cadastro base.

    The returned groups are form values only; the original SKU is never sent
    to the create flow. When the source has a B.O.M., its components are also
    loaded so the new cadastro can be saved as a complete mirror.
    """
    editable = editable_registration(registration_id)
    source = editable["record"]
    groups = {key: list(values) for key, values in editable["groups"].items()}
    bom = get_bom_by_parent(clean_text(source.get("sku")))
    components = list((bom or {}).get("components") or [])

    groups["unidade"] = [normalize_unit(source.get("unidade")) or "pc"]
    groups[excel_bancos.BOM_FORM_KEY] = ["1" if components else "0"]
    if components:
        groups.update(
            {
                "component_codigo": [clean_text(component.get("component_sku")) for component in components],
                "component_descricao": [clean_text(component.get("component_descricao")) for component in components],
                "component_unidade": [normalize_unit(component.get("unidade")) or "pc" for component in components],
                "component_search": [
                    f"{clean_text(component.get('component_sku'))} - {clean_text(component.get('component_descricao'))}".strip(" -")
                    for component in components
                ],
                "component_quantidade": [str(component.get("quantidade") or 1) for component in components],
            }
        )

    return {
        **editable,
        "groups": groups,
        "bom": bom,
        "components_count": len(components),
    }


def _registration_structure_changed(
    current: dict[str, Any],
    target_category: dict[str, Any],
    fields: list[dict[str, Any]],
    form_data: Any,
) -> bool:
    current_category_key = clean_text(current.get("category_key"))
    current_group_code = _row_group_code(current)
    target_group_code = excel_bancos.pn_group_code(fields, form_data)
    return target_category["key"] != current_category_key or target_group_code != current_group_code


def _bom_reference_snapshots(sku: str) -> dict[str, Any]:
    header_rows = _request_all(
        BOM_HEADERS_TABLE,
        [("select", "*"), ("parent_sku", f"eq.{sku}")],
        limit=10,
    )
    parent_rows = _request_all(
        BOM_COMPONENTS_TABLE,
        [("select", "*"), ("parent_sku", f"eq.{sku}")],
    )
    component_rows = _request_all(
        BOM_COMPONENTS_TABLE,
        [("select", "*"), ("component_sku", f"eq.{sku}")],
    )
    components = {clean_text(row.get("id")): row for row in [*parent_rows, *component_rows]}
    return {"headers": header_rows, "components": list(components.values())}


def _bom_header_restore_payload(row: dict[str, Any]) -> dict[str, Any]:
    keys = {
        "parent_sku",
        "parent_descricao",
        "parent_category_key",
        "parent_category_label",
        "registration_id",
        "source",
        "search_text",
    }
    return {key: row.get(key) for key in keys}


def _bom_component_restore_payload(row: dict[str, Any]) -> dict[str, Any]:
    keys = {
        "bom_id",
        "parent_sku",
        "component_sku",
        "component_descricao",
        "unidade",
        "quantidade",
        "ordem",
        "search_text",
    }
    return {key: row.get(key) for key in keys}


def _apply_bom_sku_migration(
    snapshots: dict[str, Any],
    old_sku: str,
    new_record: dict[str, Any],
) -> dict[str, int]:
    new_sku = clean_text(new_record.get("sku"))
    for header in snapshots["headers"]:
        source = clean_text(header.get("source"))
        header_payload = {
            "parent_sku": new_sku,
            "parent_descricao": clean_text(new_record.get("descricao_primaria")),
            "parent_category_key": clean_text(new_record.get("category_key")),
            "parent_category_label": clean_text(new_record.get("category_label")),
            "registration_id": new_record.get("id"),
            "source": source,
            "search_text": _search_text(
                new_sku,
                new_record.get("descricao_primaria"),
                new_record.get("category_label"),
                source,
            ),
        }
        _request(
            "PATCH",
            BOM_HEADERS_TABLE,
            [("id", f"eq.{header['id']}")],
            payload=header_payload,
            prefer="return=minimal",
        )

    for component in snapshots["components"]:
        payload = _bom_component_restore_payload(component)
        if clean_text(payload.get("parent_sku")) == old_sku:
            payload["parent_sku"] = new_sku
        if clean_text(payload.get("component_sku")) == old_sku:
            payload["component_sku"] = new_sku
            payload["component_descricao"] = clean_text(new_record.get("descricao_primaria"))
            payload["unidade"] = normalize_unit(new_record.get("unidade"))
        payload["search_text"] = _search_text(
            payload.get("parent_sku"),
            payload.get("component_sku"),
            payload.get("component_descricao"),
            payload.get("unidade"),
        )
        _request(
            "PATCH",
            BOM_COMPONENTS_TABLE,
            [("id", f"eq.{component['id']}")],
            payload=payload,
            prefer="return=minimal",
        )
    return {"bom_headers": len(snapshots["headers"]), "bom_components": len(snapshots["components"])}


def _restore_bom_references(snapshots: dict[str, Any]) -> None:
    for component in snapshots.get("components") or []:
        _request(
            "PATCH",
            BOM_COMPONENTS_TABLE,
            [("id", f"eq.{component['id']}")],
            payload=_bom_component_restore_payload(component),
            prefer="return=minimal",
        )
    for header in snapshots.get("headers") or []:
        _request(
            "PATCH",
            BOM_HEADERS_TABLE,
            [("id", f"eq.{header['id']}")],
            payload=_bom_header_restore_payload(header),
            prefer="return=minimal",
        )


def update_registration(
    registration_id: int | str,
    form_data: Any,
    actor: str = "",
    actor_user_id: int | str | None = None,
) -> dict[str, Any]:
    current = get_registration(registration_id)
    if not current:
        raise SupabaseStoreError("Cadastro não encontrado.")
    current_values = current.get("form_values") if isinstance(current.get("form_values"), dict) else {}
    previous_migration = current_values.get(SKU_MIGRATION_FORM_KEY)
    if isinstance(previous_migration, dict) and clean_text(previous_migration.get("replacement_sku")):
        raise SupabaseStoreError(
            f"Este cadastro foi substituido pelo SKU {clean_text(previous_migration.get('replacement_sku'))}."
        )

    target_category = _category(clean_text(form_data.get("categoria")) or clean_text(current.get("category_key")))
    fields = excel_bancos.get_banco_fields(target_category["key"])
    requested_group = excel_bancos._pn_group_code(form_data.get(excel_bancos.PN_GROUP_FORM_KEY))
    if not requested_group:
        raise SupabaseStoreError("Selecione o grupo do cadastro.")

    old_sku = clean_text(current.get("sku"))
    structure_changed = _registration_structure_changed(current, target_category, fields, form_data)
    new_sku = _next_sku(target_category, fields, form_data) if structure_changed else old_sku
    payload, descriptions, _ = _registration_payload(target_category, fields, form_data, new_sku, False)
    if structure_changed:
        payload["created_by"] = clean_text(current.get("created_by")) or clean_text(actor) or "sistema:cadastro"
        payload["created_by_user_id"] = current.get("created_by_user_id")
    # Inativar o registro resolve o conflito de catálogo; a duplicidade só
    # deve bloquear operações que deixariam o item ativo ou criariam outro.
    is_inactivation = bool(current.get("ativo", True)) and not bool(payload.get("ativo"))
    duplicate = None
    if not is_inactivation:
        duplicate = _find_duplicate_registration(
            target_category["key"],
            payload.get("descricao_primaria"),
            payload.get("descricao_secundaria"),
            sufixo=payload.get("sufixo"),
            unidade=payload.get("unidade"),
            field_values=payload.get("field_values"),
            include_inactive=bool(payload.get("ativo")) and not bool(current.get("ativo", True)),
            exclude_id=registration_id,
        )
    if duplicate:
        raise _duplicate_registration_error(duplicate)

    if not structure_changed:
        rows = _request(
            "PATCH",
            REGISTRATIONS_TABLE,
            [("id", f"eq.{clean_text(registration_id)}")],
            payload=payload,
            prefer="return=representation",
        )
        # The B.O.M. indicator is derived from persisted B.O.M. headers, not
        # from an edit-screen choice. This prevents a normal catalog edit from
        # changing a valid item's marker back to an inconsistent value.
        updated_record = rows[0] if rows else {**current, **payload}
        _set_catalog_bom_preference(
            new_sku,
            bool(_bom_header_by_parent(new_sku)),
            actor=actor,
        )
        if clean_text(actor):
            was_active = bool(current.get("ativo", True))
            is_active = bool(updated_record.get("ativo", True))
            if was_active and not is_active:
                action = "inativacao"
            elif not was_active and is_active:
                action = "reativacao"
            else:
                action = "alteracao"
            _record_audit_event(
                action,
                actor=actor,
                actor_user_id=actor_user_id,
                registration_id=updated_record.get("id") or registration_id,
                sku=updated_record.get("sku") or new_sku,
                category_key=updated_record.get("category_key") or target_category["key"],
                category_label=updated_record.get("category_label") or target_category["label"],
                summary=f"Cadastro {action} para o SKU {updated_record.get('sku') or new_sku}.",
                before=current,
                after=updated_record,
            )
        return updated_record

    if clean_text(form_data.get("confirmar_migracao")) != "1":
        raise SupabaseStoreError(
            "Confirme a geracao de um novo SKU e a inativacao do codigo anterior."
        )

    bom_replacement_choice = clean_text(form_data.get("substituir_referencias_bom"))
    if bom_replacement_choice not in {"0", "1"}:
        raise SupabaseStoreError(
            "Informe se as referencias do SKU anterior devem ser substituidas nas B.O.M."
        )
    replace_bom_references = bom_replacement_choice == "1"

    payload["form_values"] = {
        **payload["form_values"],
        PREVIOUS_SKU_FORM_KEY: old_sku,
    }
    snapshots = (
        _bom_reference_snapshots(old_sku)
        if replace_bom_references
        else {"headers": [], "components": []}
    )
    new_rows = _request(
        "POST",
        REGISTRATIONS_TABLE,
        payload=payload,
        prefer="return=representation",
    ) or []
    if not new_rows or not new_rows[0].get("id"):
        raise SupabaseStoreError("Nao foi possivel criar o cadastro substituto.")
    new_record = new_rows[0]

    parameter_reassigned = False
    try:
        migrated = (
            _apply_bom_sku_migration(snapshots, old_sku, new_record)
            if replace_bom_references
            else {"bom_headers": 0, "bom_components": 0}
        )
        old_form_values = dict(current_values)
        old_form_values[SKU_MIGRATION_FORM_KEY] = {
            "replacement_id": new_record["id"],
            "replacement_sku": new_sku,
            "migrated_at": datetime.now(timezone.utc).isoformat(),
            "bom_references_replaced": replace_bom_references,
            "bom_headers_updated": migrated["bom_headers"],
            "bom_components_updated": migrated["bom_components"],
        }
        old_rows = _request(
            "PATCH",
            REGISTRATIONS_TABLE,
            [("id", f"eq.{clean_text(registration_id)}")],
            payload={
                "ativo": False,
                "form_values": old_form_values,
                "search_text": _search_text(current.get("search_text"), "substituido por", new_sku),
            },
            prefer="return=representation",
        )
        if not old_rows:
            raise SupabaseStoreError("Nao foi possivel inativar o SKU anterior.")
        parameter_reassigned = _reassign_item_parameter(
            registration_id,
            new_record["id"],
            new_sku,
            actor=actor,
        )
    except Exception as exc:
        rollback_errors = []
        if parameter_reassigned:
            try:
                _reassign_item_parameter(new_record["id"], registration_id, old_sku)
            except Exception as rollback_exc:
                rollback_errors.append(f"Parametros do item: {rollback_exc}")
        if replace_bom_references:
            try:
                _restore_bom_references(snapshots)
            except Exception as rollback_exc:
                rollback_errors.append(f"B.O.M.: {rollback_exc}")
        try:
            _request(
                "PATCH",
                REGISTRATIONS_TABLE,
                [("id", f"eq.{clean_text(registration_id)}")],
                payload={
                    "ativo": current.get("ativo", True),
                    "form_values": current_values,
                    "search_text": clean_text(current.get("search_text")),
                },
                prefer="return=minimal",
            )
        except Exception as rollback_exc:
            rollback_errors.append(f"SKU anterior: {rollback_exc}")
        try:
            _request("DELETE", REGISTRATIONS_TABLE, [("id", f"eq.{new_record['id']}")])
        except Exception as rollback_exc:
            rollback_errors.append(f"SKU substituto: {rollback_exc}")
        if rollback_errors:
            raise SupabaseStoreError(
                f"Falha na migracao ({exc}). Reversao incompleta: {'; '.join(rollback_errors)}"
            ) from exc
        raise

    _set_catalog_bom_preference(old_sku, bool(_bom_header_by_parent(old_sku)), actor=actor)
    _set_catalog_bom_preference(new_sku, bool(_bom_header_by_parent(new_sku)), actor=actor)
    if clean_text(actor):
        _record_audit_event(
            "inativacao",
            actor=actor,
            actor_user_id=actor_user_id,
            registration_id=registration_id,
            sku=old_sku,
            category_key=current.get("category_key") or target_category["key"],
            category_label=current.get("category_label") or target_category["label"],
            summary=f"SKU anterior {old_sku} inativado pela migração.",
            before=current,
            after=old_rows[0] if old_rows else {**current, "ativo": False, "form_values": old_form_values},
            metadata={"replacement_sku": new_sku},
        )
        _record_audit_event(
            "migracao_sku",
            actor=actor,
            actor_user_id=actor_user_id,
            registration_id=new_record.get("id"),
            sku=new_sku,
            previous_sku=old_sku,
            category_key=new_record.get("category_key") or target_category["key"],
            category_label=new_record.get("category_label") or target_category["label"],
            summary=f"SKU {old_sku} substituído por {new_sku}.",
            before=current,
            after=new_record,
            metadata={
                "bom_references_replaced": replace_bom_references,
                "bom_headers_updated": migrated["bom_headers"],
                "bom_components_updated": migrated["bom_components"],
            },
        )
    return {
        **new_record,
        "migrated": True,
        "previous_sku": old_sku,
        "bom_references_replaced": replace_bom_references,
        **migrated,
    }


def search_products(query: str, limit: int = 25) -> list[dict[str, str]]:
    term = _search_text(query)
    if len(term) < 1:
        return []
    params = [
        ("select", "sku,descricao_primaria,category_label,unidade,search_text"),
        ("search_text", f"ilike.*{term}*"),
        ("ativo", "is.true"),
        ("order", "sku.asc"),
        ("limit", str(limit)),
    ]
    try:
        rows = _request("GET", REGISTRATIONS_TABLE, params) or []
    except SupabaseStoreError as exc:
        if not _is_missing_column_error(exc, "ativo"):
            raise
        rows = _request("GET", REGISTRATIONS_TABLE, _without_filter(params, "ativo")) or []
    return [
        {
            "codigo": clean_text(row.get("sku")),
            "descricao": clean_text(row.get("descricao_primaria")),
            "categoria": clean_text(row.get("category_label")),
            "unidade": clean_text(row.get("unidade")) or "pc",
        }
        for row in rows
    ]


def search_registration_bases(query: str, category_key: str = "", limit: int = 25) -> list[dict[str, Any]]:
    """Search active registrations that can be selected as a new-cadastro base."""
    term = clean_text(query)
    if len(term) < 1:
        return []
    rows = list_registrations(
        category_key=clean_text(category_key) or ALL_CATEGORIES_KEY,
        query=term,
        include_inactive=False,
        limit=max(1, min(limit, 100)),
    )
    return [
        {
            "id": row.get("id"),
            "sku": clean_text(row.get("sku")),
            "descricao": clean_text(row.get("descricao_primaria")),
            "categoria": clean_text(row.get("category_label")),
            "category_key": clean_text(row.get("category_key")),
            "unidade": normalize_unit(row.get("unidade")) or "pc",
        }
        for row in rows
    ]


def _registration_by_sku(sku: str) -> dict[str, Any] | None:
    rows = _request(
        "GET",
        REGISTRATIONS_TABLE,
        [
            ("select", "id,category_key,category_label,sku,descricao_primaria,descricao_secundaria,sufixo,unidade"),
            ("sku", f"eq.{clean_text(sku)}"),
            ("limit", "1"),
        ],
    )
    return rows[0] if rows else None


def get_registration_by_sku(sku: str) -> dict[str, Any] | None:
    """Return the registered catalog item identified by its SKU."""
    return _registration_by_sku(clean_text(sku))


def _set_catalog_bom_preference(parent_sku: str, possui_bom: bool, actor: str = "") -> int:
    """Synchronize the derived B.O.M. marker for every catalog row of a SKU.

    ``possui_bom`` is not a manual business choice: it mirrors whether the SKU
    is the parent of a persisted B.O.M.  Keeping the stored value synchronized
    makes the catalog list fast and prevents the legacy ``NÃO DEFINIDO`` state
    from returning after B.O.M. maintenance.
    """
    sku = clean_text(parent_sku)
    if not sku:
        return 0
    rows = _request(
        "GET",
        REGISTRATIONS_TABLE,
        [
            ("select", "id,form_values"),
            ("sku", f"eq.{sku}"),
            ("limit", "10000"),
        ],
    ) or []
    updated = 0
    for row in rows:
        form_values = row.get("form_values") if isinstance(row.get("form_values"), dict) else {}
        if form_values.get(excel_bancos.BOM_FORM_KEY) is possui_bom:
            continue
        payload = dict(form_values)
        payload[excel_bancos.BOM_FORM_KEY] = possui_bom
        _request(
            "PATCH",
            REGISTRATIONS_TABLE,
            [("id", f"eq.{row['id']}")],
            payload={"form_values": payload},
            prefer="return=minimal",
        )
        if clean_text(actor):
            _record_audit_event(
                "alteracao",
                actor=actor,
                registration_id=row.get("id"),
                sku=sku,
                summary=f"Indicador de B.O.M. sincronizado para {'sim' if possui_bom else 'não'}.",
                before={"form_values": form_values},
                after={"form_values": payload},
                metadata={"origem": "sincronizacao_bom"},
            )
        updated += 1
    return updated


def _bom_header_by_parent(parent_sku: str) -> dict[str, Any] | None:
    rows = _request(
        "GET",
        BOM_HEADERS_TABLE,
        [
            ("select", "*"),
            ("parent_sku", f"eq.{clean_text(parent_sku)}"),
            ("limit", "1"),
        ],
    )
    return rows[0] if rows else None


def _bom_by_parent(parent_sku: str) -> dict[str, Any] | None:
    header = _bom_header_by_parent(parent_sku)
    if not header:
        return None
    components = _request(
        "GET",
        BOM_COMPONENTS_TABLE,
        [
            ("select", "*"),
            ("bom_id", f"eq.{header['id']}"),
            ("order", "ordem.asc,component_sku.asc"),
            ("limit", "10000"),
        ],
    ) or []
    return {"header": header, "components": components}


def get_bom_by_parent(parent_sku: str) -> dict[str, Any] | None:
    """Return the B.O.M. currently linked to a parent SKU, if any."""
    return _bom_by_parent(clean_text(parent_sku))


def save_bom(
    parent_sku: str,
    parent_description: str,
    components: list[dict[str, Any]],
    category_key: str = "",
    category_label: str = "",
    registration_id: int | str | None = None,
    source: str = "cadastro",
    allow_incomplete: bool = False,
    review_reasons: list[str] | None = None,
    actor: str = "",
) -> dict[str, Any]:
    parent_sku = clean_text(parent_sku)
    if not parent_sku and not allow_incomplete:
        raise SupabaseStoreError("Informe o SKU do item pai da B.O.M.")
    if not components:
        raise SupabaseStoreError("Informe pelo menos um componente para a B.O.M.")

    base_parent_sku = _base_parent_sku(parent_sku)
    registration = _registration_by_sku(base_parent_sku) if base_parent_sku else None
    if registration:
        category_key = clean_text(registration.get("category_key")) or category_key
        category_label = clean_text(registration.get("category_label")) or category_label
        parent_description = _full_description(registration) or parent_description
        registration_id = registration.get("id") or registration_id

    parent_description = clean_text(parent_description) or parent_sku or "B.O.M. pendente de revisao"
    source_value = _source_with_review(source, review_reasons or [])
    payload = {
        "parent_sku": parent_sku,
        "parent_descricao": parent_description,
        "parent_category_key": clean_text(category_key),
        "parent_category_label": clean_text(category_label),
        "registration_id": registration_id,
        "source": source_value,
        "search_text": _search_text(parent_sku, base_parent_sku, parent_description, category_label, source_value),
    }

    existing = _bom_header_by_parent(parent_sku)
    if existing:
        rows = _request(
            "PATCH",
            BOM_HEADERS_TABLE,
            [("id", f"eq.{existing['id']}")],
            payload=payload,
            prefer="return=representation",
        )
    else:
        rows = _request("POST", BOM_HEADERS_TABLE, payload=payload, prefer="return=representation")
    header = rows[0] if rows else {**payload, "id": existing.get("id") if existing else None}
    bom_id = header.get("id")
    if not bom_id:
        raise SupabaseStoreError("Nao foi possivel criar o cabecalho da B.O.M.")

    _request("DELETE", BOM_COMPONENTS_TABLE, [("bom_id", f"eq.{bom_id}")])
    component_catalog = _catalog_data_by_sku(
        [component.get("codigo") or component.get("component_sku") for component in components]
    )
    component_payloads = []
    for index, component in enumerate(components, start=1):
        component_sku = clean_text(component.get("codigo") or component.get("component_sku"))
        if not component_sku and not allow_incomplete:
            continue
        try:
            quantity = float(component.get("quantidade") or component.get("quantity") or (1 if allow_incomplete else 0))
        except Exception as exc:
            if not allow_incomplete:
                raise SupabaseStoreError(f"Quantidade invalida no componente {component_sku}.") from exc
            quantity = 1.0
        if quantity <= 0 and not allow_incomplete:
            raise SupabaseStoreError(f"Quantidade deve ser maior que zero no componente {component_sku}.")
        if quantity <= 0:
            quantity = 1.0
        catalog_item = component_catalog.get(component_sku) or {}
        description = catalog_item.get("descricao_primaria") or clean_text(component.get("descricao") or component.get("component_descricao"))
        unit = catalog_item.get("unidade") or normalize_unit(component.get("unidade") or component.get("unit")) or "pc"
        component_payloads.append(
            {
                "bom_id": bom_id,
                "parent_sku": parent_sku,
                "component_sku": component_sku,
                "component_descricao": description,
                "unidade": unit,
                "quantidade": quantity,
                "ordem": index,
                "search_text": _search_text(parent_sku, base_parent_sku, parent_description, component_sku, description, unit, source_value),
            }
        )
    if not component_payloads:
        raise SupabaseStoreError("Informe pelo menos um componente valido para a B.O.M.")
    _request("POST", BOM_COMPONENTS_TABLE, payload=component_payloads, prefer="return=minimal")
    _set_catalog_bom_preference(parent_sku, True, actor=actor)
    if clean_text(actor):
        action = "bom_alteracao" if existing else "bom_criacao"
        _record_audit_event(
            action,
            actor=actor,
            registration_id=registration_id,
            sku=parent_sku,
            category_key=category_key,
            category_label=category_label,
            summary=f"B.O.M. {'atualizada' if existing else 'criada'} para {parent_sku}.",
            before={"header": existing} if existing else None,
            after={"header": header, "componentes": component_payloads},
            metadata={"source": source_value},
        )
    return {"bom": header, "components_count": len(component_payloads)}


def copy_bom(source_parent_sku: str, target_parent_sku: str, actor: str = "") -> dict[str, Any]:
    source_parent_sku = clean_text(source_parent_sku)
    target_parent_sku = clean_text(target_parent_sku)
    if not source_parent_sku:
        raise SupabaseStoreError("Informe o codigo do item pai de origem.")
    if not target_parent_sku:
        raise SupabaseStoreError("Informe o codigo do item pai de destino.")
    if source_parent_sku == target_parent_sku:
        raise SupabaseStoreError("Origem e destino devem ser codigos diferentes.")

    source = _bom_by_parent(source_parent_sku)
    if not source:
        raise SupabaseStoreError("Origem nao possui B.O.M. cadastrada.")
    target_registration = _registration_by_sku(target_parent_sku)
    if not target_registration:
        raise SupabaseStoreError("Destino nao encontrado nos cadastros.")

    components = [
        {
            "codigo": component.get("component_sku"),
            "descricao": component.get("component_descricao"),
            "unidade": component.get("unidade") or "pc",
            "quantidade": component.get("quantidade") or 1,
        }
        for component in source["components"]
    ]
    if not components:
        raise SupabaseStoreError("Origem nao possui componentes para copiar.")

    result = save_bom(
        target_parent_sku,
        _full_description(target_registration) or target_parent_sku,
        components,
        category_key=clean_text(target_registration.get("category_key")),
        category_label=clean_text(target_registration.get("category_label")),
        registration_id=target_registration.get("id"),
        source=f"copia:{source_parent_sku}",
        allow_incomplete=True,
        actor=actor,
    )
    return {
        "source_parent_sku": source_parent_sku,
        "target_parent_sku": target_parent_sku,
        "components_count": result.get("components_count") or len(components),
        "bom": result.get("bom") or {},
    }


def _in_filter(values: list[Any]) -> str:
    cleaned = [clean_text(value) for value in values if clean_text(value)]
    return "in.(" + ",".join(cleaned) + ")"


def _enrich_bom(
    header: dict[str, Any],
    components: list[dict[str, Any]],
    catalog_data: dict[str, dict[str, Any]] | None = None,
) -> dict[str, Any]:
    catalog_data = catalog_data or {}
    source = clean_text(header.get("source"))
    reasons = _review_reasons(source)
    enriched_components = []
    for component in components:
        component_sku = clean_text(component.get("component_sku"))
        component_reasons = []
        if _is_missing_bom_code(component_sku):
            component_reasons.append("component_code")
        if float(component.get("quantidade") or 0) == 1 and "quantity_default" in reasons:
            component_reasons.append("quantity_default")
        component_catalog = catalog_data.get(component_sku) or {}
        component_active = None
        component_status = "NAO ENCONTRADO"
        if component_catalog:
            component_active = component_catalog.get("ativo") is not False
            component_status = "ATIVO" if component_active else "INATIVO"
            if not component_active:
                component_reasons.append("component_inactive")
        component_description = component_catalog.get("descricao_primaria") or clean_text(component.get("component_descricao"))
        component_unit = component_catalog.get("unidade") or normalize_unit(component.get("unidade"))
        enriched_components.append(
            {
                **component,
                "component_descricao": component_description,
                "unidade": component_unit,
                "display_component_sku": _display_bom_code(component_sku),
                "component_active": component_active,
                "component_status": component_status,
                "needs_review": bool(component_reasons),
                "review_reason_codes": component_reasons,
                "review_reasons": [_review_reason_label(reason) for reason in component_reasons],
            }
        )
    if header.get("parent_sku", "").startswith(REVIEW_PARENT_PREFIX) or _is_missing_bom_code(header.get("parent_sku")):
        reasons.append("parent_code")
    if DUPLICATE_PARENT_SEPARATOR in clean_text(header.get("parent_sku")):
        reasons.append("duplicate_parent")
    for component in enriched_components:
        reasons.extend(component.get("review_reason_codes") or [])
    reason_labels = [_review_reason_label(reason) for reason in dict.fromkeys(reasons)]
    parent_sku = clean_text(header.get("parent_sku"))
    parent_catalog = catalog_data.get(_base_parent_sku(parent_sku)) or {}
    parent_description = parent_catalog.get("descricao_primaria") or clean_text(header.get("parent_descricao"))
    parent_active = parent_catalog.get("ativo") is not False
    return {
        **header,
        "parent_descricao": parent_description,
        "parent_active": parent_active,
        "parent_status": "ATIVO" if parent_active else "INATIVO",
        "display_parent_sku": _display_bom_code(parent_sku),
        "needs_review": bool(reason_labels),
        "review_reasons": reason_labels,
        "components": enriched_components,
    }


def list_boms(
    category_key: str = "",
    parent_query: str = "",
    component_query: str = "",
    include_inactive: bool = False,
    limit: int | None = 500,
) -> list[dict[str, Any]]:
    header_limit = None if limit is None else max(1, min(limit, 5000))
    bom_ids_filter: list[str] = []
    component_term = _search_text(component_query)
    if component_term:
        component_matches = _request_all(
            BOM_COMPONENTS_TABLE,
            [
                ("select", "bom_id"),
                ("search_text", f"ilike.*{component_term}*"),
                ("order", "id.asc"),
            ],
            limit=None,
        ) or []
        bom_ids_filter = list(dict.fromkeys(clean_text(row.get("bom_id")) for row in component_matches if row.get("bom_id")))
        if not bom_ids_filter:
            return []

    params: list[tuple[str, str]] = [
        ("select", "*"),
        ("order", "parent_sku.asc,id.asc"),
    ]
    if clean_text(category_key):
        params.append(("parent_category_key", f"eq.{clean_text(category_key)}"))
    parent_term = _search_text(parent_query)
    if parent_term:
        params.append(_catalog_search_filter(parent_term, "parent_sku"))
    if bom_ids_filter:
        headers = _request_all_in(BOM_HEADERS_TABLE, params, "id", bom_ids_filter)
        headers.sort(key=lambda row: (clean_text(row.get("parent_sku")), str(row.get("id", ""))))
        if header_limit is not None:
            headers = headers[:header_limit]
    else:
        headers = _request_all(BOM_HEADERS_TABLE, params, limit=header_limit)
    bom_ids = [clean_text(row.get("id")) for row in headers if row.get("id")]
    components_by_bom: dict[str, list[dict[str, Any]]] = {bom_id: [] for bom_id in bom_ids}
    if bom_ids:
        component_params: list[tuple[str, str]] = [
            ("select", "*"),
            ("order", "parent_sku.asc,ordem.asc,component_sku.asc"),
        ]
        if component_term:
            component_params.append(("search_text", f"ilike.*{component_term}*"))
        components = _request_all_in(BOM_COMPONENTS_TABLE, component_params, "bom_id", bom_ids)
        for component in components:
            components_by_bom.setdefault(clean_text(component.get("bom_id")), []).append(component)
    description_codes: list[Any] = []
    for header in headers:
        description_codes.append(_base_parent_sku(clean_text(header.get("parent_sku"))))
    for component_list in components_by_bom.values():
        for component in component_list:
            description_codes.append(component.get("component_sku"))
    catalog_data = _catalog_data_by_sku(description_codes)
    enriched = [
        _enrich_bom(header, components_by_bom.get(clean_text(header.get("id")), []), catalog_data)
        for header in headers
    ]
    if not include_inactive:
        enriched = [bom for bom in enriched if bom.get("parent_active", True)]
    return enriched


def get_bom(bom_id: int | str) -> dict[str, Any]:
    bom_id = clean_text(bom_id)
    rows = _request("GET", BOM_HEADERS_TABLE, [("select", "*"), ("id", f"eq.{bom_id}"), ("limit", "1")]) or []
    if not rows:
        raise SupabaseStoreError("B.O.M. nao encontrada.")
    components = _request(
        "GET",
        BOM_COMPONENTS_TABLE,
        [
            ("select", "*"),
            ("bom_id", f"eq.{bom_id}"),
            ("order", "ordem.asc,component_sku.asc"),
            ("limit", "10000"),
        ],
    ) or []
    description_codes = [_base_parent_sku(clean_text(rows[0].get("parent_sku")))]
    description_codes.extend(component.get("component_sku") for component in components)
    catalog_data = _catalog_data_by_sku(description_codes)
    return _enrich_bom(rows[0], components, catalog_data)


def update_bom(
    bom_id: int | str,
    parent_description: str,
    components: list[dict[str, Any]],
    parent_sku: str = "",
    actor: str = "",
) -> dict[str, Any]:
    current = get_bom(bom_id)
    current_parent_sku = clean_text(current.get("parent_sku"))
    requested_parent_sku = clean_text(parent_sku)
    current_is_duplicate_review = DUPLICATE_PARENT_SEPARATOR in current_parent_sku
    if (
        requested_parent_sku
        and requested_parent_sku == _display_bom_code(current_parent_sku)
        and not current_is_duplicate_review
    ):
        effective_parent_sku = current_parent_sku
    elif requested_parent_sku:
        existing = _bom_header_by_parent(requested_parent_sku)
        if existing and clean_text(existing.get("id")) != clean_text(bom_id):
            if current_is_duplicate_review:
                raise SupabaseStoreError(
                    "Ja existe outra B.O.M. com esse item pai. "
                    "Para resolver a duplicidade, altere o item pai para o SKU correto ou exclua uma das B.O.M."
                )
            raise SupabaseStoreError("Ja existe outra B.O.M. com esse item pai.")
        effective_parent_sku = requested_parent_sku
    else:
        effective_parent_sku = current_parent_sku
    parent_description = clean_text(parent_description) or clean_text(current.get("parent_descricao")) or effective_parent_sku
    if not components:
        raise SupabaseStoreError("Informe pelo menos um componente para a B.O.M.")
    base_parent_sku = _base_parent_sku(effective_parent_sku)
    registration = _registration_by_sku(base_parent_sku) if base_parent_sku else None
    category_key = clean_text(current.get("parent_category_key"))
    category_label = clean_text(current.get("parent_category_label"))
    registration_id = current.get("registration_id")
    if registration:
        category_key = clean_text(registration.get("category_key")) or category_key
        category_label = clean_text(registration.get("category_label")) or category_label
        parent_description = _full_description(registration) or parent_description
        registration_id = registration.get("id") or registration_id

    review_reasons = []
    if effective_parent_sku.startswith(REVIEW_PARENT_PREFIX) or _is_missing_bom_code(effective_parent_sku):
        review_reasons.append("parent_code")
    if DUPLICATE_PARENT_SEPARATOR in effective_parent_sku:
        review_reasons.append("duplicate_parent")
    for component in components:
        if _is_missing_bom_code(component.get("codigo") or component.get("component_sku")):
            review_reasons.append("component_code")
        try:
            quantity_check = float(component.get("quantidade") or component.get("quantity") or 0)
        except Exception:
            quantity_check = 0
        if quantity_check <= 0:
            review_reasons.append("quantity_default")
    source = _source_with_review("edicao", review_reasons)
    header_payload = {
        "parent_sku": effective_parent_sku,
        "parent_descricao": parent_description,
        "parent_category_key": category_key,
        "parent_category_label": category_label,
        "registration_id": registration_id,
        "source": source,
        "search_text": _search_text(effective_parent_sku, base_parent_sku, parent_description, category_label, source),
    }
    rows = _request(
        "PATCH",
        BOM_HEADERS_TABLE,
        [("id", f"eq.{clean_text(bom_id)}")],
        payload=header_payload,
        prefer="return=representation",
    )
    header = rows[0] if rows else {**current, **header_payload}

    _request("DELETE", BOM_COMPONENTS_TABLE, [("bom_id", f"eq.{clean_text(bom_id)}")])
    component_catalog = _catalog_data_by_sku(
        [component.get("codigo") or component.get("component_sku") for component in components]
    )
    component_payloads = []
    for index, component in enumerate(components, start=1):
        component_sku = clean_text(component.get("codigo") or component.get("component_sku"))
        try:
            quantity = float(component.get("quantidade") or component.get("quantity") or 1)
        except Exception:
            quantity = 1.0
        if quantity <= 0:
            quantity = 1.0
        catalog_item = component_catalog.get(component_sku) or {}
        description = catalog_item.get("descricao_primaria") or clean_text(component.get("descricao") or component.get("component_descricao"))
        unit = catalog_item.get("unidade") or normalize_unit(component.get("unidade") or component.get("unit")) or "pc"
        component_payloads.append(
            {
                "bom_id": clean_text(bom_id),
                "parent_sku": effective_parent_sku,
                "component_sku": component_sku,
                "component_descricao": description,
                "unidade": unit,
                "quantidade": quantity,
                "ordem": index,
                "search_text": _search_text(effective_parent_sku, base_parent_sku, parent_description, component_sku, description, unit, source),
            }
        )
    if not component_payloads:
        raise SupabaseStoreError("Informe pelo menos um componente valido para a B.O.M.")
    _request("POST", BOM_COMPONENTS_TABLE, payload=component_payloads, prefer="return=minimal")
    _set_catalog_bom_preference(effective_parent_sku, True, actor=actor)
    if current_parent_sku != effective_parent_sku:
        _set_catalog_bom_preference(
            current_parent_sku,
            bool(_bom_header_by_parent(current_parent_sku)),
            actor=actor,
        )
    updated_bom = {**header, "components": component_payloads}
    if clean_text(actor):
        _record_audit_event(
            "bom_alteracao",
            actor=actor,
            registration_id=registration_id,
            sku=effective_parent_sku,
            category_key=category_key,
            category_label=category_label,
            summary=f"B.O.M. atualizada para {effective_parent_sku}.",
            before=current,
            after=updated_bom,
        )
    return updated_bom


def delete_bom(bom_id: int | str, actor: str = "") -> dict[str, Any]:
    bom_id = clean_text(bom_id)
    rows = _request("GET", BOM_HEADERS_TABLE, [("select", "*"), ("id", f"eq.{bom_id}"), ("limit", "1")]) or []
    if not rows:
        raise SupabaseStoreError("B.O.M. nao encontrada.")
    parent_sku = clean_text(rows[0].get("parent_sku"))
    _request("DELETE", BOM_COMPONENTS_TABLE, [("bom_id", f"eq.{bom_id}")])
    _request("DELETE", BOM_HEADERS_TABLE, [("id", f"eq.{bom_id}")])
    _set_catalog_bom_preference(
        parent_sku,
        bool(_bom_header_by_parent(parent_sku)),
        actor=actor,
    )
    if clean_text(actor):
        _record_audit_event(
            "bom_exclusao",
            actor=actor,
            registration_id=rows[0].get("registration_id"),
            sku=parent_sku,
            category_key=rows[0].get("parent_category_key"),
            category_label=rows[0].get("parent_category_label"),
            summary=f"B.O.M. de {parent_sku} excluída.",
            before=rows[0],
        )
    return rows[0]


def _equivalence_factor(value: Any, default: float = 1.0) -> float:
    try:
        factor = float(str(value or default).replace(",", "."))
    except (TypeError, ValueError):
        factor = default
    if factor <= 0:
        raise SupabaseStoreError("O fator por unidade funcional deve ser maior que zero.")
    return factor


def _equivalence_priority(value: Any, default: int = 100) -> int:
    try:
        return max(1, int(value if value not in (None, "") else default))
    except (TypeError, ValueError) as exc:
        raise SupabaseStoreError("A prioridade do código alternativo deve ser numérica.") from exc


def _equivalence_group_view(
    group: dict[str, Any],
    members: list[dict[str, Any]],
    catalog: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    enriched_members = []
    for member in sorted(members, key=lambda item: (int(item.get("prioridade") or 100), clean_text(item.get("sku")))):
        sku = clean_text(member.get("sku"))
        item = catalog.get(sku) or {}
        enriched_members.append(
            {
                **member,
                "sku": sku,
                "descricao": item.get("descricao_primaria") or "",
                "unidade": item.get("unidade") or "",
                "registration_active": item.get("ativo") is not False if item else False,
                "fator_unidade_funcional": _equivalence_factor(member.get("fator_unidade_funcional")),
                "prioridade": int(member.get("prioridade") or 100),
            }
        )
    return {**group, "members": enriched_members, "members_count": len(enriched_members)}


def list_equivalence_groups(
    query: str = "",
    include_inactive: bool = False,
    limit: int = 500,
) -> list[dict[str, Any]]:
    params = [("select", "*"), ("order", "codigo.asc")]
    if not include_inactive:
        params.append(("ativo", "is.true"))
    term = _search_text(query)
    if term:
        params.append(("or", f"(codigo.ilike.*{term}*,nome.ilike.*{term}*,aplicacao.ilike.*{term}*)"))
    groups = _request_all(EQUIVALENCE_GROUPS_TABLE, params, limit=max(1, min(limit, 5000)))
    group_ids = [clean_text(group.get("id")) for group in groups if clean_text(group.get("id"))]
    members_by_group: dict[str, list[dict[str, Any]]] = {group_id: [] for group_id in group_ids}
    if group_ids:
        member_params = [
            ("select", "*"),
            ("grupo_id", _in_filter(group_ids)),
            ("order", "prioridade.asc,sku.asc"),
        ]
        if not include_inactive:
            member_params.append(("ativo", "is.true"))
        for member in _request_all(EQUIVALENCE_MEMBERS_TABLE, member_params, limit=10000):
            members_by_group.setdefault(clean_text(member.get("grupo_id")), []).append(member)
    codes = [member.get("sku") for members in members_by_group.values() for member in members]
    catalog = _catalog_data_by_sku(codes)
    return [
        _equivalence_group_view(group, members_by_group.get(clean_text(group.get("id")), []), catalog)
        for group in groups
    ]


def get_equivalence_group(group_id: str, include_inactive: bool = True) -> dict[str, Any]:
    group_id = clean_text(group_id)
    rows = _request(
        "GET",
        EQUIVALENCE_GROUPS_TABLE,
        [("select", "*"), ("id", f"eq.{group_id}"), ("limit", "1")],
    ) or []
    if not rows:
        raise SupabaseStoreError("Grupo de alternativos não encontrado.")
    group = rows[0]
    member_params = [
        ("select", "*"),
        ("grupo_id", f"eq.{group_id}"),
        ("order", "prioridade.asc,sku.asc"),
    ]
    if not include_inactive:
        member_params.append(("ativo", "is.true"))
    members = _request("GET", EQUIVALENCE_MEMBERS_TABLE, member_params) or []
    catalog = _catalog_data_by_sku([member.get("sku") for member in members])
    return _equivalence_group_view(group, members, catalog)


def save_equivalence_group(
    values: dict[str, Any],
    *,
    actor: str = "",
    actor_user_id: int | str | None = None,
) -> dict[str, Any]:
    group_id = clean_text(values.get("id"))
    code = clean_text(values.get("codigo")).upper() or f"EQ-{uuid.uuid4().hex[:8].upper()}"
    name = clean_text(values.get("nome"))
    if not name:
        raise SupabaseStoreError("Informe o nome do grupo de alternativos.")
    payload = {
        "codigo": code,
        "nome": name,
        "aplicacao": clean_text(values.get("aplicacao")),
        "unidade_funcional": normalize_unit(values.get("unidade_funcional")) or "pc",
        "observacoes": clean_text(values.get("observacoes")),
        "ativo": status_to_active(values.get("ativo"), default=True),
        "updated_at": datetime.now(timezone.utc).isoformat(),
    }
    before: dict[str, Any] = {}
    if group_id:
        before = get_equivalence_group(group_id, include_inactive=True)
        rows = _request(
            "PATCH",
            EQUIVALENCE_GROUPS_TABLE,
            [("id", f"eq.{group_id}")],
            payload=payload,
            prefer="return=representation",
        ) or []
        if not rows:
            raise SupabaseStoreError("Grupo de alternativos não encontrado para alteração.")
        was_active = bool(before.get("ativo", True))
        action = "equivalencia_grupo_alteracao"
    else:
        payload.update(
            {
                "id": str(uuid.uuid4()),
                "created_by": clean_text(actor) or "sistema:cadastro",
                "created_by_user_id": _optional_positive_int(actor_user_id),
            }
        )
        rows = _request(
            "POST", EQUIVALENCE_GROUPS_TABLE, payload=payload, prefer="return=representation"
        ) or []
        action = "equivalencia_grupo_criacao"
    group = rows[0] if rows else payload
    if group_id:
        is_active = bool(group.get("ativo", True))
        if was_active and not is_active:
            action = "equivalencia_grupo_inativacao"
        elif not was_active and is_active:
            action = "equivalencia_grupo_reativacao"
    if clean_text(actor):
        _record_audit_event(
            action,
            actor=actor,
            actor_user_id=actor_user_id,
            summary=f"Grupo de alternativos {code} {'alterado' if group_id else 'criado'}.",
            before=before,
            after=group,
            metadata={"grupo_equivalencia_id": group.get("id"), "grupo_equivalencia_codigo": code},
        )
    return get_equivalence_group(clean_text(group.get("id")), include_inactive=True)


def save_equivalence_member(
    group_id: str,
    values: dict[str, Any],
    *,
    actor: str = "",
    actor_user_id: int | str | None = None,
) -> dict[str, Any]:
    group = get_equivalence_group(group_id, include_inactive=True)
    member_id = clean_text(values.get("id"))
    sku = clean_text(values.get("sku")).upper()
    if not sku:
        raise SupabaseStoreError("Informe o SKU alternativo.")
    registration = _registration_by_sku(sku)
    if not registration:
        raise SupabaseStoreError(f"SKU {sku} não encontrado no Cadastro.")
    payload = {
        "grupo_id": clean_text(group.get("id")),
        "registration_id": registration.get("id"),
        "sku": sku,
        "fator_unidade_funcional": _equivalence_factor(values.get("fator_unidade_funcional")),
        "prioridade": _equivalence_priority(values.get("prioridade")),
        "ativo": status_to_active(values.get("ativo"), default=True),
        "observacoes": clean_text(values.get("observacoes")),
        "updated_at": datetime.now(timezone.utc).isoformat(),
    }
    before: dict[str, Any] = {}
    if member_id:
        existing = _request(
            "GET", EQUIVALENCE_MEMBERS_TABLE,
            [("select", "*"), ("id", f"eq.{member_id}"), ("limit", "1")],
        ) or []
        if not existing or clean_text(existing[0].get("grupo_id")) != clean_text(group.get("id")):
            raise SupabaseStoreError("Código alternativo não encontrado neste grupo.")
        before = existing[0]
        rows = _request(
            "PATCH", EQUIVALENCE_MEMBERS_TABLE, [("id", f"eq.{member_id}")],
            payload=payload, prefer="return=representation",
        ) or []
        action = "equivalencia_membro_alteracao"
    else:
        duplicate = _request(
            "GET", EQUIVALENCE_MEMBERS_TABLE,
            [("select", "id"), ("grupo_id", f"eq.{group.get('id')}"), ("sku", f"eq.{sku}"), ("limit", "1")],
        ) or []
        if duplicate:
            raise SupabaseStoreError(f"O SKU {sku} já pertence a este grupo de alternativos.")
        payload.update(
            {
                "id": str(uuid.uuid4()),
                "created_by": clean_text(actor) or "sistema:cadastro",
                "created_by_user_id": _optional_positive_int(actor_user_id),
            }
        )
        rows = _request(
            "POST", EQUIVALENCE_MEMBERS_TABLE, payload=payload, prefer="return=representation"
        ) or []
        action = "equivalencia_membro_criacao"
    member = rows[0] if rows else payload
    if member_id:
        was_active = bool(before.get("ativo", True))
        is_active = bool(member.get("ativo", True))
        if was_active and not is_active:
            action = "equivalencia_membro_inativacao"
        elif not was_active and is_active:
            action = "equivalencia_membro_reativacao"
    if clean_text(actor):
        _record_audit_event(
            action,
            actor=actor,
            actor_user_id=actor_user_id,
            registration_id=registration.get("id"),
            sku=sku,
            category_key=clean_text(registration.get("category_key")),
            category_label=clean_text(registration.get("category_label")),
            summary=f"SKU {sku} {'alterado' if member_id else 'incluído'} no grupo {group.get('codigo')}.",
            before=before,
            after=member,
            metadata={"grupo_equivalencia_id": group.get("id"), "grupo_equivalencia_codigo": group.get("codigo")},
        )
    return get_equivalence_group(clean_text(group.get("id")), include_inactive=True)


def equivalence_options_for_sku(sku: str) -> list[dict[str, Any]]:
    code = clean_text(sku).upper()
    if not code:
        return []
    memberships = _request(
        "GET", EQUIVALENCE_MEMBERS_TABLE,
        [("select", "grupo_id"), ("sku", f"eq.{code}"), ("ativo", "is.true")],
    ) or []
    group_ids = list(dict.fromkeys(clean_text(row.get("grupo_id")) for row in memberships if clean_text(row.get("grupo_id"))))
    result = []
    for group_id in group_ids:
        group = get_equivalence_group(group_id, include_inactive=False)
        if group.get("ativo"):
            result.append(group)
    return result


def _normalize_header(value: Any) -> str:
    return excel_bancos.normalize_label(value).replace(" ", "_").lower()


def _parse_quantity_for_import(value: Any) -> tuple[float, bool]:
    text = clean_text(value)
    if _is_missing_bom_code(text):
        return 1.0, True
    try:
        parsed = float(text.replace(".", "").replace(",", ".") if "," in text else text)
    except Exception:
        return 1.0, True
    if parsed <= 0:
        return 1.0, True
    return parsed, False


def _bom_parent_description_from_filename(filename: str) -> str:
    stem = Path(clean_text(filename)).stem
    return re.sub(r"^\s*\d+[\.\-\s]+", "", stem).strip() or stem


def _parse_bom_workbook(content: bytes, filename: str = "") -> dict[str, dict[str, Any]]:
    wb = load_workbook(BytesIO(content), data_only=True)
    parents: dict[str, dict[str, Any]] = {}
    try:
        for ws in wb.worksheets:
            header_row = None
            header_map: dict[str, int] = {}
            for row_index in range(1, min(ws.max_row, 10) + 1):
                headers = {_normalize_header(ws.cell(row_index, col).value): col for col in range(1, ws.max_column + 1)}
                if "item_codigo" in headers and "componente_codigo" in headers:
                    header_row = row_index
                    header_map = headers
                    break
            if not header_row:
                continue
            item_block_col = header_map.get("item_bloco")
            parent_hint = clean_text(ws.cell(header_row, item_block_col + 1).value) if item_block_col else ""
            review_parent_key = _review_parent_key(f"{filename}:{ws.title}")
            for row_index in range(header_row + 1, ws.max_row + 1):
                raw_parent_sku = clean_text(ws.cell(row_index, header_map["item_codigo"]).value)
                row_parent_description = clean_text(
                    ws.cell(row_index, header_map.get("item_descricao", 0)).value
                ) if header_map.get("item_descricao") else ""
                raw_component_sku = clean_text(ws.cell(row_index, header_map["componente_codigo"]).value)
                description = clean_text(ws.cell(row_index, header_map.get("descricao", 3)).value)
                unit = clean_text(ws.cell(row_index, header_map.get("unidade", 4)).value) or "pc"
                quantity_value = ws.cell(row_index, header_map.get("quantidade", 5)).value
                if not any([raw_parent_sku, raw_component_sku, description, clean_text(quantity_value)]):
                    continue
                reasons: list[str] = []
                parent_missing = _is_missing_bom_code(raw_parent_sku)
                component_missing = _is_missing_bom_code(raw_component_sku)
                parent_sku = review_parent_key if parent_missing else raw_parent_sku
                component_sku = "" if component_missing else raw_component_sku
                if parent_missing:
                    reasons.append("parent_code")
                if component_missing:
                    reasons.append("component_code")
                quantity, quantity_defaulted = _parse_quantity_for_import(quantity_value)
                if quantity_defaulted:
                    reasons.append("quantity_default")
                if component_missing and not description:
                    reasons.append("empty_component")
                group = parents.setdefault(
                    parent_sku,
                    {
                        "parent_description": (
                            row_parent_description
                            or parent_hint
                            or (description if parent_missing else "")
                            or _bom_parent_description_from_filename(filename)
                            or parent_sku
                        ),
                        "components": [],
                        "review_reasons": [],
                    },
                )
                group["review_reasons"].extend(reasons)
                group["components"].append(
                    {
                        "codigo": component_sku,
                        "descricao": description,
                        "unidade": unit,
                        "quantidade": quantity,
                    }
                )
    finally:
        wb.close()
    return parents


def template_bom_xlsx() -> bytes:
    return build_import_template(
        "BOM",
        [
            {"header": "item_codigo", "required": True, "description": "SKU do item pai. Repita em todas as linhas da estrutura.", "example": "30180001", "width": 18},
            {"header": "item_descricao", "required": False, "description": "Descricao primaria do item pai.", "example": "CJ EXEMPLO", "width": 54},
            {"header": "componente_codigo", "required": True, "description": "SKU do componente.", "example": "10180001", "width": 22},
            {"header": "descricao", "required": False, "description": "Descricao do componente. O cadastro do SKU tem prioridade.", "example": "COMPONENTE EXEMPLO", "width": 64},
            {"header": "unidade", "required": False, "description": "Unidade de medida. O cadastro do SKU tem prioridade.", "example": "pc", "width": 16},
            {"header": "quantidade", "required": True, "description": "Consumo numerico maior que zero.", "example": "1", "width": 18},
        ],
        warning=(
            "ATENCAO: ao importar um item_codigo ja existente, a composicao atual desse item sera substituida. "
            "Use uma linha por componente e repita o item pai."
        ),
    )


def import_bom_workbook(content: bytes, filename: str = "", actor: str = "") -> dict[str, Any]:
    imported = 0
    parents = _parse_bom_workbook(content, filename)
    for parent_sku, data in parents.items():
        reasons = list(dict.fromkeys(data.get("review_reasons") or []))
        save_bom(
            parent_sku,
            data["parent_description"],
            data["components"],
            source=f"import:{filename or 'xlsx'}",
            allow_incomplete=bool(reasons),
            review_reasons=reasons,
            actor=actor,
        )
        imported += 1
    return {
        "parents": imported,
        "components": sum(len(item["components"]) for item in parents.values()),
        "review_parents": sum(1 for item in parents.values() if item.get("review_reasons")),
    }


def import_bom_directory(directory: str | Path, actor: str = "") -> dict[str, Any]:
    root = Path(directory)
    if not root.exists():
        raise SupabaseStoreError(f"Diretorio de B.O.M. nao encontrado: {root}")
    files = sorted(path for path in root.rglob("*") if path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm"} and not path.name.startswith("~$"))
    parsed_entries: list[dict[str, Any]] = []
    result = {"files": len(files), "parents": 0, "components": 0, "review_parents": 0, "duplicate_parents": 0, "errors": []}
    for path in files:
        relative = str(path.relative_to(root))
        try:
            parents = _parse_bom_workbook(path.read_bytes(), relative)
            for parent_sku, data in parents.items():
                parsed_entries.append({"file": relative, "parent_sku": parent_sku, "data": data})
        except Exception as exc:
            result["errors"].append({"file": relative, "error": str(exc)})

    parent_counts: dict[str, int] = {}
    for entry in parsed_entries:
        parent_counts[entry["parent_sku"]] = parent_counts.get(entry["parent_sku"], 0) + 1
    seen_parent: dict[str, int] = {}
    for entry in parsed_entries:
        original_parent_sku = entry["parent_sku"]
        data = entry["data"]
        reasons = list(dict.fromkeys(data.get("review_reasons") or []))
        storage_parent_sku = original_parent_sku
        if parent_counts.get(original_parent_sku, 0) > 1:
            seen_parent[original_parent_sku] = seen_parent.get(original_parent_sku, 0) + 1
            if seen_parent[original_parent_sku] > 1:
                storage_parent_sku = _duplicate_parent_key(original_parent_sku, entry["file"])
                result["duplicate_parents"] += 1
            reasons.append("duplicate_parent")
        save_bom(
            storage_parent_sku,
            data["parent_description"],
            data["components"],
            source=f"import:{entry['file']}",
            allow_incomplete=bool(reasons),
            review_reasons=reasons,
            actor=actor,
        )
        result["parents"] += 1
        result["components"] += len(data["components"])
        if reasons:
            result["review_parents"] += 1
    return result


def export_boms(
    category_key: str = "",
    parent_query: str = "",
    component_query: str = "",
    include_inactive: bool = False,
    review_only: bool = False,
) -> Path:
    rows = list_boms(
        category_key=category_key,
        parent_query=parent_query,
        component_query=component_query,
        include_inactive=include_inactive,
        limit=None,
    )
    if review_only:
        rows = [bom for bom in rows if bom.get("needs_review")]
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    output = EXPORT_DIR / f"bom_{stamp}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "BOM"
    overview = wb.create_sheet("Estruturas")
    overview.append(["categoria", "codigo_estrutura", "item_pai", "descricao", "status", "componentes"])
    headers = [
        "categoria",
        "item_codigo",
        "item_descricao",
        "status_item_pai",
        "componente_codigo",
        "descricao",
        "unidade",
        "quantidade",
    ]
    ws.append(headers)
    for bom in rows:
        overview.append([
            bom.get("parent_category_label"), bom.get("parent_sku"),
            bom.get("display_parent_sku") or _display_bom_code(bom.get("parent_sku")),
            bom.get("parent_descricao"), bom.get("parent_status"),
            len(bom.get("components") or []),
        ])
        for component in bom.get("components") or []:
            quantity = component.get("quantidade")
            try:
                quantity = int(quantity) if float(quantity).is_integer() else float(quantity)
            except Exception:
                pass
            ws.append(
                [
                    bom.get("parent_category_label"),
                    bom.get("display_parent_sku") if "display_parent_sku" in bom else _display_bom_code(bom.get("parent_sku")),
                    bom.get("parent_descricao"),
                    bom.get("parent_status") or ("ATIVO" if bom.get("parent_active", True) else "INATIVO"),
                    component.get("display_component_sku") if "display_component_sku" in component else _display_bom_code(component.get("component_sku")),
                    component.get("component_descricao"),
                    component.get("unidade"),
                    quantity,
                ]
            )
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E2E8F0")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for column, width in {"A": 24, "B": 16, "C": 54, "D": 18, "E": 20, "F": 72, "G": 12, "H": 14}.items():
        ws.column_dimensions[column].width = width
    for row_cells in ws.iter_rows(min_row=2):
        for cell in row_cells:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    for cell in overview[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E2E8F0")
    for column, width in {"A": 26, "B": 25, "C": 16, "D": 72, "E": 16, "F": 16}.items():
        overview.column_dimensions[column].width = width
    overview.freeze_panes = "A2"
    overview.auto_filter.ref = overview.dimensions
    wb.save(output)
    wb.close()
    return output


def export_registrations(
    category_key: str,
    query: str = "",
    filters: dict[str, str] | None = None,
    group_code: str = "",
    missing_unit: bool = False,
    include_inactive: bool = False,
) -> Path:
    # Na tela, "Todas as categorias" usa __all__. A ausência do parâmetro na
    # URL também representa a exportação geral, e não a categoria padrão.
    export_category_key = clean_text(category_key) or ALL_CATEGORIES_KEY
    all_categories = all_categories_key(export_category_key)
    category = {"key": ALL_CATEGORIES_KEY, "label": "Todas as categorias"} if all_categories else _category(export_category_key)
    fields = [] if all_categories else excel_bancos.get_banco_fields_for_display(category["key"])
    rows = list_registrations(
        ALL_CATEGORIES_KEY if all_categories else category["key"],
        query=query,
        filters=filters,
        group_code=group_code,
        missing_unit=missing_unit,
        include_inactive=include_inactive,
        limit=10000,
    )
    technical_fields = all_export_technical_fields(rows) if all_categories else []
    parameters_by_registration = item_parameters_for_export() if all_categories else {}
    average_costs_by_sku = (
        item_average_costs_for_export([clean_text(row.get("sku")) for row in rows])
        if all_categories
        else {}
    )
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    output = EXPORT_DIR / f"cadastros_{category['key']}_{stamp}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = ("Todos Cadastros" if all_categories else _sheet_name(category))[:31]
    headers = [
        "CATEGORIA",
        "SKU",
        "DESCRIÇÃO PRIMÁRIA",
        "DESCRIÇÃO SECUNDÁRIA",
        "UNIDADE",
        "STATUS",
        "SUFIXO",
        "CARACTERES PRIMARIO",
        "CARACTERES SECUNDARIO",
    ]
    headers.insert(2, "GRUPO")
    if all_categories:
        headers.insert(7, "B.O.M.")
        headers.extend(
            [
                "FABRICAÇÃO",
                "UNIDADE DO TEMPO",
                "FORNECIMENTO (DIAS)",
                "TRANSPORTE (DIAS)",
                "RECEBIMENTO (DIAS)",
                "INSPEÇÃO RECEBIMENTO (DIAS)",
                "ESTOCAGEM (DIAS)",
                "EXPEDIÇÃO (DIAS)",
                "MONTAGEM DO KIT (DIAS)",
                "SETUP (DIAS)",
                "PRODUÇÃO (DIAS)",
                "LIBERAÇÃO (DIAS)",
                "PREÇO DE COMPRA PARAMETRIZADO",
                "PREÇO MÉDIO ATUALIZADO (ÚLTIMAS 10 ENTRADAS)",
                "ENTRADAS CONSIDERADAS NO PREÇO MÉDIO",
                "ÚLTIMA ENTRADA CONSIDERADA",
            ]
        )
        headers.extend(f"CAMPO TÉCNICO — {field['label']}" for field in technical_fields)
    else:
        headers.extend(excel_bancos.header_for_field(field["label"], field["scope"]) for field in fields)
    ws.append(headers)
    for row in rows:
        values = row.get("field_values") if isinstance(row.get("field_values"), dict) else {}
        parameter = parameters_by_registration.get(clean_text(row.get("id"))) or {}
        average = average_costs_by_sku.get(clean_text(row.get("sku")).upper()) or {}
        bom_value = row.get("possui_bom")
        row_values = [
            row.get("category_label"),
            row.get("sku"),
            f"{row.get('grupo_codigo') or ''} - {row.get('grupo_label') or ''}".strip(" -"),
            row.get("descricao_primaria"),
            row.get("descricao_secundaria"),
            row.get("unidade"),
            "ATIVO" if row.get("ativo", True) else "INATIVO",
            row.get("sufixo"),
            row.get("caracteres_primario"),
            row.get("caracteres_secundario"),
        ]
        if all_categories:
            row_values.insert(7, "SIM" if bom_value is True else "NÃO" if bom_value is False else "NÃO DEFINIDO")
            row_values.extend(
                [
                    parameter.get("origem_fabricacao") or "NÃO PARAMETRIZADO",
                    parameter.get("unidade_tempo") or "",
                    parameter.get("fornecimento_dias") or "",
                    parameter.get("transporte_dias") or "",
                    parameter.get("recebimento_dias") or "",
                    parameter.get("inspecao_recebimento_dias") or "",
                    parameter.get("estocagem_dias") or "",
                    parameter.get("expedicao_dias") or "",
                    parameter.get("montagem_kit_dias") or "",
                    parameter.get("setup_dias") or "",
                    parameter.get("producao_dias") or "",
                    parameter.get("liberacao_dias") or "",
                    parameter.get("preco_compra") if parameter.get("preco_compra") is not None else "",
                    average.get("preco_medio") if average.get("preco_medio") is not None else "",
                    average.get("entradas_consideradas") if average.get("entradas_consideradas") is not None else "",
                    average.get("ultima_entrada") or "",
                ]
            )
            for field in technical_fields:
                value = values.get(field["key"], "")
                row_values.append(" | ".join(map(str, value)) if isinstance(value, list) else value)
        else:
            row_values.extend(values.get(field["key"], "") for field in fields)
        ws.append(row_values)

    header_fill = PatternFill("solid", fgColor="E2E8F0")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    widths = {1: 24, 2: 14, 3: 22, 4: 48, 5: 72, 6: 14, 7: 16, 8: 14, 9: 18, 10: 18, 11: 22}
    for index in range(1, len(headers) + 1):
        ws.column_dimensions[ws.cell(1, index).column_letter].width = widths.get(index, 28 if all_categories else 28)
    if all_categories:
        header_index = {header: index for index, header in enumerate(headers, start=1)}
        for header in (
            "PREÇO DE COMPRA PARAMETRIZADO",
            "PREÇO MÉDIO ATUALIZADO (ÚLTIMAS 10 ENTRADAS)",
        ):
            column = header_index[header]
            for row_index in range(2, ws.max_row + 1):
                ws.cell(row_index, column).number_format = 'R$ #,##0.0000'
        for header in (
            "FORNECIMENTO (DIAS)",
            "TRANSPORTE (DIAS)",
            "RECEBIMENTO (DIAS)",
            "INSPEÇÃO RECEBIMENTO (DIAS)",
            "ESTOCAGEM (DIAS)",
            "EXPEDIÇÃO (DIAS)",
            "MONTAGEM DO KIT (DIAS)",
            "SETUP (DIAS)",
            "PRODUÇÃO (DIAS)",
            "LIBERAÇÃO (DIAS)",
        ):
            column = header_index[header]
            for row_index in range(2, ws.max_row + 1):
                ws.cell(row_index, column).number_format = '0.000'
    for row_cells in ws.iter_rows(min_row=2):
        for cell in row_cells:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    wb.save(output)
    wb.close()
    return output

