import json
import os
import re
import tempfile
import urllib.error
import urllib.request
from collections import defaultdict
from datetime import datetime
from decimal import Decimal

import frappe
from frappe import _
from frappe.desk.query_report import run as run_query_report
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


OPENAI_RESPONSES_URL = "https://api.openai.com/v1/responses"
DEFAULT_MODEL = "gpt-5.6-terra"
DEFAULT_MATERIALITY_PERCENT = Decimal("10")
DEFAULT_MATERIALITY_AMOUNT = Decimal("1000")
MAX_AI_ROWS = 120

REPORT_CATALOG = [
    {"name": "Profit and Loss Statement", "area": "Financial Statements"},
    {"name": "Balance Sheet", "area": "Financial Statements"},
    {"name": "Cash Flow", "area": "Financial Statements"},
    {"name": "Trial Balance", "area": "General Ledger"},
    {"name": "General Ledger", "area": "General Ledger"},
    {"name": "Accounts Receivable", "area": "Receivables"},
    {"name": "Accounts Payable", "area": "Payables"},
    {"name": "Sales Register", "area": "Revenue"},
    {"name": "Purchase Register", "area": "Expenses"},
    {"name": "Stock Ledger", "area": "Inventory"},
    {"name": "Stock Balance", "area": "Inventory"},
]

EXTRACTS = [
    "gl_account_movement",
    "large_gl_entries",
    "journal_entries",
    "sales_invoice_exceptions",
    "purchase_invoice_exceptions",
    "payment_entries",
    "stock_value_movement",
    "negative_stock_or_value",
]


@frappe.whitelist()
def run_audit(payload):
    """Run a prompt-directed ERPNext audit and export a detailed Excel workbook."""
    data = _parse_payload(payload)
    _normalize_payload(data)
    _validate_payload(data)
    _assert_access()

    reports = _run_requested_reports(data)
    extracts = _run_investigation_extracts(data)
    ai_result = _get_ai_audit(data, reports, extracts)
    file_doc = _build_workbook(data, reports, extracts, ai_result)

    return {
        "file_url": file_doc.file_url,
        "file_name": file_doc.file_name,
        "summary": ai_result.get("executive_summary") or "Audit workbook generated.",
        "risk_score": ai_result.get("risk_score"),
        "findings": ai_result.get("findings", []),
        "files_to_review": ai_result.get("files_to_review", []),
    }


@frappe.whitelist()
def check_configuration():
    settings = _get_settings()
    return {
        "has_openai_key": bool(_get_openai_key()),
        "default_model": (settings.get("default_model") if settings else None) or DEFAULT_MODEL,
        "settings_doctype": "DagaarSoft Open AI Auditor Settings",
        "catalog_reports": [item["name"] for item in REPORT_CATALOG],
        "extracts": EXTRACTS,
    }


def _parse_payload(payload):
    if isinstance(payload, str):
        return json.loads(payload)
    return payload or {}


def _normalize_payload(data):
    report_names = data.get("report_names") or data.get("selected_reports") or []
    if isinstance(report_names, str):
        report_names = [item.strip() for item in report_names.splitlines() if item.strip()]
    if not report_names or data.get("audit_mode") == "Full Company Audit":
        report_names = [item["name"] for item in REPORT_CATALOG]
    data["report_names"] = report_names

    data["materiality_percent"] = _to_decimal(
        data.get("materiality_percent") or DEFAULT_MATERIALITY_PERCENT
    )
    data["materiality_amount"] = _to_decimal(
        data.get("materiality_amount") or DEFAULT_MATERIALITY_AMOUNT
    )
    data["max_rows_per_extract"] = int(data.get("max_rows_per_extract") or 200)


def _validate_payload(data):
    required = ["company", "period_a", "period_b", "prompt"]
    missing = [field for field in required if not data.get(field)]
    if missing:
        frappe.throw(_("Missing required fields: {0}").format(", ".join(missing)))

    for period_key in ("period_a", "period_b"):
        period = data.get(period_key) or {}
        if not period.get("from_date") or not period.get("to_date"):
            frappe.throw(_("Both from date and to date are required for {0}.").format(period_key))

    if not _get_openai_key():
        frappe.throw(
            _(
                "OpenAI API key is not configured. Add it in DagaarSoft Open AI Auditor Settings, "
                "or add openai_api_key to site_config.json, or set OPENAI_API_KEY in the bench environment."
            )
        )


def _assert_access():
    if frappe.session.user == "Guest":
        frappe.throw(_("Login required."), frappe.PermissionError)

    allowed_roles = {"System Manager", "Accounts Manager", "Accounts User", "Auditor"}
    user_roles = set(frappe.get_roles(frappe.session.user))
    if not allowed_roles.intersection(user_roles):
        frappe.throw(
            _("You need an Accounts, Auditor, or System Manager role to run audits."),
            frappe.PermissionError,
        )


def _run_requested_reports(data):
    reports = []
    for report_name in data["report_names"]:
        report = {
            "report_name": report_name,
            "area": _report_area(report_name),
            "status": "ok",
            "error": None,
            "period_a": None,
            "period_b": None,
            "comparison": [],
        }
        try:
            report["period_a"] = _run_report(report_name, data, "a")
            report["period_b"] = _run_report(report_name, data, "b")
            report["comparison"] = _compare_reports(
                report["period_a"]["rows"], report["period_b"]["rows"], data
            )
        except Exception as exc:
            report["status"] = "failed"
            report["error"] = str(exc)
        reports.append(report)
    return reports


def _report_area(report_name):
    for item in REPORT_CATALOG:
        if item["name"] == report_name:
            return item["area"]
    return "User Selected"


def _run_report(report_name, data, period_key):
    period = data[period_key]
    filters = _report_filters(report_name, data, period)
    try:
        result = run_query_report(
            report_name,
            filters=filters,
            ignore_prepared_report=True,
            are_default_filters=False,
        )
    except TypeError:
        result = run_query_report(report_name, filters=filters)

    columns = _normalize_columns(result.get("columns") or [])
    rows = _normalize_rows(result.get("result") or result.get("data") or [], columns)
    return {"filters": filters, "columns": columns, "rows": rows}


def _report_filters(report_name, data, period):
    filters = {
        "company": data["company"],
        "from_date": period["from_date"],
        "to_date": period["to_date"],
        "period_start_date": period["from_date"],
        "period_end_date": period["to_date"],
        "filter_based_on": "Date Range",
        "periodicity": data.get("periodicity") or "Monthly",
        "based_on": "Posting Date",
        "ageing_based_on": "Posting Date",
        "range1": 30,
        "range2": 60,
        "range3": 90,
        "range4": 120,
    }
    for optional in ("finance_book", "cost_center", "project", "warehouse"):
        if data.get(optional):
            filters[optional] = data[optional]
    if report_name in ("Stock Ledger", "Stock Balance") and data.get("item_code"):
        filters["item_code"] = data["item_code"]
    return filters


def _run_investigation_extracts(data):
    extract_map = {
        "gl_account_movement": _extract_gl_account_movement,
        "large_gl_entries": _extract_large_gl_entries,
        "journal_entries": _extract_journal_entries,
        "sales_invoice_exceptions": _extract_sales_invoice_exceptions,
        "purchase_invoice_exceptions": _extract_purchase_invoice_exceptions,
        "payment_entries": _extract_payment_entries,
        "stock_value_movement": _extract_stock_value_movement,
        "negative_stock_or_value": _extract_negative_stock_or_value,
    }
    extracts = []
    for name, handler in extract_map.items():
        extract = {"name": name, "status": "ok", "rows": [], "error": None}
        try:
            extract["rows"] = handler(data)
        except Exception as exc:
            extract["status"] = "failed"
            extract["error"] = str(exc)
        extracts.append(extract)
    return extracts


def _extract_gl_account_movement(data):
    if not _table_exists("GL Entry"):
        return []
    return _sql(
        """
        select
            account,
            account_currency,
            sum(case when posting_date between %(a_from)s and %(a_to)s then debit - credit else 0 end) as period_a_net,
            sum(case when posting_date between %(b_from)s and %(b_to)s then debit - credit else 0 end) as period_b_net,
            sum(case when posting_date between %(b_from)s and %(b_to)s then debit - credit else 0 end)
              - sum(case when posting_date between %(a_from)s and %(a_to)s then debit - credit else 0 end) as difference,
            count(*) as entry_count
        from `tabGL Entry`
        where company = %(company)s and is_cancelled = 0
          and posting_date between %(a_from)s and %(b_to)s
        group by account, account_currency
        order by abs(difference) desc
        limit %(limit)s
        """,
        data,
    )


def _extract_large_gl_entries(data):
    if not _table_exists("GL Entry"):
        return []
    return _sql(
        """
        select posting_date, voucher_type, voucher_no, account, party_type, party,
               debit, credit, debit - credit as net_amount, remarks
        from `tabGL Entry`
        where company = %(company)s and is_cancelled = 0
          and posting_date between %(b_from)s and %(b_to)s
          and abs(debit - credit) >= %(materiality_amount)s
        order by abs(debit - credit) desc
        limit %(limit)s
        """,
        data,
    )


def _extract_journal_entries(data):
    if not _table_exists("Journal Entry"):
        return []
    return _sql(
        """
        select name, posting_date, voucher_type, total_debit, total_credit,
               difference, user_remark, owner, modified_by
        from `tabJournal Entry`
        where company = %(company)s and docstatus = 1
          and posting_date between %(b_from)s and %(b_to)s
        order by greatest(total_debit, total_credit) desc
        limit %(limit)s
        """,
        data,
    )


def _extract_sales_invoice_exceptions(data):
    if not _table_exists("Sales Invoice"):
        return []
    return _sql(
        """
        select name, posting_date, customer, grand_total, outstanding_amount,
               rounded_total, status, owner, modified_by
        from `tabSales Invoice`
        where company = %(company)s and docstatus = 1
          and posting_date between %(b_from)s and %(b_to)s
          and (
            outstanding_amount <> 0
            or grand_total >= %(materiality_amount)s
            or status in ('Overdue', 'Unpaid', 'Return', 'Credit Note Issued')
          )
        order by abs(grand_total) desc
        limit %(limit)s
        """,
        data,
    )


def _extract_purchase_invoice_exceptions(data):
    if not _table_exists("Purchase Invoice"):
        return []
    return _sql(
        """
        select name, posting_date, supplier, grand_total, outstanding_amount,
               rounded_total, status, owner, modified_by
        from `tabPurchase Invoice`
        where company = %(company)s and docstatus = 1
          and posting_date between %(b_from)s and %(b_to)s
          and (
            outstanding_amount <> 0
            or grand_total >= %(materiality_amount)s
            or status in ('Overdue', 'Unpaid', 'Return', 'Debit Note Issued')
          )
        order by abs(grand_total) desc
        limit %(limit)s
        """,
        data,
    )


def _extract_payment_entries(data):
    if not _table_exists("Payment Entry"):
        return []
    return _sql(
        """
        select name, posting_date, payment_type, party_type, party,
               paid_amount, received_amount, unallocated_amount,
               reference_no, reference_date, owner
        from `tabPayment Entry`
        where company = %(company)s and docstatus = 1
          and posting_date between %(b_from)s and %(b_to)s
          and (
            unallocated_amount <> 0
            or paid_amount >= %(materiality_amount)s
            or received_amount >= %(materiality_amount)s
          )
        order by greatest(paid_amount, received_amount, abs(unallocated_amount)) desc
        limit %(limit)s
        """,
        data,
    )


def _extract_stock_value_movement(data):
    if not _table_exists("Stock Ledger Entry"):
        return []
    return _sql(
        """
        select item_code, warehouse,
               sum(case when posting_date between %(a_from)s and %(a_to)s then stock_value_difference else 0 end) as period_a_value_change,
               sum(case when posting_date between %(b_from)s and %(b_to)s then stock_value_difference else 0 end) as period_b_value_change,
               sum(case when posting_date between %(b_from)s and %(b_to)s then stock_value_difference else 0 end)
                - sum(case when posting_date between %(a_from)s and %(a_to)s then stock_value_difference else 0 end) as difference,
               count(*) as movement_count
        from `tabStock Ledger Entry`
        where company = %(company)s and is_cancelled = 0
          and posting_date between %(a_from)s and %(b_to)s
        group by item_code, warehouse
        order by abs(difference) desc
        limit %(limit)s
        """,
        data,
    )


def _extract_negative_stock_or_value(data):
    if not _table_exists("Stock Ledger Entry"):
        return []
    return _sql(
        """
        select posting_date, voucher_type, voucher_no, item_code, warehouse,
               actual_qty, qty_after_transaction, stock_value_difference, stock_value
        from `tabStock Ledger Entry`
        where company = %(company)s and is_cancelled = 0
          and posting_date between %(b_from)s and %(b_to)s
          and (qty_after_transaction < 0 or stock_value < 0 or abs(stock_value_difference) >= %(materiality_amount)s)
        order by abs(stock_value_difference) desc
        limit %(limit)s
        """,
        data,
    )


def _sql(query, data):
    params = {
        "company": data["company"],
        "a_from": data["period_a"]["from_date"],
        "a_to": data["period_a"]["to_date"],
        "b_from": data["period_b"]["from_date"],
        "b_to": data["period_b"]["to_date"],
        "materiality_amount": float(data["materiality_amount"]),
        "limit": data["max_rows_per_extract"],
    }
    return [_jsonable_dict(row) for row in frappe.db.sql(query, params, as_dict=True)]


def _table_exists(doctype):
    try:
        return bool(frappe.db.table_exists(doctype))
    except Exception:
        return bool(frappe.db.exists("DocType", doctype))


def _normalize_columns(columns):
    normalized = []
    for column in columns:
        if isinstance(column, str):
            fieldname = column.split(":")[0]
            label = fieldname.replace("_", " ").title()
        else:
            fieldname = column.get("fieldname") or column.get("label")
            label = column.get("label") or fieldname
        if fieldname:
            normalized.append({"fieldname": str(fieldname), "label": str(label or fieldname)})
    return normalized


def _normalize_rows(rows, columns):
    normalized = []
    fieldnames = [column["fieldname"] for column in columns]
    for row in rows:
        if isinstance(row, dict):
            clean = _jsonable_dict(row)
        elif isinstance(row, (list, tuple)):
            clean = {
                fieldnames[index] if index < len(fieldnames) else f"col_{index + 1}": _jsonable(value)
                for index, value in enumerate(row)
            }
        else:
            continue
        clean["_audit_key"] = _row_key(clean)
        normalized.append(clean)
    return normalized


def _row_key(row):
    for key in ("account", "account_name", "cost_center", "party", "customer", "supplier", "item_code", "warehouse", "name"):
        if row.get(key):
            return str(row[key])
    labels = [
        value.strip()
        for key, value in row.items()
        if not key.startswith("_") and isinstance(value, str) and value.strip()
    ]
    return " | ".join(labels[:2]) or "Unlabelled Row"


def _compare_reports(rows_a, rows_b, data):
    by_key = defaultdict(lambda: {"a": None, "b": None})
    for row in rows_a:
        by_key[row["_audit_key"]]["a"] = row
    for row in rows_b:
        by_key[row["_audit_key"]]["b"] = row

    comparisons = []
    for key, pair in sorted(by_key.items()):
        row_a = pair["a"] or {}
        row_b = pair["b"] or {}
        numeric_fields = sorted(set(_numeric_fields(row_a)) | set(_numeric_fields(row_b)))
        for field in numeric_fields:
            amount_a = _to_decimal(row_a.get(field))
            amount_b = _to_decimal(row_b.get(field))
            delta = amount_b - amount_a
            percent_change = _percent_change(amount_a, delta)
            material = abs(delta) > 0 and (
                abs(percent_change or Decimal("0")) >= data["materiality_percent"]
                or abs(delta) >= data["materiality_amount"]
            )
            comparisons.append(
                {
                    "row_key": key,
                    "field": field,
                    "period_a": float(amount_a),
                    "period_b": float(amount_b),
                    "difference": float(delta),
                    "percent_change": float(percent_change) if percent_change is not None else None,
                    "material": material,
                }
            )
    comparisons.sort(key=lambda item: abs(item["difference"]), reverse=True)
    return comparisons


def _numeric_fields(row):
    return [key for key, value in row.items() if not key.startswith("_") and _is_number(value)]


def _is_number(value):
    try:
        _to_decimal(value)
        return True
    except Exception:
        return False


def _to_decimal(value):
    if value in (None, ""):
        return Decimal("0")
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    if isinstance(value, str):
        cleaned = re.sub(r"[^0-9.\-]", "", value)
        if cleaned in ("", "-", ".", "-."):
            return Decimal("0")
        return Decimal(cleaned)
    return Decimal(str(value))


def _percent_change(base, delta):
    if base == 0:
        return None
    return (delta / abs(base)) * Decimal("100")


def _get_ai_audit(data, reports, extracts):
    system_prompt = (
        "You are DagaarSoft Open AI Auditor, a senior big-company ERPNext auditor. "
        "Use the user's long prompt as the audit program. Investigate the provided ERPNext "
        "financial reports, stock reports, ledger extracts, invoices, payments, and journal entries. "
        "Do not invent facts. Separate proven findings from hypotheses. Give precise report names, "
        "voucher types, accounts, parties, items, and files/records requiring review when evidence exists."
    )
    evidence_package = {
        "company": data["company"],
        "period_a": data["period_a"],
        "period_b": data["period_b"],
        "materiality_percent": float(data["materiality_percent"]),
        "materiality_amount": float(data["materiality_amount"]),
        "audit_prompt": data["prompt"],
        "report_results": [_ai_report_summary(report) for report in reports],
        "investigation_extracts": [_ai_extract_summary(extract) for extract in extracts],
    }
    schema = _ai_schema()
    request_payload = {
        "model": data.get("model") or DEFAULT_MODEL,
        "store": False,
        "input": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": json.dumps(evidence_package, default=str)},
        ],
        "text": {
            "format": {
                "type": "json_schema",
                "name": "dagaarsoft_big_company_audit",
                "strict": True,
                "schema": schema,
            }
        },
    }

    response = _openai_request(request_payload)
    output_text = response.get("output_text") or _extract_output_text(response)
    try:
        return json.loads(output_text)
    except Exception:
        return {
            "executive_summary": output_text or "OpenAI returned no parseable audit summary.",
            "risk_score": "Unknown",
            "findings": [],
            "files_to_review": [],
            "suggested_next_tests": ["Review workbook extracts manually."],
            "follow_up_questions": ["OpenAI result was not valid JSON."],
        }


def _ai_schema():
    finding = {
        "type": "object",
        "additionalProperties": False,
        "required": [
            "severity",
            "audit_area",
            "finding_title",
            "observation",
            "evidence",
            "possible_cause",
            "financial_impact",
            "recommended_action",
            "records_to_check",
        ],
        "properties": {
            "severity": {"type": "string", "enum": ["Critical", "High", "Medium", "Low"]},
            "audit_area": {"type": "string"},
            "finding_title": {"type": "string"},
            "observation": {"type": "string"},
            "evidence": {"type": "string"},
            "possible_cause": {"type": "string"},
            "financial_impact": {"type": "string"},
            "recommended_action": {"type": "string"},
            "records_to_check": {"type": "array", "items": {"type": "string"}},
        },
    }
    review_file = {
        "type": "object",
        "additionalProperties": False,
        "required": ["record_type", "record_name", "reason", "priority"],
        "properties": {
            "record_type": {"type": "string"},
            "record_name": {"type": "string"},
            "reason": {"type": "string"},
            "priority": {"type": "string", "enum": ["High", "Medium", "Low"]},
        },
    }
    return {
        "type": "object",
        "additionalProperties": False,
        "required": [
            "executive_summary",
            "risk_score",
            "findings",
            "files_to_review",
            "suggested_next_tests",
            "follow_up_questions",
        ],
        "properties": {
            "executive_summary": {"type": "string"},
            "risk_score": {"type": "string", "enum": ["Critical", "High", "Medium", "Low", "Unknown"]},
            "findings": {"type": "array", "items": finding},
            "files_to_review": {"type": "array", "items": review_file},
            "suggested_next_tests": {"type": "array", "items": {"type": "string"}},
            "follow_up_questions": {"type": "array", "items": {"type": "string"}},
        },
    }


def _ai_report_summary(report):
    material_rows = [row for row in report.get("comparison", []) if row.get("material")]
    return {
        "report_name": report["report_name"],
        "area": report.get("area"),
        "status": report.get("status"),
        "error": report.get("error"),
        "period_a_row_count": len((report.get("period_a") or {}).get("rows") or []),
        "period_b_row_count": len((report.get("period_b") or {}).get("rows") or []),
        "largest_movements": material_rows[:MAX_AI_ROWS],
    }


def _ai_extract_summary(extract):
    rows = extract.get("rows") or []
    return {
        "name": extract["name"],
        "status": extract.get("status"),
        "error": extract.get("error"),
        "row_count": len(rows),
        "sample_or_largest_rows": rows[:MAX_AI_ROWS],
    }


def _openai_request(payload):
    request = urllib.request.Request(
        OPENAI_RESPONSES_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {_get_openai_key()}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=180) as response:
            return json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        error_body = exc.read().decode("utf-8", errors="replace")
        frappe.throw(_("OpenAI request failed: {0}").format(error_body[:1200]))
    except Exception as exc:
        frappe.throw(_("OpenAI request failed: {0}").format(str(exc)))


def _extract_output_text(response):
    parts = []
    for item in response.get("output", []):
        for content in item.get("content", []):
            if content.get("type") in ("output_text", "text"):
                parts.append(content.get("text") or "")
    return "\n".join(part for part in parts if part)


def _get_openai_key():
    settings = _get_settings()
    if settings:
        try:
            password = settings.get_password("openai_api_key")
            if password:
                return password
        except Exception:
            pass
    return frappe.conf.get("openai_api_key") or os.environ.get("OPENAI_API_KEY")


def _get_settings():
    try:
        if frappe.db.exists("DocType", "DagaarSoft Open AI Auditor Settings"):
            return frappe.get_single("DagaarSoft Open AI Auditor Settings")
    except Exception:
        return None
    return None


def _build_workbook(data, reports, extracts, ai_result):
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Executive Audit"
    _write_summary_sheet(summary, data, ai_result)
    _write_findings_sheet(workbook.create_sheet("Findings"), ai_result)
    _write_review_sheet(workbook.create_sheet("Records To Review"), ai_result)
    _write_report_inventory(workbook.create_sheet("Report Inventory"), reports)

    for report in reports:
        safe_name = _sheet_safe_name(report["report_name"])
        if report.get("period_a"):
            _write_rows_sheet(
                workbook.create_sheet(_unique_sheet_name(workbook, f"{safe_name} A")),
                report["period_a"]["rows"],
                report["period_a"]["columns"],
            )
        if report.get("period_b"):
            _write_rows_sheet(
                workbook.create_sheet(_unique_sheet_name(workbook, f"{safe_name} B")),
                report["period_b"]["rows"],
                report["period_b"]["columns"],
            )
        _write_comparison_sheet(
            workbook.create_sheet(_unique_sheet_name(workbook, f"{safe_name} Diff")),
            report.get("comparison") or [],
        )

    for extract in extracts:
        _write_generic_sheet(
            workbook.create_sheet(_unique_sheet_name(workbook, extract["name"][:28])),
            extract.get("rows") or [{"status": extract.get("status"), "error": extract.get("error")}],
        )

    filename = _workbook_filename(data)
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        temp_path = tmp.name
    workbook.save(temp_path)
    with open(temp_path, "rb") as handle:
        content = handle.read()
    os.remove(temp_path)

    file_doc = frappe.get_doc(
        {"doctype": "File", "file_name": filename, "is_private": 1, "content": content}
    )
    file_doc.save(ignore_permissions=False)
    return file_doc


def _write_summary_sheet(sheet, data, ai_result):
    rows = [
        ["DagaarSoft Open AI Auditor"],
        ["Company", data["company"]],
        ["Period A", f"{data['period_a']['from_date']} to {data['period_a']['to_date']}"],
        ["Period B", f"{data['period_b']['from_date']} to {data['period_b']['to_date']}"],
        ["Risk Score", ai_result.get("risk_score")],
        ["Generated", datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC")],
        [],
        ["Executive Summary", ai_result.get("executive_summary", "")],
        [],
        ["Suggested Next Tests"],
    ]
    for row in rows:
        sheet.append(row)
    for test in ai_result.get("suggested_next_tests", []):
        sheet.append([test])
    sheet.append([])
    sheet.append(["Follow-up Questions"])
    for question in ai_result.get("follow_up_questions", []):
        sheet.append([question])
    _style_sheet(sheet)


def _write_findings_sheet(sheet, ai_result):
    headers = [
        "severity",
        "audit_area",
        "finding_title",
        "observation",
        "evidence",
        "possible_cause",
        "financial_impact",
        "recommended_action",
        "records_to_check",
    ]
    sheet.append(headers)
    for finding in ai_result.get("findings", []):
        sheet.append([_cell_value(finding.get(header)) for header in headers])
    _style_sheet(sheet)


def _write_review_sheet(sheet, ai_result):
    headers = ["priority", "record_type", "record_name", "reason"]
    sheet.append(headers)
    for item in ai_result.get("files_to_review", []):
        sheet.append([_cell_value(item.get(header)) for header in headers])
    _style_sheet(sheet)


def _write_report_inventory(sheet, reports):
    sheet.append(["report_name", "area", "status", "error", "period_a_rows", "period_b_rows", "diff_rows"])
    for report in reports:
        sheet.append(
            [
                report["report_name"],
                report.get("area"),
                report.get("status"),
                report.get("error"),
                len((report.get("period_a") or {}).get("rows") or []),
                len((report.get("period_b") or {}).get("rows") or []),
                len(report.get("comparison") or []),
            ]
        )
    _style_sheet(sheet)


def _write_rows_sheet(sheet, rows, columns):
    headers = [column["fieldname"] for column in columns] or sorted(
        {key for row in rows for key in row.keys() if not key.startswith("_")}
    )
    sheet.append(headers or ["No Data"])
    for row in rows:
        sheet.append([_cell_value(row.get(header)) for header in headers])
    _style_sheet(sheet)


def _write_comparison_sheet(sheet, comparison):
    headers = ["row_key", "field", "period_a", "period_b", "difference", "percent_change", "material"]
    sheet.append(headers)
    for row in comparison:
        sheet.append([_cell_value(row.get(header)) for header in headers])
    _style_sheet(sheet)


def _write_generic_sheet(sheet, rows):
    headers = sorted({key for row in rows for key in row.keys()})
    sheet.append(headers or ["No Data"])
    for row in rows:
        sheet.append([_cell_value(row.get(header)) for header in headers])
    _style_sheet(sheet)


def _style_sheet(sheet):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for column_cells in sheet.columns:
        column_letter = get_column_letter(column_cells[0].column)
        max_length = max(len(str(cell.value or "")) for cell in column_cells)
        sheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 56)
    sheet.freeze_panes = "A2"


def _unique_sheet_name(workbook, name):
    base = _sheet_safe_name(name)
    candidate = base[:31]
    index = 2
    while candidate in workbook.sheetnames:
        suffix = f" {index}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        index += 1
    return candidate


def _workbook_filename(data):
    stamp = datetime.utcnow().strftime("%Y%m%d_%H%M%S")
    company = re.sub(r"[^A-Za-z0-9]+", "_", data["company"]).strip("_")[:40]
    return f"dagaarsoft_open_ai_big_audit_{company}_{stamp}.xlsx"


def _sheet_safe_name(name):
    return re.sub(r"[\[\]\*:/\\?]", " ", str(name)).strip()[:31] or "Sheet"


def _jsonable_dict(row):
    return {key: _jsonable(value) for key, value in dict(row).items()}


def _jsonable(value):
    if isinstance(value, Decimal):
        return float(value)
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return value


def _cell_value(value):
    if isinstance(value, (dict, list, tuple)):
        return json.dumps(value, default=str)
    return value
