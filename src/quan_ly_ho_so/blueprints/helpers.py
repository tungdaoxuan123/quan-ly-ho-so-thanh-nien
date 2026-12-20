"""Shared route helpers, template renderers, pagination, and CA import session state."""

from __future__ import annotations

from datetime import datetime

from flask import render_template, session, url_for

from quan_ly_ho_so.auth import current_user
from quan_ly_ho_so.config import FORM_GROUPS, PREVIEW_FIELD_MAP, PREVIEW_SIBLING_HEADERS
from quan_ly_ho_so.forms.enums import NvqsStatus
from quan_ly_ho_so.forms.fields import field_definitions, form_values
from quan_ly_ho_so.services.approvals import (
    get_latest_request_by_cccd,
    get_pending_request_by_cccd,
    is_identity_critical,
)
from quan_ly_ho_so.services.audit import log_action
from quan_ly_ho_so.services.documents import list_documents
from quan_ly_ho_so.services.security import csrf_token
from quan_ly_ho_so.state import state
from quan_ly_ho_so.utils.text import fold
from quan_ly_ho_so.workbook.ca_import import plan_import
from quan_ly_ho_so.workbook.cache import (
    active_people,
    find_record,
    record_files,
    records_by_citizen_id,
    signature_token,
)


def valid_date(value):
    """Return `value` if it is a YYYY-MM-DD date (what <input type="date"> sends), else ""."""
    try:
        return datetime.strptime(value.strip(), "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        return ""


def audit(action, record=None, details=None):
    """Write one entry of the update history under whoever is signed in (guests have no account)."""
    username = (current_user() or {}).get("username", "khách")
    log_action(username, action, record["stt"] if record else "", record["name"] if record else "", details)


def owner_citizen_id(stt):
    """Resolve the record's CCCD, which is what app-owned data is filed under."""
    record = find_record(stt)
    return record["citizen_id"] if record else None


def ca_session_state(create=False):
    """Keep one browser session's CA preview/result away from other users."""
    key = csrf_token() if create else session.get("csrf_token")
    imports = state.setdefault("ca_imports", {})
    if create:
        return imports.setdefault(key, {})
    return imports.get(key, {})


def ca_preview_is_current(pending):
    return (
        pending.get("workbook") == str(state["workbook"])
        and pending.get("sheet") == state["sheet"]
        and pending.get("signature") == signature_token(state["signature"])
    )


def ca_report(pending, plan, preview=False):
    """What the import page shows, both as a preview before adding and as the result afterwards."""
    return {
        "preview": preview,
        "files": pending["files"],
        "read": len(pending["people"]),
        "errors": pending["errors"],
        "counts": {key: len(value) for key, value in plan.items()},
        "groups": [
            ("Sẽ được thêm mới vào Excel tổng" if preview else "Đã thêm mới vào Excel tổng", plan["add"]),
            ("Sẽ được cập nhật theo file CA (đã có trong Excel tổng)" if preview else "Đã cập nhật theo file CA", plan["update"]),
            ("Đã có trong Excel tổng, dữ liệu không khác — giữ nguyên", plan["existing"]),
            ("Không có số CCCD — bỏ qua, hãy bổ sung CCCD rồi nhập lại", plan["no_citizen_id"]),
            ("Trùng CCCD ngay trong các tệp vừa chọn — chỉ lấy dòng đầu", plan["repeated"]),
            ("Có thay đổi trong file CA nhưng không cập nhật — đã chọn chỉ thêm mới", plan.get("not_updated", [])),
        ],
    }


def pending_ca_report():
    pending = ca_session_state().get("pending")
    if pending is None:
        return None
    if not ca_preview_is_current(pending):
        return None
    report = ca_report(pending, plan_import(pending["people"], records_by_citizen_id()), preview=True)
    # People already in the workbook that none of the chosen files lists (matched by CCCD).
    listed = {person["citizen_id"] for person in pending["people"] if person["citizen_id"]}
    missing = [
        {**person, "file": "Excel tổng", "notes": [] if person["citizen_id"] else ["chưa có CCCD, không đối chiếu được"]}
        for person in active_people()
        if person["citizen_id"] not in listed
    ]
    report["groups"].append(("Có trong Excel tổng nhưng không có trong file CA", missing))
    report["counts"]["missing"] = len(missing)
    return report


def page_url(page_number, params):
    query = dict(params)
    query["page"] = page_number
    return url_for("main.index", **query)


def page_links(page, pages, params, around=2):
    """The record list's page bar: first, last and `around` pages either side of the current one, None for "…".

    Printing every number stops working at a few thousand records (7000 records are 140 pages). `fields` are the
    current search and filters, so "Đến trang" keeps them.
    """
    shown = sorted({1, pages, *range(max(1, page - around), min(pages, page + around) + 1)})
    links, previous = [], 0
    for number in shown:
        if number - previous == 2:  # a lone hidden page: show it rather than "…"
            links.append((previous + 1, page_url(previous + 1, params)))
        elif number - previous > 2:
            links.append(None)
        links.append((number, page_url(number, params)))
        previous = number
    fields = [(name, item) for name, value in params.items() for item in (value if isinstance(value, list) else [value]) if item]
    return {
        "links": links,
        "previous": page_url(page - 1, params) if page > 1 else "",
        "next": page_url(page + 1, params) if page < pages else "",
        "fields": fields,
    }


def render_form(title, record=None, values=None, errors=None, message=None, nvqs_type=None):
    definitions = field_definitions()
    errors = errors or []
    open_sections = {"Thông tin cá nhân"}
    for error in errors:
        folded_error = fold(error)
        for definition in definitions:
            if fold(definition["header"]) in folded_error:
                open_sections.add(definition["section"])
    grouped = []
    for section_name, _ in FORM_GROUPS:
        grouped.append({"name": section_name, "fields": [field for field in definitions if field["section"] == section_name]})
    owner_cccd = record["citizen_id"] if record else ""
    documents = record_files(state["workbook"], owner_cccd) if owner_cccd and state["workbook"] else []
    attachments = list_documents(owner_cccd) if owner_cccd else []
    return render_template(
        "records/form.html",
        documents=documents,
        attachments=attachments,
        open_documents=bool(documents or attachments),
        owner_citizen_id=owner_cccd,
        title=title,
        workbook_name=state["workbook"].name if state["workbook"] else "",
        sheet_name=state["sheet"] or "",
        sections=grouped,
        values=values if values is not None else form_values(record),
        errors=errors,
        open_sections=open_sections,
        message=message,
        original_stt=record["stt"] if record else "",
        signature=signature_token(state["signature"]),
        csrf=csrf_token(),
        read_only=not state["workbook"] or state["workbook"].suffix.lower() == ".xlsm",
        preview_url=url_for("records.preview_person", stt=record["stt"]) if record else url_for("records.new_person_preview"),
        nvqs_options=NvqsStatus.options(),
        nvqs_type=nvqs_type if nvqs_type is not None else ((record or {}).get("type") or ""),
    )


def render_preview(title, record=None, values=None, errors=None, message=None):
    values = values if values is not None else form_values(record)

    def field_for(header):
        column = state["headers"].get(header)
        if not column:
            return {"name": None, "value": ""}
        name = f"column_{column}"
        return {"name": name, "value": values.get(name, "")}

    doc = {key: field_for(header) for key, header in PREVIEW_FIELD_MAP}
    siblings = [field_for(header) for header in PREVIEW_SIBLING_HEADERS]
    mapped_headers = {header for _, header in PREVIEW_FIELD_MAP} | set(PREVIEW_SIBLING_HEADERS)
    definitions = field_definitions()
    extra_fields = [definition for definition in definitions if definition["header"] not in mapped_headers]
    return render_template(
        "records/preview.html",
        title=title,
        workbook_name=state["workbook"].name if state["workbook"] else "",
        sheet_name=state["sheet"] or "",
        stt_value=record["stt"] if record else "(tự động)",
        doc=doc,
        siblings=siblings,
        extra_fields=extra_fields,
        values=values,
        errors=errors or [],
        message=message,
        original_stt=record["stt"] if record else "",
        signature=signature_token(state["signature"]),
        csrf=csrf_token(),
        read_only=not state["workbook"] or state["workbook"].suffix.lower() == ".xlsm",
        form_url=url_for("records.edit_person", stt=record["stt"]) if record else url_for("records.new_person"),
    )


def render_guest_form(mode, cccd="", record=None, values=None, errors=None, pending_request=None, latest_request=None):
    """Render the guest lookup page in readonly or create mode."""
    definitions = field_definitions()
    for field in definitions:
        field["is_identity_critical"] = is_identity_critical(field["header"])

    grouped = []
    for section_name, _ in FORM_GROUPS:
        grouped.append({
            "name": section_name,
            "fields": [field for field in definitions if field["section"] == section_name],
        })
    cccd_column = state["headers"].get("Căn cước")
    cccd_field_name = f"column_{cccd_column}" if cccd_column else ""
    if values is None:
        if mode == "readonly" and record:
            values = form_values(record)
        elif mode == "create":
            values = form_values(None)
            if cccd_field_name:
                values[cccd_field_name] = cccd
        else:
            values = {}

    if record and cccd:
        if pending_request is None:
            pending_request = get_pending_request_by_cccd(cccd)
        if latest_request is None:
            latest_request = get_latest_request_by_cccd(cccd)

    return render_template(
        "guest/lookup.html",
        mode=mode,
        cccd=cccd,
        record=record,
        sections=grouped,
        values=values,
        errors=errors or [],
        signature=signature_token(state["signature"]),
        csrf=csrf_token(),
        cccd_field_name=cccd_field_name,
        pending_request=pending_request,
        latest_request=latest_request,
    )
