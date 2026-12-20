"""Public guest lookup, self-registration, and profile edit request routes."""

from __future__ import annotations

import logging

from flask import Blueprint, flash, redirect, render_template, request, url_for

from quan_ly_ho_so.blueprints.helpers import audit, render_guest_form
from quan_ly_ho_so.forms.fields import (
    CITIZEN_ID_ERROR,
    coerce_cell_value,
    field_definitions,
    form_values,
    valid_citizen_id,
    validate_form_values,
)
from quan_ly_ho_so.services.approvals import (
    IDENTITY_CRITICAL_HEADERS,
    create_profile_edit_request,
    has_pending_request,
)
from quan_ly_ho_so.services.audit import compute_changes
from quan_ly_ho_so.services.security import client_ip, csrf_token, valid_csrf
from quan_ly_ho_so.services.throttle import TOO_MANY_ATTEMPTS, guest_lookups, guest_saves
from quan_ly_ho_so.state import state
from quan_ly_ho_so.utils.text import display_value
from quan_ly_ho_so.workbook.cache import find_record_by_citizen_id
from quan_ly_ho_so.workbook.manager import refresh_state
from quan_ly_ho_so.workbook.writer import save_person

bp = Blueprint("guest", __name__)


@bp.get("/tra-cuu")
def guest_lookup():
    refresh_state()
    if state["workbook"] is None:
        return render_template(
            "guest/lookup.html",
            mode=None, cccd="", record=None, sections=[], values={}, errors=[],
            signature="", csrf=csrf_token(), cccd_field_name="",
        )
    return render_guest_form(mode=None, cccd="")


@bp.post("/tra-cuu")
def guest_lookup_post():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("guest.guest_lookup"))
    refresh_state()
    if state["workbook"] is None:
        flash("Hệ thống chưa sẵn sàng. Vui lòng liên hệ quản trị viên.", "error")
        return redirect(url_for("guest.guest_lookup"))
    cccd = request.form.get("cccd", "").strip()
    if not cccd:
        flash("Vui lòng nhập số CCCD.", "error")
        return redirect(url_for("guest.guest_lookup"))
    if not valid_citizen_id(cccd):
        flash(CITIZEN_ID_ERROR, "error")
        return redirect(url_for("guest.guest_lookup"))
    if guest_lookups.blocked(client_ip()):
        flash(TOO_MANY_ATTEMPTS, "error")
        return redirect(url_for("guest.guest_lookup"))
    guest_lookups.record(client_ip())
    record = find_record_by_citizen_id(cccd)
    if record:
        return render_guest_form(mode="readonly", cccd=cccd, record=record)
    return render_guest_form(mode="confirm", cccd=cccd)


@bp.post("/tra-cuu/them")
def guest_start_create():
    """The guest said yes to adding their own profile: show the form."""
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("guest.guest_lookup"))
    refresh_state()
    if state["workbook"] is None:
        flash("Hệ thống chưa sẵn sàng. Vui lòng liên hệ quản trị viên.", "error")
        return redirect(url_for("guest.guest_lookup"))
    cccd = request.form.get("cccd", "").strip()
    if not cccd:
        flash("Vui lòng nhập số CCCD.", "error")
        return redirect(url_for("guest.guest_lookup"))
    if not valid_citizen_id(cccd):
        flash(CITIZEN_ID_ERROR, "error")
        return redirect(url_for("guest.guest_lookup"))
    if guest_lookups.blocked(client_ip()):
        flash(TOO_MANY_ATTEMPTS, "error")
        return redirect(url_for("guest.guest_lookup"))
    guest_lookups.record(client_ip())
    record = find_record_by_citizen_id(cccd)
    if record:
        return render_guest_form(mode="readonly", cccd=cccd, record=record)
    return render_guest_form(mode="create", cccd=cccd)


@bp.post("/tra-cuu/save")
def guest_save():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("guest.guest_lookup"))
    refresh_state()
    if state["workbook"] is None:
        flash("Hệ thống chưa sẵn sàng. Vui lòng liên hệ quản trị viên.", "error")
        return redirect(url_for("guest.guest_lookup"))
    if state["workbook"].suffix.lower() == ".xlsm":
        flash("Hệ thống không hỗ trợ lưu hồ sơ vào tệp .xlsm.", "error")
        return redirect(url_for("guest.guest_lookup"))
    cccd = request.form.get("cccd", "").strip()
    if not cccd:
        flash("Thiếu số CCCD.", "error")
        return redirect(url_for("guest.guest_lookup"))
    if not valid_citizen_id(cccd):
        flash(CITIZEN_ID_ERROR, "error")
        return redirect(url_for("guest.guest_lookup"))
    if guest_saves.blocked(client_ip()):
        flash(TOO_MANY_ATTEMPTS, "error")
        return redirect(url_for("guest.guest_lookup"))
    existing = find_record_by_citizen_id(cccd)
    if existing:
        flash("Hồ sơ với số CCCD này đã tồn tại.", "error")
        return render_guest_form(mode="readonly", cccd=cccd, record=existing)
    definitions = field_definitions()
    values = {definition["name"]: request.form.get(definition["name"], "") for definition in definitions}
    for definition in definitions:
        if definition["header"] == "Căn cước":
            values[definition["name"]] = cccd
    values_by_column = {definition["column"]: values[definition["name"]] for definition in definitions}
    values_for_validation = {column: raw for column, raw in values_by_column.items()}
    values_for_validation["__original_stt"] = ""
    validation_errors = validate_form_values(values_for_validation)
    if validation_errors:
        return render_guest_form(mode="create", cccd=cccd, values=values, errors=validation_errors)
    headers_by_column = {definition["column"]: definition["header"] for definition in definitions}
    updates = {column: coerce_cell_value(headers_by_column[column], raw) for column, raw in values_by_column.items()}
    try:
        _, stt = save_person(
            state["workbook"], state["sheet"], updates, request.form.get("signature", ""),
        )
        refresh_state(force=True)
        guest_saves.record(client_ip())
        audit("create", find_record_by_citizen_id(cccd), {"reason": f"Khách tự nhập (CCCD {cccd})"})
        flash(f"Đã tạo hồ sơ thành công (STT {stt}). Cảm ơn bạn!", "success")
        new_record = find_record_by_citizen_id(cccd)
        if new_record:
            return render_guest_form(mode="readonly", cccd=cccd, record=new_record)
        return redirect(url_for("guest.guest_lookup"))
    except Exception as error:
        logging.exception("Guest could not save record: %s", error)
        return render_guest_form(mode="create", cccd=cccd, values=values, errors=[str(error)])


@bp.post("/tra-cuu/cap-nhat")
@bp.post("/tra-cuu/update")
def guest_update_request():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("guest.guest_lookup"))
    refresh_state()
    if state["workbook"] is None:
        flash("Hệ thống chưa sẵn sàng. Vui lòng liên hệ quản trị viên.", "error")
        return redirect(url_for("guest.guest_lookup"))
    cccd = request.form.get("cccd", "").strip()
    if not cccd:
        flash("Thiếu số CCCD.", "error")
        return redirect(url_for("guest.guest_lookup"))
    if not valid_citizen_id(cccd):
        flash(CITIZEN_ID_ERROR, "error")
        return redirect(url_for("guest.guest_lookup"))
    record = find_record_by_citizen_id(cccd)
    if not record:
        flash("Không tìm thấy hồ sơ thanh niên với số CCCD này.", "error")
        return redirect(url_for("guest.guest_lookup"))

    if has_pending_request(cccd):
        flash("Hồ sơ đang có một yêu cầu cập nhật chờ xét duyệt. Bạn tạm thời không thể gửi thêm yêu cầu mới.", "error")
        return render_guest_form(mode="readonly", cccd=cccd, record=record)

    definitions = field_definitions()
    labels_by_name = {definition["name"]: definition["header"] for definition in definitions}
    raw_values = {}
    for definition in definitions:
        name = definition["name"]
        header = definition["header"]
        if name in request.form:
            raw_values[name] = request.form[name]
        else:
            raw_values[name] = display_value(record["data"].get(header))

    for definition in definitions:
        header = definition["header"]
        if header in IDENTITY_CRITICAL_HEADERS:
            raw_values[definition["name"]] = display_value(record["data"].get(header))

    values_by_column = {definition["column"]: raw_values[definition["name"]] for definition in definitions}
    values_for_validation = {column: raw for column, raw in values_by_column.items()}
    values_for_validation["__original_stt"] = record["stt"]
    validation_errors = validate_form_values(values_for_validation)
    if validation_errors:
        return render_guest_form(mode="readonly", cccd=cccd, record=record, values=raw_values, errors=validation_errors)

    old_values = form_values(record)
    changes = compute_changes(old_values, raw_values, labels_by_name)
    changes = [c for c in changes if c["field"] not in IDENTITY_CRITICAL_HEADERS]

    if not changes:
        flash("Không có thông tin nào thay đổi để gửi yêu cầu cập nhật.", "error")
        return render_guest_form(mode="readonly", cccd=cccd, record=record, values=raw_values)

    try:
        name_header = "TÊN THƯỜNG DÙNG"
        record_name = record["data"].get(name_header, "") or record["name"]
        create_profile_edit_request(
            cccd=cccd,
            stt=str(record["stt"]),
            record_name=record_name,
            submitted_values={labels_by_name[name]: value for name, value in raw_values.items()},
            original_values={labels_by_name[name]: value for name, value in old_values.items()},
            changes=changes,
        )
        flash("Yêu cầu cập nhật thông tin đã được gửi thành công đến Quản trị viên để xét duyệt.", "success")
        return render_guest_form(mode="readonly", cccd=cccd, record=record)
    except Exception as error:
        logging.exception("Could not create profile edit request: %s", error)
        flash(f"Lỗi khi gửi yêu cầu cập nhật: {error}", "error")
        return render_guest_form(mode="readonly", cccd=cccd, record=record, values=raw_values)
