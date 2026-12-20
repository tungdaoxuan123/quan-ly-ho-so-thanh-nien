"""Record CRUD, file attachments, bulk updates, soft delete/restore, and CA import routes."""

from __future__ import annotations

import hashlib
import io
import logging
from pathlib import Path

from flask import Blueprint, Response, abort, flash, redirect, request, send_file, url_for

from quan_ly_ho_so.auth import auth_required, current_user
from quan_ly_ho_so.blueprints.helpers import (
    audit,
    ca_preview_is_current,
    ca_report,
    ca_session_state,
    owner_citizen_id,
    render_form,
    render_preview,
)
from quan_ly_ho_so.config import QUARTER_CHOICES
from quan_ly_ho_so.forms.enums import NvqsStatus
from quan_ly_ho_so.forms.fields import (
    coerce_cell_value,
    field_definitions,
    form_values,
    validate_form_values,
)
from quan_ly_ho_so.services import documents
from quan_ly_ho_so.services.attachments import AttachmentError, document_thumbnail, prepare_document
from quan_ly_ho_so.services.audit import compute_changes, log_action
from quan_ly_ho_so.services.security import valid_csrf
from quan_ly_ho_so.state import state
from quan_ly_ho_so.utils.text import format_field_value
from quan_ly_ho_so.workbook.ca_import import plan_import, read_ca_files
from quan_ly_ho_so.workbook.cache import (
    delete_record_file,
    find_record,
    move_record_owner,
    record_file_image,
    records_by_citizen_id,
    set_record_attribute,
    set_record_type,
    set_records_deleted,
    signature_token,
)
from quan_ly_ho_so.workbook.manager import refresh_state
from quan_ly_ho_so.workbook.writer import append_people, save_person

bp = Blueprint("records", __name__)


@bp.get("/person/new")
@auth_required(permission="create")
def new_person():
    refresh_state()
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    return render_form("Thêm hồ sơ")


@bp.get("/person/<stt>/edit")
@auth_required(permission="update")
def edit_person(stt):
    refresh_state()
    record = find_record(stt)
    if record is None:
        flash("Không tìm thấy hồ sơ. Hãy làm mới tệp Excel và thử lại.", "error")
        return redirect(url_for("main.index"))
    return render_form("Cập nhật hồ sơ", record=record)


@bp.get("/person/new/preview")
@auth_required(permission="create")
def new_person_preview():
    refresh_state()
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    return render_preview("Thêm hồ sơ")


@bp.get("/person/<stt>/preview")
@auth_required(permission="read")
def preview_person(stt):
    refresh_state()
    record = find_record(stt)
    if record is None:
        flash("Không tìm thấy hồ sơ. Hãy làm mới tệp Excel và thử lại.", "error")
        return redirect(url_for("main.index"))
    return render_preview("Xem trước hồ sơ", record=record)


@bp.post("/person/save")
@auth_required
def save_person_route():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy mở lại biểu mẫu.", "error")
        return redirect(url_for("main.index"))
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    user = current_user()
    definitions = field_definitions()
    values = {definition["name"]: request.form.get(definition["name"], "") for definition in definitions}
    original_stt = request.form.get("original_stt", "").strip() or None
    if original_stt and not user.get("can_update"):
        flash("Bạn không có quyền chỉnh sửa hồ sơ.", "error")
        return redirect(url_for("main.index"))
    if not original_stt and not user.get("can_create"):
        flash("Bạn không có quyền thêm mới hồ sơ.", "error")
        return redirect(url_for("main.index"))
    values_by_column = {definition["column"]: values[definition["name"]] for definition in definitions}
    values_for_validation = {column: raw for column, raw in values_by_column.items()}
    values_for_validation["__original_stt"] = original_stt or ""
    validation_errors = validate_form_values(values_for_validation)
    record = find_record(original_stt) if original_stt else None
    if original_stt and record is None:
        validation_errors.append("Hồ sơ đã thay đổi bên ngoài ứng dụng. Hãy làm mới và mở lại hồ sơ.")
    if state["workbook"].suffix.lower() == ".xlsm":
        validation_errors.append("Ứng dụng không hỗ trợ lưu biểu mẫu vào tệp .xlsm.")
    nvqs_type = request.form.get("nvqs_type")
    if nvqs_type and nvqs_type not in NvqsStatus.__members__:
        validation_errors.append("Diện nghĩa vụ quân sự không hợp lệ.")
    citizen_column = state["headers"].get("Căn cước")
    citizen_id = values_by_column.get(citizen_column, "").strip() if citizen_column else ""
    if nvqs_type and not citizen_id:
        validation_errors.append("Hãy nhập số CCCD trước khi chọn Diện, vì Diện được lưu theo số CCCD.")
    is_preview = request.form.get("view") == "preview"
    render_page = render_preview if is_preview else render_form
    status_argument = {} if is_preview else {"nvqs_type": nvqs_type or ""}
    if validation_errors:
        return render_page("Cập nhật hồ sơ" if original_stt else "Thêm hồ sơ", record=record, values=values, errors=validation_errors, **status_argument)

    headers_by_column = {definition["column"]: definition["header"] for definition in definitions}
    labels_by_name = {definition["name"]: definition["header"] for definition in definitions}
    formatted_values = {
        definition["name"]: format_field_value(definition["header"], values[definition["name"]])
        for definition in definitions
    }
    old_form_values = form_values(record) if record else {}
    updates = {column: coerce_cell_value(headers_by_column[column], raw) for column, raw in values_by_column.items()}
    try:
        _, stt = save_person(
            state["workbook"], state["sheet"], updates, request.form.get("signature", ""), original_stt=original_stt,
        )
        if record is not None:
            move_record_owner(state["workbook"], record["citizen_id"], citizen_id)
            documents.move_documents(record["citizen_id"], citizen_id)
        if nvqs_type is not None and citizen_id:
            set_record_type(state["workbook"], citizen_id, nvqs_type)
        username = user.get("username", "unknown")
        name_column = state["headers"].get("TÊN THƯỜNG DÙNG")
        record_name = formatted_values.get(f"column_{name_column}", "") if name_column else ""
        if original_stt:
            changes = compute_changes(old_form_values, formatted_values, labels_by_name)
            if changes:
                log_action(username, "update", str(stt), record_name, {"changes": changes})
        else:
            log_action(username, "create", str(stt), record_name, {"fields": {labels_by_name.get(k, k): v for k, v in formatted_values.items() if v}})
        refresh_state(force=True)
        flash(f"Đã lưu hồ sơ STT {stt}.", "success")
        return redirect(url_for("main.index"))
    except Exception as error:
        logging.exception("Could not save workbook: %s", error)
        return render_page("Cập nhật hồ sơ" if original_stt else "Thêm hồ sơ", record=record, values=values, errors=[str(error)], **status_argument)


@bp.post("/person/<stt>/files")
@auth_required(permission="update")
def upload_record_file(stt):
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    citizen_id = owner_citizen_id(stt)
    if citizen_id is None:
        flash("Không tìm thấy hồ sơ. Hãy làm mới tệp Excel và thử lại.", "error")
        return redirect(url_for("main.index"))
    if not citizen_id:
        flash("Hồ sơ chưa có số CCCD. Hãy nhập số CCCD và lưu hồ sơ trước khi thêm tài liệu.", "error")
        return redirect(url_for("records.edit_person", stt=stt))
    upload = request.files.get("document")
    if upload is None or not upload.filename:
        flash("Hãy chọn tệp tài liệu để tải lên.", "error")
        return redirect(url_for("records.edit_person", stt=stt))
    try:
        filename, data = prepare_document(upload.read(), Path(upload.filename).name)
        filename = documents.save_document(citizen_id, filename, data)
    except AttachmentError as error:
        flash(str(error), "error")
        return redirect(url_for("records.edit_person", stt=stt))
    except Exception as error:
        logging.exception("Could not store uploaded document: %s", error)
        flash(f"Không thể lưu tài liệu: {error}", "error")
        return redirect(url_for("records.edit_person", stt=stt))
    audit("update", find_record(stt), {"reason": f"Thêm tài liệu liên quan: {filename}"})
    flash(f"Đã thêm tài liệu {filename} vào hồ sơ liên quan.", "success")
    return redirect(url_for("records.edit_person", stt=stt))


@bp.get("/person/<stt>/documents/<name>")
@auth_required(permission="read")
def record_document_file(stt, name):
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    citizen_id = owner_citizen_id(stt)
    path = documents.document_path(citizen_id, name) if citizen_id else None
    if path is None:
        abort(404)
    if request.args.get("size") == "thumb":
        try:
            thumbnail = document_thumbnail(path)
        except AttachmentError as error:
            logging.warning("No thumbnail for %s: %s", path.name, error)
            abort(404)
        response = send_file(io.BytesIO(thumbnail), mimetype="image/jpeg", etag=hashlib.sha1(thumbnail).hexdigest())
    else:
        response = send_file(path, as_attachment=request.args.get("download") == "1", download_name=path.name)
    response.headers["Cache-Control"] = "private, no-cache"
    return response


@bp.post("/person/<stt>/documents/<name>/delete")
@auth_required(permission="update")
def remove_record_document(stt, name):
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    citizen_id = owner_citizen_id(stt)
    if citizen_id and documents.delete_document(citizen_id, name):
        audit("update", find_record(stt), {"reason": f"Xóa tài liệu liên quan: {name}"})
        flash("Đã xóa tài liệu khỏi hồ sơ liên quan.", "success")
    else:
        flash("Không tìm thấy tài liệu cần xóa.", "error")
    return redirect(url_for("records.edit_person", stt=stt))


@bp.get("/person/<stt>/files/<int:file_id>")
@auth_required(permission="read")
def record_file(stt, file_id):
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    citizen_id = owner_citizen_id(stt)
    data = record_file_image(state["workbook"], citizen_id, file_id, thumbnail=request.args.get("size") == "thumb") if citizen_id else None
    if data is None:
        abort(404)
    response = Response(data, mimetype="image/jpeg")
    response.set_etag(hashlib.sha1(data).hexdigest())
    response.headers["Cache-Control"] = "private, no-cache"
    return response.make_conditional(request)


@bp.post("/person/<stt>/files/<int:file_id>/delete")
@auth_required(permission="update")
def remove_record_file(stt, file_id):
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    citizen_id = owner_citizen_id(stt)
    if citizen_id and delete_record_file(state["workbook"], citizen_id, file_id):
        flash("Đã xóa một trang tài liệu khỏi hồ sơ liên quan.", "success")
    else:
        flash("Không tìm thấy trang tài liệu cần xóa.", "error")
    return redirect(url_for("records.edit_person", stt=stt))


def apply_to_selection(field, value, label, shown_value):
    """Set one manager-chosen field on every ticked record, filed under each owner's CCCD."""
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    refresh_state()
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    selected_stt = request.form.getlist("stt")
    if not selected_stt:
        flash("Hãy chọn ít nhất một hồ sơ để sửa hàng loạt.", "error")
        return redirect(url_for("main.index"))

    changed, missing, without_citizen_id = 0, [], []
    for stt in selected_stt:
        record = find_record(stt)
        if record is None:
            missing.append(stt)
        elif not record["citizen_id"]:
            without_citizen_id.append(stt)
        else:
            previous = record["type" if field == "type" else field]
            set_record_attribute(state["workbook"], record["citizen_id"], field, value)
            audit("update", record, {"changes": [{"field": label, "from": previous or "", "to": shown_value or ""}]})
            changed += 1
    if changed:
        refresh_state(force=True)
        if shown_value:
            flash(f"Đã đặt {label} \"{shown_value}\" cho {changed} hồ sơ.", "success")
        else:
            flash(f"Đã xóa {label} của {changed} hồ sơ.", "success")
    if without_citizen_id:
        flash(
            f"Bỏ qua hồ sơ STT {', '.join(without_citizen_id)} vì chưa có số CCCD — {label} được lưu theo số CCCD.",
            "error",
        )
    if missing:
        flash(f"Không tìm thấy hồ sơ STT: {', '.join(missing)}. Hãy làm mới tệp Excel và thử lại.", "error")
    return redirect(url_for("main.index"))


@bp.post("/bulk/dien")
@auth_required(permission="update")
def bulk_update_dien():
    value = request.form.get("bulk_dien", "").strip()
    if value and value not in NvqsStatus.__members__:
        flash("Diện nghĩa vụ quân sự không hợp lệ.", "error")
        return redirect(url_for("main.index"))
    return apply_to_selection("type", value, "Diện", NvqsStatus.value_for(value))


@bp.post("/bulk/khu-pho")
@auth_required(permission="update")
def bulk_update_quarter():
    value = request.form.get("bulk_quarter", "").strip()
    if value and value not in QUARTER_CHOICES:
        flash("Khu phố không hợp lệ.", "error")
        return redirect(url_for("main.index"))
    return apply_to_selection("quarter", value, "Khu phố", value)


@bp.post("/import/ca")
@auth_required(permission="create")
def import_ca_lists():
    """Read the Ministry's khu phố lists and show who would be added; nothing is written yet."""
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    refresh_state()
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    uploads = [upload for upload in request.files.getlist("ca_files") if upload.filename]
    if not uploads:
        flash("Hãy chọn ít nhất một tệp Excel của bộ CA.", "error")
        return redirect(url_for("main.index"))
    try:
        people, file_errors = read_ca_files([(Path(upload.filename).name, upload.read()) for upload in uploads])
    except Exception as error:
        logging.exception("Could not read CA lists: %s", error)
        flash(f"Không thể đọc file CA: {error}", "error")
        return redirect(url_for("main.index"))
    ca_session_state(create=True)["pending"] = {
        "files": len(uploads), "people": people, "errors": file_errors,
        "workbook": str(state["workbook"]), "sheet": state["sheet"],
        "signature": signature_token(state["signature"]),
    }
    return redirect(url_for("main.index"))


@bp.post("/import/ca/confirm")
@auth_required(permission="create")
def import_ca_confirm():
    """Add the people from the previewed CA lists that the workbook still does not have."""
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    refresh_state()
    pending = ca_session_state().get("pending")
    if state["workbook"] is None or pending is None:
        flash("Không có file CA nào đang chờ thêm. Hãy chọn lại tệp.", "error")
        return redirect(url_for("main.index"))
    if not ca_preview_is_current(pending):
        ca_session_state().pop("pending", None)
        flash("Tệp Excel hoặc dữ liệu đã thay đổi từ lúc xem trước. Hãy chọn lại file CA.", "error")
        return redirect(url_for("main.index"))
    try:
        plan = plan_import(pending["people"], records_by_citizen_id())
        if request.form.get("only_add"):
            plan["not_updated"], plan["update"] = plan["update"], []
        if plan["update"] and not current_user().get("can_update"):
            flash("Bạn không có quyền chỉnh sửa hồ sơ đã có. Hãy chọn chỉ thêm mới hoặc liên hệ Quản trị viên.", "error")
            return redirect(url_for("main.index"))
        if plan["add"] or plan["update"]:
            updates = [
                (person["row"], person["citizen_id"], {c["header"]: c["value"] for c in person["changes"] if c["header"]})
                for person in plan["update"]
            ]
            stts = append_people(
                state["workbook"], state["sheet"], [person["values"] for person in plan["add"]],
                signature_token(state["signature"]), updates,
            )
            for person in plan["update"]:
                audit(
                    "update", {"stt": person["stt"], "name": person["name"]},
                    {"changes": [{"field": c["field"], "from": c["old"], "to": c["new"]} for c in person["changes"]],
                     "reason": f"Cập nhật từ file CA ({person['file']})"},
                )
                for change in person["changes"]:
                    if not change["header"]:
                        set_record_attribute(state["workbook"], person["citizen_id"], "quarter", change["value"])
            for person, stt in zip(plan["add"], stts):
                person["stt"] = stt
                audit("create", {"stt": stt, "name": person["values"]["TÊN THƯỜNG DÙNG"]}, {"reason": f"Nhập từ file CA ({person['file']})"})
                if person["quarter"]:
                    set_record_attribute(state["workbook"], person["citizen_id"], "quarter", person["quarter"])
            refresh_state(force=True)
    except Exception as error:
        logging.exception("Could not import CA lists: %s", error)
        flash(f"Không thể thêm người từ file CA: {error}", "error")
        return redirect(url_for("main.index"))
    ca_session_state().pop("pending", None)
    ca_session_state(create=True)["report"] = ca_report(pending, plan)
    return redirect(url_for("main.index"))


@bp.post("/import/ca/cancel")
@auth_required(permission="create")
def import_ca_cancel():
    if valid_csrf(request.form.get("csrf_token")):
        ca_session_state().pop("pending", None)
    return redirect(url_for("main.index"))


def change_deleted_flag(deleted):
    """Soft-delete or restore every ticked record, filed under each owner's CCCD."""
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    refresh_state()
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    selected_stt = request.form.getlist("stt")
    if not selected_stt:
        flash("Hãy chọn ít nhất một hồ sơ.", "error")
        return redirect(url_for("main.index"))

    citizen_ids, missing, without_citizen_id, records = [], [], [], []
    for stt in selected_stt:
        record = find_record(stt)
        if record is None:
            missing.append(stt)
        elif not record["citizen_id"]:
            without_citizen_id.append(stt)
        else:
            citizen_ids.append(record["citizen_id"])
            records.append(record)
    if citizen_ids:
        set_records_deleted(state["workbook"], citizen_ids, deleted)
        for record in records:
            audit("delete" if deleted else "restore", record, {"reason": "Xóa mềm" if deleted else "Khôi phục"})
        refresh_state(force=True)
        action = "Đã xóa" if deleted else "Đã khôi phục"
        flash(f"{action} {len(citizen_ids)} hồ sơ." + (" Hồ sơ vẫn còn trong tệp Excel và có thể khôi phục." if deleted else ""), "success")
    if without_citizen_id:
        flash(f"Bỏ qua hồ sơ STT {', '.join(without_citizen_id)} vì chưa có số CCCD — trạng thái xóa được lưu theo số CCCD.", "error")
    if missing:
        flash(f"Không tìm thấy hồ sơ STT: {', '.join(missing)}. Hãy làm mới tệp Excel và thử lại.", "error")
    return redirect(url_for("main.index"))


@bp.post("/bulk/delete")
@auth_required(permission="delete")
def bulk_delete():
    return change_deleted_flag(True)


@bp.post("/bulk/restore")
@auth_required(permission="delete")
def bulk_restore():
    return change_deleted_flag(False)
