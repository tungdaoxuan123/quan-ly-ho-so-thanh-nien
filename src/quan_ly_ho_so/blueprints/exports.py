"""Word document generation and Excel list / Diện export routes."""

from __future__ import annotations

import logging
import zipfile

from flask import Blueprint, flash, redirect, request, url_for

from quan_ly_ho_so.auth import auth_required
from quan_ly_ho_so.blueprints.helpers import audit
from quan_ly_ho_so.config import (
    DEFAULT_OUTPUT_NAME,
    DIEN_TEMPLATE_DIR,
    LIST_TEMPLATE,
    MAX_EXPORT_RECORDS,
    TEMPLATE,
)
from quan_ly_ho_so.forms.enums import NvqsStatus
from quan_ly_ho_so.services.security import valid_csrf
from quan_ly_ho_so.state import state
from quan_ly_ho_so.word.export import build_document, cleanup_expired_docx, combine_booklet, unique_output_path
from quan_ly_ho_so.workbook.cache import find_record, query_records
from quan_ly_ho_so.workbook.dien_export import DIEN_TEMPLATES, build_dien_workbook
from quan_ly_ho_so.workbook.list_export import build_list_workbook
from quan_ly_ho_so.workbook.manager import refresh_state

bp = Blueprint("exports", __name__)


@bp.post("/generate/<stt>")
@auth_required(permission="read")
def generate(stt):
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    refresh_state()
    record = find_record(stt)
    if state["workbook"] is None or record is None:
        flash("Không tìm thấy hồ sơ. Hãy làm mới tệp Excel và thử lại.", "error")
        return redirect(url_for("main.index"))
    output_dir = state["workbook"].parent / DEFAULT_OUTPUT_NAME
    cleanup_expired_docx(output_dir)
    try:
        document, values = build_document(state["workbook"], state["sheet"], record["row"], TEMPLATE)
        booklet = combine_booklet([document], TEMPLATE)
        output_dir.mkdir(parents=True, exist_ok=True)
        output_name = f"{values['record_stt']} - {values['common_name']}" if values["record_stt"] else values["common_name"]
        output = unique_output_path(output_dir, output_name)
        booklet.save(output)
    except Exception as error:
        logging.exception("Could not generate document: %s", error)
        flash(f"Không thể tạo tệp Word: {error}", "error")
        return redirect(url_for("main.index"))
    state["last_output_dir"] = output_dir
    flash(f"Đã tạo tệp Word: {output.name}.", "success")
    return redirect(url_for("main.download", filename=output.name))


@bp.post("/generate/batch")
@auth_required(permission="read")
def generate_batch():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    refresh_state()
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    selected_stt = request.form.getlist("stt")
    if not selected_stt:
        flash("Hãy chọn ít nhất một hồ sơ để tạo Word hàng loạt.", "error")
        return redirect(url_for("main.index"))

    records = []
    missing = []
    for stt in selected_stt:
        record = find_record(stt)
        (records if record is not None else missing).append(record if record is not None else stt)
    if missing:
        flash(f"Không tìm thấy hồ sơ STT: {', '.join(missing)}. Hãy làm mới tệp Excel và thử lại.", "error")
        return redirect(url_for("main.index"))

    output_dir = state["workbook"].parent / DEFAULT_OUTPUT_NAME
    cleanup_expired_docx(output_dir)
    try:
        docs = [
            build_document(state["workbook"], state["sheet"], record["row"], TEMPLATE)[0] for record in records
        ]
        combined = combine_booklet(docs, TEMPLATE)
        output_dir.mkdir(parents=True, exist_ok=True)
        first_stt, last_stt = records[0]["stt"], records[-1]["stt"]
        label = f"{first_stt}-{last_stt}" if first_stt != last_stt else first_stt
        output_name = f"Lô hồ sơ {label} ({len(records)} người)"
        output = unique_output_path(output_dir, output_name)
        combined.save(output)
    except Exception as error:
        logging.exception("Could not generate batch document: %s", error)
        flash(f"Không thể tạo tệp Word hàng loạt: {error}", "error")
        return redirect(url_for("main.index"))
    state["last_output_dir"] = output_dir
    flash(f"Đã tạo tệp Word gộp cho {len(records)} hồ sơ: {output.name}.", "success")
    return redirect(url_for("main.download", filename=output.name))


@bp.post("/export/batch")
@auth_required(permission="export")
def export_batch_excel():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    refresh_state()
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    selected_stt = request.form.getlist("stt")
    if not selected_stt:
        flash("Hãy chọn ít nhất một hồ sơ để tạo Excel hàng loạt.", "error")
        return redirect(url_for("main.index"))
    if not LIST_TEMPLATE.is_file():
        flash(f"Không tìm thấy tệp mẫu {LIST_TEMPLATE.name} cạnh ứng dụng.", "error")
        return redirect(url_for("main.index"))

    records = []
    missing = []
    for stt in selected_stt:
        record = find_record(stt)
        (records if record is not None else missing).append(record if record is not None else stt)
    if missing:
        flash(f"Không tìm thấy hồ sơ STT: {', '.join(missing)}. Hãy làm mới tệp Excel và thử lại.", "error")
        return redirect(url_for("main.index"))

    output_dir = state["workbook"].parent / DEFAULT_OUTPUT_NAME
    try:
        listing = build_list_workbook(records, LIST_TEMPLATE)
        output_dir.mkdir(parents=True, exist_ok=True)
        first_stt, last_stt = records[0]["stt"], records[-1]["stt"]
        label = f"{first_stt}-{last_stt}" if first_stt != last_stt else first_stt
        output = unique_output_path(output_dir, f"Danh sách thanh niên {label} ({len(records)} người)", suffix=".xlsx")
        listing.save(output)
    except Exception as error:
        logging.exception("Could not export record list: %s", error)
        flash(f"Không thể tạo tệp Excel hàng loạt: {error}", "error")
        return redirect(url_for("main.index"))
    state["last_output_dir"] = output_dir
    audit("export", None, {"reason": f"Xuất Excel hàng loạt {len(records)} hồ sơ: {output.name}"})
    flash(f"Đã tạo tệp Excel danh sách cho {len(records)} hồ sơ: {output.name}.", "success")
    return redirect(url_for("main.download", filename=output.name))


@bp.post("/export/dien")
@auth_required(permission="export")
def export_by_dien():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy làm mới trang và thử lại.", "error")
        return redirect(url_for("main.index"))
    refresh_state()
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    chosen = [code for code in request.form.getlist("export_dien") if code in NvqsStatus.__members__]
    if not chosen:
        flash("Hãy chọn ít nhất một diện để xuất Excel.", "error")
        return redirect(url_for("main.index"))

    output_dir = state["workbook"].parent / DEFAULT_OUTPUT_NAME
    written, empty, missing_template = [], [], []
    try:
        output_dir.mkdir(parents=True, exist_ok=True)
        for code in chosen:
            label = NvqsStatus.value_for(code)
            template = DIEN_TEMPLATE_DIR / DIEN_TEMPLATES[code]
            if not template.is_file():
                missing_template.append(template.name)
                continue
            records, _ = query_records("", {"dien": [code]}, MAX_EXPORT_RECORDS, 0)
            if not records:
                empty.append(label)
                continue
            listing = build_dien_workbook(records, template)
            output = unique_output_path(output_dir, f"{label} ({len(records)} người)", suffix=".xlsx")
            listing.save(output)
            written.append(output)
    except Exception as error:
        logging.exception("Could not export by diện: %s", error)
        flash(f"Không thể tạo tệp Excel theo diện: {error}", "error")
        return redirect(url_for("main.index"))

    for name in missing_template:
        flash(f"Không tìm thấy tệp mẫu {name} trong thư mục resources/template.", "error")
    if empty:
        flash(f"Không có hồ sơ nào thuộc diện: {', '.join(empty)}.", "error")
    if not written:
        return redirect(url_for("main.index"))

    audit("export", None, {"reason": f"Xuất Excel theo diện: {', '.join(path.name for path in written)}"})
    state["last_output_dir"] = output_dir
    if len(written) == 1:
        flash(f"Đã tạo tệp Excel: {written[0].name}.", "success")
        return redirect(url_for("main.download", filename=written[0].name))

    bundle = unique_output_path(output_dir, f"Danh sách theo diện ({len(written)} tệp)", suffix=".zip")
    with zipfile.ZipFile(bundle, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in written:
            archive.write(path, path.name)
    flash(f"Đã tạo {len(written)} tệp Excel theo diện, tải về trong {bundle.name}.", "success")
    return redirect(url_for("main.download", filename=bundle.name))
