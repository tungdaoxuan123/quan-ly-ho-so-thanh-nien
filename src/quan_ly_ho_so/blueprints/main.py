"""Main dashboard, workbook management, downloads, and LAN CA certificate routes."""

from __future__ import annotations

import logging
import os
import secrets
from pathlib import Path

from flask import (
    Blueprint,
    abort,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    send_from_directory,
    url_for,
)
from werkzeug.utils import secure_filename

from quan_ly_ho_so.auth import auth_required, current_user
from quan_ly_ho_so.blueprints.helpers import (
    ca_session_state,
    page_links,
    pending_ca_report,
    valid_date,
)
from quan_ly_ho_so.config import (
    FILTER_DB_COLUMNS,
    HTTPS_DIR,
    MAX_RECORDS_PER_PAGE,
    QUARTER_CHOICES,
    SUPPORTED_SUFFIXES,
    UNSET_DIEN_FILTER,
    UNSET_QUARTER_FILTER,
    UPLOAD_DIR,
)
from quan_ly_ho_so.errors import WorkbookError
from quan_ly_ho_so.forms.enums import NvqsStatus
from quan_ly_ho_so.services.security import csrf_token, valid_csrf
from quan_ly_ho_so.state import state
from quan_ly_ho_so.utils.text import fold
from quan_ly_ho_so.workbook.cache import query_filter_options, query_records, signature_token
from quan_ly_ho_so.workbook.manager import native_workbook_dialog, refresh_state, set_workbook
from quan_ly_ho_so.workbook.writer import backup_workbook

bp = Blueprint("main", __name__)


@bp.get("/")
@auth_required
def index():
    refresh_state()
    user = current_user()
    if state["workbook"] is None:
        return render_template("index.html", loaded=False, error=state["error"], csrf=csrf_token(), current_user=user)
    if not user.get("can_read"):
        return render_template(
            "index.html",
            loaded=True,
            error=state["error"],
            workbook_name=state["workbook"].name,
            sheet_name=state["sheet"],
            record_count=state["record_count"],
            loaded_at=state["loaded_at"].strftime("%Y-%m-%d %H:%M:%S") if state["loaded_at"] else "",
            records=[],
            filtered_count=0,
            shown_start=0,
            shown_end=0,
            page=1,
            pages=1,
            pagination=None,
            query="",
            filters={},
            filters_active=False,
            options={},
            signature=signature_token(state["signature"]),
            csrf=csrf_token(),
            read_only=state["workbook"].suffix.lower() == ".xlsm",
            dien_options=NvqsStatus.options(),
            unset_dien=UNSET_DIEN_FILTER,
            unset_quarter=UNSET_QUARTER_FILTER,
            selection_scope="",
            quarter_choices=QUARTER_CHOICES,
            import_report=None,
            current_user=user,
        )
    query = request.args.get("q", "").strip()
    options = {key: query_filter_options(key) for key in FILTER_DB_COLUMNS}
    # Every option filter can carry several values; keep the canonical spelling of each and drop strangers.
    filters = {}
    for key, values in options.items():
        wanted = {fold(value) for value in request.args.getlist(key)}
        filters[key] = [value for value in values if fold(value) in wanted]
    filters["address"] = request.args.get("address", "").strip()
    for key in ("created_from", "created_to", "updated_from", "updated_to"):
        filters[key] = valid_date(request.args.get(key, ""))
    filters["deleted"] = "1" if request.args.get("deleted") == "1" else ""
    filters["dien"] = [
        code for code in dict.fromkeys(request.args.getlist("dien"))
        if code in NvqsStatus.__members__ or code == UNSET_DIEN_FILTER
    ]
    wanted_quarters = {fold(value) for value in request.args.getlist("quarter")}
    filters["quarter"] = [
        quarter for quarter in (UNSET_QUARTER_FILTER, *QUARTER_CHOICES) if fold(quarter) in wanted_quarters
    ]
    try:
        page = max(1, int(request.args.get("page", "1")))
    except ValueError:
        page = 1
    start = (page - 1) * MAX_RECORDS_PER_PAGE
    visible, filtered_count = query_records(query, filters, MAX_RECORDS_PER_PAGE, start)
    pages = max(1, (filtered_count + MAX_RECORDS_PER_PAGE - 1) // MAX_RECORDS_PER_PAGE)
    page = min(page, pages)
    corrected_start = (page - 1) * MAX_RECORDS_PER_PAGE
    if corrected_start != start:
        start = corrected_start
        visible, filtered_count = query_records(query, filters, MAX_RECORDS_PER_PAGE, start)
    params = {"q": query, **filters}
    return render_template(
        "index.html",
        loaded=True,
        error=state["error"],
        workbook_name=state["workbook"].name,
        sheet_name=state["sheet"],
        record_count=state["record_count"],
        loaded_at=state["loaded_at"].strftime("%Y-%m-%d %H:%M:%S") if state["loaded_at"] else "",
        records=visible,
        filtered_count=filtered_count,
        shown_start=start + 1 if visible else 0,
        shown_end=start + len(visible),
        page=page,
        pages=pages,
        pagination=page_links(page, pages, params),
        query=query,
        filters=filters,
        filters_active=any(filters.values()),
        options=options,
        signature=signature_token(state["signature"]),
        csrf=csrf_token(),
        read_only=state["workbook"].suffix.lower() == ".xlsm",
        dien_options=NvqsStatus.options(),
        unset_dien=UNSET_DIEN_FILTER,
        unset_quarter=UNSET_QUARTER_FILTER,
        selection_scope=f"{state['workbook']}:{state['sheet']}",
        quarter_choices=QUARTER_CHOICES,
        import_report=ca_session_state().pop("report", None) or pending_ca_report(),
        current_user=user,
    )


@bp.get("/api/status")
@auth_required
def api_status():
    refresh_state()
    return jsonify({
        "loaded": state["workbook"] is not None,
        "signature": signature_token(state["signature"]),
        "record_count": state["record_count"],
        "error": state["error"],
    })


@bp.get("/refresh")
@auth_required
def refresh():
    refresh_state(force=True)
    if state["error"]:
        flash(state["error"], "error")
    else:
        flash("Đã làm mới dữ liệu từ tệp Excel.", "success")
    return redirect(url_for("main.index"))


@bp.get("/choose")
@auth_required(role="admin")
def choose_workbook():
    selected = native_workbook_dialog()
    if selected is None:
        flash("Chưa chọn tệp Excel. Hãy dùng mục tải tệp lên nếu hộp chọn tệp không mở được.", "error")
        return redirect(url_for("main.index"))
    try:
        set_workbook(selected)
        flash(f"Đã tải tệp {selected.name}.", "success")
    except Exception as error:
        logging.exception("Could not select workbook: %s", error)
        flash(str(error), "error")
    return redirect(url_for("main.index"))


@bp.post("/load")
@auth_required(role="admin")
def load_uploaded_workbook():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("main.index"))
    upload = request.files.get("workbook")
    if upload is None or not upload.filename:
        flash("Hãy chọn tệp Excel trước.", "error")
        return redirect(url_for("main.index"))
    filename = secure_filename(upload.filename)
    if Path(filename).suffix.lower() not in SUPPORTED_SUFFIXES:
        flash("Hãy chọn tệp có đuôi .xlsx hoặc .xlsm.", "error")
        return redirect(url_for("main.index"))
    try:
        UPLOAD_DIR.mkdir(exist_ok=True)
        destination = UPLOAD_DIR / filename
        try:
            target = destination.open("xb")
        except FileExistsError:
            destination = UPLOAD_DIR / f"{Path(filename).stem}-{secrets.token_hex(8)}{Path(filename).suffix}"
            target = destination.open("xb")
        with target:
            upload.save(target)
        set_workbook(destination)
        flash(f"Đã tải bản sao tệp {filename}.", "success")
    except Exception as error:
        logging.exception("Could not load uploaded workbook: %s", error)
        flash(f"Không thể tải tệp Excel: {error}", "error")
    return redirect(url_for("main.index"))


@bp.post("/backup-excel")
@auth_required(role="admin")
def backup_excel():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Phiên làm việc đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("main.index"))
    workbook = state["workbook"]
    if workbook is None:
        flash("Hãy chọn tệp Excel trước khi sao lưu.", "error")
        return redirect(url_for("main.index"))
    try:
        backup = backup_workbook(workbook)
    except (OSError, WorkbookError) as error:
        flash(f"Không thể sao lưu tệp Excel: {error}", "error")
    else:
        flash(f"Đã sao lưu Excel: {backup.name}. Bản sao nằm cạnh tệp Excel đang dùng trên máy chủ.", "success")
    return redirect(url_for("main.index"))


@bp.get("/open-excel")
@auth_required
def open_excel():
    if state["workbook"] is None:
        return redirect(url_for("main.index"))
    try:
        os.startfile(str(state["workbook"]))
        flash("Đã mở tệp bằng Excel hoặc ứng dụng bảng tính mặc định.", "success")
    except OSError as error:
        flash(f"Không thể mở tệp Excel: {error}", "error")
    return redirect(url_for("main.index"))


@bp.get("/downloads/<path:filename>")
@auth_required(permission="read")
def download(filename):
    # Word files are "in" (print); anything else a person can download is an exported Excel/ZIP file.
    if Path(filename).suffix.lower() != ".docx" and not current_user().get("can_export"):
        flash("Bạn không có quyền xuất tệp Excel.", "error")
        return redirect(url_for("main.index"))
    output_dir = state.get("last_output_dir")
    if output_dir is None or not output_dir.is_dir():
        flash("Không tìm thấy thư mục chứa tệp Word đã tạo.", "error")
        return redirect(url_for("main.index"))
    return send_from_directory(output_dir, filename, as_attachment=True)


@bp.get("/chung-chi")
def https_ca_certificate():
    """The LAN CA certificate, so a phone can install it once and stop showing the HTTPS warning."""
    ca_path = HTTPS_DIR / "ca.pem"
    if not ca_path.is_file():
        abort(404)
    return send_file(ca_path, mimetype="application/x-x509-ca-cert", as_attachment=True, download_name="QuanLyHoSo-CA.crt")
