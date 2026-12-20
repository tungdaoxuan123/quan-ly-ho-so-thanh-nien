"""Administration, user management, approval queue, and audit log routes."""

from __future__ import annotations

import logging
import urllib.parse

from flask import Blueprint, flash, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash

from quan_ly_ho_so.auth import (
    DEFAULT_USER_PASSWORD,
    auth_required,
    create_user,
    current_user,
    delete_user,
    get_user_by_id,
    list_users,
    reset_user_password,
    update_user,
)
from quan_ly_ho_so.services.approvals import (
    approve_request,
    count_pending_requests,
    list_requests,
    reject_request,
)
from quan_ly_ho_so.services.audit import get_audit_logs, get_audit_performers
from quan_ly_ho_so.services.security import csrf_token, valid_csrf

bp = Blueprint("admin", __name__)


@bp.get("/admin")
@auth_required(role="admin")
def admin_dashboard():
    users = list_users()
    admin_user = next((u for u in users if u["role"] == "admin"), None)
    return render_template(
        "admin/dashboard.html",
        users=users,
        admin_user=admin_user,
        csrf=csrf_token(),
        current_user=current_user(),
    )


@bp.get("/admin/requests")
@bp.get("/admin/approvals")
@auth_required(permissions=["update"], require_all=False)
def admin_approvals_queue():
    status_filter = request.args.get("status", "pending").strip().lower()
    query = request.args.get("q", "").strip()
    try:
        page = max(1, int(request.args.get("page", 1)))
    except ValueError:
        page = 1
    limit = 20
    offset = (page - 1) * limit
    reqs, total_filtered = list_requests(status=status_filter, query=query, limit=limit, offset=offset)
    pending_count = count_pending_requests()
    _, total_all = list_requests(status="all", limit=1, offset=0)
    total_pages = max(1, (total_filtered + limit - 1) // limit)
    return render_template(
        "admin/approvals.html",
        requests=reqs,
        pending_count=pending_count,
        total_requests=total_all,
        total_filtered=total_filtered,
        current_status=status_filter,
        current_query=query,
        current_page=page,
        total_pages=total_pages,
        csrf=csrf_token(),
        current_user=current_user(),
    )


@bp.post("/admin/requests/<int:request_id>/review")
@auth_required(permissions=["update"], require_all=False)
def admin_review_request(request_id):
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("admin.admin_approvals_queue"))
    action = request.form.get("action", "").strip().lower()
    note = request.form.get("note", "").strip()
    return_status = request.form.get("return_status", "pending")
    return_q = request.form.get("return_q", "")
    user = current_user()
    reviewer = user.get("username", "admin")

    try:
        if action == "approve":
            approve_request(request_id, reviewer=reviewer, admin_note=note)
            flash(f"Đã PHÊ DUYỆT yêu cầu #{request_id} và đồng bộ thông tin hồ sơ thành công.", "success")
        elif action == "reject":
            reject_request(request_id, reviewer=reviewer, rejection_reason=note)
            flash(f"Đã TỪ CHỐI yêu cầu #{request_id}. Hồ sơ đã được tự động mở khóa.", "info")
        else:
            flash("Hành động xét duyệt không hợp lệ.", "error")
    except Exception as error:
        logging.exception("Error reviewing request %s: %s", request_id, error)
        flash(f"Lỗi khi xét duyệt yêu cầu #{request_id}: {error}", "error")

    return redirect(url_for("admin.admin_approvals_queue", status=return_status, q=return_q))


@bp.post("/admin/users/create")
@auth_required(role="admin")
def admin_create_user():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    username = request.form.get("username", "").strip()
    can_create = bool(request.form.get("can_create"))
    can_read = bool(request.form.get("can_read"))
    can_update = bool(request.form.get("can_update"))
    can_delete = bool(request.form.get("can_delete"))
    can_export = bool(request.form.get("can_export"))
    try:
        create_user(
            username,
            password=DEFAULT_USER_PASSWORD,
            can_create=can_create,
            can_read=can_read,
            can_update=can_update,
            can_delete=can_delete,
            can_export=can_export,
            must_change_password=True,
        )
        flash(f"Đã tạo người dùng '{username}' thành công (mật khẩu mặc định: '{DEFAULT_USER_PASSWORD}'). Người dùng sẽ phải tự cài mật khẩu mới khi đăng nhập lần đầu.", "success")
    except Exception as error:
        flash(f"Không thể tạo người dùng: {error}", "error")
    return redirect(url_for("admin.admin_dashboard"))


@bp.post("/admin/users/<int:user_id>/update")
@auth_required(role="admin")
def admin_update_user(user_id):
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    can_create = bool(request.form.get("can_create"))
    can_read = bool(request.form.get("can_read"))
    can_update = bool(request.form.get("can_update"))
    can_delete = bool(request.form.get("can_delete"))
    can_export = bool(request.form.get("can_export"))
    try:
        updated = update_user(
            user_id,
            password=None,
            can_create=can_create,
            can_read=can_read,
            can_update=can_update,
            can_delete=can_delete,
            can_export=can_export,
        )
        flash(f"Đã cập nhật quyền người dùng '{updated['username']}' thành công.", "success")
    except Exception as error:
        flash(f"Không thể cập nhật người dùng: {error}", "error")
    return redirect(url_for("admin.admin_dashboard"))


@bp.post("/admin/users/<int:user_id>/reset-password")
@auth_required(role="admin")
def admin_reset_user_password(user_id):
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    try:
        updated = reset_user_password(user_id)
        flash(f"Đã đặt lại mật khẩu cho người dùng '{updated['username']}' về mặc định ('{DEFAULT_USER_PASSWORD}'). Người dùng sẽ bắt buộc phải tự cài đặt mật khẩu mới khi đăng nhập.", "success")
    except Exception as error:
        flash(f"Không thể đặt lại mật khẩu: {error}", "error")
    return redirect(url_for("admin.admin_dashboard"))


@bp.post("/admin/users/<int:user_id>/delete")
@auth_required(role="admin")
def admin_delete_user(user_id):
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    try:
        delete_user(user_id)
        flash("Đã xóa người dùng thành công.", "success")
    except Exception as error:
        flash(f"Không thể xóa người dùng: {error}", "error")
    return redirect(url_for("admin.admin_dashboard"))


@bp.post("/admin/change-password")
@auth_required(role="admin")
def admin_change_password():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    current_user_obj = current_user()
    admin_record = get_user_by_id(current_user_obj["id"])
    current_pw = request.form.get("current_password", "")
    new_pw = request.form.get("new_password", "")
    confirm_pw = request.form.get("confirm_password", "")
    if not admin_record or not check_password_hash(admin_record["password_hash"], current_pw):
        flash("Mật khẩu hiện tại không chính xác.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    if len(new_pw) < 4:
        flash("Mật khẩu mới phải có ít nhất 4 ký tự.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    if new_pw == DEFAULT_USER_PASSWORD:
        flash("Mật khẩu mới không được trùng với mật khẩu mặc định (123456). Vui lòng chọn mật khẩu mới khác an toàn hơn.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    if new_pw != confirm_pw:
        flash("Mật khẩu mới và xác nhận mật khẩu không khớp nhau.", "error")
        return redirect(url_for("admin.admin_dashboard"))
    try:
        update_user(current_user_obj["id"], password=new_pw, must_change_password=False)
        session["must_change_password"] = False
        flash("Đã đổi mật khẩu Quản trị viên thành công.", "success")
    except Exception as error:
        flash(f"Không thể đổi mật khẩu: {error}", "error")
    return redirect(url_for("admin.admin_dashboard"))


@bp.get("/audit-log")
@bp.get("/admin/audit-log")
@auth_required(role="admin")
def admin_audit_log():
    try:
        page = max(1, int(request.args.get("page", "1")))
    except ValueError:
        page = 1

    q = (request.args.get("q") or request.args.get("search") or request.args.get("query") or "").strip()
    stt = (request.args.get("stt") or "").strip() or None
    username = (request.args.get("username") or request.args.get("user") or request.args.get("nguoi_thuc_hien") or "").strip() or None
    action = (request.args.get("action") or request.args.get("hanh_dong") or "").strip() or None
    date_from = (request.args.get("date_from") or request.args.get("from_date") or request.args.get("tu_ngay") or "").strip() or None
    date_to = (request.args.get("date_to") or request.args.get("to_date") or request.args.get("den_ngay") or "").strip() or None
    record_name = (request.args.get("record_name") or request.args.get("ho_ten") or request.args.get("name") or "").strip() or None

    per_page = 50
    entries, total = get_audit_logs(
        limit=per_page,
        offset=(page - 1) * per_page,
        stt=stt,
        username=username,
        action=action,
        date_from=date_from,
        date_to=date_to,
        query=q or None,
        record_name=record_name,
    )
    pages = max(1, (total + per_page - 1) // per_page)
    performers = get_audit_performers()

    has_filters = bool(q or stt or username or action or date_from or date_to or record_name)

    def audit_page_url(target_page: int) -> str:
        params = dict(request.args)
        params["page"] = str(target_page)
        cleaned = {k: v for k, v in params.items() if v}
        return f"{request.path}?{urllib.parse.urlencode(cleaned)}"

    if pages <= 9:
        page_range = list(range(1, pages + 1))
    else:
        raw_range = sorted({1, 2, pages - 1, pages, max(1, page - 1), page, min(pages, page + 1)})
        page_range = []
        prev = 0
        for p in raw_range:
            if prev and p - prev == 2:
                page_range.append(prev + 1)
            elif prev and p - prev > 2:
                page_range.append("...")
            page_range.append(p)
            prev = p

    return render_template(
        "admin/audit_log.html",
        entries=entries,
        total=total,
        page=page,
        pages=pages,
        page_range=page_range,
        per_page=per_page,
        stt=stt or "",
        q=q,
        username=username or "",
        action=action or "",
        date_from=date_from or "",
        date_to=date_to or "",
        record_name=record_name or "",
        performers=performers,
        has_filters=has_filters,
        audit_page_url=audit_page_url,
        reset_url=request.path,
        csrf=csrf_token(),
        current_user=current_user(),
    )
