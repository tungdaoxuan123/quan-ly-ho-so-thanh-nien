"""Authentication and user profile routes."""

from __future__ import annotations

from flask import Blueprint, flash, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash

from quan_ly_ho_so.auth import (
    DEFAULT_USER_PASSWORD,
    auth_required,
    authenticate,
    current_user,
    get_user_by_id,
    login_user,
    logout_user,
    update_user,
)
from quan_ly_ho_so.services.security import client_ip, csrf_token, valid_csrf
from quan_ly_ho_so.services.throttle import TOO_MANY_ATTEMPTS, login_failures

bp = Blueprint("auth", __name__)


@bp.get("/login")
def login():
    if current_user():
        return redirect(url_for("main.index"))
    next_url = request.args.get("next", "")
    return render_template(
        "auth/login.html",
        csrf=csrf_token(),
        next_url=next_url,
        username="",
    )


@bp.post("/login")
def login_post():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử đăng nhập lại.", "error")
        return redirect(url_for("auth.login"))
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "")
    next_url = request.form.get("next", "")
    attempt_key = (client_ip(), username.lower())
    if login_failures.blocked(attempt_key):
        flash(TOO_MANY_ATTEMPTS, "error")
        return render_template("auth/login.html", csrf=csrf_token(), next_url=next_url, username=username), 429
    user = authenticate(username, password)
    if user is None:
        login_failures.record(attempt_key)
        flash("Tên đăng nhập hoặc mật khẩu không chính xác.", "error")
        return render_template(
            "auth/login.html",
            csrf=csrf_token(),
            next_url=next_url,
            username=username,
        )
    login_failures.clear(attempt_key)
    login_user(user)
    if user.get("must_change_password"):
        flash("Đây là lần đầu đăng nhập hoặc mật khẩu vừa được đặt lại. Vui lòng tự cài đặt mật khẩu mới.", "error")
        return redirect(url_for("auth.force_change_password"))
    flash(f"Đăng nhập thành công. Xin chào {user['username']}!", "success")
    if next_url and next_url.startswith("/") and not next_url.startswith("//"):
        return redirect(next_url)
    return redirect(url_for("main.index"))


@bp.route("/logout", methods=["GET", "POST"])
def logout():
    logout_user()
    flash("Đã đăng xuất khỏi hệ thống.", "success")
    return redirect(url_for("auth.login"))


@bp.get("/force-change-password")
@auth_required
def force_change_password():
    user = current_user()
    if not user or not user.get("must_change_password"):
        return redirect(url_for("main.index"))
    return render_template(
        "auth/force_change_password.html",
        csrf=csrf_token(),
        username=user["username"],
    )


@bp.post("/force-change-password")
@auth_required
def force_change_password_post():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("auth.force_change_password"))
    user = current_user()
    if not user:
        return redirect(url_for("auth.login"))
    new_pw = request.form.get("new_password", "").strip()
    confirm_pw = request.form.get("confirm_password", "").strip()
    if len(new_pw) < 4:
        flash("Mật khẩu mới phải có ít nhất 4 ký tự.", "error")
        return render_template("auth/force_change_password.html", csrf=csrf_token(), username=user["username"])
    if new_pw == DEFAULT_USER_PASSWORD:
        flash("Mật khẩu mới không được trùng với mật khẩu mặc định (123456). Vui lòng chọn mật khẩu mới khác an toàn hơn.", "error")
        return render_template("auth/force_change_password.html", csrf=csrf_token(), username=user["username"])
    if new_pw != confirm_pw:
        flash("Mật khẩu mới và xác nhận mật khẩu không khớp nhau.", "error")
        return render_template("auth/force_change_password.html", csrf=csrf_token(), username=user["username"])
    try:
        update_user(user["id"], password=new_pw, must_change_password=False)
        session["must_change_password"] = False
        flash("Cài đặt mật khẩu mới thành công! Bạn có thể bắt đầu sử dụng hệ thống.", "success")
        return redirect(url_for("main.index"))
    except Exception as error:
        flash(f"Không thể cập nhật mật khẩu: {error}", "error")
        return render_template("auth/force_change_password.html", csrf=csrf_token(), username=user["username"])


@bp.get("/profile")
@auth_required
def user_profile():
    user_info = current_user()
    user_db = get_user_by_id(user_info["id"])
    return render_template(
        "auth/profile.html",
        user=user_db or user_info,
        current_user=user_info,
        csrf=csrf_token(),
    )


@bp.post("/profile/change-password")
@auth_required
def profile_change_password():
    if not valid_csrf(request.form.get("csrf_token")):
        flash("Biểu mẫu đã hết hạn. Hãy thử lại.", "error")
        return redirect(url_for("auth.user_profile"))
    user_info = current_user()
    user_db = get_user_by_id(user_info["id"])
    current_pw = request.form.get("current_password", "")
    new_pw = request.form.get("new_password", "").strip()
    confirm_pw = request.form.get("confirm_password", "").strip()
    if not user_db or not check_password_hash(user_db["password_hash"], current_pw):
        flash("Mật khẩu hiện tại không chính xác.", "error")
        return redirect(url_for("auth.user_profile"))
    if len(new_pw) < 4:
        flash("Mật khẩu mới phải có ít nhất 4 ký tự.", "error")
        return redirect(url_for("auth.user_profile"))
    if new_pw == DEFAULT_USER_PASSWORD:
        flash("Mật khẩu mới không được trùng với mật khẩu mặc định (123456). Vui lòng chọn mật khẩu mới khác an toàn hơn.", "error")
        return redirect(url_for("auth.user_profile"))
    if new_pw != confirm_pw:
        flash("Mật khẩu mới và xác nhận mật khẩu không khớp nhau.", "error")
        return redirect(url_for("auth.user_profile"))
    try:
        update_user(user_info["id"], password=new_pw, must_change_password=False)
        session["must_change_password"] = False
        flash("Đổi mật khẩu thành công!", "success")
    except Exception as error:
        flash(f"Không thể đổi mật khẩu: {error}", "error")
    return redirect(url_for("auth.user_profile"))
