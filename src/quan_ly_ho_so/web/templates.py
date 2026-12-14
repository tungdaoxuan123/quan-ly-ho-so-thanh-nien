"""HTML page templates and the renderers that feed them from workbook state."""

from flask import render_template_string, url_for

from quan_ly_ho_so.config import FORM_GROUPS, PREVIEW_FIELD_MAP, PREVIEW_SIBLING_HEADERS
from quan_ly_ho_so.forms.enums import NvqsStatus
from quan_ly_ho_so.forms.fields import field_definitions, form_values
from quan_ly_ho_so.security import csrf_token
from quan_ly_ho_so.state import state
from quan_ly_ho_so.utils.text import fold
from quan_ly_ho_so.documents import list_documents
from quan_ly_ho_so.web.auth_templates import (
    ADMIN_PAGE,
    FORCE_CHANGE_PASSWORD_PAGE,
    LOGIN_PAGE,
    PROFILE_PAGE,
)
from quan_ly_ho_so.workbook.cache import record_files, signature_token

BASE_CSS = r"""
    :root { color-scheme: light; --bg: #f3f5f9; --surface: #fff; --border: #dde3ec; --border-strong: #c3ccda; --text: #1a2438; --muted: #64718a; --primary: #1d4f91; --primary-hover: #173f75; --primary-soft: #e7eef8; --ok: #1f5c33; --ok-bg: #e8f5ec; --err: #9a2b2b; --err-bg: #fdeceb; --shadow: 0 1px 2px rgba(20,32,56,.06), 0 4px 14px rgba(20,32,56,.05); font-family: Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; color: var(--text); background: var(--bg); }
    *, *::before, *::after { box-sizing: border-box; }
    body { margin: 0; font-size: 15px; line-height: 1.5; background: var(--bg); }
    h1, h2, h3 { color: #12213d; letter-spacing: -.01em; } h1 { font-size: 22px; margin: 0 0 4px; } h2 { font-size: 17px; margin: 0 0 6px; }
    .topbar { background: #12294b; } .topbar-inner { max-width: 1240px; margin: 0 auto; padding: 14px 28px; display: flex; align-items: center; gap: 14px; }
    .brand-mark { width: 38px; height: 38px; border-radius: 10px; background: rgba(255,255,255,.14); color: #fff; display: grid; place-items: center; font-weight: 700; font-size: 14px; letter-spacing: .04em; }
    .topbar h1 { color: #fff; font-size: 17px; margin: 0; } .topbar-sub { font-size: 12.5px; color: #b9c7de; }
    .user-nav { margin-left: auto; display: flex; gap: 8px; align-items: center; flex-wrap: wrap; color: #dbe5f5; font-size: 13.5px; } .user-nav a { color: #fff; text-decoration: none; border: 1px solid rgba(255,255,255,.35); border-radius: 8px; padding: 5px 10px; } .user-nav a:hover { background: rgba(255,255,255,.14); }
    .container { max-width: 1240px; margin: 0 auto; padding: 24px 28px 48px; }
    .muted, .status { color: var(--muted); } .status { font-size: 14px; } .required { color: #b3261e; }
    label { display: flex; flex-direction: column; gap: 6px; font-weight: 600; font-size: 13.5px; color: #2b3852; }
    input, select, textarea { font: inherit; font-weight: 400; color: var(--text); background: #fff; border: 1px solid var(--border-strong); border-radius: 8px; padding: 9px 11px; width: 100%; transition: border-color .15s, box-shadow .15s; }
    input::placeholder, textarea::placeholder { color: #93a0b5; }
    input:focus, select:focus, textarea:focus { outline: none; border-color: var(--primary); box-shadow: 0 0 0 3px rgba(29,79,145,.18); }
    input[readonly], textarea[readonly] { background: #f3f5f9; }
    input[type=checkbox] { width: 16px; height: 16px; padding: 0; accent-color: var(--primary); cursor: pointer; }
    button, .button { font: inherit; font-weight: 600; font-size: 14px; display: inline-flex; align-items: center; justify-content: center; gap: 6px; background: var(--primary); color: #fff; border: 1px solid var(--primary); border-radius: 8px; padding: 9px 15px; cursor: pointer; text-decoration: none; white-space: nowrap; transition: background .15s, border-color .15s; }
    button:hover, .button:hover { background: var(--primary-hover); border-color: var(--primary-hover); }
    button.secondary, .button.secondary { background: #fff; color: var(--primary); border-color: var(--border-strong); }
    button.secondary:hover, .button.secondary:hover { background: var(--primary-soft); border-color: var(--primary); }
    button:focus-visible, .button:focus-visible, summary:focus-visible { outline: none; box-shadow: 0 0 0 3px rgba(29,79,145,.3); }
    button:disabled { opacity: .55; cursor: not-allowed; }
    .card, form.panel { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 20px; margin: 16px 0; box-shadow: var(--shadow); }
    .actions { display: flex; gap: 10px; flex-wrap: wrap; align-items: center; }
    .notice { padding: 12px 16px; border-radius: 8px; background: var(--ok-bg); color: var(--ok); border: 1px solid rgba(31,92,51,.2); margin: 0 0 14px; }
    .notice.error { background: var(--err-bg); color: var(--err); border-color: rgba(154,43,43,.2); }
    summary { cursor: pointer; }
    @media (max-width: 700px) { .topbar-inner, .container { padding-left: 16px; padding-right: 16px; } }
"""

PAGE = r"""
<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Quản lý hồ sơ thanh niên</title>
  <style>
/*BASE_CSS*/
    .summary { display: flex; gap: 16px; flex-wrap: wrap; align-items: center; justify-content: space-between; margin-top: 0; }
    .file-name { font-size: 17px; font-weight: 700; color: #12213d; margin-bottom: 6px; } .meta { display: flex; gap: 8px; flex-wrap: wrap; }
    .chip { background: var(--primary-soft); color: #23446f; border-radius: 999px; padding: 3px 11px; font-size: 12.5px; font-weight: 600; }
    .search-row, .filter-grid { display: grid; gap: 12px; } .search-row { grid-template-columns: minmax(260px, 1fr) auto auto; align-items: end; margin-top: 10px; } .filter-grid { grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); margin: 14px 0; }
    label.inline-check { flex-direction: row; align-items: center; gap: 8px; align-self: end; padding-bottom: 9px; } label.inline-check input { width: auto; margin: 0; }
    .multi-filter { display: flex; flex-direction: column; gap: 6px; font-weight: 600; font-size: 13.5px; color: #2b3852; position: relative; }
    .multi-menu { position: relative; } .multi-summary { list-style: none; cursor: pointer; user-select: none; font-weight: 400; color: var(--text); background: #fff; border: 1px solid var(--border-strong); border-radius: 8px; padding: 9px 32px 9px 11px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; position: relative; }
    .multi-summary::-webkit-details-marker { display: none; }
    .multi-summary::after { content: ""; position: absolute; right: 13px; top: 50%; width: 6px; height: 6px; border-right: 2px solid currentColor; border-bottom: 2px solid currentColor; transform: translateY(-70%) rotate(45deg); }
    .multi-menu[open] > .multi-summary { border-color: var(--primary); box-shadow: 0 0 0 3px rgba(29,79,145,.18); }
    .multi-list { position: absolute; left: 0; min-width: 100%; width: max-content; max-width: 320px; top: calc(100% + 4px); z-index: 20; max-height: 260px; overflow-y: auto; background: #fff; border: 1px solid var(--border); border-radius: 9px; box-shadow: var(--shadow); padding: 4px; }
    .multi-list label.multi-item { flex-direction: row; align-items: center; gap: 8px; padding: 6px 8px; border-radius: 6px; font-weight: 500; cursor: pointer; } .multi-item:hover { background: var(--primary-soft); } .multi-item input { width: auto; margin: 0; flex: none; }
    details.advanced { border-top: 1px solid var(--border); margin-top: 18px; padding-top: 14px; }
    details.advanced > summary, .row-menu > summary { list-style: none; } details.advanced > summary::-webkit-details-marker, .row-menu > summary::-webkit-details-marker { display: none; }
    details.advanced > summary { color: var(--primary); font-weight: 600; } details.advanced > summary::before { content: ""; display: inline-block; width: 7px; height: 7px; margin-right: 9px; border-right: 2px solid currentColor; border-bottom: 2px solid currentColor; transform: rotate(-45deg); transition: transform .15s; } details.advanced[open] > summary::before { transform: rotate(45deg) translate(-2px, -2px); }
    .table-card { padding: 0; overflow: hidden; }
    .table-toolbar { display: flex; gap: 12px; flex-wrap: wrap; align-items: center; justify-content: space-between; padding: 14px 20px; border-bottom: 1px solid var(--border); } .batch { display: flex; gap: 14px; flex-wrap: wrap; align-items: center; }
    .table-wrap { overflow-x: auto; } table { width: 100%; min-width: 820px; border-collapse: collapse; }
    th, td { text-align: left; padding: 12px 16px; border-bottom: 1px solid #edf0f5; vertical-align: middle; }
    th { color: #4a5872; background: #f7f9fc; font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: .05em; white-space: nowrap; }
    tbody tr:hover { background: #f8fafd; } tbody tr:last-child td { border-bottom: 0; }
    td.date { white-space: nowrap; font-variant-numeric: tabular-nums; }
    td.stt { color: var(--muted); font-variant-numeric: tabular-nums; } td.name { font-weight: 600; color: #12213d; } td.cccd { font-variant-numeric: tabular-nums; }
    td.actions-cell, th.actions-head { text-align: right; white-space: nowrap; } td.empty { text-align: center; color: var(--muted); padding: 40px 16px; }
    .table-hint { margin: 0; padding: 14px 20px; border-top: 1px solid var(--border); background: #f7f9fc; font-size: 13px; }
    button.danger { background: #fff; color: #a3323b; border: 1px solid #e3c2c5; } button.danger:hover:not(:disabled) { background: #fbeeee; }
    .import-changes { margin: 2px 0 6px; padding-left: 20px; font-size: 13px; color: #44516a; } .import-changes s { color: #9a2b2b; }
    .import-report { padding: 16px 20px; margin-top: 16px; } .import-report h2 { margin: 0 0 8px; font-size: 16px; } .import-report summary { cursor: pointer; font-weight: 600; margin-top: 8px; } .import-list { max-height: 240px; overflow-y: auto; margin: 6px 0 0; padding-left: 22px; font-size: 13px; } .import-error { color: #a3323b; } .import-actions { display: flex; gap: 10px; margin: 10px 0; }
    .bulk-menu { position: relative; display: inline-block; }
    .bulk-menu > summary { list-style: none; cursor: pointer; user-select: none; }
    .bulk-menu > summary::-webkit-details-marker { display: none; }
    .bulk-menu > summary::after { content: ""; display: inline-block; margin-left: 8px; width: 6px; height: 6px; border-right: 2px solid currentColor; border-bottom: 2px solid currentColor; transform: rotate(45deg) translate(-2px, -2px); }
    .bulk-menu[aria-disabled="true"] > summary { opacity: .55; cursor: not-allowed; }
    .bulk-menu-list { position: absolute; right: 0; top: calc(100% + 6px); z-index: 20; min-width: 190px; display: flex; flex-direction: column; background: #fff; border: 1px solid var(--border); border-radius: 9px; box-shadow: var(--shadow); overflow: hidden; }
    .bulk-menu-list button { background: #fff; color: #12213d; border: 0; border-radius: 0; text-align: left; padding: 11px 14px; cursor: pointer; }
    .bulk-menu-list button:hover { background: var(--primary-soft); }
    .modal { border: 0; border-radius: 12px; padding: 0; width: min(440px, 92vw); box-shadow: 0 18px 50px rgba(9,17,32,.28); }
    .modal::backdrop { background: rgba(9,17,32,.5); }
    .modal-body { padding: 20px 22px; } .modal-body h2 { margin: 0 0 6px; font-size: 18px; color: #12213d; }
    .modal-body .muted { margin: 0 0 16px; font-size: 13px; }
    .modal-body label { display: flex; flex-direction: column; gap: 6px; font-weight: 600; font-size: 14px; }
    /* Must outrank the rule above, or the browser's [hidden] rule loses and both fields show. */
    .modal-body label[hidden] { display: none; }
    .modal-body select { width: 100%; }
    .modal-actions { display: flex; justify-content: flex-end; gap: 10px; padding: 14px 22px; border-top: 1px solid var(--border); background: #f7f9fc; border-radius: 0 0 12px 12px; }
    .check-toolbar { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; margin-bottom: 10px; } .check-toolbar button { padding: 5px 10px; font-size: 13px; } .check-toolbar .status { margin-left: auto; }
    .check-list { display: grid; gap: 2px; max-height: 300px; overflow-y: auto; border: 1px solid var(--border); border-radius: 8px; padding: 6px; }
    /* Qualified with .modal-body, or the column layout for form labels above wins and the box drops onto its own line. */
    .modal-body label.check-item { display: flex; flex-direction: row; align-items: center; gap: 9px; padding: 7px 9px; border-radius: 6px; font-weight: 500; cursor: pointer; }
    .check-item:hover { background: var(--primary-soft); } .check-item input { width: auto; margin: 0; flex: none; }
    .selected-section { margin: 16px 0; } .selected-heading { display: flex; gap: 8px 16px; flex-wrap: wrap; align-items: center; margin-bottom: 6px; } .selected-heading h2 { margin: 0; font-size: 15px; } .selected-heading button { padding: 5px 9px; }
    .selected-list { list-style: none; padding: 0; margin: 0; max-height: 180px; overflow-y: auto; display: flex; flex-wrap: wrap; gap: 4px 16px; }
    .selected-list li { display: inline-flex; gap: 3px; align-items: baseline; } .selected-list .selected-person { overflow-wrap: anywhere; }
    .selected-list button, .selected-list button:hover { background: none; border: 0; color: var(--primary); padding: 0; font-size: 13px; font-weight: 500; text-decoration: underline; }
    .row-menu > summary { padding: 6px 12px; font-size: 13px; } .row-menu > summary::after { content: ""; width: 6px; height: 6px; margin-left: 4px; border-right: 2px solid currentColor; border-bottom: 2px solid currentColor; transform: rotate(45deg) translateY(-2px); }
    .row-menu-list { position: fixed; z-index: 10; min-width: 160px; background: #fff; border: 1px solid var(--border); border-radius: 10px; box-shadow: 0 10px 28px rgba(20,32,56,.18); padding: 5px; display: flex; flex-direction: column; text-align: left; }
    .row-menu-list a, .row-menu-list button { display: block; width: 100%; text-align: left; padding: 8px 12px; background: none; color: var(--text); border: 0; border-radius: 6px; font-size: 14px; font-weight: 500; cursor: pointer; text-decoration: none; }
    .row-menu-list .row-delete { color: #a3323b; }
    .row-menu-list a:hover, .row-menu-list button:hover { background: var(--primary-soft); color: var(--primary); }
    .pagination { display: flex; gap: 6px; flex-wrap: wrap; justify-content: center; align-items: center; margin-top: 20px; } .pagination .button { min-width: 38px; padding: 7px 10px; }
    .pagination .page-gap { padding: 0 4px; color: #637089; } .page-jump { display: flex; align-items: center; gap: 6px; margin-left: 12px; }
    /* The global label stacks its text above the field (form layout); here text, box and "Đi" sit on one line, all as tall as the page buttons. */
    .page-jump label { flex-direction: row; align-items: center; gap: 6px; font-weight: 500; font-size: 14px; }
    .pagination .button, .page-jump input, .page-jump button { height: 36px; } .page-jump input { width: 72px; padding: 0 8px; } .page-jump button { padding: 0 14px; }
    @media (max-width: 700px) { .page-jump { margin-left: 0; width: 100%; justify-content: center; } }
    @media (max-width: 700px) { .search-row { grid-template-columns: 1fr; } .search-row button, .search-row .button { width: 100%; } }
  </style>
</head>
<body>
  <header class="topbar"><div class="topbar-inner"><span class="brand-mark">HS</span><div><h1>Quản lý hồ sơ thanh niên</h1><div class="topbar-sub">Tra cứu, cập nhật hồ sơ và tạo tệp Word từ Excel</div></div>{% if current_user %}<div class="user-nav"><span>Xin chào, <strong>{{ current_user.username }}</strong>{% if current_user.is_admin %} · Quản trị viên{% endif %}</span><a href="{{ url_for('user_profile') }}">Tài khoản &amp; quyền</a>{% if current_user.is_admin or current_user.can_update %}<a href="{{ url_for('admin_approvals_queue') }}">Duyệt yêu cầu{% if pending_request_count %} <span class="badge warning" style="padding: 1px 6px; font-size: 11px; border-radius: 10px; background: #fff3cd; color: #856404; font-weight: 700;">{{ pending_request_count }}</span>{% endif %}</a>{% endif %}{% if current_user.is_admin %}<a href="{{ url_for('admin_dashboard') }}">Quản trị</a><a href="{{ url_for('admin_audit_log') }}">Nhật ký</a>{% endif %}<a href="{{ url_for('logout') }}">Đăng xuất</a></div>{% endif %}</div></header>
  <main class="container">
  {% with messages = get_flashed_messages(with_categories=true) %}{% for category, message in messages %}<p class="notice {{ 'error' if category == 'error' else '' }}">{{ message }}</p>{% endfor %}{% endwith %}
  {% if error %}<p class="notice error">{{ error }}</p>{% endif %}
  {% if not loaded %}
    {% if current_user.is_admin %}<section class="card"><h2>Chọn tệp Excel</h2><p>Chọn tệp Excel gốc để ứng dụng đọc trực tiếp. Thay đổi đã lưu trong Excel sẽ xuất hiện sau khi làm mới.</p><div class="actions"><a class="button" href="{{ url_for('choose_workbook') }}">Chọn tệp Excel</a></div>
      <details class="advanced"><summary>Hoặc tải lên bản sao tệp Excel</summary><form class="panel" action="{{ url_for('load_uploaded_workbook') }}" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf_token" value="{{ csrf }}"><label>Tệp Excel<input type="file" name="workbook" accept=".xlsx,.xlsm" required></label><p><button type="submit">Dùng bản sao đã tải lên</button></p></form></details>
    </section>{% else %}<section class="card"><p>Chưa có tệp Excel. Vui lòng liên hệ Quản trị viên để chọn tệp dữ liệu.</p></section>{% endif %}
  {% else %}
    <section class="card summary"><div><div class="file-name">{{ workbook_name }}</div><div class="meta"><span class="chip">Trang tính: {{ sheet_name }}</span><span class="chip">{{ record_count }} hồ sơ</span><span class="chip">Đồng bộ SQLite lúc {{ loaded_at }}</span></div></div><div class="actions"><a class="button secondary" href="{{ url_for('refresh') }}">Làm mới</a><a class="button secondary" href="{{ url_for('open_excel') }}">Mở bằng Excel</a>{% if current_user.is_admin %}<a class="button secondary" href="{{ url_for('choose_workbook') }}">Đổi tệp Excel</a><form action="{{ url_for('backup_excel') }}" method="post"><input type="hidden" name="csrf_token" value="{{ csrf }}"><button type="submit" class="secondary">Sao lưu Excel</button></form>{% endif %}{% if current_user.can_create %}<button type="button" class="secondary" id="import-ca-btn"{% if read_only %} disabled{% endif %}>Nhập file CA</button><a class="button" href="{{ url_for('new_person') }}">Thêm hồ sơ</a>{% endif %}</div>{% if current_user.is_admin %}<details class="advanced"><summary>Hoặc đổi bằng cách tải lên bản sao Excel</summary><form class="panel" action="{{ url_for('load_uploaded_workbook') }}" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf_token" value="{{ csrf }}"><p>Bản sao được lưu trên máy chạy ứng dụng; thay đổi sau này được ghi vào bản sao đó.</p><label>Tệp Excel<input type="file" name="workbook" accept=".xlsx,.xlsm" required></label><p><button type="submit">Dùng bản sao đã tải lên</button></p></form></details>{% endif %}</section>
    {% if current_user and not current_user.can_read %}<section class="card"><h2>Không có quyền xem dữ liệu</h2><p class="notice error">Tài khoản của bạn chưa được cấp quyền xem dữ liệu hồ sơ. Vui lòng liên hệ Quản trị viên.</p></section>{% endif %}
    {% if import_report %}<section class="card import-report"><h2>{% if import_report.preview %}Xem trước file CA — chưa thêm gì vào Excel tổng{% else %}Kết quả nhập file CA{% endif %}</h2><p>Đã đọc {{ import_report.read }} người từ {{ import_report.files }} tệp: <strong>{{ import_report.counts.add }} {% if import_report.preview %}sẽ được thêm mới{% else %}thêm mới{% endif %}</strong>, {{ import_report.counts['update'] }} {% if import_report.preview %}sẽ được cập nhật{% else %}cập nhật{% endif %}, {{ import_report.counts.existing }} đã có (không khác, giữ nguyên), {{ import_report.counts.no_citizen_id }} không có CCCD (bỏ qua){% if import_report.preview %}, {{ import_report.counts.missing }} người trong Excel tổng không có trong file CA{% endif %}{% if import_report.counts.repeated %}, {{ import_report.counts.repeated }} trùng trong tệp (bỏ qua){% endif %}{% if import_report.counts.not_updated %}, {{ import_report.counts.not_updated }} có thay đổi nhưng không cập nhật (chỉ thêm mới){% endif %}.</p>{% for error in import_report.errors %}<p class="import-error">{{ error }}</p>{% endfor %}{% if import_report.preview %}<form class="import-actions" method="post"><input type="hidden" name="csrf_token" value="{{ csrf }}">{% if import_report.counts.add or import_report.counts['update'] %}<button type="submit" formaction="{{ url_for('import_ca_confirm') }}">{% if import_report.counts.add and import_report.counts['update'] %}Thêm {{ import_report.counts.add }} mới và cập nhật {{ import_report.counts['update'] }} người{% elif import_report.counts.add %}Thêm {{ import_report.counts.add }} người vào Excel tổng{% else %}Cập nhật {{ import_report.counts['update'] }} người trong Excel tổng{% endif %}</button>{% endif %}{% if import_report.counts.add and import_report.counts['update'] %}<button type="submit" class="secondary" formaction="{{ url_for('import_ca_confirm') }}" name="only_add" value="1">Chỉ thêm {{ import_report.counts.add }} mới, không cập nhật</button>{% endif %}<button type="submit" class="secondary" formaction="{{ url_for('import_ca_cancel') }}">{% if import_report.counts.add or import_report.counts['update'] %}Hủy, không ghi gì{% else %}Đóng{% endif %}</button></form>{% endif %}{% for title, people in import_report.groups %}{% if people %}<details {% if loop.first %}open{% endif %}><summary>{{ title }} ({{ people|length }})</summary><ul class="import-list">{% for person in people %}<li>{% if person.stt %}STT {{ person.stt }} · {% endif %}<strong>{{ person.name }}</strong>{% if person.citizen_id %} · {{ person.citizen_id }}{% endif %}{% if person.quarter %} · {{ person.quarter }}{% endif %} <span class="muted">({{ person.file }}){% for note in person.notes %} — {{ note }}{% endfor %}</span>{% if person.changes %}<ul class="import-changes">{% for change in person.changes %}<li>{{ change.field }}: {% if change.old %}<s>{{ change.old[:70] }}</s> → {% endif %}<strong>{{ change.new[:70] }}</strong></li>{% endfor %}</ul>{% endif %}</li>{% endfor %}</ul></details>{% endif %}{% endfor %}</section>{% endif %}
    {% if current_user.can_create %}
    <dialog class="modal" id="import-ca-dialog"><form action="{{ url_for('import_ca_lists') }}" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf_token" value="{{ csrf }}"><div class="modal-body"><h2>Nhập file CA</h2><p class="muted">Chọn một hoặc nhiều tệp Excel danh sách của bộ CA (các tệp khu phố kp1.xlsx… hoặc danh sách cả phường). Ứng dụng đọc tệp và cho bạn xem trước ai sẽ được thêm hoặc cập nhật; chưa có gì được ghi vào Excel tổng cho đến khi bạn bấm nút thêm. Người đã có (theo CCCD) được cập nhật theo file: chỉ ghi các ô file CA có dữ liệu và khác hiện tại, ô trống trong file không xóa dữ liệu đang có, ghi chú được thêm vào cuối chứ không thay thế (ở bước xem trước có thể chọn chỉ thêm mới, không cập nhật); người không có CCCD hoặc CCCD sai được bỏ qua và liệt kê lại. Khu phố lấy từ cột "Khu phố mới", hoặc từ địa chỉ thường trú nếu file không có cột đó.</p><label>Tệp Excel<input type="file" name="ca_files" accept=".xlsx" multiple required></label></div><div class="modal-actions"><button type="button" class="secondary" id="import-ca-cancel">Hủy bỏ</button><button type="submit">Xem trước</button></div></form></dialog>
    {% endif %}
    {% if read_only %}<p class="notice">Tệp .xlsm chỉ có thể xem và tạo Word trong ứng dụng. Hãy dùng Excel để lưu thay đổi.</p>{% endif %}
    <form class="card quick-search" action="{{ url_for('index') }}" method="get"><h2>Tìm kiếm hồ sơ</h2><div class="search-row"><label>Họ tên, STT hoặc CCCD<input name="q" value="{{ query }}" placeholder="Ví dụ: Nguyễn, 12 hoặc số CCCD" autofocus></label><button type="submit">Tìm kiếm</button><a class="button secondary" href="{{ url_for('index') }}">Xóa tìm kiếm</a></div>
      <details class="advanced" {% if filters_active %}open{% endif %}><summary>Bộ lọc nâng cao{% if filters_active %} đang được áp dụng{% endif %}</summary>{% macro multi(name, label, items, selected) %}<div class="multi-filter"><span>{{ label }}</span><details class="multi-menu"><summary class="multi-summary"></summary><div class="multi-list">{% for item in items %}{% set value, text = (item if item is not string else (item, item)) %}<label class="multi-item"><input type="checkbox" name="{{ name }}" value="{{ value }}" {% if value in selected %}checked{% endif %}>{{ text }}</label>{% endfor %}</div></details></div>{% endmacro %}<div class="filter-grid">{{ multi('birth_year', 'Năm sinh', options.birth_year, filters.birth_year) }}{{ multi('occupation', 'Nghề nghiệp', options.occupation, filters.occupation) }}{{ multi('education', 'Trình độ văn hóa', options.education, filters.education) }}{{ multi('ethnicity', 'Dân tộc', options.ethnicity, filters.ethnicity) }}{{ multi('religion', 'Tôn giáo', options.religion, filters.religion) }}{{ multi('quarter', 'Khu phố', [(unset_quarter, 'Chưa có Khu phố')] + quarter_choices, filters.quarter) }}{{ multi('dien', 'Diện', [(unset_dien, '<chưa có>')] + dien_options, filters.dien) }}<label>Địa chỉ<input name="address" value="{{ filters.address }}" placeholder="Thường trú hoặc nơi ở hiện nay"></label><label>Ngày tạo từ<input type="date" name="created_from" value="{{ filters.created_from }}"></label><label>Ngày tạo đến<input type="date" name="created_to" value="{{ filters.created_to }}"></label><label>Ngày cập nhật từ<input type="date" name="updated_from" value="{{ filters.updated_from }}"></label><label>Ngày cập nhật đến<input type="date" name="updated_to" value="{{ filters.updated_to }}"></label><label class="inline-check"><input type="checkbox" name="deleted" value="1" {% if filters.deleted %}checked{% endif %}>Chỉ xem hồ sơ đã xóa</label></div><p class="actions"><button type="submit">Áp dụng bộ lọc</button><a class="button secondary" href="{{ url_for('index') }}">Xóa bộ lọc</a></p></details>
    </form>
    <form id="batch-form" action="{{ url_for('generate_batch') }}" method="post"><input type="hidden" name="csrf_token" value="{{ csrf }}"></form>
    {% if current_user.can_update %}
    <dialog class="modal" id="bulk-dialog">
      <div class="modal-body">
        <h2 id="bulk-title">Sửa hàng loạt</h2>
        <p class="muted">Áp dụng cho <strong id="bulk-count">0</strong> hồ sơ đã chọn.</p>
        <label id="bulk-quarter-field">Khu phố<select name="bulk_quarter" form="batch-form"><option value="">&lt;chưa có&gt;</option>{% for quarter in quarter_choices %}<option value="{{ quarter }}">{{ quarter }}</option>{% endfor %}</select></label>
        <label id="bulk-dien-field">Diện (nghĩa vụ quân sự)<select name="bulk_dien" form="batch-form"><option value="">&lt;chưa có&gt;</option>{% for code, text in dien_options %}<option value="{{ code }}">{{ text }}</option>{% endfor %}</select></label>
      </div>
      <div class="modal-actions"><button type="button" class="secondary" id="bulk-cancel">Hủy bỏ</button><button type="submit" form="batch-form" id="bulk-save">Lưu</button></div>
    </dialog>
    {% endif %}
    {% if current_user.can_export %}
    <form id="dien-export-form" action="{{ url_for('export_by_dien') }}" method="post"><input type="hidden" name="csrf_token" value="{{ csrf }}"></form>
    <dialog class="modal" id="dien-export-dialog">
      <div class="modal-body">
        <h2>Xuất Excel theo Diện</h2>
        <p class="muted">Chọn một hoặc nhiều diện cần đưa vào tệp Excel.</p>
        <div class="check-toolbar"><button type="button" class="secondary" id="dien-check-all">Chọn tất cả</button><button type="button" class="secondary" id="dien-check-none">Bỏ chọn tất cả</button><span class="status" id="dien-check-count">Chưa chọn diện nào</span></div>
        <div class="check-list">{% for code, text in dien_options %}<label class="check-item"><input type="checkbox" name="export_dien" value="{{ code }}" form="dien-export-form">{{ text }}</label>{% endfor %}</div>
      </div>
      <div class="modal-actions"><button type="button" class="secondary" id="dien-export-cancel">Hủy bỏ</button><button type="submit" form="dien-export-form" id="dien-export-confirm" disabled>Xuất Excel</button></div>
    </dialog>
    {% endif %}
    <section class="selected-section" id="selected-panel" aria-labelledby="selected-heading" hidden><div class="selected-heading"><h2 id="selected-heading">Hồ sơ đã chọn (<span id="selected-total">0</span>)</h2><span class="muted">Lựa chọn được giữ lại khi lọc hoặc đổi trang.</span><button type="button" class="secondary" id="clear-selection" disabled>Bỏ chọn tất cả</button></div><ul class="selected-list" id="selected-list"></ul></section>
    <section class="card table-card">
      <div class="table-toolbar"><span class="status">Hiển thị {{ shown_start }}–{{ shown_end }} trong tổng số {{ filtered_count }} hồ sơ phù hợp</span><div class="batch"><span id="selected-count" class="status">Chưa chọn hồ sơ</span>{% if current_user.can_read %}<button type="submit" form="batch-form" id="batch-btn" disabled>Tạo Word hàng loạt</button>{% endif %}{% if current_user.can_update %}<details class="bulk-menu" id="bulk-menu"><summary class="button secondary" id="bulk-summary" role="button">Sửa hàng loạt</summary><div class="bulk-menu-list"><button type="button" data-bulk="quarter">Khu phố</button><button type="button" data-bulk="dien">Diện</button></div></details>{% endif %}{% if current_user.can_delete %}{% if filters.deleted %}<button type="submit" form="batch-form" id="restore-btn" class="secondary" formaction="{{ url_for('bulk_restore') }}" disabled>Khôi phục</button>{% else %}<button type="submit" form="batch-form" id="delete-btn" class="danger" formaction="{{ url_for('bulk_delete') }}" onclick="return confirm('Xóa ' + document.getElementById('bulk-count').textContent + ' hồ sơ đã chọn? Hồ sơ chỉ bị ẩn khỏi ứng dụng, vẫn còn trong tệp Excel và có thể khôi phục.')" disabled>Xóa hàng loạt</button>{% endif %}{% endif %}{% if current_user.can_export %}<button type="button" class="secondary" id="export-dien-btn">Xuất Excel theo Diện</button><button type="submit" form="batch-form" id="batch-excel-btn" class="secondary" formaction="{{ url_for('export_batch_excel') }}" disabled>Tạo Excel hàng loạt</button>{% endif %}</div></div>
      <div class="table-wrap"><table><thead><tr><th><input type="checkbox" id="select-all" aria-label="Chọn tất cả"></th><th>STT</th><th>Họ và tên</th><th>Năm sinh</th><th>CCCD</th><th>Nghề nghiệp</th><th>Khu phố</th><th>Diện</th><th>Ngày tạo</th><th>Ngày cập nhật</th><th class="actions-head">Thao tác</th></tr></thead><tbody>{% for record in records %}<tr><td><input class="row-select" type="checkbox" name="stt" value="{{ record.stt }}" data-name="{{ record.name }}" form="batch-form" aria-label="Chọn hồ sơ {{ record.stt }}"></td><td class="stt">{{ record.stt }}</td><td class="name">{{ record.name }}</td><td>{{ record.birth_year }}</td><td class="cccd">{{ record.citizen_id }}</td><td>{{ record.occupation }}</td><td>{% if record.quarter %}{{ record.quarter }}{% else %}<span class="muted">&lt;chưa có&gt;</span>{% endif %}</td><td>{% if record.dien %}{{ record.dien }}{% else %}<span class="muted">&lt;chưa có&gt;</span>{% endif %}</td><td class="date" title="{{ record.created_at }}">{{ record.created_at[:10] }}</td><td class="date" title="{{ record.updated_at }}">{{ record.updated_at[:10] }}</td><td class="actions-cell"><details class="row-menu" ontoggle="positionRowMenu(this)"><summary class="button secondary">Thao tác</summary><div class="row-menu-list">{% if current_user.can_update %}<a href="{{ url_for('edit_person', stt=record.stt) }}">Sửa</a>{% endif %}{% if current_user.can_read %}<a href="{{ url_for('preview_person', stt=record.stt) }}">Xem trước</a><form action="{{ url_for('generate', stt=record.stt) }}" method="post"><input type="hidden" name="csrf_token" value="{{ csrf }}"><button type="submit">Tạo Word</button></form>{% endif %}{% if current_user.is_admin %}<a href="{{ url_for('admin_audit_log', stt=record.stt) }}">Nhật ký hoạt động</a>{% endif %}{% if not current_user.can_delete %}{% elif record.is_deleted %}<form action="{{ url_for('bulk_restore') }}" method="post"><input type="hidden" name="csrf_token" value="{{ csrf }}"><input type="hidden" name="stt" value="{{ record.stt }}"><button type="submit">Khôi phục</button></form>{% else %}<form action="{{ url_for('bulk_delete') }}" method="post" onsubmit="return confirm('Xóa hồ sơ STT {{ record.stt }} - {{ record.name }}? Hồ sơ chỉ bị ẩn khỏi ứng dụng, vẫn còn trong tệp Excel và có thể khôi phục.')"><input type="hidden" name="csrf_token" value="{{ csrf }}"><input type="hidden" name="stt" value="{{ record.stt }}"><button type="submit" class="row-delete">Xóa</button></form>{% endif %}</div></details></td></tr>{% else %}<tr><td colspan="11" class="empty">Không tìm thấy hồ sơ phù hợp.</td></tr>{% endfor %}</tbody></table></div>
      <p class="table-hint muted">Chọn nhiều hồ sơ rồi bấm "Tạo Word hàng loạt" để in chung một tệp Word gộp cho cả lô — mỗi tờ sẽ dùng phần trống của trang I-IV để in phần V-VI của người ngay trước, tiết kiệm giấy khi gấp thành tập.{% if current_user.can_export %} Bấm "Tạo Excel hàng loạt" để xuất danh sách những hồ sơ đã chọn ra tệp Excel theo mẫu, kèm cột "Khu phố" và "Diện" ở cuối.{% endif %}</p>
    </section>
    {% if pages > 1 %}<nav class="pagination" aria-label="Phân trang">{% if pagination.previous %}<a class="button secondary" href="{{ pagination.previous }}">‹ Trước</a>{% endif %}{% for link in pagination.links %}{% if link %}<a class="button {{ '' if link[0] == page else 'secondary' }}" href="{{ link[1] }}"{% if link[0] == page %} aria-current="page"{% endif %}>{{ link[0] }}</a>{% else %}<span class="page-gap">…</span>{% endif %}{% endfor %}{% if pagination.next %}<a class="button secondary" href="{{ pagination.next }}">Sau ›</a>{% endif %}<form class="page-jump" method="get" action="{{ url_for('index') }}">{% for name, value in pagination.fields %}<input type="hidden" name="{{ name }}" value="{{ value }}">{% endfor %}<label>Đến trang <input type="number" name="page" min="1" max="{{ pages }}" value="{{ page }}" inputmode="numeric"></label><span class="muted">/ {{ pages }}</span><button type="submit" class="secondary">Đi</button></form></nav>{% endif %}
    <script>
      function positionRowMenu(d) { if (!d.open) return; document.querySelectorAll('.row-menu[open]').forEach(function(o){ if (o !== d) o.open = false; }); var r = d.getBoundingClientRect(), m = d.querySelector('.row-menu-list'); m.style.left = r.left + 'px'; m.style.top = (r.bottom + 4) + 'px'; }
      document.addEventListener('click', function(e){ document.querySelectorAll('.row-menu[open]').forEach(function(o){ if (!o.contains(e.target)) o.open = false; }); });
      const selectionKey = 'qlhs:batch:' + {{ selection_scope|tojson }};
      const rowCheckboxes = Array.from(document.querySelectorAll('.row-select'));
      const selectAll = document.getElementById('select-all');
      const batchForm = document.getElementById('batch-form');
      document.querySelectorAll('.multi-menu').forEach(function (menu) {
        const boxes = Array.from(menu.querySelectorAll('input[type="checkbox"]'));
        function refreshSummary() {
          const picked = boxes.filter(function (box) { return box.checked; });
          menu.querySelector('summary').textContent = !picked.length ? 'Tất cả' : picked.length === 1 ? picked[0].parentElement.textContent.trim() : 'Đã chọn ' + picked.length;
        }
        boxes.forEach(function (box) { box.addEventListener('change', refreshSummary); });
        refreshSummary();
      });
      document.addEventListener('click', function (event) {
        document.querySelectorAll('.multi-menu[open]').forEach(function (menu) { if (!menu.contains(event.target)) menu.open = false; });
      });
      const bulkMenu = document.getElementById('bulk-menu');
      const bulkDialog = document.getElementById('bulk-dialog');
      if (bulkDialog) {
      const bulkFields = {
        quarter: {label: 'Khu phố', field: document.getElementById('bulk-quarter-field'), action: {{ url_for('bulk_update_quarter')|tojson }}},
        dien: {label: 'Diện', field: document.getElementById('bulk-dien-field'), action: {{ url_for('bulk_update_dien')|tojson }}}
      };
      function showBulkDialog(kind) {
        const chosen = bulkFields[kind];
        document.getElementById('bulk-title').textContent = 'Sửa hàng loạt · ' + chosen.label;
        // Only the field on show may travel with the form, so the other one cannot overwrite anything.
        Object.values(bulkFields).forEach(function (entry) {
          const active = entry === chosen;
          const select = entry.field.querySelector('select');
          entry.field.hidden = !active;
          select.disabled = !active;
          select.selectedIndex = 0;
        });
        document.getElementById('bulk-save').setAttribute('formaction', chosen.action);
        bulkMenu.open = false;
        bulkDialog.showModal();
      }
      if (bulkMenu) bulkMenu.addEventListener('click', function (event) {
        if (bulkMenu.getAttribute('aria-disabled') === 'true') { event.preventDefault(); return; }
        const choice = event.target.closest('[data-bulk]');
        if (choice) showBulkDialog(choice.dataset.bulk);
      });
      document.getElementById('bulk-cancel').addEventListener('click', function () { bulkDialog.close(); });
      bulkDialog.addEventListener('click', function (event) { if (event.target === bulkDialog) bulkDialog.close(); });
      }

      const importCaDialog = document.getElementById('import-ca-dialog');
      const importCaButton = document.getElementById('import-ca-btn');
      if (importCaDialog) {
      if (importCaButton) importCaButton.addEventListener('click', function () { importCaDialog.showModal(); });
      document.getElementById('import-ca-cancel').addEventListener('click', function () { importCaDialog.close(); });
      importCaDialog.addEventListener('click', function (event) { if (event.target === importCaDialog) importCaDialog.close(); });
      }

      const dienExportDialog = document.getElementById('dien-export-dialog');
      if (dienExportDialog) {
      const dienBoxes = Array.from(dienExportDialog.querySelectorAll('input[name="export_dien"]'));
      function updateDienExport() {
        const chosen = dienBoxes.filter(function (box) { return box.checked; }).length;
        document.getElementById('dien-check-count').textContent = chosen ? 'Đã chọn ' + chosen + ' diện' : 'Chưa chọn diện nào';
        document.getElementById('dien-export-confirm').disabled = !chosen;
      }
      dienBoxes.forEach(function (box) { box.addEventListener('change', updateDienExport); });
      document.getElementById('dien-check-all').addEventListener('click', function () {
        dienBoxes.forEach(function (box) { box.checked = true; }); updateDienExport();
      });
      document.getElementById('dien-check-none').addEventListener('click', function () {
        dienBoxes.forEach(function (box) { box.checked = false; }); updateDienExport();
      });
      const exportDienButton = document.getElementById('export-dien-btn');
      if (exportDienButton) exportDienButton.addEventListener('click', function () {
        dienBoxes.forEach(function (box) { box.checked = false; });
        updateDienExport();
        dienExportDialog.showModal();
      });
      document.getElementById('dien-export-cancel').addEventListener('click', function () { dienExportDialog.close(); });
      dienExportDialog.addEventListener('click', function (event) { if (event.target === dienExportDialog) dienExportDialog.close(); });
      }
      let savedSelection = [];
      try { savedSelection = JSON.parse(sessionStorage.getItem(selectionKey) || '[]'); } catch (error) { savedSelection = []; }
      const selectedRecords = new Map();
      if (Array.isArray(savedSelection)) savedSelection.forEach(function(item){
        if (typeof item === 'string') selectedRecords.set(item, '');
        else if (item && typeof item.stt === 'string') selectedRecords.set(item.stt, typeof item.name === 'string' ? item.name : '');
      });
      function saveSelection() {
        try {
          if (selectedRecords.size) sessionStorage.setItem(selectionKey, JSON.stringify(Array.from(selectedRecords, function(entry){ return {stt: entry[0], name: entry[1]}; })));
          else sessionStorage.removeItem(selectionKey);
        } catch (error) { console.warn('Không thể lưu lựa chọn hồ sơ', error); }
      }
      function renderSelectedRecords() {
        const panel = document.getElementById('selected-panel');
        const list = document.getElementById('selected-list');
        const items = document.createDocumentFragment();
        selectedRecords.forEach(function(name, stt){
          const item = document.createElement('li');
          const person = document.createElement('span');
          person.className = 'selected-person';
          person.textContent = name ? 'STT ' + stt + ' · ' + name : 'STT ' + stt;
          const remove = document.createElement('button');
          remove.type = 'button'; remove.textContent = 'Bỏ chọn';
          remove.setAttribute('aria-label', 'Bỏ chọn hồ sơ ' + stt + (name ? ' ' + name : ''));
          remove.addEventListener('click', function(){
            selectedRecords.delete(stt);
            rowCheckboxes.forEach(function(box){ if (box.value === stt) box.checked = false; });
            saveSelection(); updateSelection();
          });
          item.append(person, remove);
          items.appendChild(item);
        });
        list.replaceChildren(items);
        panel.hidden = !selectedRecords.size;
        document.getElementById('selected-total').textContent = selectedRecords.size;
      }
      function updateSelection() {
        const count = selectedRecords.size;
        document.getElementById('selected-count').textContent = count ? 'Đã chọn ' + count + ' hồ sơ' : 'Chưa chọn hồ sơ';
        ['batch-btn', 'batch-excel-btn'].forEach(function (id) { const button = document.getElementById(id); if (button) button.disabled = !count; });
        ['delete-btn', 'restore-btn'].forEach(function (id) { const button = document.getElementById(id); if (button) button.disabled = !count; });
        document.getElementById('clear-selection').disabled = !count;
        if (bulkMenu) { bulkMenu.setAttribute('aria-disabled', count ? 'false' : 'true'); if (!count) bulkMenu.open = false; }
        document.getElementById('bulk-count').textContent = count;
        const visibleSelected = rowCheckboxes.filter(function(box){ return box.checked; }).length;
        selectAll.disabled = !rowCheckboxes.length;
        selectAll.checked = !!rowCheckboxes.length && visibleSelected === rowCheckboxes.length;
        selectAll.indeterminate = visibleSelected > 0 && visibleSelected < rowCheckboxes.length;
        renderSelectedRecords();
      }
      rowCheckboxes.forEach(function(box){
        box.checked = selectedRecords.has(box.value);
        if (box.checked) selectedRecords.set(box.value, box.dataset.name || '');
        box.addEventListener('change', function(){
          if (box.checked) selectedRecords.set(box.value, box.dataset.name || '');
          else selectedRecords.delete(box.value);
          saveSelection(); updateSelection();
        });
      });
      if (selectedRecords.size) saveSelection();
      selectAll.addEventListener('change', function(){
        rowCheckboxes.forEach(function(box){
          box.checked = selectAll.checked;
          if (box.checked) selectedRecords.set(box.value, box.dataset.name || '');
          else selectedRecords.delete(box.value);
        });
        saveSelection(); updateSelection();
      });
      document.getElementById('clear-selection').addEventListener('click', function(){
        selectedRecords.clear();
        rowCheckboxes.forEach(function(box){ box.checked = false; });
        saveSelection(); updateSelection();
      });
      batchForm.addEventListener('submit', function(){
        batchForm.querySelectorAll('.saved-selection').forEach(function(input){ input.remove(); });
        const visibleStt = new Set(rowCheckboxes.filter(function(box){ return box.checked; }).map(function(box){ return box.value; }));
        selectedRecords.forEach(function(name, stt){
          if (visibleStt.has(stt)) return;
          const input = document.createElement('input');
          input.type = 'hidden'; input.name = 'stt'; input.value = stt; input.className = 'saved-selection';
          batchForm.appendChild(input);
        });
      });
      updateSelection();
      window.addEventListener('scroll', function(){ document.querySelectorAll('.row-menu[open]').forEach(function(o){ o.open = false; }); }, true);
    </script>
    <script>const currentSignature = {{ signature|tojson }}; setInterval(async () => { try { const response = await fetch({{ url_for('api_status')|tojson }}, {cache: 'no-store'}); const status = await response.json(); if (status.signature && currentSignature && status.signature !== currentSignature) window.location.reload(); } catch (error) { console.warn('Không thể kiểm tra thay đổi tệp Excel', error); } }, 5000);</script>
  {% endif %}
  </main>
</body>
</html>
"""



FORM_PAGE = r"""
<!doctype html>
<html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>{{ title }} · Quản lý hồ sơ thanh niên</title>
<style>
/*BASE_CSS*/
  .container { max-width: 1080px; }
  form.record { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 20px; box-shadow: var(--shadow); margin-top: 16px; }
  .section-card { border: 1px solid var(--border); border-radius: 10px; margin: 0 0 14px; overflow: hidden; background: #fff; }
  .section-card > summary { list-style: none; display: flex; justify-content: space-between; align-items: center; gap: 12px; padding: 14px 18px; color: #12213d; font-weight: 700; background: #f7f9fc; }
  .section-card > summary::-webkit-details-marker { display: none; }
  .section-card > summary > span:first-child::before { content: ""; display: inline-block; width: 7px; height: 7px; margin-right: 10px; border-right: 2px solid var(--primary); border-bottom: 2px solid var(--primary); transform: rotate(-45deg); transition: transform .15s; }
  .section-card[open] > summary > span:first-child::before { transform: rotate(45deg) translate(-2px, -2px); }
  .section-card[open] > summary { border-bottom: 1px solid var(--border); background: var(--primary-soft); }
  .field-count { color: var(--muted); font-size: 13px; font-weight: 500; } .section-body { padding: 18px; }
  .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); gap: 16px; } textarea { min-height: 84px; resize: vertical; } .wide { grid-column: 1 / -1; }
  .form-actions { position: sticky; bottom: 0; display: flex; gap: 10px; flex-wrap: wrap; margin: 20px -20px -20px; padding: 14px 20px; background: rgba(255,255,255,.96); border-top: 1px solid var(--border); border-radius: 0 0 12px 12px; backdrop-filter: blur(4px); }
  .status-card { border: 1px solid #cddcec; background: #f2f7fc; border-radius: 9px; padding: 14px 16px; margin-bottom: 14px; } .status-card label { max-width: 520px; } .status-card .hint { color: #4b5875; font-size: 13px; font-weight: 500; margin: 6px 0 0; }
  .upload-row { display: flex; gap: 10px; flex-wrap: wrap; align-items: center; margin-bottom: 14px; } .upload-row input[type=file] { flex: 1; min-width: 240px; }
  .doc-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(160px, 1fr)); gap: 14px; }
  .doc-item { border: 1px solid var(--border); border-radius: 9px; overflow: hidden; background: #fff; display: flex; flex-direction: column; }
  .doc-item a:has(> img) { display: block; } .doc-item img.doc-thumb { cursor: pointer; }
  .doc-item img { width: 100%; height: 190px; object-fit: cover; object-position: top; cursor: zoom-in; display: block; background: #eef2f7; }
  .doc-meta { padding: 8px 10px; font-size: 12px; color: var(--muted); display: flex; justify-content: space-between; align-items: center; gap: 8px; }
  .doc-meta a { color: var(--primary); font-size: 12px; white-space: nowrap; }
  .doc-meta span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .doc-meta button { padding: 4px 9px; font-size: 12px; background: #fff; color: #a3323b; border: 1px solid #e3c2c5; border-radius: 6px; }
  .doc-empty { color: var(--muted); margin: 0; }
  .viewer { position: fixed; inset: 0; z-index: 50; background: rgba(9,17,32,.88); border: 0; padding: 0; width: 100%; height: 100%; max-width: 100%; max-height: 100%; }
  .viewer::backdrop { background: rgba(9,17,32,.88); }
  .viewer-body { position: absolute; inset: 0; display: flex; align-items: center; justify-content: center; padding: 24px; }
  .viewer img { max-width: 100%; max-height: 100%; object-fit: contain; background: #fff; border-radius: 4px; }
  .viewer-close { position: absolute; top: 16px; right: 20px; background: #fff; color: #12213d; border: 0; border-radius: 7px; padding: 8px 14px; cursor: pointer; }
  @media (max-width: 700px) { .grid { grid-template-columns: 1fr; } }
</style></head><body>
<header class="topbar"><div class="topbar-inner"><span class="brand-mark">HS</span><div><div class="topbar-title" style="color:#fff;font-weight:700;font-size:17px">Quản lý hồ sơ thanh niên</div><div class="topbar-sub">Tra cứu, cập nhật hồ sơ và tạo tệp Word từ Excel</div></div></div></header>
<main class="container">
<h1>{{ title }}</h1><p class="muted">Tệp Excel: {{ workbook_name }} · Trang tính: {{ sheet_name }}</p><p class="muted"><span class="required">*</span> Trường bắt buộc</p>
{% with messages = get_flashed_messages(with_categories=true) %}{% for category, flashed in messages %}<p class="notice {{ 'error' if category == 'error' else '' }}">{{ flashed }}</p>{% endfor %}{% endwith %}
{% if message %}<p class="notice">{{ message }}</p>{% endif %}{% if errors %}<div class="notice error"><strong>Chưa thể lưu hồ sơ:</strong><ul>{% for error in errors %}<li>{{ error }}</li>{% endfor %}</ul></div>{% endif %}
<form class="record" action="{{ url_for('save_person_route') }}" method="post"><input type="hidden" name="csrf_token" value="{{ csrf }}"><input type="hidden" name="original_stt" value="{{ original_stt }}"><input type="hidden" name="signature" value="{{ signature }}"><input type="hidden" name="view" value="form">
  <div class="status-card"><label>Diện (nghĩa vụ quân sự)<select name="nvqs_type" {% if read_only %}disabled{% endif %}><option value="">&lt;chưa có&gt;</option>{% for code, text in nvqs_options %}<option value="{{ code }}" {% if nvqs_type == code %}selected{% endif %}>{{ text }}</option>{% endfor %}</select></label><p class="hint">Diện được lưu cùng hồ sơ trong cơ sở dữ liệu của ứng dụng.</p></div>
  {% for section in sections %}<details class="section-card" {% if section.name in open_sections %}open{% endif %}><summary><span>{{ section.name }}</span><span class="field-count">{{ section.fields|length }} trường</span></summary><div class="section-body"><div class="grid">{% for field in section.fields %}<label class="{{ 'wide' if field.input_type == 'textarea' else '' }}"><span>{{ field.label }}{% if field.required %} <span class="required">*</span>{% endif %}</span>{% if field.input_type == 'textarea' %}<textarea name="{{ field.name }}" {% if read_only %}readonly{% endif %}>{{ values.get(field.name, '') }}</textarea>{% else %}<input type="{{ field.input_type }}" name="{{ field.name }}"{% if field.header == 'Căn cước' %} maxlength="12" inputmode="numeric"{% endif %} value="{{ values.get(field.name, '') }}" {% if field.required %}required{% endif %} {% if read_only %}readonly{% endif %}>{% endif %}</label>{% endfor %}</div></div></details>{% endfor %}
  <details class="section-card" {% if open_documents %}open{% endif %}><summary><span>Hồ sơ liên quan</span><span class="field-count">{{ documents|length + attachments|length }} tệp</span></summary><div class="section-body">
    {% if not original_stt %}
      <p class="doc-empty">Hãy lưu hồ sơ trước, sau đó mở lại để thêm tài liệu liên quan.</p>
    {% elif not owner_citizen_id %}
      <p class="doc-empty">Hồ sơ chưa có số CCCD. Tài liệu liên quan được lưu theo số CCCD, nên hãy nhập số CCCD và lưu hồ sơ trước.</p>
    {% else %}
      <div class="upload-row"><input type="file" name="document" form="attach-form" accept=".pdf,.doc,.docx,.docm,.rtf,.odt,.png,.jpg,.jpeg,.gif,.bmp,.webp,.tif,.tiff" required><button type="submit" form="attach-form">Tải tài liệu lên</button></div>
      <p class="hint muted">Ảnh và PDF được lưu nguyên bản; tệp Word được chuyển thành PDF. Tệp nằm trong thư mục "Tài liệu liên quan" cạnh ứng dụng, mỗi người một thư mục theo số CCCD. Bấm vào tài liệu để mở trong thẻ mới.</p>
    {% endif %}
    {% if documents or attachments %}
      <div class="doc-grid">{% for attachment in attachments %}<figure class="doc-item" style="margin:0"><a href="{{ url_for('record_document_file', stt=original_stt, name=attachment.name) }}" target="_blank" rel="noopener"><img src="{{ url_for('record_document_file', stt=original_stt, name=attachment.name) }}?size=thumb" alt="{{ attachment.name }}" loading="lazy" class="doc-thumb"></a><figcaption class="doc-meta"><span title="{{ attachment.name }}">{{ attachment.name }}</span><a href="{{ url_for('record_document_file', stt=original_stt, name=attachment.name) }}?download=1">Tải về</a><button type="submit" form="delete-document-{{ loop.index }}" title="Xóa tài liệu này">Xóa</button></figcaption></figure>{% endfor %}{% for document in documents %}<figure class="doc-item" style="margin:0"><img src="{{ url_for('record_file', stt=original_stt, file_id=document.id) }}?size=thumb" alt="{{ document.source_name }} trang {{ document.page }}" loading="lazy" data-full="{{ url_for('record_file', stt=original_stt, file_id=document.id) }}"><figcaption class="doc-meta"><span title="{{ document.source_name }}">{{ document.source_name }} · tr.{{ document.page }}</span><button type="submit" form="delete-form-{{ document.id }}" title="Xóa ảnh này">Xóa</button></figcaption></figure>{% endfor %}</div>
    {% else %}
      <p class="doc-empty">Chưa có thông tin</p>
    {% endif %}
  </div></details>
  <div class="form-actions">{% if not read_only %}<button type="submit">Lưu vào Excel</button>{% endif %}<a class="button secondary" href="{{ preview_url }}">Xem trước biểu mẫu</a><a class="button secondary" href="{{ url_for('index') }}">Quay lại danh sách</a></div>
</form>
{% if original_stt %}
  <form id="attach-form" action="{{ url_for('upload_record_file', stt=original_stt) }}" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf_token" value="{{ csrf }}"></form>
  {% for attachment in attachments %}<form id="delete-document-{{ loop.index }}" action="{{ url_for('remove_record_document', stt=original_stt, name=attachment.name) }}" method="post" onsubmit="return confirm('Xóa tài liệu này khỏi hồ sơ?')"><input type="hidden" name="csrf_token" value="{{ csrf }}"></form>{% endfor %}
  {% for document in documents %}<form id="delete-form-{{ document.id }}" action="{{ url_for('remove_record_file', stt=original_stt, file_id=document.id) }}" method="post" onsubmit="return confirm('Xóa ảnh tài liệu này khỏi hồ sơ?')"><input type="hidden" name="csrf_token" value="{{ csrf }}"></form>{% endfor %}
{% endif %}
<dialog class="viewer" id="viewer"><div class="viewer-body"><img id="viewer-image" alt="Ảnh tài liệu phóng to"></div><button type="button" class="viewer-close" onclick="document.getElementById('viewer').close()">Đóng</button></dialog>
<script>
  (function () {
    var viewer = document.getElementById('viewer'), image = document.getElementById('viewer-image');
    document.querySelectorAll('.doc-item img[data-full]').forEach(function (thumb) {
      thumb.addEventListener('click', function () { image.src = thumb.dataset.full; viewer.showModal(); });
    });
    viewer.addEventListener('click', function (event) { if (event.target === viewer || event.target.classList.contains('viewer-body')) viewer.close(); });
    viewer.addEventListener('close', function () { image.removeAttribute('src'); });
  })();
</script>
</main></body></html>
"""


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
    owner_citizen_id = record["citizen_id"] if record else ""
    documents = record_files(state["workbook"], owner_citizen_id) if owner_citizen_id and state["workbook"] else []
    attachments = list_documents(owner_citizen_id) if owner_citizen_id else []
    return render_template_string(
        FORM_PAGE,
        documents=documents,
        attachments=attachments,
        open_documents=bool(documents or attachments),
        owner_citizen_id=owner_citizen_id,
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
        preview_url=url_for("preview_person", stt=record["stt"]) if record else url_for("new_person_preview"),
        nvqs_options=NvqsStatus.options(),
        nvqs_type=nvqs_type if nvqs_type is not None else ((record or {}).get("type") or ""),
    )


PREVIEW_PAGE = r"""
<!doctype html>
<html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>{{ title }} · Quản lý hồ sơ thanh niên</title>
<style>
/*BASE_CSS*/
  :root { background: #dde3ec; } body { background: #dde3ec; max-width: 1500px; margin: 0 auto; padding: 0 24px 24px; }
  .toolbar { position: sticky; top: 0; z-index: 20; display: flex; flex-wrap: wrap; gap: 12px; align-items: center; justify-content: space-between; margin: 0 -24px 20px; padding: 12px 24px; background: #fff; border-bottom: 1px solid var(--border); box-shadow: 0 2px 10px rgba(20,32,56,.08); }
  .toolbar h1 { font-size: 18px; margin: 0 0 2px; } .muted { color: var(--muted); font-size: 13px; } .toolbar p { margin: 0; }
  .notice.success { background: var(--ok-bg); color: var(--ok); } .notice { max-width: 1500px; }

  .sheet { background: #fff; margin: 0 auto 24px; padding: 44px 56px; box-shadow: 0 6px 28px rgba(23,32,51,0.18); font-family: "Times New Roman", Georgia, "Noto Serif", serif; font-size: 14.5px; line-height: 1.55; color: #111; }
  .center { text-align: center; } .bold { font-weight: 700; } .upper { text-transform: uppercase; }
  .doc-meta { text-align: right; font-size: 12px; color: #555; margin: -10px 0 6px; white-space: pre-line; }
  .doc-title { font-size: 21px; letter-spacing: 1px; margin: 10px 0 20px; }
  .underline { text-decoration: underline; }
  .columns { display: flex; gap: 40px; align-items: flex-start; margin-top: 6px; }
  .col { flex: 1; min-width: 0; }
  h3.section { font-weight: 700; margin: 18px 0 8px; font-size: 14.5px; }
  h3.section:first-child { margin-top: 0; }
  p.line { margin: 5px 0; display: flex; flex-wrap: wrap; column-gap: 12px; row-gap: 3px; align-items: baseline; }
  p.note { font-style: italic; font-size: 13px; color: #333; margin: 6px 0; }
  .f { border: 0; border-bottom: 1px solid #24344a; background: transparent; font: inherit; padding: 0 2px; min-width: 110px; cursor: text; }
  .f { width: auto; border-radius: 0; box-shadow: none; } .f:focus { outline: none; background: #eef4fb; box-shadow: none; }
  .f:disabled { border-bottom-style: dashed; color: #a33; font-style: italic; background: transparent; }
  .manual { border-bottom: 1px solid #24344a; display: inline-block; min-width: 90px; }
  .sub { margin-left: 14px; }
  .signature-row { display: flex; justify-content: flex-end; margin-top: 26px; }
  .signature-box { text-align: center; min-width: 230px; }
  .signature-gap { height: 64px; }
  details.page2 { margin-top: 18px; border-top: 1px dashed #bcc4d1; padding-top: 12px; }
  details.page2 summary { cursor: pointer; color: #1e5b91; font-weight: 700; }
  .page2-body p { margin: 6px 0; }

  .extra-card, .section-card { max-width: 1500px; margin: 0 auto 20px; background: #fff; border: 1px solid var(--border); border-radius: 12px; overflow: hidden; box-shadow: var(--shadow); }
  .extra-card summary, .section-card summary { cursor: pointer; display: flex; justify-content: space-between; gap: 12px; padding: 14px 16px; color: #12213d; font-weight: 700; background: #f7f9fc; }
  .field-count { color: var(--muted); font-size: 13px; font-weight: 500; }
  .section-body { padding: 18px; font-family: inherit; }
  .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); gap: 14px; }
  .grid label { display: flex; flex-direction: column; gap: 5px; font-weight: 600; font-size: 14px; }
  .grid textarea { min-height: 76px; resize: vertical; } .wide { grid-column: 1 / -1; }

  @media (max-width: 900px) { .columns { flex-direction: column; } .sheet { padding: 24px 18px; } .signature-row { justify-content: center; } }
</style></head><body>
  <div class="toolbar">
    <div><h1>{{ title }}</h1><p class="muted">Tệp Excel: {{ workbook_name }} · Trang tính: {{ sheet_name }} · STT: {{ stt_value }}</p></div>
    <div class="actions">{% if not read_only %}<button type="submit" form="preview-form">Lưu vào Excel</button>{% endif %}<a class="button secondary" href="{{ form_url }}">Xem dạng danh sách</a><a class="button secondary" href="{{ url_for('index') }}">Quay lại danh sách</a></div>
  </div>
  {% if message %}<p class="notice success">{{ message }}</p>{% endif %}
  {% if errors %}<div class="notice"><strong>Chưa thể lưu hồ sơ:</strong><ul>{% for error in errors %}<li>{{ error }}</li>{% endfor %}</ul></div>{% endif %}

  {% macro f(field, cls="") %}{% if field.name %}<input class="f {{ cls }}" type="text" name="{{ field.name }}" value="{{ field.value }}" form="preview-form" {% if read_only %}readonly{% endif %}>{% else %}<input class="f" type="text" value="" disabled title="Cột này chưa có trong tệp Excel">{% endif %}{% endmacro %}

  <form id="preview-form" action="{{ url_for('save_person_route') }}" method="post"><input type="hidden" name="csrf_token" value="{{ csrf }}"><input type="hidden" name="original_stt" value="{{ original_stt }}"><input type="hidden" name="signature" value="{{ signature }}"><input type="hidden" name="view" value="preview"></form>

  <div class="sheet">
    <p class="center bold">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</p>
    <p class="center bold underline">Độc lập - Tự do - Hạnh phúc</p>
    <p class="doc-meta">Biểu số 09/GNN-2025{{ "\n" }}Khổ biểu 29,7 x 42 cm</p>
    <p class="center bold doc-title">LÝ LỊCH<br>NGHĨA VỤ QUÂN SỰ</p>

    <div class="columns">
      <div class="col">
        <h3 class="section">I. SƠ YẾU LÝ LỊCH</h3>
        <p class="line">Họ, chữ đệm và tên khai sinh (viết chữ in hoa): {{ f(doc.birth_name, "upper") }}</p>
        <p class="line">Họ, chữ đệm và tên thường dùng: {{ f(doc.common_name) }}</p>
        <p class="line">Sinh ngày: {{ f(doc.birth_day) }} tháng: {{ f(doc.birth_month) }} năm: {{ f(doc.birth_year) }} &nbsp; Giới tính (nam, nữ): <span class="manual"></span></p>
        <p class="line">Số thẻ căn cước/CCCD: {{ f(doc.citizen_id) }}</p>
        <p class="line">Nơi đăng ký khai sinh: {{ f(doc.birthplace) }}</p>
        <p class="line">Quê quán: {{ f(doc.hometown) }}</p>
        <p class="line">Dân tộc: {{ f(doc.ethnicity) }} &nbsp; Tôn giáo: {{ f(doc.religion) }} &nbsp; Quốc tịch: Việt Nam</p>
        <p class="line">Nơi thường trú của gia đình: {{ f(doc.permanent_address) }}</p>
        <p class="line">Nơi ở hiện tại của bản thân: {{ f(doc.current_address) }}</p>
        <p class="line">Thành phần gia đình: {{ f(doc.family_background) }} &nbsp; Bản thân: {{ f(doc.personal_status) }}</p>
        <p class="line">Trình độ giáo dục phổ thông: {{ f(doc.education) }}</p>
        <p class="line">Trình độ đào tạo: {{ f(doc.specialization) }} &nbsp; Ngoại ngữ: <span class="manual"></span></p>
        <p class="line">Chuyên ngành đào tạo: {{ f(doc.training_major) }}</p>
        <p class="line">Ngày vào Đảng CSVN: <span class="manual"></span> &nbsp; Chính thức: <span class="manual"></span></p>
        <p class="line">Ngày vào Đoàn TNCS Hồ Chí Minh: <span class="manual"></span></p>
        <p class="line">Khen thưởng: <span class="manual"></span> &nbsp; Kỷ luật: <span class="manual"></span></p>
        <p class="line">Nghề nghiệp: {{ f(doc.occupation) }} &nbsp; Lương: <span class="manual"></span> &nbsp; Ngạch: <span class="manual"></span> &nbsp; Bậc: <span class="manual"></span></p>
        <p class="line">Nơi làm việc, (học tập): {{ f(doc.workplace) }}</p>
        <p class="line">Đã đi nước ngoài (tên nước, thời gian, lý do): <span class="manual" style="min-width:260px;"></span></p>
        <p class="line">Họ tên cha: {{ f(doc.father_name) }} &nbsp; (sống, chết): {{ f(doc.father_life_status) }}</p>
        <p class="line">Sinh ngày: {{ f(doc.father_birth_day) }} tháng {{ f(doc.father_birth_month) }} năm {{ f(doc.father_birth_year) }} &nbsp; Nghề nghiệp: {{ f(doc.father_occupation) }}</p>
        <p class="line">Họ tên mẹ: {{ f(doc.mother_name) }} &nbsp; (sống, chết): {{ f(doc.mother_life_status) }}</p>
        <p class="line">Sinh ngày: {{ f(doc.mother_birth_day) }} tháng {{ f(doc.mother_birth_month) }} năm {{ f(doc.mother_birth_year) }} &nbsp; Nghề nghiệp: {{ f(doc.mother_occupation) }}</p>
        <p class="line">Họ tên vợ (chồng): {{ f(doc.spouse_name) }} &nbsp; Sinh ngày: <span class="manual"></span> tháng: <span class="manual"></span> năm: {{ f(doc.spouse_year) }}</p>
        <p class="line">Nghề nghiệp: {{ f(doc.spouse_occupation) }} &nbsp; Bản thân đã có: {{ f(doc.spouse_children) }} con</p>
        <p class="line">Cha mẹ có {{ f(doc.sibling_count) }} người con, {{ f(doc.brother_count) }} trai, {{ f(doc.sister_count) }} gái; bản thân là con thứ: {{ f(doc.birth_order) }}</p>

        <div class="signature-row"><div class="signature-box"><p class="bold">NGƯỜI KHAI</p><p class="muted">(Ký ghi rõ họ tên)</p><div class="signature-gap"></div>{{ f(doc.common_name) }}</div></div>
      </div>

      <div class="col">
        <h3 class="section">II. TÌNH HÌNH KINH TẾ, CHÍNH TRỊ CỦA GIA ĐÌNH</h3>
        <p class="note">(Của cha đẻ, mẹ đẻ hoặc người trực tiếp nuôi dưỡng của bản thân và của vợ hoặc chồng; anh chị em ruột; con đẻ, con nuôi theo quy định của pháp luật; nghề nghiệp, tình hình kinh tế, chính trị của từng người qua các thời kỳ).</p>
        <p class="line">1. Họ tên cha: {{ f(doc.father_name) }} &nbsp; Sinh năm: {{ f(doc.father_birth_year) }}</p>
        <p class="line sub">- Nghề nghiệp: {{ f(doc.father_occupation) }}</p>
        <p class="line sub">- Trước 30/4/1975: {{ f(doc.father_before_1975) }}</p>
        <p class="line sub">- Sau 30/4/1975: {{ f(doc.father_after_1975) }}</p>
        <p class="line sub">- Hiện nay: {{ f(doc.father_current) }}</p>
        <p class="line sub">Tình hình kinh tế: Ổn định</p>
        <p class="note sub">Thái độ chính trị: Luôn chấp hành tốt đường lối, chủ trương của Đảng, chính sách, pháp luật của Nhà nước, quy định của địa phương nơi cư trú</p>
        <p class="line">2. Họ tên mẹ: {{ f(doc.mother_name) }} &nbsp; Sinh năm: {{ f(doc.mother_birth_year) }}</p>
        <p class="line sub">- Nghề nghiệp: {{ f(doc.mother_occupation) }}</p>
        <p class="line sub">- Trước 30/4/1975: {{ f(doc.mother_before_1975) }}</p>
        <p class="line sub">- Sau 30/4/1975: {{ f(doc.mother_after_1975) }}</p>
        <p class="line sub">- Hiện nay: {{ f(doc.mother_current) }}</p>
        <p class="line sub">Tình hình kinh tế: Ổn định</p>
        <p class="note sub">Thái độ chính trị: Luôn chấp hành tốt đường lối, chủ trương của Đảng, chính sách, pháp luật của Nhà nước, quy định của địa phương nơi cư trú</p>
        <h3 class="section" style="margin-top:14px;">3. Anh/Chị em ruột</h3>
        {% for sibling in siblings %}<p class="line sub">- Anh/chị/em {{ loop.index }}: {{ f(sibling) }}</p>{% endfor %}

        <h3 class="section">III. TÌNH HÌNH KINH TẾ, CHÍNH TRỊ, QUÁ TRÌNH CÔNG TÁC CỦA BẢN THÂN</h3>
        <p class="line">1. Quá trình công tác của bản thân</p>
        <p class="line sub">Cấp 1: {{ f(doc.education_level_1) }}</p>
        <p class="line sub">Cấp 2: {{ f(doc.education_level_2) }}</p>
        <p class="line sub">Cấp 3: {{ f(doc.education_level_3) }}</p>
        <p class="line sub">Hiện nay: {{ f(doc.current_history) }}</p>
        <p class="line">2. Thái độ chính trị</p>
        <p class="note sub">Bản thân luôn chấp hành tốt mọi đường lối chủ trương của Đảng, chính sách và pháp luật của Nhà nước, quy định của địa phương nơi cư trú</p>
      </div>
    </div>

    <details class="page2">
      <summary>Xem trang 2 — Nhận xét và kết luận (điền tay sau khi in, không chỉnh sửa ở đây)</summary>
      <div class="page2-body">
        <h3 class="section">IV. NHẬN XÉT VÀ KẾT LUẬN CỦA CÔNG AN PHƯỜNG</h3>
        <p>Kết luận tiêu chuẩn chính trị theo Điều 4, Thông tư 105/20216/TTLT-BQP-BCA: đủ điều kiện giao quân.</p>
        <h3 class="section">V. KẾT LUẬN CỦA BAN CHỈ HUY QUÂN SỰ PHƯỜNG</h3>
        <h3 class="section">VI. KẾT LUẬN CỦA HỘI ĐỒNG NVQS PHƯỜNG TRƯỚC KHI CÔNG DÂN NHẬP NGŨ</h3>
      </div>
    </details>
  </div>

  <details class="extra-card" {% if extra_fields %}open{% endif %}>
    <summary><span>Trường bổ sung (không hiển thị trong biểu mẫu in)</span><span class="field-count">{{ extra_fields|length }} trường</span></summary>
    <div class="section-body"><div class="grid">{% for field in extra_fields %}<label class="{{ 'wide' if field.input_type == 'textarea' else '' }}"><span>{{ field.label }}{% if field.required %} <span class="required">*</span>{% endif %}</span>{% if field.input_type == 'textarea' %}<textarea name="{{ field.name }}" form="preview-form" {% if read_only %}readonly{% endif %}>{{ values.get(field.name, '') }}</textarea>{% else %}<input type="{{ field.input_type }}" name="{{ field.name }}"{% if field.header == 'Căn cước' %} maxlength="12" inputmode="numeric"{% endif %} form="preview-form" value="{{ values.get(field.name, '') }}" {% if read_only %}readonly{% endif %}>{% endif %}</label>{% endfor %}</div></div>
  </details>

  <script>
    (function () {
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      const resize = (input) => {
        if (!input.classList.contains('f')) return;
        const raw = input.value || input.placeholder || '';
        const text = input.classList.contains('upper') ? raw.toUpperCase() : raw;
        const style = getComputedStyle(input);
        ctx.font = `${style.fontStyle} ${style.fontWeight} ${style.fontSize} ${style.fontFamily}`;
        const width = ctx.measureText(text).width;
        input.style.width = Math.max(width + 16, 110) + 'px';
      };
      document.querySelectorAll('input.f[name], .grid input[name], .grid textarea[name]').forEach((el) => {
        resize(el);
        el.addEventListener('input', () => {
          resize(el);
          document.querySelectorAll(`[name="${CSS.escape(el.name)}"]`).forEach((mirror) => {
            if (mirror !== el) { mirror.value = el.value; resize(mirror); }
          });
        });
      });
    })();
  </script>
</body></html>
"""

PAGE = PAGE.replace("/*BASE_CSS*/", BASE_CSS)
FORM_PAGE = FORM_PAGE.replace("/*BASE_CSS*/", BASE_CSS)
PREVIEW_PAGE = PREVIEW_PAGE.replace("/*BASE_CSS*/", BASE_CSS)


GUEST_PAGE = r"""
<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Tra cứu hồ sơ thanh niên</title>
  <style>
    :root { color-scheme: light; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; color: #172033; background: #f5f7fb; }
    body { max-width: 900px; margin: 0 auto; padding: 28px; }
    h1 { color: #163d68; margin: 0 0 6px; } .muted { color: #637089; }
    .card { background: #fff; border: 1px solid #dbe3ee; border-radius: 12px; padding: 24px; margin: 16px 0; box-shadow: 0 2px 10px #1720330c; }
    label { display: flex; flex-direction: column; gap: 6px; font-weight: 600; }
    input, textarea, select, button { font: inherit; border-radius: 7px; border: 1px solid #bdc9d9; padding: 10px 12px; box-sizing: border-box; }
    input, textarea { width: 100%; background: #fff; }
    button, .button { background: #1e5b91; border: 0; color: #fff; cursor: pointer; text-decoration: none; display: inline-block; padding: 10px 16px; border-radius: 7px; white-space: nowrap; }
    .button.secondary { color: #1e5b91; background: #e9f1f8; }
    .notice { padding: 12px 14px; border-radius: 8px; margin: 12px 0; }
    .notice.error { background: #fdecec; color: #8f2f2f; }
    .notice.success { background: #e9f4eb; color: #265b31; }
    .notice.info { background: #e0edff; color: #163d68; border: 1px solid #b8d5ff; }
    .notice.warning { background: #fffbeb; color: #b45309; border: 1px solid #fef3c7; }
    .badge-lock { display: inline-block; padding: 2px 7px; border-radius: 4px; font-size: 11px; font-weight: 600; background: #fef3c7; color: #92400e; border: 1px solid #fde68a; margin-left: 6px; vertical-align: middle; }
    .locked-field { background: #f1f5f9 !important; border-color: #cbd5e1 !important; color: #475569 !important; cursor: not-allowed; }
    .diff-table { width: 100%; border-collapse: collapse; margin-top: 8px; font-size: 13.5px; background: #fff; border-radius: 6px; overflow: hidden; border: 1px solid #e2e8f0; }
    .diff-table th, .diff-table td { padding: 9px 12px; border-bottom: 1px solid #e2e8f0; text-align: left; }
    .diff-table th { background: #f8fafc; font-weight: 600; color: #475569; }
    .diff-old { color: #b91c1c; background: #fff1f2; }
    .diff-old del { text-decoration: line-through; }
    .diff-new { color: #15803d; background: #f0fdf4; font-weight: 600; }
    .diff-new ins { text-decoration: none; }
    .search-box { display: flex; gap: 12px; align-items: end; }
    .search-box label { flex: 1; }
    .section-card { border: 1px solid #dbe3ee; border-radius: 9px; margin: 14px 0; overflow: hidden; }
    .section-card summary { cursor: pointer; display: flex; justify-content: space-between; gap: 12px; padding: 14px 16px; color: #163d68; font-weight: 700; background: #f7f9fc; }
    .section-card[open] summary { border-bottom: 1px solid #dbe3ee; background: #eef4fa; }
    .field-count { color: #637089; font-size: 14px; font-weight: 500; }
    .section-body { padding: 16px; }
    .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(250px, 1fr)); gap: 14px; }
    .wide { grid-column: 1 / -1; }
    textarea { min-height: 84px; resize: vertical; }
    .actions { display: flex; gap: 10px; flex-wrap: wrap; margin-top: 18px; }
    .required { color: #a52a2a; }
    .readonly-field { background: #f7f9fc; border-color: #dbe3ee; color: #344a66; }
    .info-tooltip { position: relative; display: inline-block; cursor: help; }
    .info-tooltip .tooltip-text { visibility: hidden; background: #163d68; color: #fff; text-align: center; padding: 8px 12px; border-radius: 6px; font-size: 13px; font-weight: 400; position: absolute; z-index: 1; bottom: 125%; left: 50%; transform: translateX(-50%); white-space: nowrap; box-shadow: 0 2px 8px rgba(0,0,0,.15); opacity: 0; transition: opacity .2s; }
    .info-tooltip .tooltip-text::after { content: ""; position: absolute; top: 100%; left: 50%; margin-left: -5px; border: 5px solid transparent; border-top-color: #163d68; }
    .info-tooltip:hover .tooltip-text, .info-tooltip:focus .tooltip-text { visibility: visible; opacity: 1; }
    @media (max-width: 700px) {
      body { padding: 14px; }
      .search-box { flex-direction: column; align-items: stretch; }
      .grid { grid-template-columns: 1fr; }
      .info-tooltip .tooltip-text { white-space: normal; min-width: 200px; left: 0; transform: none; }
    }
  </style>
</head>
<body>
  <h1>🔍 Tra cứu hồ sơ thanh niên</h1>
  <p class="muted">Nhập số CCCD để kiểm tra thông tin hồ sơ hoặc tạo mới</p>
  {% with messages = get_flashed_messages(with_categories=true) %}
    {% for category, message in messages %}
      <p class="notice {{ 'error' if category == 'error' else 'success' if category == 'success' else 'info' }}">{{ message }}</p>
    {% endfor %}
  {% endwith %}
  <div class="card">
    <form action="{{ url_for('guest_lookup_post') }}" method="post">
      <input type="hidden" name="csrf_token" value="{{ csrf }}">
      <div class="search-box">
        <label>Số căn cước công dân (CCCD)
          <input type="text" name="cccd" value="{{ cccd }}" placeholder="Nhập 12 chữ số CCCD" pattern="[0-9]{12}" maxlength="12" inputmode="numeric" title="CCCD gồm 12 chữ số" required autofocus>
        </label>
        <button type="submit">Tra cứu</button>
      </div>
    </form>
  </div>

  {% if mode == 'readonly' and record %}
    {% if pending_request %}
    <div class="notice warning">
      <strong>🔒 Yêu cầu chỉnh sửa đang chờ phê duyệt:</strong>
      <p style="margin: 4px 0 0;">Bạn đã gửi yêu cầu cập nhật thông tin lúc <strong>{{ pending_request.submitted_at[:19].replace('T', ' ') }}</strong>. Chức năng gửi chỉnh sửa tạm thời bị khóa cho đến khi Quản trị viên xét duyệt yêu cầu này.</p>
    </div>
    <div class="card" style="border-left: 4px solid #f59e0b;">
      <h3 style="margin-top: 0; color: #163d68; font-size: 16px;">Chi tiết các thông tin bạn đã gửi thay đổi (đang chờ duyệt):</h3>
      <table class="diff-table">
        <thead>
          <tr>
            <th>Trường thông tin</th>
            <th>Giá trị cũ</th>
            <th>Giá trị mới đề xuất</th>
          </tr>
        </thead>
        <tbody>
          {% for change in pending_request.changes %}
          <tr>
            <td><strong>{{ change.field }}</strong></td>
            <td class="diff-old"><del>{{ change['from'] or '(trống)' }}</del></td>
            <td class="diff-new"><ins>{{ change.to or '(trống)' }}</ins></td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>

    <!-- Read-only view while locked -->
    <p class="muted">Dưới đây là thông tin hiện tại của hồ sơ trong hệ thống:</p>
    {% for section in sections %}
    <details class="section-card" {% if loop.first %}open{% endif %}>
      <summary><span>{{ section.name }}</span><span class="field-count">{{ section.fields|length }} trường</span></summary>
      <div class="section-body"><div class="grid">
        {% for field in section.fields %}
        <label class="{{ 'wide' if field.input_type == 'textarea' else '' }}">
          <span>
            {{ field.label }}
            {% if field.is_identity_critical %}
              <span class="badge-lock">🔒</span>
            {% endif %}
          </span>
          {% if field.input_type == 'textarea' %}
          <textarea class="readonly-field locked-field" readonly>{{ values.get(field.name, '') }}</textarea>
          {% else %}
          <input type="{{ field.input_type }}" class="readonly-field locked-field" value="{{ values.get(field.name, '') }}" readonly>
          {% endif %}
        </label>
        {% endfor %}
      </div></div>
    </details>
    {% endfor %}

    {% else %}
    <!-- User is unlocked and can edit general profile fields -->
    {% if latest_request and latest_request.status == 'rejected' %}
    <div class="notice error">
      <strong>⚠️ Yêu cầu cập nhật gần nhất đã bị từ chối</strong> (lúc {{ latest_request.reviewed_at[:19].replace('T', ' ') }})
      {% if latest_request.reviewer_note %}
      <p style="margin: 4px 0 0;"><strong>Lý do từ chối:</strong> {{ latest_request.reviewer_note }}</p>
      {% endif %}
      <p style="margin: 4px 0 0;" class="muted">Hệ thống đã tự động mở khóa. Bạn có thể chỉnh sửa lại thông tin chính xác bên dưới và gửi lại yêu cầu.</p>
    </div>
    {% elif latest_request and latest_request.status == 'approved' %}
    <div class="notice success">
      <strong>✅ Yêu cầu cập nhật gần nhất của bạn đã được phê duyệt</strong> (lúc {{ latest_request.reviewed_at[:19].replace('T', ' ') }}).
      {% if latest_request.reviewer_note %}
      <p style="margin: 4px 0 0;"><strong>Ghi chú:</strong> {{ latest_request.reviewer_note }}</p>
      {% endif %}
      <p style="margin: 4px 0 0;">Dữ liệu bên dưới đã được cập nhật chính thức.</p>
    </div>
    {% else %}
    <div class="notice info">
      <span class="info-tooltip" tabindex="0">
        ℹ️ Hồ sơ đã tồn tại — Cập nhật thông tin hồ sơ:
        <span class="tooltip-text">Kiểm tra thông tin và liên hệ admin nếu cần sửa đổi</span>
      </span>
      Bạn có thể chỉnh sửa các trường thông tin chung bên dưới và bấm <strong>"Gửi yêu cầu cập nhật"</strong>. Các trường định danh quan trọng (Họ tên, Ngày sinh, CCCD) không thể tự chỉnh sửa để bảo đảm an toàn.
    </div>
    {% endif %}

    <form action="{{ url_for('guest_update_request') }}" method="post">
      <input type="hidden" name="csrf_token" value="{{ csrf }}">
      <input type="hidden" name="cccd" value="{{ cccd }}">
      <input type="hidden" name="signature" value="{{ signature }}">
      {% for section in sections %}
      <details class="section-card" {% if loop.first %}open{% endif %}>
        <summary><span>{{ section.name }}</span><span class="field-count">{{ section.fields|length }} trường</span></summary>
        <div class="section-body"><div class="grid">
          {% for field in section.fields %}
          <label class="{{ 'wide' if field.input_type == 'textarea' else '' }}">
            <span>
              {{ field.label }}
              {% if field.is_identity_critical %}
                <span class="badge-lock" title="Trường định danh quan trọng - Không thể tự sửa đổi">🔒</span>
              {% elif field.required %}
                <span class="required">*</span>
              {% endif %}
            </span>
            {% if field.is_identity_critical %}
              {% if field.input_type == 'textarea' %}
              <textarea name="{{ field.name }}" class="readonly-field locked-field" readonly title="Trường định danh không thể sửa đổi">{{ values.get(field.name, '') }}</textarea>
              {% else %}
              <input type="{{ field.input_type }}" name="{{ field.name }}" class="readonly-field locked-field" value="{{ values.get(field.name, '') }}" readonly title="Trường định danh không thể sửa đổi">
              {% endif %}
            {% else %}
              {% if field.input_type == 'textarea' %}
              <textarea name="{{ field.name }}">{{ values.get(field.name, '') }}</textarea>
              {% else %}
              <input type="{{ field.input_type }}" name="{{ field.name }}" value="{{ values.get(field.name, '') }}">
              {% endif %}
            {% endif %}
          </label>
          {% endfor %}
        </div></div>
      </details>
      {% endfor %}
      {% if errors %}
      <div class="notice error"><strong>Chưa thể gửi yêu cầu:</strong><ul>{% for error in errors %}<li>{{ error }}</li>{% endfor %}</ul></div>
      {% endif %}
      <div class="actions">
        <button type="submit">Gửi yêu cầu cập nhật</button>
        <a class="button secondary" href="{{ url_for('guest_lookup') }}">Quay lại</a>
      </div>
    </form>
    {% endif %}

  {% elif mode == 'confirm' %}
  <div class="card">
    <p><strong>Chưa có hồ sơ</strong> với CCCD <strong>{{ cccd }}</strong>.</p>
    <p class="muted">Bạn có muốn thêm thông tin của mình vào hệ thống không? Sau khi gửi, hồ sơ chỉ xem được, không tự sửa lại được.</p>
    <form action="{{ url_for('guest_start_create') }}" method="post" class="actions">
      <input type="hidden" name="csrf_token" value="{{ csrf }}">
      <input type="hidden" name="cccd" value="{{ cccd }}">
      <button type="submit">Có, thêm thông tin của tôi</button>
      <a class="button secondary" href="{{ url_for('guest_lookup') }}">Không, quay lại</a>
    </form>
  </div>

  {% elif mode == 'create' %}
  <p class="notice info">Không tìm thấy hồ sơ với CCCD <strong>{{ cccd }}</strong>. Vui lòng điền thông tin bên dưới để tạo hồ sơ mới.</p>
  <form action="{{ url_for('guest_save') }}" method="post">
    <input type="hidden" name="csrf_token" value="{{ csrf }}">
    <input type="hidden" name="cccd" value="{{ cccd }}">
    <input type="hidden" name="signature" value="{{ signature }}">
    {% for section in sections %}
    <details class="section-card" {% if loop.first %}open{% endif %}>
      <summary><span>{{ section.name }}</span><span class="field-count">{{ section.fields|length }} trường</span></summary>
      <div class="section-body"><div class="grid">
        {% for field in section.fields %}
        <label class="{{ 'wide' if field.input_type == 'textarea' else '' }}">
          {{ field.label }}{% if field.required %} <span class="required">*</span>{% endif %}
          {% if field.input_type == 'textarea' %}
          <textarea name="{{ field.name }}" {% if field.name == cccd_field_name %}readonly{% endif %}>{{ values.get(field.name, '') }}</textarea>
          {% else %}
          <input type="{{ field.input_type }}" name="{{ field.name }}"{% if field.header == 'Căn cước' %} maxlength="12" inputmode="numeric"{% endif %} value="{{ values.get(field.name, '') }}" {% if field.required %}required{% endif %} {% if field.name == cccd_field_name %}readonly{% endif %}>
          {% endif %}
        </label>
        {% endfor %}
      </div></div>
    </details>
    {% endfor %}
    {% if errors %}
    <div class="notice error"><strong>Chưa thể lưu hồ sơ:</strong><ul>{% for error in errors %}<li>{{ error }}</li>{% endfor %}</ul></div>
    {% endif %}
    <div class="actions">
      <button type="submit">Gửi hồ sơ</button>
      <a class="button secondary" href="{{ url_for('guest_lookup') }}">Quay lại</a>
    </div>
  </form>
  {% endif %}
  <p class="muted" style="text-align:center;margin-top:28px"><a href="{{ url_for('login') }}">Cán bộ đăng nhập</a></p>
</body>
</html>
"""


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
    return render_template_string(
        PREVIEW_PAGE,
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
        form_url=url_for("edit_person", stt=record["stt"]) if record else url_for("new_person"),
    )


def render_guest_form(mode, cccd="", record=None, values=None, errors=None, pending_request=None, latest_request=None):
    """Render the guest lookup page in readonly or create mode."""
    from quan_ly_ho_so.forms.fields import field_definitions, form_values
    from quan_ly_ho_so.approvals import (
        get_latest_request_by_cccd,
        get_pending_request_by_cccd,
        is_identity_critical,
    )
    definitions = field_definitions()
    for field in definitions:
        field["is_identity_critical"] = is_identity_critical(field["header"])

    grouped = []
    for section_name, _ in FORM_GROUPS:
        grouped.append({
            "name": section_name,
            "fields": [field for field in definitions if field["section"] == section_name],
        })
    # Determine the CCCD field name
    cccd_column = state["headers"].get("Căn cước")
    cccd_field_name = f"column_{cccd_column}" if cccd_column else ""
    if values is None:
        if mode == "readonly" and record:
            values = form_values(record)
        elif mode == "create":
            values = form_values(None)
            # Pre-fill CCCD
            if cccd_field_name:
                values[cccd_field_name] = cccd
        else:
            values = {}

    if record and cccd:
        if pending_request is None:
            pending_request = get_pending_request_by_cccd(cccd)
        if latest_request is None:
            latest_request = get_latest_request_by_cccd(cccd)

    return render_template_string(
        GUEST_PAGE,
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


AUDIT_LOG_PAGE = r"""
<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Nhật ký hoạt động · Quản lý hồ sơ thanh niên</title>
  <style>
    :root { color-scheme: light; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; color: #172033; background: #f5f7fb; }
    body { max-width: 1240px; margin: 0 auto; padding: 28px; } h1 { margin: 0 0 6px; color: #163d68; }
    .muted { color: #637089; } .status { font-size: 14px; color: #637089; }
    .card { background: #fff; border: 1px solid #dbe3ee; border-radius: 12px; padding: 20px; margin: 16px 0; box-shadow: 0 2px 10px #1720330c; }
    button, .button { font: inherit; background: #1e5b91; border: 0; color: #fff; cursor: pointer; text-decoration: none; display: inline-flex; align-items: center; justify-content: center; padding: 10px 14px; border-radius: 7px; white-space: nowrap; font-size: 14px; box-sizing: border-box; }
    .button.secondary { color: #1e5b91; background: #e9f1f8; }
    .button.active { background: #163d68; font-weight: 600; cursor: default; }
    .button.disabled { opacity: 0.45; pointer-events: none; }
    .table-wrap { overflow-x: auto; } table { width: 100%; min-width: 700px; border-collapse: collapse; } th, td { text-align: left; padding: 10px; border-bottom: 1px solid #e4e9f0; vertical-align: top; font-size: 14px; }
    th { color: #344a66; background: #eef3f8; }
    .badge { display: inline-block; padding: 2px 8px; border-radius: 10px; font-size: 12px; font-weight: 600; }
    .badge.create { background: #e0f7e9; color: #1a7f37; }
    .badge.update { background: #fff3cd; color: #856404; }
    .badge.delete { background: #fdecec; color: #8f2f2f; }
    .badge.restore { background: #e3f2fd; color: #0d47a1; }
    .badge.export { background: #f3e5f5; color: #6a1b9a; }
    .badge.request_update { background: #e0f2fe; color: #0369a1; }
    .badge.approve_update { background: #dcfce7; color: #15803d; }
    .badge.reject_update { background: #fee2e2; color: #b91c1c; }
    .change-list { font-size: 13px; color: #444; margin: 4px 0 0; padding: 0; list-style: none; }
    .change-list li { margin: 2px 0; }
    .change-list .field { font-weight: 600; color: #163d68; }
    .change-list .old { color: #8f2f2f; text-decoration: line-through; }
    .change-list .new { color: #1a7f37; }
    .pagination { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 16px; align-items: center; }
    .pagination .page-info { margin-left: auto; font-size: 13px; color: #637089; }
    .page-ellipsis { padding: 8px 4px; color: #8898aa; font-weight: bold; }
    .actions { display: flex; gap: 10px; flex-wrap: wrap; align-items: center; margin-bottom: 16px; }

    /* Search & Filters UI */
    .filter-card { padding: 18px 20px; }
    .search-row { display: flex; gap: 10px; margin-bottom: 14px; }
    .search-input-wrap { flex: 1; position: relative; }
    .search-input-wrap input { width: 100%; box-sizing: border-box; font: inherit; font-size: 14px; padding: 10px 12px; border: 1px solid #ccd6e3; border-radius: 7px; background: #fff; }
    .search-input-wrap input:focus { outline: none; border-color: #1e5b91; box-shadow: 0 0 0 2px #1e5b9122; }
    .filter-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; align-items: end; }
    .filter-group { display: flex; flex-direction: column; gap: 4px; }
    .filter-group label { font-size: 13px; font-weight: 600; color: #344a66; }
    .filter-group input, .filter-group select { font: inherit; font-size: 14px; padding: 8px 10px; border: 1px solid #ccd6e3; border-radius: 6px; background: #fff; color: #172033; box-sizing: border-box; width: 100%; }
    .filter-group input:focus, .filter-group select:focus { outline: none; border-color: #1e5b91; box-shadow: 0 0 0 2px #1e5b9122; }
    .filter-actions { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; margin-top: 14px; padding-top: 12px; border-top: 1px dashed #e4e9f0; }

    @media (max-width: 700px) {
      body { padding: 14px; }
      .search-row { flex-direction: column; }
      .pagination .page-info { width: 100%; margin-left: 0; text-align: center; }
    }
  </style>
</head>
<body>
  <h1>Nhật ký hoạt động</h1>
  <p class="muted">{% if stt %}Lịch sử thao tác cho riêng hồ sơ STT {{ stt }}{% else %}Lịch sử thao tác tạo, sửa, xóa hồ sơ thanh niên{% endif %}</p>
  <div class="actions">
    {% if current_user and current_user.is_admin %}
      <a class="button secondary" href="{{ url_for('admin_approvals_queue') }}">Hàng đợi duyệt</a>
      <a class="button secondary" href="{{ url_for('admin_dashboard') }}">← Quản trị người dùng</a>
    {% endif %}
    <a class="button secondary" href="{{ url_for('index') }}">← Danh sách hồ sơ</a>
    {% if stt or has_filters %}
      <a class="button secondary" href="{{ reset_url }}">Xem toàn bộ nhật ký</a>
    {% endif %}
  </div>

  <div class="card filter-card">
    <form method="get" action="{{ request.path }}">
      <!-- Tìm kiếm: Người thực hiện, STT, Họ tên -->
      <div class="search-row">
        <div class="search-input-wrap">
          <input type="text" name="q" value="{{ q }}" placeholder="🔍 Tìm kiếm theo Người thực hiện, STT, Họ tên..." aria-label="Tìm kiếm Người thực hiện, STT, Họ tên">
        </div>
        <button type="submit" class="button">Tìm kiếm</button>
      </div>

      <!-- Bộ lọc: Thời gian, Người thực hiện, Hành động -->
      <div class="filter-grid">
        <div class="filter-group">
          <label for="filter-date-from">Thời gian từ:</label>
          <input type="date" id="filter-date-from" name="date_from" value="{{ date_from }}">
        </div>
        <div class="filter-group">
          <label for="filter-date-to">Thời gian đến:</label>
          <input type="date" id="filter-date-to" name="date_to" value="{{ date_to }}">
        </div>
        <div class="filter-group">
          <label for="filter-user">Người thực hiện:</label>
          <select id="filter-user" name="username">
            <option value="">Tất cả người thực hiện</option>
            {% for u in performers %}
            <option value="{{ u }}" {% if username == u %}selected{% endif %}>{{ u }}</option>
            {% endfor %}
          </select>
        </div>
        <div class="filter-group">
          <label for="filter-action">Hành động:</label>
          <select id="filter-action" name="action">
            <option value="">Tất cả hành động</option>
            <option value="create" {% if action == 'create' %}selected{% endif %}>Tạo mới</option>
            <option value="update" {% if action == 'update' %}selected{% endif %}>Cập nhật</option>
            <option value="delete" {% if action == 'delete' %}selected{% endif %}>Xóa mềm</option>
            <option value="restore" {% if action == 'restore' %}selected{% endif %}>Khôi phục</option>
            <option value="export" {% if action == 'export' %}selected{% endif %}>Xuất file</option>
          </select>
        </div>
        <div class="filter-group">
          <label for="filter-stt">STT hồ sơ:</label>
          <input type="text" id="filter-stt" name="stt" value="{{ stt }}" placeholder="Lọc theo STT...">
        </div>
      </div>

      <div class="filter-actions">
        <button type="submit" class="button">Áp dụng bộ lọc</button>
        {% if has_filters %}
        <a class="button secondary" href="{{ reset_url }}">Xóa bộ lọc</a>
        {% endif %}
      </div>
    </form>
  </div>

  <p class="status">Tổng cộng {{ total }} lượt thao tác{% if stt %} cho hồ sơ STT {{ stt }}{% endif %}</p>
  <div class="card">
    <div class="table-wrap">
      <table>
        <thead><tr><th>Thời gian</th><th>Người thực hiện</th><th>Hành động</th><th>STT</th><th>Họ tên</th><th>Chi tiết thay đổi</th></tr></thead>
        <tbody>
          {% for entry in entries %}
          <tr>
            <td>{{ entry.timestamp[:19].replace('T', ' ') }}</td>
            <td><strong>{{ entry.username }}</strong></td>
            <td>
              {% if entry.action == 'create' %}<span class="badge create">Tạo mới</span>
              {% elif entry.action == 'update' %}<span class="badge update">Cập nhật</span>
              {% elif entry.action == 'delete' %}<span class="badge delete">Xóa mềm</span>
              {% elif entry.action == 'restore' %}<span class="badge restore">Khôi phục</span>
              {% elif entry.action == 'export' %}<span class="badge export">Xuất file</span>
              {% elif entry.action == 'request_update' %}<span class="badge request_update">Yêu cầu sửa</span>
              {% elif entry.action == 'approve_update' %}<span class="badge approve_update">Duyệt yêu cầu</span>
              {% elif entry.action == 'reject_update' %}<span class="badge reject_update">Từ chối yêu cầu</span>
              {% else %}<span class="badge">{{ entry.action }}</span>{% endif %}
            </td>
            <td>{{ entry.stt }}</td>
            <td>{{ entry.record_name }}</td>
            <td>
              {% if entry.details and entry.details.changes is defined %}
                <ul class="change-list">
                  {% for change in entry.details.changes %}
                  <li><span class="field">{{ change.field }}</span>: <span class="old">{{ change['from'] or '(trống)' }}</span> → <span class="new">{{ change.to or '(trống)' }}</span></li>
                  {% endfor %}
                </ul>
              {% elif entry.details and entry.details.fields is defined %}
                <ul class="change-list">
                  {% for field, value in entry.details.fields.items() %}
                  <li><span class="field">{{ field }}</span>: <span class="new">{{ value }}</span></li>
                  {% endfor %}
                </ul>
              {% elif entry.details and entry.details.reason is defined %}
                <span class="muted">{{ entry.details.reason }}</span>
              {% endif %}
              {% if entry.details and entry.details.admin_note %}
                <div style="margin-top: 4px; font-size: 13px; color: #163d68;"><strong>Ghi chú:</strong> {{ entry.details.admin_note }}</div>
              {% elif entry.details and entry.details.rejection_reason %}
                <div style="margin-top: 4px; font-size: 13px; color: #8f2f2f;"><strong>Lý do từ chối:</strong> {{ entry.details.rejection_reason }}</div>
              {% endif %}
            </td>
          </tr>
          {% else %}
          <tr><td colspan="6">Chưa có lượt thao tác nào{% if stt %} cho hồ sơ STT {{ stt }}{% endif %}.</td></tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
    {% if pages > 1 %}
    <nav class="pagination">
      {% if page > 1 %}
      <a class="button secondary" href="{{ audit_page_url(page - 1) }}">← Trước</a>
      {% else %}
      <span class="button secondary disabled">← Trước</span>
      {% endif %}

      {% for p in page_range %}
        {% if p == '...' %}
        <span class="page-ellipsis">…</span>
        {% else %}
        <a class="button {{ 'secondary' if p != page else '' }}" href="{{ audit_page_url(p) }}">{{ p }}</a>
        {% endif %}
      {% endfor %}

      {% if page < pages %}
      <a class="button secondary" href="{{ audit_page_url(page + 1) }}">Sau →</a>
      {% else %}
      <span class="button secondary disabled">Sau →</span>
      {% endif %}

      <span class="page-info">Trang {{ page }} / {{ pages }} (Tối đa 50 dòng/trang)</span>
    </nav>
    {% endif %}
  </div>
</body>
</html>
"""


def page_url(page_number, params):
    query = dict(params)
    query["page"] = page_number
    return url_for("index", **query)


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
