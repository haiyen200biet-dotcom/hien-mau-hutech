import os
import sqlite3
from datetime import date, datetime
from functools import wraps
from io import BytesIO

from flask import Flask, flash, redirect, render_template, request, send_file, session, url_for
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from werkzeug.security import check_password_hash, generate_password_hash

from database import get_db, init_db

app = Flask(__name__)
app.secret_key = (os.environ.get("SECRET_KEY") or "").strip() or "hutech-hien-mau-2026-dev"

init_db()


def tinh_tuoi(ngay_sinh_str, ngay_moc=None):
    ns = datetime.strptime(ngay_sinh_str, "%Y-%m-%d").date()
    moc = ngay_moc or date.today()
    return moc.year - ns.year - ((moc.month, moc.day) < (ns.month, ns.day))


def kiem_tra_can_nang_the_tich(can_nang, the_tich):
    nguong = {250: 42.0, 350: 45.0, 450: 50.0}
    if the_tich not in nguong:
        return "Thể tích hiến máu chỉ chấp nhận 250, 350 hoặc 450 ml."
    if can_nang < nguong[the_tich]:
        return f"Cân nặng ({can_nang} kg) không đạt mức tối thiểu {nguong[the_tich]} kg cho {the_tich} ml."
    return None


def kiem_tra_khoang_cach_84_ngay(conn, ma_so, ngay_dot_moi_str, exclude_ma_phieu=None):
    ngay_moi = datetime.strptime(ngay_dot_moi_str, "%Y-%m-%d").date()
    query = """
        SELECT p.ma_phieu, d.ngay_to_chuc, d.ten_dot
        FROM PHIEU_HIEN_MAU p
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        WHERE p.ma_so = ? AND p.trang_thai_hien = 'Đã hiến'
    """
    params = [ma_so]
    if exclude_ma_phieu is not None:
        query += " AND p.ma_phieu != ?"
        params.append(exclude_ma_phieu)

    for row in conn.execute(query, params).fetchall():
        ngay_cu = datetime.strptime(row["ngay_to_chuc"], "%Y-%m-%d").date()
        khoang_cach = abs((ngay_moi - ngay_cu).days)
        if khoang_cach < 84:
            return (
                f"Vi phạm ràng buộc 84 ngày: gần nhất đã hiến vào {row['ngay_to_chuc']} "
                f"({row['ten_dot']}), cách {khoang_cach} ngày (< 84 ngày)."
            )
    return None


def cap_gcn_neu_chua_co(conn, ma_phieu, ngay_cap, noi_cap):
    existing = conn.execute(
        "SELECT ma_gcn FROM GIAY_CHUNG_NHAN WHERE ma_phieu = ?", (ma_phieu,)
    ).fetchone()
    if existing:
        return
    nam = ngay_cap[:4]
    ma_gcn = f"GCN{nam}-{ma_phieu:04d}"
    so_the = f"TMHH-{nam}-{ma_phieu:04d}"
    conn.execute(
        """
        INSERT INTO GIAY_CHUNG_NHAN (ma_gcn, ma_phieu, ngay_cap, so_the_hien_mau, noi_cap)
        VALUES (?, ?, ?, ?, ?)
        """,
        (ma_gcn, ma_phieu, ngay_cap, so_the, noi_cap),
    )


def format_integrity_error(err):
    msg = str(err).lower()
    if "cccd" in msg:
        return "Số CCCD này đã tồn tại trong hệ thống."
    if "email" in msg:
        return "Email này đã được sử dụng."
    if "ma_nguoi_dung" in msg or "ma_so" in msg:
        return "Mã số (MSSV / Mã GV) này đã tồn tại."
    return f"Lỗi ràng buộc dữ liệu: {err}"


def build_excel(sheet_title, headers, rows, filename):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31]

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="0054A6", end_color="0054A6", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    for row_data in rows:
        ws.append(list(row_data))

    for r_idx in range(2, len(rows) + 2):
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))
        for r_idx in range(2, len(rows) + 2):
            val = ws.cell(row=r_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 48)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def login_required(f):
    @wraps(f)
    def wrapper(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return wrapper


def admin_required(f):
    @wraps(f)
    def wrapper(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        if session.get("role") != "ADMIN":
            flash("Bạn không có quyền truy cập chức năng quản trị.", "error")
            return redirect(url_for("campaigns"))
        return f(*args, **kwargs)
    return wrapper


@app.route("/")
def index():
    if "user_id" not in session:
        return redirect(url_for("login"))
    if session.get("role") == "ADMIN":
        return redirect(url_for("dashboard"))
    return redirect(url_for("campaigns"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        conn = get_db()
        user = conn.execute(
            "SELECT * FROM TAI_KHOAN WHERE ma_nguoi_dung = ?", (username,)
        ).fetchone()

        if user and user["trang_thai"] == 1 and check_password_hash(user["mat_khau"], password):
            profile = conn.execute(
                "SELECT ho_ten FROM NGUOI_HIEN_MAU WHERE ma_so = ?", (username,)
            ).fetchone()
            session["user_id"] = user["ma_nguoi_dung"]
            session["role"] = user["vai_tro"]
            session["full_name"] = profile["ho_ten"] if profile else "Quản trị viên Hệ thống"
            conn.close()
            if user["vai_tro"] == "ADMIN":
                return redirect(url_for("dashboard"))
            return redirect(url_for("campaigns"))

        conn.close()
        flash("Mã đăng nhập hoặc mật khẩu không đúng.", "error")

    return render_template("login.html")


@app.route("/register", methods=["GET", "POST"])
def register():
    conn = get_db()
    khoa_list = conn.execute("SELECT * FROM KHOA_DONVI ORDER BY ten_khoa").fetchall()

    if request.method == "POST":
        ma_so = request.form.get("ma_so", "").strip()
        ho_ten = request.form.get("ho_ten", "").strip()
        gioi_tinh = request.form.get("gioi_tinh", "Nam")
        ngay_sinh = request.form.get("ngay_sinh", "").strip()
        cccd = request.form.get("cccd", "").strip()
        so_dien_thoai = request.form.get("so_dien_thoai", "").strip()
        email = request.form.get("email", "").strip()
        loai_doi_tuong = request.form.get("loai_doi_tuong", "Sinh viên")
        lop_hoac_chuc_vu = request.form.get("lop_hoac_chuc_vu", "").strip()
        ma_khoa = request.form.get("ma_khoa", "CNTT")
        nhom_mau = request.form.get("nhom_mau", "Chưa rõ")
        yeu_to_rh = request.form.get("yeu_to_rh", "Chưa rõ")
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        try:
            can_nang = float(request.form.get("can_nang", 0))
        except ValueError:
            can_nang = 0

        error = None
        if not all([ma_so, ho_ten, ngay_sinh, cccd, so_dien_thoai, email, lop_hoac_chuc_vu]):
            error = "Vui lòng nhập đầy đủ các trường có dấu *."
        elif ma_so.lower() == "admin":
            error = "Không được đăng ký mã số trùng với tài khoản quản trị."
        elif len(password) < 6:
            error = "Mật khẩu phải có ít nhất 6 ký tự."
        elif password != confirm_password:
            error = "Mật khẩu xác nhận không khớp."
        elif can_nang <= 0:
            error = "Cân nặng phải lớn hơn 0."
        else:
            try:
                tuoi = tinh_tuoi(ngay_sinh)
                if tuoi < 18 or tuoi > 60:
                    error = f"Người hiến máu phải từ 18 đến 60 tuổi (hiện tại {tuoi} tuổi)."
            except ValueError:
                error = "Ngày sinh không hợp lệ."

        if error:
            conn.close()
            flash(error, "error")
            return render_template("register.html", khoa_list=khoa_list)

        vai_tro = "GIANG_VIEN" if loai_doi_tuong == "Giảng viên" else "SINH_VIEN"
        try:
            conn.execute(
                "INSERT INTO TAI_KHOAN (ma_nguoi_dung, mat_khau, vai_tro, trang_thai) VALUES (?, ?, ?, 1)",
                (ma_so, generate_password_hash(password), vai_tro),
            )
            conn.execute("""
                INSERT INTO NGUOI_HIEN_MAU
                (ma_so, ho_ten, gioi_tinh, ngay_sinh, cccd, so_dien_thoai, email,
                 loai_doi_tuong, lop_hoac_chuc_vu, ma_khoa, nhom_mau, yeu_to_rh, can_nang)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (ma_so, ho_ten, gioi_tinh, ngay_sinh, cccd, so_dien_thoai, email,
                  loai_doi_tuong, lop_hoac_chuc_vu, ma_khoa, nhom_mau, yeu_to_rh, can_nang))
            conn.commit()
            conn.close()
            flash("Đăng ký tài khoản thành công! Hãy đăng nhập bằng mã số và mật khẩu vừa tạo.", "success")
            return redirect(url_for("login"))
        except sqlite3.IntegrityError as e:
            conn.rollback()
            conn.close()
            flash(format_integrity_error(e), "error")
            return render_template("register.html", khoa_list=khoa_list)

    conn.close()
    return render_template("register.html", khoa_list=khoa_list)


@app.route("/change-password", methods=["GET", "POST"])
@login_required
def change_password():
    if request.method == "POST":
        old_pw = request.form.get("old_password", "")
        new_pw = request.form.get("new_password", "")
        confirm_pw = request.form.get("confirm_password", "")

        conn = get_db()
        user = conn.execute(
            "SELECT * FROM TAI_KHOAN WHERE ma_nguoi_dung = ?", (session["user_id"],)
        ).fetchone()

        if not user or not check_password_hash(user["mat_khau"], old_pw):
            flash("Mật khẩu hiện tại không đúng.", "error")
        elif len(new_pw) < 6:
            flash("Mật khẩu mới phải có ít nhất 6 ký tự.", "error")
        elif new_pw != confirm_pw:
            flash("Mật khẩu xác nhận không khớp.", "error")
        elif new_pw == old_pw:
            flash("Mật khẩu mới phải khác mật khẩu hiện tại.", "error")
        else:
            conn.execute(
                "UPDATE TAI_KHOAN SET mat_khau = ? WHERE ma_nguoi_dung = ?",
                (generate_password_hash(new_pw), session["user_id"]),
            )
            conn.commit()
            conn.close()
            flash("Đổi mật khẩu thành công!", "success")
            return redirect(url_for("index"))

        conn.close()

    return render_template("change_password.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/dashboard")
@admin_required
def dashboard():
    conn = get_db()
    tong_nguoi = conn.execute("SELECT COUNT(*) FROM NGUOI_HIEN_MAU").fetchone()[0]
    tong_sv = conn.execute("SELECT COUNT(*) FROM NGUOI_HIEN_MAU WHERE loai_doi_tuong = 'Sinh viên'").fetchone()[0]
    tong_gv = conn.execute("SELECT COUNT(*) FROM NGUOI_HIEN_MAU WHERE loai_doi_tuong = 'Giảng viên'").fetchone()[0]
    tong_dot = conn.execute("SELECT COUNT(*) FROM DOT_HIEN_MAU").fetchone()[0]
    tong_luot_hien = conn.execute("SELECT COUNT(*) FROM PHIEU_HIEN_MAU WHERE trang_thai_hien = 'Đã hiến'").fetchone()[0]
    tong_ml = conn.execute(
        "SELECT COALESCE(SUM(the_tich_ml), 0) FROM PHIEU_HIEN_MAU WHERE trang_thai_hien = 'Đã hiến'"
    ).fetchone()[0]

    nhom_mau_rows = conn.execute("""
        SELECT nhom_mau, COUNT(*) AS so_luong
        FROM NGUOI_HIEN_MAU
        GROUP BY nhom_mau
        ORDER BY CASE nhom_mau WHEN 'O' THEN 1 WHEN 'A' THEN 2 WHEN 'B' THEN 3 WHEN 'AB' THEN 4 ELSE 5 END
    """).fetchall()

    recent_donations = conn.execute("""
        SELECT p.ma_phieu, n.ho_ten, n.ma_so, n.loai_doi_tuong, d.ten_dot, d.ngay_to_chuc,
               p.the_tich_ml, p.trang_thai_hien
        FROM PHIEU_HIEN_MAU p
        JOIN NGUOI_HIEN_MAU n ON p.ma_so = n.ma_so
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        ORDER BY p.ma_phieu DESC
        LIMIT 6
    """).fetchall()
    conn.close()

    return render_template(
        "dashboard.html",
        tong_nguoi=tong_nguoi,
        tong_sv=tong_sv,
        tong_gv=tong_gv,
        tong_dot=tong_dot,
        tong_luot_hien=tong_luot_hien,
        tong_ml=tong_ml,
        nhom_mau_rows=nhom_mau_rows,
        recent_donations=recent_donations,
    )


@app.route("/donors")
@admin_required
def donors():
    q = request.args.get("q", "").strip()
    conn = get_db()
    khoa_list = conn.execute("SELECT * FROM KHOA_DONVI ORDER BY ten_khoa").fetchall()

    if q:
        like_q = f"%{q}%"
        rows = conn.execute("""
            SELECT n.*, k.ten_khoa
            FROM NGUOI_HIEN_MAU n
            JOIN KHOA_DONVI k ON n.ma_khoa = k.ma_khoa
            WHERE n.ma_so LIKE ? OR n.ho_ten LIKE ? OR n.lop_hoac_chuc_vu LIKE ? OR n.nhom_mau LIKE ?
            ORDER BY n.loai_doi_tuong, n.ma_so
        """, (like_q, like_q, like_q, like_q)).fetchall()
    else:
        rows = conn.execute("""
            SELECT n.*, k.ten_khoa
            FROM NGUOI_HIEN_MAU n
            JOIN KHOA_DONVI k ON n.ma_khoa = k.ma_khoa
            ORDER BY n.loai_doi_tuong, n.ma_so
        """).fetchall()
    conn.close()
    return render_template("donors.html", donors=rows, khoa_list=khoa_list, q=q)


@app.route("/donors/add", methods=["POST"])
@admin_required
def donor_add():
    ma_so = request.form.get("ma_so", "").strip()
    ho_ten = request.form.get("ho_ten", "").strip()
    gioi_tinh = request.form.get("gioi_tinh", "Nam")
    ngay_sinh = request.form.get("ngay_sinh", "").strip()
    cccd = request.form.get("cccd", "").strip()
    so_dien_thoai = request.form.get("so_dien_thoai", "").strip()
    email = request.form.get("email", "").strip()
    loai_doi_tuong = request.form.get("loai_doi_tuong", "Sinh viên")
    lop_hoac_chuc_vu = request.form.get("lop_hoac_chuc_vu", "").strip()
    ma_khoa = request.form.get("ma_khoa", "CNTT")
    nhom_mau = request.form.get("nhom_mau", "Chưa rõ")
    yeu_to_rh = request.form.get("yeu_to_rh", "Chưa rõ")

    try:
        can_nang = float(request.form.get("can_nang", 0))
    except ValueError:
        flash("Cân nặng phải là số hợp lệ.", "error")
        return redirect(url_for("donors"))

    if not ma_so or not ho_ten or not ngay_sinh or not cccd or not email:
        flash("Vui lòng nhập đầy đủ các trường bắt buộc.", "error")
        return redirect(url_for("donors"))

    try:
        tuoi = tinh_tuoi(ngay_sinh)
    except ValueError:
        flash("Ngày sinh không đúng định dạng YYYY-MM-DD.", "error")
        return redirect(url_for("donors"))

    if tuoi < 18 or tuoi > 60:
        flash(f"Người hiến máu phải từ 18 đến 60 tuổi (hiện tại {tuoi} tuổi).", "error")
        return redirect(url_for("donors"))

    if can_nang <= 0:
        flash("Cân nặng phải lớn hơn 0.", "error")
        return redirect(url_for("donors"))

    vai_tro = "GIANG_VIEN" if loai_doi_tuong == "Giảng viên" else "SINH_VIEN"
    conn = get_db()
    try:
        conn.execute(
            "INSERT INTO TAI_KHOAN (ma_nguoi_dung, mat_khau, vai_tro, trang_thai) VALUES (?, ?, ?, 1)",
            (ma_so, generate_password_hash("123456"), vai_tro),
        )
        conn.execute("""
            INSERT INTO NGUOI_HIEN_MAU
            (ma_so, ho_ten, gioi_tinh, ngay_sinh, cccd, so_dien_thoai, email,
             loai_doi_tuong, lop_hoac_chuc_vu, ma_khoa, nhom_mau, yeu_to_rh, can_nang)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (ma_so, ho_ten, gioi_tinh, ngay_sinh, cccd, so_dien_thoai, email,
              loai_doi_tuong, lop_hoac_chuc_vu, ma_khoa, nhom_mau, yeu_to_rh, can_nang))
        conn.commit()
        flash(f"Đã thêm {ho_ten} ({ma_so}). Mật khẩu mặc định: 123456.", "success")
    except sqlite3.IntegrityError as e:
        conn.rollback()
        flash(format_integrity_error(e), "error")
    finally:
        conn.close()
    return redirect(url_for("donors"))


@app.route("/donors/edit/<ma_so>", methods=["POST"])
@admin_required
def donor_edit(ma_so):
    ho_ten = request.form.get("ho_ten", "").strip()
    so_dien_thoai = request.form.get("so_dien_thoai", "").strip()
    lop_hoac_chuc_vu = request.form.get("lop_hoac_chuc_vu", "").strip()
    nhom_mau = request.form.get("nhom_mau", "Chưa rõ")
    yeu_to_rh = request.form.get("yeu_to_rh", "Chưa rõ")
    try:
        can_nang = float(request.form.get("can_nang", 0))
    except ValueError:
        flash("Cân nặng không hợp lệ.", "error")
        return redirect(url_for("donors"))

    if can_nang <= 0:
        flash("Cân nặng phải lớn hơn 0.", "error")
        return redirect(url_for("donors"))

    conn = get_db()
    try:
        conn.execute("""
            UPDATE NGUOI_HIEN_MAU
            SET ho_ten = ?, so_dien_thoai = ?, lop_hoac_chuc_vu = ?,
                nhom_mau = ?, yeu_to_rh = ?, can_nang = ?
            WHERE ma_so = ?
        """, (ho_ten, so_dien_thoai, lop_hoac_chuc_vu, nhom_mau, yeu_to_rh, can_nang, ma_so))
        conn.commit()
        flash(f"Đã cập nhật hồ sơ {ma_so}.", "success")
    except sqlite3.IntegrityError as e:
        conn.rollback()
        flash(format_integrity_error(e), "error")
    finally:
        conn.close()
    return redirect(url_for("donors"))


@app.route("/donors/delete/<ma_so>", methods=["POST"])
@admin_required
def donor_delete(ma_so):
    conn = get_db()
    try:
        conn.execute("DELETE FROM NGUOI_HIEN_MAU WHERE ma_so = ?", (ma_so,))
        conn.execute("DELETE FROM TAI_KHOAN WHERE ma_nguoi_dung = ?", (ma_so,))
        conn.commit()
        flash(f"Đã xóa người hiến máu {ma_so}.", "success")
    except sqlite3.IntegrityError:
        conn.rollback()
        flash(f"Không thể xóa {ma_so} vì đã có phiếu hiến máu trong hệ thống.", "error")
    finally:
        conn.close()
    return redirect(url_for("donors"))


@app.route("/campaigns")
@login_required
def campaigns():
    conn = get_db()
    rows = conn.execute("""
        SELECT d.*,
               COUNT(p.ma_phieu) AS so_dang_ky,
               SUM(CASE WHEN p.trang_thai_hien = 'Đã hiến' THEN 1 ELSE 0 END) AS so_da_hien
        FROM DOT_HIEN_MAU d
        LEFT JOIN PHIEU_HIEN_MAU p ON d.ma_dot = p.ma_dot AND p.trang_thai_hien != 'Hủy'
        GROUP BY d.ma_dot
        ORDER BY d.ngay_to_chuc DESC
    """).fetchall()

    da_dang_ky_set = set()
    if session.get("role") != "ADMIN":
        my_rows = conn.execute(
            "SELECT ma_dot FROM PHIEU_HIEN_MAU WHERE ma_so = ?", (session["user_id"],)
        ).fetchall()
        da_dang_ky_set = {r["ma_dot"] for r in my_rows}
    conn.close()
    return render_template("campaigns.html", campaigns=rows, da_dang_ky_set=da_dang_ky_set)


@app.route("/campaigns/add", methods=["POST"])
@admin_required
def campaign_add():
    ten_dot = request.form.get("ten_dot", "").strip()
    ngay_to_chuc = request.form.get("ngay_to_chuc", "").strip()
    gio_bat_dau = request.form.get("gio_bat_dau", "07:00")
    gio_ket_thuc = request.form.get("gio_ket_thuc", "11:30")
    dia_diem = request.form.get("dia_diem", "").strip()
    don_vi_tiep_nhan = request.form.get("don_vi_tiep_nhan", "").strip()
    trang_thai = request.form.get("trang_thai", "Đang mở")
    try:
        chi_tieu = int(request.form.get("chi_tieu", 0))
    except ValueError:
        chi_tieu = 0

    if not ten_dot or not ngay_to_chuc or not dia_diem or chi_tieu <= 0:
        flash("Vui lòng nhập đầy đủ thông tin đợt hiến máu và chỉ tiêu > 0.", "error")
        return redirect(url_for("campaigns"))

    conn = get_db()
    conn.execute("""
        INSERT INTO DOT_HIEN_MAU
        (ten_dot, ngay_to_chuc, gio_bat_dau, gio_ket_thuc, dia_diem, don_vi_tiep_nhan, chi_tieu, trang_thai)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    """, (ten_dot, ngay_to_chuc, gio_bat_dau, gio_ket_thuc, dia_diem, don_vi_tiep_nhan, chi_tieu, trang_thai))
    conn.commit()
    conn.close()
    flash("Đã tạo đợt hiến máu mới.", "success")
    return redirect(url_for("campaigns"))


@app.route("/campaigns/status/<int:ma_dot>", methods=["POST"])
@admin_required
def campaign_status(ma_dot):
    trang_thai = request.form.get("trang_thai", "Đang mở")
    conn = get_db()
    try:
        conn.execute("UPDATE DOT_HIEN_MAU SET trang_thai = ? WHERE ma_dot = ?", (trang_thai, ma_dot))
        conn.commit()
        flash("Đã cập nhật trạng thái đợt hiến máu.", "success")
    except sqlite3.IntegrityError as e:
        conn.rollback()
        flash(f"Trạng thái không hợp lệ: {e}", "error")
    finally:
        conn.close()
    return redirect(url_for("campaigns"))


@app.route("/campaigns/register/<int:ma_dot>", methods=["POST"])
@login_required
def campaign_register(ma_dot):
    if session.get("role") == "ADMIN":
        flash("Quản trị viên tạo phiếu tại mục Phiếu hiến máu.", "error")
        return redirect(url_for("campaigns"))

    ma_so = session["user_id"]
    conn = get_db()
    dot = conn.execute("SELECT * FROM DOT_HIEN_MAU WHERE ma_dot = ?", (ma_dot,)).fetchone()
    nguoi = conn.execute("SELECT * FROM NGUOI_HIEN_MAU WHERE ma_so = ?", (ma_so,)).fetchone()

    if not dot or dot["trang_thai"] != "Đang mở":
        conn.close()
        flash("Đợt hiến máu hiện không mở đăng ký.", "error")
        return redirect(url_for("campaigns"))
    if not nguoi:
        conn.close()
        flash("Không tìm thấy hồ sơ người hiến máu.", "error")
        return redirect(url_for("campaigns"))

    ngay_dot = datetime.strptime(dot["ngay_to_chuc"], "%Y-%m-%d").date()
    tuoi = tinh_tuoi(nguoi["ngay_sinh"], ngay_dot)
    if tuoi < 18 or tuoi > 60:
        conn.close()
        flash(f"Không đủ điều kiện độ tuổi (yêu cầu 18–60, bạn {tuoi} tuổi vào ngày tổ chức).", "error")
        return redirect(url_for("campaigns"))

    loi_84 = kiem_tra_khoang_cach_84_ngay(conn, ma_so, dot["ngay_to_chuc"])
    if loi_84:
        conn.close()
        flash(loi_84, "error")
        return redirect(url_for("campaigns"))

    try:
        conn.execute("""
            INSERT INTO PHIEU_HIEN_MAU (ma_so, ma_dot, ngay_dang_ky, du_dieu_kien, trang_thai_hien)
            VALUES (?, ?, ?, 'Chờ khám', 'Đã đăng ký')
        """, (ma_so, ma_dot, date.today().isoformat()))
        conn.commit()
        flash(f"Đăng ký thành công đợt: {dot['ten_dot']}.", "success")
    except sqlite3.IntegrityError:
        conn.rollback()
        flash("Bạn đã có phiếu đăng ký ở đợt hiến máu này rồi.", "error")
    finally:
        conn.close()
    return redirect(url_for("my_history"))


@app.route("/donations")
@admin_required
def donations():
    ma_dot_filter = request.args.get("ma_dot", "").strip()
    trang_thai_filter = request.args.get("trang_thai", "").strip()

    conn = get_db()
    query = """
        SELECT p.*, n.ho_ten, n.loai_doi_tuong, n.can_nang, n.nhom_mau, n.yeu_to_rh,
               d.ten_dot, d.ngay_to_chuc, g.ma_gcn
        FROM PHIEU_HIEN_MAU p
        JOIN NGUOI_HIEN_MAU n ON p.ma_so = n.ma_so
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        LEFT JOIN GIAY_CHUNG_NHAN g ON p.ma_phieu = g.ma_phieu
        WHERE 1=1
    """
    params = []
    if ma_dot_filter:
        query += " AND p.ma_dot = ?"
        params.append(ma_dot_filter)
    if trang_thai_filter:
        query += " AND p.trang_thai_hien = ?"
        params.append(trang_thai_filter)
    query += " ORDER BY p.ma_phieu DESC"

    rows = conn.execute(query, params).fetchall()
    campaign_list = conn.execute("SELECT ma_dot, ten_dot, ngay_to_chuc FROM DOT_HIEN_MAU ORDER BY ngay_to_chuc DESC").fetchall()
    donor_list = conn.execute("SELECT ma_so, ho_ten, loai_doi_tuong FROM NGUOI_HIEN_MAU ORDER BY ma_so").fetchall()
    conn.close()

    return render_template(
        "donations.html",
        donations=rows,
        campaign_list=campaign_list,
        donor_list=donor_list,
        ma_dot_filter=ma_dot_filter,
        trang_thai_filter=trang_thai_filter,
    )


@app.route("/donations/add", methods=["POST"])
@admin_required
def donation_add():
    ma_so = request.form.get("ma_so", "").strip()
    ma_dot = request.form.get("ma_dot", "").strip()
    ghi_chu = request.form.get("ghi_chu", "").strip()

    conn = get_db()
    dot = conn.execute("SELECT * FROM DOT_HIEN_MAU WHERE ma_dot = ?", (ma_dot,)).fetchone()
    nguoi = conn.execute("SELECT * FROM NGUOI_HIEN_MAU WHERE ma_so = ?", (ma_so,)).fetchone()
    if not dot or not nguoi:
        conn.close()
        flash("Người hiến hoặc đợt hiến không tồn tại.", "error")
        return redirect(url_for("donations"))

    ngay_dot = datetime.strptime(dot["ngay_to_chuc"], "%Y-%m-%d").date()
    tuoi = tinh_tuoi(nguoi["ngay_sinh"], ngay_dot)
    if tuoi < 18 or tuoi > 60:
        conn.close()
        flash(f"Người hiến phải từ 18–60 tuổi vào ngày tổ chức (hiện {tuoi} tuổi).", "error")
        return redirect(url_for("donations"))

    loi_84 = kiem_tra_khoang_cach_84_ngay(conn, ma_so, dot["ngay_to_chuc"])
    if loi_84:
        conn.close()
        flash(loi_84, "error")
        return redirect(url_for("donations"))

    try:
        conn.execute("""
            INSERT INTO PHIEU_HIEN_MAU (ma_so, ma_dot, ngay_dang_ky, ghi_chu)
            VALUES (?, ?, ?, ?)
        """, (ma_so, ma_dot, date.today().isoformat(), ghi_chu))
        conn.commit()
        flash("Đã thêm phiếu đăng ký hiến máu.", "success")
    except sqlite3.IntegrityError:
        conn.rollback()
        flash("Người này đã có phiếu trong đợt đã chọn.", "error")
    finally:
        conn.close()
    return redirect(url_for("donations"))


@app.route("/donations/update/<int:ma_phieu>", methods=["POST"])
@admin_required
def donation_update(ma_phieu):
    huyet_ap = request.form.get("huyet_ap", "").strip()
    try:
        nhiet_do = float(request.form.get("nhiet_do") or 0)
        the_tich_ml = int(request.form.get("the_tich_ml") or 0)
    except ValueError:
        flash("Nhiệt độ hoặc thể tích không hợp lệ.", "error")
        return redirect(url_for("donations"))

    if nhiet_do < 0:
        flash("Nhiệt độ không được âm.", "error")
        return redirect(url_for("donations"))

    du_dieu_kien = request.form.get("du_dieu_kien", "Chờ khám")
    trang_thai_hien = request.form.get("trang_thai_hien", "Đã đăng ký")
    ghi_chu = request.form.get("ghi_chu", "").strip()

    conn = get_db()
    phieu = conn.execute("""
        SELECT p.*, n.can_nang, d.ngay_to_chuc, d.don_vi_tiep_nhan
        FROM PHIEU_HIEN_MAU p
        JOIN NGUOI_HIEN_MAU n ON p.ma_so = n.ma_so
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        WHERE p.ma_phieu = ?
    """, (ma_phieu,)).fetchone()

    if not phieu:
        conn.close()
        flash("Không tìm thấy phiếu hiến máu.", "error")
        return redirect(url_for("donations"))

    if trang_thai_hien == "Đã hiến":
        if du_dieu_kien != "Đủ điều kiện":
            conn.close()
            flash("Phiếu phải ở trạng thái 'Đủ điều kiện' trước khi xác nhận 'Đã hiến'.", "error")
            return redirect(url_for("donations"))
        loi_cn = kiem_tra_can_nang_the_tich(phieu["can_nang"], the_tich_ml)
        if loi_cn:
            conn.close()
            flash(loi_cn, "error")
            return redirect(url_for("donations"))
        loi_84 = kiem_tra_khoang_cach_84_ngay(conn, phieu["ma_so"], phieu["ngay_to_chuc"], exclude_ma_phieu=ma_phieu)
        if loi_84:
            conn.close()
            flash(loi_84, "error")
            return redirect(url_for("donations"))

    try:
        conn.execute("""
            UPDATE PHIEU_HIEN_MAU
            SET huyet_ap = ?, nhiet_do = ?, the_tich_ml = ?,
                du_dieu_kien = ?, trang_thai_hien = ?, ghi_chu = ?
            WHERE ma_phieu = ?
        """, (huyet_ap, nhiet_do, the_tich_ml, du_dieu_kien, trang_thai_hien, ghi_chu, ma_phieu))
        if trang_thai_hien == "Đã hiến":
            cap_gcn_neu_chua_co(conn, ma_phieu, phieu["ngay_to_chuc"], phieu["don_vi_tiep_nhan"])
        conn.commit()
        flash(f"Đã cập nhật phiếu #{ma_phieu}.", "success")
    except sqlite3.IntegrityError as e:
        conn.rollback()
        flash(f"Cập nhật vi phạm ràng buộc: {e}", "error")
    finally:
        conn.close()
    return redirect(url_for("donations"))


@app.route("/donations/delete/<int:ma_phieu>", methods=["POST"])
@admin_required
def donation_delete(ma_phieu):
    conn = get_db()
    conn.execute("DELETE FROM PHIEU_HIEN_MAU WHERE ma_phieu = ?", (ma_phieu,))
    conn.commit()
    conn.close()
    flash(f"Đã xóa phiếu #{ma_phieu}.", "success")
    return redirect(url_for("donations"))


@app.route("/donations/cancel/<int:ma_phieu>", methods=["POST"])
@login_required
def donation_cancel(ma_phieu):
    conn = get_db()
    phieu = conn.execute(
        "SELECT * FROM PHIEU_HIEN_MAU WHERE ma_phieu = ? AND ma_so = ?",
        (ma_phieu, session["user_id"]),
    ).fetchone()
    if phieu and phieu["trang_thai_hien"] == "Đã đăng ký":
        conn.execute("UPDATE PHIEU_HIEN_MAU SET trang_thai_hien = 'Hủy' WHERE ma_phieu = ?", (ma_phieu,))
        conn.commit()
        flash("Đã hủy đăng ký phiếu hiến máu.", "success")
    else:
        flash("Không thể hủy phiếu này.", "error")
    conn.close()
    return redirect(url_for("my_history"))


@app.route("/my-history")
@login_required
def my_history():
    conn = get_db()
    profile = conn.execute("""
        SELECT n.*, k.ten_khoa
        FROM NGUOI_HIEN_MAU n
        JOIN KHOA_DONVI k ON n.ma_khoa = k.ma_khoa
        WHERE n.ma_so = ?
    """, (session["user_id"],)).fetchone()

    history = conn.execute("""
        SELECT p.*, d.ten_dot, d.ngay_to_chuc, d.dia_diem, g.ma_gcn, g.so_the_hien_mau
        FROM PHIEU_HIEN_MAU p
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        LEFT JOIN GIAY_CHUNG_NHAN g ON p.ma_phieu = g.ma_phieu
        WHERE p.ma_so = ?
        ORDER BY d.ngay_to_chuc DESC
    """, (session["user_id"],)).fetchall()
    conn.close()
    return render_template("my_history.html", profile=profile, history=history)


@app.route("/certificates")
@admin_required
def certificates():
    conn = get_db()
    rows = conn.execute("""
        SELECT g.*, p.the_tich_ml, n.ma_so, n.ho_ten, n.loai_doi_tuong, n.lop_hoac_chuc_vu,
               d.ten_dot, d.ngay_to_chuc
        FROM GIAY_CHUNG_NHAN g
        JOIN PHIEU_HIEN_MAU p ON g.ma_phieu = p.ma_phieu
        JOIN NGUOI_HIEN_MAU n ON p.ma_so = n.ma_so
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        ORDER BY g.ngay_cap DESC, g.ma_gcn DESC
    """).fetchall()
    conn.close()
    return render_template("certificates.html", certs=rows)


@app.route("/certificates/print/<ma_gcn>")
@login_required
def certificate_print(ma_gcn):
    conn = get_db()
    cert = conn.execute("""
        SELECT g.*, p.the_tich_ml, n.ma_so, n.ho_ten, n.ngay_sinh, n.cccd,
               n.loai_doi_tuong, n.lop_hoac_chuc_vu, n.nhom_mau, n.yeu_to_rh,
               k.ten_khoa, d.ten_dot, d.ngay_to_chuc, d.dia_diem
        FROM GIAY_CHUNG_NHAN g
        JOIN PHIEU_HIEN_MAU p ON g.ma_phieu = p.ma_phieu
        JOIN NGUOI_HIEN_MAU n ON p.ma_so = n.ma_so
        JOIN KHOA_DONVI k ON n.ma_khoa = k.ma_khoa
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        WHERE g.ma_gcn = ?
    """, (ma_gcn,)).fetchone()
    conn.close()

    if not cert:
        flash("Không tìm thấy giấy chứng nhận.", "error")
        return redirect(url_for("index"))
    if session.get("role") != "ADMIN" and cert["ma_so"] != session["user_id"]:
        flash("Bạn không có quyền xem giấy chứng nhận của người khác.", "error")
        return redirect(url_for("my_history"))

    return render_template("certificate_print.html", cert=cert)


# ====== CÁC ROUTE XUẤT EXCEL (.xlsx) CHO ADMIN ======
@app.route("/export/donors")
@admin_required
def export_donors():
    q = request.args.get("q", "").strip()
    conn = get_db()
    if q:
        like_q = f"%{q}%"
        rows = conn.execute("""
            SELECT n.ma_so, n.ho_ten, n.gioi_tinh, n.ngay_sinh, n.cccd, n.so_dien_thoai,
                   n.email, n.loai_doi_tuong, n.lop_hoac_chuc_vu, k.ten_khoa,
                   n.nhom_mau, n.yeu_to_rh, n.can_nang
            FROM NGUOI_HIEN_MAU n
            JOIN KHOA_DONVI k ON n.ma_khoa = k.ma_khoa
            WHERE n.ma_so LIKE ? OR n.ho_ten LIKE ? OR n.lop_hoac_chuc_vu LIKE ? OR n.nhom_mau LIKE ?
            ORDER BY n.loai_doi_tuong, n.ma_so
        """, (like_q, like_q, like_q, like_q)).fetchall()
    else:
        rows = conn.execute("""
            SELECT n.ma_so, n.ho_ten, n.gioi_tinh, n.ngay_sinh, n.cccd, n.so_dien_thoai,
                   n.email, n.loai_doi_tuong, n.lop_hoac_chuc_vu, k.ten_khoa,
                   n.nhom_mau, n.yeu_to_rh, n.can_nang
            FROM NGUOI_HIEN_MAU n
            JOIN KHOA_DONVI k ON n.ma_khoa = k.ma_khoa
            ORDER BY n.loai_doi_tuong, n.ma_so
        """).fetchall()
    conn.close()

    headers = [
        "STT", "Mã số", "Họ và tên", "Giới tính", "Ngày sinh", "CCCD",
        "Số điện thoại", "Email", "Đối tượng", "Lớp / Chức vụ", "Khoa / Đơn vị",
        "Nhóm máu", "Yếu tố Rh", "Cân nặng (kg)",
    ]
    data = [(idx, *tuple(r)) for idx, r in enumerate(rows, start=1)]
    filename = f"danh_sach_nguoi_hien_mau_{date.today().isoformat()}.xlsx"
    return build_excel("NguoiHienMau", headers, data, filename)


@app.route("/export/donations")
@admin_required
def export_donations():
    ma_dot_filter = request.args.get("ma_dot", "").strip()
    trang_thai_filter = request.args.get("trang_thai", "").strip()

    conn = get_db()
    query = """
        SELECT p.ma_phieu, n.ma_so, n.ho_ten, n.loai_doi_tuong, n.lop_hoac_chuc_vu,
               d.ten_dot, d.ngay_to_chuc, p.ngay_dang_ky, p.huyet_ap, p.nhiet_do,
               p.the_tich_ml, p.du_dieu_kien, p.trang_thai_hien, COALESCE(g.ma_gcn, ''),
               p.ghi_chu
        FROM PHIEU_HIEN_MAU p
        JOIN NGUOI_HIEN_MAU n ON p.ma_so = n.ma_so
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        LEFT JOIN GIAY_CHUNG_NHAN g ON p.ma_phieu = g.ma_phieu
        WHERE 1=1
    """
    params = []
    if ma_dot_filter:
        query += " AND p.ma_dot = ?"
        params.append(ma_dot_filter)
    if trang_thai_filter:
        query += " AND p.trang_thai_hien = ?"
        params.append(trang_thai_filter)
    query += " ORDER BY d.ngay_to_chuc DESC, p.ma_phieu DESC"

    rows = conn.execute(query, params).fetchall()
    conn.close()

    headers = [
        "Mã phiếu", "Mã số", "Họ và tên", "Đối tượng", "Lớp / Chức vụ",
        "Đợt hiến máu", "Ngày tổ chức", "Ngày đăng ký", "Huyết áp", "Nhiệt độ (°C)",
        "Thể tích (ml)", "Đủ điều kiện", "Trạng thái", "Mã GCN", "Ghi chú",
    ]
    data = [tuple(r) for r in rows]
    filename = f"danh_sach_phieu_hien_mau_{date.today().isoformat()}.xlsx"
    return build_excel("PhieuHienMau", headers, data, filename)


@app.route("/export/certificates")
@admin_required
def export_certificates():
    conn = get_db()
    rows = conn.execute("""
        SELECT g.ma_gcn, g.so_the_hien_mau, n.ma_so, n.ho_ten, n.loai_doi_tuong,
               n.lop_hoac_chuc_vu, k.ten_khoa, d.ten_dot, d.ngay_to_chuc,
               p.the_tich_ml, g.ngay_cap, g.noi_cap
        FROM GIAY_CHUNG_NHAN g
        JOIN PHIEU_HIEN_MAU p ON g.ma_phieu = p.ma_phieu
        JOIN NGUOI_HIEN_MAU n ON p.ma_so = n.ma_so
        JOIN KHOA_DONVI k ON n.ma_khoa = k.ma_khoa
        JOIN DOT_HIEN_MAU d ON p.ma_dot = d.ma_dot
        ORDER BY g.ngay_cap DESC, g.ma_gcn DESC
    """).fetchall()
    conn.close()

    headers = [
        "Mã GCN", "Số thẻ hiến máu", "Mã số", "Họ và tên", "Đối tượng",
        "Lớp / Chức vụ", "Khoa / Đơn vị", "Đợt hiến máu", "Ngày tổ chức",
        "Thể tích (ml)", "Ngày cấp", "Nơi cấp",
    ]
    data = [tuple(r) for r in rows]
    filename = f"danh_sach_giay_chung_nhan_{date.today().isoformat()}.xlsx"
    return build_excel("GiayChungNhan", headers, data, filename)


if __name__ == "__main__":
    app.run(debug=True)