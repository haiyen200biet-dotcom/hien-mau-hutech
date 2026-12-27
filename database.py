import sqlite3
from pathlib import Path
from werkzeug.security import generate_password_hash

DB_PATH = Path(__file__).parent / "hien_mau_hutech.db"


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def init_db():
    conn = get_db()
    cur = conn.cursor()

    cur.executescript("""
    CREATE TABLE IF NOT EXISTS KHOA_DONVI (
        ma_khoa     TEXT PRIMARY KEY,
        ten_khoa    TEXT NOT NULL UNIQUE
    );

    CREATE TABLE IF NOT EXISTS TAI_KHOAN (
        ma_nguoi_dung   TEXT PRIMARY KEY,
        mat_khau        TEXT NOT NULL,
        vai_tro         TEXT NOT NULL CHECK (vai_tro IN ('ADMIN', 'GIANG_VIEN', 'SINH_VIEN')),
        trang_thai      INTEGER NOT NULL DEFAULT 1 CHECK (trang_thai IN (0, 1))
    );

    CREATE TABLE IF NOT EXISTS NGUOI_HIEN_MAU (
        ma_so               TEXT PRIMARY KEY,
        ho_ten              TEXT NOT NULL,
        gioi_tinh           TEXT NOT NULL CHECK (gioi_tinh IN ('Nam', 'Nữ', 'Khác')),
        ngay_sinh           TEXT NOT NULL,
        cccd                TEXT NOT NULL UNIQUE,
        so_dien_thoai       TEXT NOT NULL,
        email               TEXT NOT NULL UNIQUE,
        loai_doi_tuong      TEXT NOT NULL CHECK (loai_doi_tuong IN ('Giảng viên', 'Sinh viên')),
        lop_hoac_chuc_vu    TEXT NOT NULL,
        ma_khoa             TEXT NOT NULL,
        nhom_mau            TEXT NOT NULL DEFAULT 'Chưa rõ' CHECK (nhom_mau IN ('A', 'B', 'AB', 'O', 'Chưa rõ')),
        yeu_to_rh           TEXT NOT NULL DEFAULT 'Chưa rõ' CHECK (yeu_to_rh IN ('+', '-', 'Chưa rõ')),
        can_nang            REAL NOT NULL CHECK (can_nang > 0),
        FOREIGN KEY (ma_so) REFERENCES TAI_KHOAN(ma_nguoi_dung) ON UPDATE CASCADE ON DELETE RESTRICT,
        FOREIGN KEY (ma_khoa) REFERENCES KHOA_DONVI(ma_khoa) ON UPDATE CASCADE ON DELETE RESTRICT
    );

    CREATE TABLE IF NOT EXISTS DOT_HIEN_MAU (
        ma_dot              INTEGER PRIMARY KEY AUTOINCREMENT,
        ten_dot             TEXT NOT NULL,
        ngay_to_chuc        TEXT NOT NULL,
        gio_bat_dau         TEXT NOT NULL,
        gio_ket_thuc        TEXT NOT NULL,
        dia_diem            TEXT NOT NULL,
        don_vi_tiep_nhan    TEXT NOT NULL,
        chi_tieu            INTEGER NOT NULL CHECK (chi_tieu > 0),
        trang_thai          TEXT NOT NULL DEFAULT 'Đang mở'
                            CHECK (trang_thai IN ('Sắp diễn ra', 'Đang mở', 'Đã kết thúc'))
    );

    CREATE TABLE IF NOT EXISTS PHIEU_HIEN_MAU (
        ma_phieu        INTEGER PRIMARY KEY AUTOINCREMENT,
        ma_so           TEXT NOT NULL,
        ma_dot          INTEGER NOT NULL,
        ngay_dang_ky    TEXT NOT NULL,
        the_tich_ml     INTEGER NOT NULL DEFAULT 0 CHECK (the_tich_ml IN (0, 250, 350, 450)),
        huyet_ap        TEXT DEFAULT '',
        nhiet_do        REAL DEFAULT 0 CHECK (nhiet_do >= 0),
        du_dieu_kien    TEXT NOT NULL DEFAULT 'Chờ khám'
                        CHECK (du_dieu_kien IN ('Chờ khám', 'Đủ điều kiện', 'Không đủ điều kiện')),
        trang_thai_hien TEXT NOT NULL DEFAULT 'Đã đăng ký'
                        CHECK (trang_thai_hien IN ('Đã đăng ký', 'Đã hiến', 'Hủy')),
        ghi_chu         TEXT DEFAULT '',
        UNIQUE (ma_so, ma_dot),
        FOREIGN KEY (ma_so) REFERENCES NGUOI_HIEN_MAU(ma_so) ON UPDATE CASCADE ON DELETE RESTRICT,
        FOREIGN KEY (ma_dot) REFERENCES DOT_HIEN_MAU(ma_dot) ON UPDATE CASCADE ON DELETE RESTRICT
    );

    CREATE TABLE IF NOT EXISTS GIAY_CHUNG_NHAN (
        ma_gcn          TEXT PRIMARY KEY,
        ma_phieu        INTEGER NOT NULL UNIQUE,
        ngay_cap        TEXT NOT NULL,
        so_the_hien_mau TEXT NOT NULL UNIQUE,
        noi_cap         TEXT NOT NULL,
        FOREIGN KEY (ma_phieu) REFERENCES PHIEU_HIEN_MAU(ma_phieu) ON UPDATE CASCADE ON DELETE CASCADE
    );
    """)

    if cur.execute("SELECT COUNT(*) FROM KHOA_DONVI").fetchone()[0] == 0:
        khoa_data = [
            ("CNTT", "Công nghệ Thông tin"),
            ("KTTC", "Kinh tế - Tài chính"),
            ("KTCN", "Kỹ thuật - Công nghệ"),
            ("NN", "Ngoại ngữ"),
            ("LUAT", "Luật"),
            ("DLKS", "Du lịch - Nhà hàng - Khách sạn"),
        ]
        cur.executemany("INSERT INTO KHOA_DONVI VALUES (?, ?)", khoa_data)

        pw_default = generate_password_hash("123456")
        pw_admin = generate_password_hash("admin123")
        tai_khoan_data = [
            ("admin", pw_admin, "ADMIN", 1),
            ("2380602572", pw_default, "SINH_VIEN", 1),
            ("2380614986", pw_default, "SINH_VIEN", 1),
            ("2380614987", pw_default, "SINH_VIEN", 1),
            ("GV001", pw_default, "GIANG_VIEN", 1),
            ("GV002", pw_default, "GIANG_VIEN", 1),
        ]
        cur.executemany("INSERT INTO TAI_KHOAN VALUES (?, ?, ?, ?)", tai_khoan_data)

        nguoi_hien_data = [
            ("2380602572", "Trần Xuân Vinh", "Nam", "2005-03-15", "079205000001", "0900000001", "2380602572@sv.hutech.edu.vn", "Sinh viên", "23DTHE4", "CNTT", "O", "+", 68.0),
            ("2380614986", "Trần Nguyễn Quốc Khánh", "Nam", "2005-07-20", "079205000002", "0900000002", "2380614986@sv.hutech.edu.vn", "Sinh viên", "23DTHE4", "CNTT", "A", "+", 62.0),
            ("2380614987", "Trần Thị Bảo Trân", "Nữ", "2005-11-10", "079305000003", "0900000003", "2380614987@sv.hutech.edu.vn", "Sinh viên", "23DTHE4", "KTTC", "B", "+", 49.0),
            ("GV001", "Nguyễn Văn Minh", "Nam", "1986-04-12", "079086000004", "0900000004", "gv001@hutech.edu.vn", "Giảng viên", "Giảng viên chính", "CNTT", "AB", "+", 70.0),
            ("GV002", "Lê Thu Hà", "Nữ", "1990-09-05", "079190000005", "0900000005", "gv002@hutech.edu.vn", "Giảng viên", "Giảng viên", "NN", "O", "-", 52.0),
        ]
        cur.executemany("INSERT INTO NGUOI_HIEN_MAU VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", nguoi_hien_data)

        dot_data = [
            ("Ngày hội Hiến máu Xuân Hồng 2026 - Đợt 1", "2026-03-10", "07:00", "11:30", "Sảnh A - Trụ sở Điện Biên Phủ", "Bệnh viện Truyền máu Huyết học TP.HCM", 300, "Đã kết thúc"),
            ("Giọt máu nghĩa tình HUTECH - Đợt 2", "2026-08-18", "07:00", "11:30", "Sảnh R - Khu Công nghệ cao (Thu Duc Campus)", "Trung tâm Hiến máu Nhân đạo TP.HCM", 400, "Đã kết thúc"),
            ("Hiến máu Nhân đạo HUTECH cuối năm 2026", "2026-12-30", "07:00", "11:30", "Sảnh A - 475A Điện Biên Phủ", "Bệnh viện Truyền máu Huyết học TP.HCM", 350, "Đang mở"),
        ]
        cur.executemany("""
            INSERT INTO DOT_HIEN_MAU (ten_dot, ngay_to_chuc, gio_bat_dau, gio_ket_thuc, dia_diem, don_vi_tiep_nhan, chi_tieu, trang_thai)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, dot_data)

        phieu_data = [
            ("2380602572", 1, "2026-03-01", 350, "120/80", 36.6, "Đủ điều kiện", "Đã hiến", "Sức khỏe ổn định"),
            ("2380614986", 1, "2026-03-02", 350, "118/78", 36.5, "Đủ điều kiện", "Đã hiến", "Tốt"),
            ("GV001", 1, "2026-03-03", 450, "122/80", 36.7, "Đủ điều kiện", "Đã hiến", "Tốt"),
            ("2380602572", 2, "2026-08-10", 350, "119/79", 36.6, "Đủ điều kiện", "Đã hiến", "Đã hiến lần 2"),
            ("2380614987", 2, "2026-08-12", 250, "110/70", 36.5, "Đủ điều kiện", "Đã hiến", "Phù hợp thể tích 250ml"),
            ("GV002", 2, "2026-08-15", 0, "90/60", 36.4, "Không đủ điều kiện", "Hủy", "Huyết áp hơi thấp"),
            ("2380602572", 3, "2026-12-20", 0, "", 0.0, "Chờ khám", "Đã đăng ký", ""),
        ]
        cur.executemany("""
            INSERT INTO PHIEU_HIEN_MAU (ma_so, ma_dot, ngay_dang_ky, the_tich_ml, huyet_ap, nhiet_do, du_dieu_kien, trang_thai_hien, ghi_chu)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, phieu_data)

        gcn_data = [
            ("GCN2026-0001", 1, "2026-03-10", "TMHH-2026-0001", "Hội Chữ thập đỏ TP.HCM"),
            ("GCN2026-0002", 2, "2026-03-10", "TMHH-2026-0002", "Hội Chữ thập đỏ TP.HCM"),
            ("GCN2026-0003", 3, "2026-03-10", "TMHH-2026-0003", "Hội Chữ thập đỏ TP.HCM"),
            ("GCN2026-0004", 4, "2026-08-18", "TMHH-2026-0004", "Trung tâm Hiến máu Nhân đạo TP.HCM"),
            ("GCN2026-0005", 5, "2026-08-18", "TMHH-2026-0005", "Trung tâm Hiến máu Nhân đạo TP.HCM"),
        ]
        cur.executemany("INSERT INTO GIAY_CHUNG_NHAN VALUES (?, ?, ?, ?, ?)", gcn_data)

    conn.commit()
    conn.close()


if __name__ == "__main__":
    init_db()
    print(f"Da khoi tao CSDL thanh cong tai: {DB_PATH}")