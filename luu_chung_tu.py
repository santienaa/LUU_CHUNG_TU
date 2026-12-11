import io
import sqlite3
import textwrap
from datetime import date, datetime
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Định Vị Cuốn & Tủ Ngăn Chứng Từ",
    page_icon="🗄️",
    layout="wide",
)

DB_FILE = "chung_tu_archive.db"


# ==========================================
# 1. KHỞI TẠO & KẾT NỐI DATABASE
# ==========================================
def get_conn():
    conn = sqlite3.connect(DB_FILE, check_same_thread=False)
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS cabinets (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            description TEXT DEFAULT ''
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS drawers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cabinet_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            description TEXT DEFAULT '',
            FOREIGN KEY (cabinet_id) REFERENCES cabinets(id) ON DELETE CASCADE,
            UNIQUE(cabinet_id, name)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS binders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            binder_name TEXT UNIQUE NOT NULL,
            doc_type TEXT NOT NULL,
            date_from TEXT NOT NULL,
            date_to TEXT NOT NULL,
            drawer_id INTEGER NOT NULL,
            note TEXT DEFAULT '',
            FOREIGN KEY (drawer_id) REFERENCES drawers(id) ON DELETE RESTRICT
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS voucher_lines (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            stt INTEGER,
            so_ct TEXT NOT NULL,
            ngay_ct TEXT NOT NULL,
            loai_ct TEXT NOT NULL,
            bo_phan TEXT DEFAULT '',
            binder_id INTEGER NOT NULL,
            FOREIGN KEY (binder_id) REFERENCES binders(id) ON DELETE CASCADE
        )
    """)

    cur.execute("CREATE INDEX IF NOT EXISTS idx_voucher_so_ct ON voucher_lines(so_ct)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_voucher_ngay_ct ON voucher_lines(ngay_ct)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_voucher_loai_ct ON voucher_lines(loai_ct)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_voucher_binder ON voucher_lines(binder_id)")

    cur.execute("SELECT COUNT(*) FROM cabinets")
    if cur.fetchone()[0] == 0:
        cur.executemany(
            "INSERT INTO cabinets (name, description) VALUES (?, ?)",
            [
                ("Tủ 01", "Lưu chứng từ Ngân hàng & Tiền mặt"),
                ("Tủ 02", "Lưu chứng từ Phải trả & Tạm ứng"),
            ],
        )
        cur.executemany(
            "INSERT INTO drawers (cabinet_id, name, description) VALUES (?, ?, ?)",
            [
                (1, "Ngăn 1", "Kỳ Tháng 01/2026"),
                (1, "Ngăn 2", "Kỳ Tháng 02/2026"),
                (2, "Ngăn 1", "Phải trả"),
                (2, "Ngăn 2", "Tạm ứng 141"),
            ],
        )
        cur.execute(
            """
            INSERT INTO binders (binder_name, doc_type, date_from, date_to, drawer_id, note)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                "Cuốn BC T01/2026 (01/01/2026 - 31/01/2026)",
                "BÁO CÓ NGÂN HÀNG",
                "2026-01-01",
                "2026-01-31",
                1,
                "Đóng theo kỳ tháng 01/2026",
            ),
        )
        binder_id = cur.lastrowid
        cur.executemany(
            """
            INSERT INTO voucher_lines (stt, so_ct, ngay_ct, loai_ct, bo_phan, binder_id)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            [
                (9, "BC00001/01", "2026-01-01", "BÁO CÓ NGÂN HÀNG", "ND", binder_id),
                (10, "BC00001/01", "2026-01-01", "BÁO CÓ NGÂN HÀNG", "HK", binder_id),
                (27, "BC00002/01", "2026-01-02", "BÁO CÓ NGÂN HÀNG", "ND", binder_id),
            ],
        )

    conn.commit()
    conn.close()


init_db()


# ==========================================
# 2. CÁC HÀM XỬ LÝ DỮ LIỆU & ĐỊNH VỊ
# ==========================================
def parse_vn_date(val):
    if pd.isna(val):
        return None
    if isinstance(val, (datetime, date, pd.Timestamp)):
        return pd.to_datetime(val).strftime("%Y-%m-%d")
    s = str(val).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    dt = pd.to_datetime(s, dayfirst=True, errors="coerce")
    return None if pd.isna(dt) else dt.strftime("%Y-%m-%d")


def to_py_date(iso_str: str) -> date:
    return datetime.strptime(str(iso_str)[:10], "%Y-%m-%d").date()


def fmt_vn_date(iso_str):
    if not iso_str:
        return ""
    try:
        return datetime.strptime(str(iso_str)[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return str(iso_str)


def get_drawers_df():
    conn = get_conn()
    df = pd.read_sql_query(
        """
        SELECT
            dr.id AS drawer_id,
            c.id AS cabinet_id,
            c.name AS cabinet_name,
            c.description AS cabinet_desc,
            dr.name AS drawer_name,
            dr.description AS drawer_desc,
            c.name || ' - ' || dr.name AS location_label
        FROM drawers dr
        JOIN cabinets c ON dr.cabinet_id = c.id
        ORDER BY c.name, dr.name
        """,
        conn,
    )
    conn.close()
    return df


def get_binders_df():
    conn = get_conn()
    df = pd.read_sql_query(
        """
        SELECT
            b.id AS binder_id,
            b.binder_name,
            b.doc_type,
            b.date_from,
            b.date_to,
            b.drawer_id,
            b.note,
            c.id AS cabinet_id,
            c.name AS cabinet_name,
            dr.name AS drawer_name,
            COUNT(v.id) AS line_count,
            COUNT(DISTINCT v.so_ct) AS so_ct_count
        FROM binders b
        JOIN drawers dr ON b.drawer_id = dr.id
        JOIN cabinets c ON dr.cabinet_id = c.id
        LEFT JOIN voucher_lines v ON v.binder_id = b.id
        GROUP BY b.id
        ORDER BY b.date_from DESC, b.doc_type, b.binder_name
        """,
        conn,
    )
    conn.close()
    return df


def search_vouchers(query_text: str):
    """Chỉ cần nhập 1 trong các thông tin: Số CT, Loại Chứng từ, hoặc Ngày CT."""
    q = (query_text or "").strip()
    if not q:
        return pd.DataFrame()

    iso_date_candidates = set()
    parsed_iso = parse_vn_date(q)
    if parsed_iso:
        iso_date_candidates.add(parsed_iso)
    if "/" in q and len(q.split("/")) == 3:
        parts = q.split("/")
        if len(parts[2]) == 4:
            iso_date_candidates.add(f"{parts[2]}-{parts[1].zfill(2)}-{parts[0].zfill(2)}")

    conn = get_conn()
    base_sql = """
        SELECT
            v.id AS line_id,
            v.stt AS "STT",
            v.so_ct AS "Số CT",
            v.ngay_ct AS ngay_ct_iso,
            v.loai_ct AS "Loại Chứng từ",
            v.bo_phan AS "Bộ phận",
            b.id AS binder_id,
            b.binder_name AS "Tên Cuốn chứng từ",
            b.date_from,
            b.date_to,
            c.id AS cabinet_id,
            c.name AS "Tủ",
            dr.id AS drawer_id,
            dr.name AS "Ngăn"
        FROM voucher_lines v
        JOIN binders b ON v.binder_id = b.id
        JOIN drawers dr ON b.drawer_id = dr.id
        JOIN cabinets c ON dr.cabinet_id = c.id
        WHERE
            LOWER(v.so_ct) LIKE LOWER(?)
            OR LOWER(v.loai_ct) LIKE LOWER(?)
            OR v.ngay_ct LIKE ?
            OR LOWER(b.binder_name) LIKE LOWER(?)
    """
    params = [f"%{q}%", f"%{q}%", f"%{q}%", f"%{q}%"]

    for iso_d in iso_date_candidates:
        base_sql += " OR v.ngay_ct = ?"
        params.append(iso_d)

    base_sql += " ORDER BY v.ngay_ct, v.loai_ct, v.so_ct, v.stt"
    df = pd.read_sql_query(base_sql, conn, params=params)
    conn.close()

    if not df.empty:
        df["Ngày CT"] = df["ngay_ct_iso"].apply(fmt_vn_date)
        df["Kỳ cuốn"] = df.apply(
            lambda r: f"{fmt_vn_date(r['date_from'])} - {fmt_vn_date(r['date_to'])}",
            axis=1,
        )
    return df


def render_visual_location_map(
    highlighted_cabinet_id=None,
    highlighted_drawer_id=None,
    highlighted_binder_id=None,
    only_active_cabinet=False,
):
    """Mô phỏng trực quan sơ đồ Tủ - Ngăn - Cuốn chứng từ và làm nổi bật vị trí tìm được."""
    drawers_df = get_drawers_df()
    binders_df = get_binders_df()

    if drawers_df.empty:
        st.warning("Chưa có dữ liệu Tủ & Ngăn để mô phỏng.")
        return

    st.markdown(
        textwrap.dedent("""
        <style>
        .cab-box {
            border: 2px solid #cbd5e1;
            border-radius: 12px;
            padding: 14px;
            margin-bottom: 16px;
            background-color: #f8fafc;
        }
        .cab-box-active {
            border: 2.5px solid #d97706;
            border-radius: 12px;
            padding: 14px;
            margin-bottom: 16px;
            background-color: #fffbeb;
            box-shadow: 0 0 0 3px rgba(245, 158, 11, 0.2);
        }
        .cab-title {
            font-size: 1.05rem;
            font-weight: 700;
            color: #0f172a;
            margin-bottom: 4px;
        }
        .cab-sub {
            font-size: 0.85rem;
            color: #64748b;
            margin-bottom: 10px;
        }
        .drawer-card {
            border: 1.5px solid #cbd5e1;
            border-radius: 9px;
            padding: 10px 12px;
            margin-bottom: 8px;
            background-color: #ffffff;
        }
        .drawer-card-active {
            border: 2.5px solid #dc2626;
            border-radius: 9px;
            padding: 10px 12px;
            margin-bottom: 8px;
            background-color: #fef2f2;
            box-shadow: 0 4px 12px rgba(220, 38, 38, 0.16);
        }
        .binder-pill {
            display: inline-block;
            padding: 3px 8px;
            margin: 3px 4px 0 0;
            border-radius: 6px;
            font-size: 0.82rem;
            background-color: #e2e8f0;
            color: #1e293b;
            font-weight: 500;
        }
        .binder-pill-active {
            display: inline-block;
            padding: 3px 8px;
            margin: 3px 4px 0 0;
            border-radius: 6px;
            font-size: 0.82rem;
            background-color: #fee2e2;
            color: #991b1b;
            border: 1px solid #ef4444;
            font-weight: 700;
        }
        .badge-hit {
            background-color: #dc2626;
            color: #ffffff;
            padding: 2px 7px;
            border-radius: 999px;
            font-size: 0.75rem;
            font-weight: 700;
            margin-left: 6px;
        }
        </style>
        """),
        unsafe_allow_html=True,
    )

    cabinets = drawers_df[["cabinet_id", "cabinet_name", "cabinet_desc"]].drop_duplicates()
    if only_active_cabinet and highlighted_cabinet_id is not None:
        cabinets = cabinets[cabinets["cabinet_id"] == int(highlighted_cabinet_id)]

    if cabinets.empty:
        return

    cols = st.columns(min(3, len(cabinets)))

    for idx, (_, cab) in enumerate(cabinets.iterrows()):
        cab_id = int(cab["cabinet_id"])
        cab_active = highlighted_cabinet_id is not None and int(highlighted_cabinet_id) == cab_id
        box_cls = "cab-box-active" if cab_active else "cab-box"

        cab_drawers = drawers_df[drawers_df["cabinet_id"] == cab_id]
        drawers_html = []

        for _, drw in cab_drawers.iterrows():
            drw_id = int(drw["drawer_id"])
            drw_active = highlighted_drawer_id is not None and int(highlighted_drawer_id) == drw_id
            drw_cls = "drawer-card-active" if drw_active else "drawer-card"
            hit_badge = '<span class="badge-hit">VỊ TRÍ CHỨNG TỪ</span>' if drw_active else ""

            drw_binders = binders_df[binders_df["drawer_id"] == drw_id]
            if drw_binders.empty:
                binders_html = '<div style="color:#94a3b8;font-size:0.82rem;margin-top:4px;">(Ngăn trống - chưa xếp cuốn)</div>'
            else:
                pills = []
                for _, bnd in drw_binders.iterrows():
                    b_id = int(bnd["binder_id"])
                    b_active = highlighted_binder_id is not None and int(highlighted_binder_id) == b_id
                    p_cls = "binder-pill-active" if b_active else "binder-pill"
                    mark = "📍 " if b_active else "📘 "
                    pills.append(
                        f'<span class="{p_cls}">{mark}{bnd["binder_name"]} ({bnd["so_ct_count"]} Số CT)</span>'
                    )
                binders_html = f'<div style="margin-top:6px;">{"".join(pills)}</div>'

            desc_txt = (
                f" — <span style='color:#64748b;font-size:0.82rem;'>{drw['drawer_desc']}</span>"
                if drw["drawer_desc"]
                else ""
            )
            drawer_block = (
                f'<div class="{drw_cls}">'
                f'<div style="font-weight:700;color:#1e293b;">🗄️ {drw["drawer_name"]}{hit_badge}{desc_txt}</div>'
                f"{binders_html}"
                f"</div>"
            )
            drawers_html.append(drawer_block)

        cab_desc_html = (
            f'<div class="cab-sub">{cab["cabinet_desc"]}</div>'
            if cab["cabinet_desc"]
            else '<div class="cab-sub">Tủ lưu trữ hồ sơ</div>'
        )
        cab_html = (
            f'<div class="{box_cls}">'
            f'<div class="cab-title">🚪 {cab["cabinet_name"]}</div>'
            f"{cab_desc_html}"
            f'{"".join(drawers_html)}'
            f"</div>"
        )
        with cols[idx % len(cols)]:
            st.markdown(cab_html, unsafe_allow_html=True)


def build_period_groups(df_valid: pd.DataFrame, period_mode: str):
    """Tạo khóa kỳ đóng cuốn theo Loại Chứng từ và kỳ phát sinh."""
    d = df_valid.copy()
    if period_mode == "Theo từng tháng (YYYY-MM)":
        d["_period_key"] = d["_iso_date"].str.slice(0, 7)
    elif period_mode == "Theo từng ngày (DD/MM/YYYY)":
        d["_period_key"] = d["_iso_date"]
    else:
        d["_period_key"] = "ALL"

    grouped = (
        d.groupby(["_loai", "_period_key"], as_index=False)
        .agg(
            min_d=("_iso_date", "min"),
            max_d=("_iso_date", "max"),
            so_ct_n=("_so_ct", "nunique"),
            dong_n=("_so_ct", "count"),
        )
        .sort_values(["min_d", "_loai"])
        .reset_index(drop=True)
    )
    return grouped, d


def merge_binders(source_ids: list[int], target_name: str, target_drawer_id: int, delete_sources: bool):
    """Gộp nhiều cuốn thành 1 cuốn mới (hoặc cập nhật vào cuốn đích) và chuyển toàn bộ dòng chứng từ."""
    if len(source_ids) < 2:
        raise ValueError("Cần chọn ít nhất 2 cuốn để gộp.")
    target_name = (target_name or "").strip()
    if not target_name:
        raise ValueError("Tên cuốn sau khi gộp không được để trống.")

    conn = get_conn()
    cur = conn.cursor()

    placeholders = ",".join("?" for _ in source_ids)
    cur.execute(
        f"""
        SELECT doc_type, MIN(date_from), MAX(date_to)
        FROM binders
        WHERE id IN ({placeholders})
        """,
        source_ids,
    )
    meta = cur.fetchone()
    doc_types_sql = f"SELECT GROUP_CONCAT(DISTINCT doc_type) FROM binders WHERE id IN ({placeholders})"
    cur.execute(doc_types_sql, source_ids)
    merged_types = cur.fetchone()[0] or (meta[0] if meta else "")
    min_d = meta[1] if meta and meta[1] else date.today().strftime("%Y-%m-%d")
    max_d = meta[2] if meta and meta[2] else min_d

    cur.execute("SELECT id FROM binders WHERE binder_name = ?", (target_name,))
    existing = cur.fetchone()
    if existing:
        target_id = existing[0]
        cur.execute(
            """
            UPDATE binders
            SET doc_type = ?, date_from = MIN(date_from, ?), date_to = MAX(date_to, ?), drawer_id = ?
            WHERE id = ?
            """,
            (merged_types, min_d, max_d, target_drawer_id, target_id),
        )
    else:
        cur.execute(
            """
            INSERT INTO binders (binder_name, doc_type, date_from, date_to, drawer_id, note)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                target_name,
                merged_types,
                min_d,
                max_d,
                target_drawer_id,
                f"Gộp từ {len(source_ids)} cuốn",
            ),
        )
        target_id = cur.lastrowid

    cur.execute(
        f"UPDATE voucher_lines SET binder_id = ? WHERE binder_id IN ({placeholders}) AND binder_id != ?",
        [target_id, *source_ids, target_id],
    )

    if delete_sources:
        other_sources = [sid for sid in source_ids if sid != target_id]
        if other_sources:
            p2 = ",".join("?" for _ in other_sources)
            cur.execute(f"DELETE FROM binders WHERE id IN ({p2})", other_sources)

    conn.commit()
    conn.close()
    return target_id


def delete_binder(binder_id: int):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("DELETE FROM binders WHERE id = ?", (binder_id,))
    conn.commit()
    conn.close()


# ==========================================
# 3. GIAO DIỆN CHÍNH
# ==========================================
st.title("🗄️ Tra Cứu Vị Trí Cuốn – Ngăn – Tủ Chứng Từ")
st.caption("Hỗ trợ nhiều Loại Chứng từ, lọc khoảng ngày/loại khi nạp file, gộp/xóa cuốn và mô phỏng trực quan Tủ – Ngăn.")

tab_find, tab_import, tab_setup = st.tabs([
    "🔍 Tra cứu & Mô phỏng vị trí",
    "📥 Nhập file chứng từ & Đóng cuốn",
    "🏗️ Quản lý Tủ, Ngăn & Cuốn",
])

# ------------------------------------------
# TAB 1: TRA CỨU & MÔ PHỎNG TRỰC QUAN
# ------------------------------------------
with tab_find:
    col_q, col_opt1, col_opt2 = st.columns([2.5, 1.2, 1.3])
    with col_q:
        query_val = st.text_input(
            "Gõ 1 trong các thông tin: Số CT, Loại Chứng từ, hoặc Ngày CT",
            placeholder="Ví dụ: BC00001/01   |   BÁO CÓ NGÂN HÀNG   |   01/01/2026 hoặc 2026-01-01",
        )
    with col_opt1:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        only_active_cab = st.checkbox("Chỉ hiện Tủ chứa kết quả", value=True)
    with col_opt2:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        show_all_map = st.checkbox("Hiện sơ đồ khi chưa tìm", value=False)

    res_df = search_vouchers(query_val)

    if query_val.strip():
        if res_df.empty:
            st.warning(f"Không tìm thấy chứng từ nào khớp với từ khóa **'{query_val.strip()}'**.")
            if show_all_map:
                render_visual_location_map(only_active_cabinet=False)
        else:
            st.success(
                f"Tìm thấy **{len(res_df)}** dòng chứng từ thuộc **{res_df['Số CT'].nunique()}** Số CT "
                f"trên **{res_df['binder_id'].nunique()}** Cuốn chứng từ."
            )

            loc_summary = (
                res_df.groupby(
                    ["binder_id", "Tên Cuốn chứng từ", "Loại Chứng từ", "Kỳ cuốn", "Tủ", "Ngăn", "cabinet_id", "drawer_id"],
                    as_index=False,
                )
                .agg(
                    so_dong=("line_id", "count"),
                    so_ct_khop=("Số CT", "nunique"),
                )
            )

            loc_choices = {
                f"{r['Tên Cuốn chứng từ']}  ➔  {r['Tủ']} / {r['Ngăn']} ({r['so_ct_khop']} Số CT)": int(r["binder_id"])
                for _, r in loc_summary.iterrows()
            }
            selected_label = st.selectbox(
                "🎯 Chọn vị trí để làm nổi bật trên mô phỏng Tủ - Ngăn:",
                list(loc_choices.keys()),
            )
            active_binder_id = loc_choices[selected_label]
            active_row = loc_summary[loc_summary["binder_id"] == active_binder_id].iloc[0]

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Tủ lưu trữ", active_row["Tủ"])
            m2.metric("Ngăn lưu trữ", active_row["Ngăn"])
            m3.metric("Cuốn chứng từ", active_row["Tên Cuốn chứng từ"])
            m4.metric("Loại chứng từ", active_row["Loại Chứng từ"])

            st.subheader("🗺️ Mô phỏng trực quan vị trí lưu trữ")
            render_visual_location_map(
                highlighted_cabinet_id=int(active_row["cabinet_id"]),
                highlighted_drawer_id=int(active_row["drawer_id"]),
                highlighted_binder_id=active_binder_id,
                only_active_cabinet=only_active_cab,
            )

            st.subheader("📋 Chi tiết các chứng từ tìm được")
            view_cols = ["STT", "Số CT", "Ngày CT", "Loại Chứng từ", "Bộ phận", "Tên Cuốn chứng từ", "Tủ", "Ngăn"]
            max_preview = 500
            if len(res_df) > max_preview:
                st.caption(f"Đang hiển thị {max_preview} / {len(res_df)} dòng để giữ tốc độ mượt. Tải Excel bên dưới để xem toàn bộ.")
                st.dataframe(res_df[view_cols].head(max_preview), use_container_width=True, hide_index=True)
            else:
                st.dataframe(res_df[view_cols], use_container_width=True, hide_index=True)

            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                res_df[view_cols].to_excel(writer, index=False, sheet_name="KetQuaTraCuu")
            st.download_button(
                "📥 Tải kết quả tra cứu (.xlsx)",
                data=buf.getvalue(),
                file_name=f"tra_cuu_{date.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    else:
        st.info("Nhập **Số CT**, **Loại Chứng từ**, hoặc **Ngày CT** vào ô phía trên để định vị ngay vị trí Tủ & Ngăn.")
        if show_all_map:
            st.subheader("🗺️ Sơ đồ Tủ – Ngăn – Cuốn chứng từ hiện tại")
            render_visual_location_map(only_active_cabinet=False)

# ------------------------------------------
# TAB 2: NHẬP FILE EXCEL & ĐÓNG CUỐN
# ------------------------------------------
with tab_import:
    st.subheader("Tải file Excel chứng từ, lọc khoảng ngày / loại & tự động đóng cuốn")
    st.markdown(
        "Hỗ trợ tệp nhiều dòng và nhiều Loại Chứng từ với các cột: "
        "`STT`, `Số CT`, `Ngày CT`, `Loại Chứng từ`, `Bộ phận`."
    )

    drawers_df = get_drawers_df()
    if drawers_df.empty:
        st.error("Cần tạo ít nhất 1 Tủ và 1 Ngăn ở tab **Quản lý Tủ, Ngăn & Cuốn** trước.")
    else:
        uploaded_xl = st.file_uploader("Chọn file Excel (.xlsx / .xls)", type=["xlsx", "xls"])
        if uploaded_xl is not None:
            xl = pd.ExcelFile(uploaded_xl)
            c_s1, c_s2 = st.columns(2)
            with c_s1:
                sheet_sel = st.selectbox(
                    "Chọn sheet:",
                    xl.sheet_names,
                    index=xl.sheet_names.index("kvct") if "kvct" in xl.sheet_names else 0,
                )
            with c_s2:
                period_mode = st.selectbox(
                    "Cách chia cuốn theo kỳ phát sinh:",
                    [
                        "1 cuốn / Loại CT theo kỳ đã lọc",
                        "Theo từng tháng (YYYY-MM)",
                        "Theo từng ngày (DD/MM/YYYY)",
                    ],
                )

            raw_df = pd.read_excel(uploaded_xl, sheet_name=sheet_sel)
            required_cols = {"Số CT", "Ngày CT", "Loại Chứng từ"}
            if not required_cols.issubset(set(raw_df.columns)):
                st.error(f"Thiếu cột bắt buộc: {required_cols - set(raw_df.columns)}")
            else:
                temp_df = raw_df.copy()
                temp_df["_iso_date"] = temp_df["Ngày CT"].apply(parse_vn_date)
                temp_df["_loai"] = temp_df["Loại Chứng từ"].astype(str).str.strip()
                temp_df["_so_ct"] = temp_df["Số CT"].astype(str).str.strip()

                base_valid = temp_df.dropna(subset=["_iso_date"]).copy()
                base_valid = base_valid[(base_valid["_so_ct"] != "") & (base_valid["_loai"] != "")]

                if base_valid.empty:
                    st.warning("Không có dòng chứng từ hợp lệ (thiếu Số CT, Loại Chứng từ hoặc Ngày CT đúng định dạng).")
                else:
                    min_file_date = to_py_date(base_valid["_iso_date"].min())
                    max_file_date = to_py_date(base_valid["_iso_date"].max())
                    all_types = sorted(base_valid["_loai"].unique().tolist())

                    st.markdown("#### Bộ lọc dữ liệu trước khi đóng cuốn")
                    f_col1, f_col2, f_col3 = st.columns([1.1, 1.1, 1.8])
                    with f_col1:
                        filter_from = st.date_input("Từ ngày:", value=min_file_date, min_value=min_file_date, max_value=max_file_date)
                    with f_col2:
                        filter_to = st.date_input("Đến ngày:", value=max_file_date, min_value=min_file_date, max_value=max_file_date)
                    with f_col3:
                        selected_types = st.multiselect("Chọn Loại Chứng từ cần nạp:", options=all_types, default=all_types)

                    if filter_from > filter_to:
                        st.error("'Từ ngày' không được lớn hơn 'Đến ngày'.")
                    elif not selected_types:
                        st.warning("Vui lòng chọn ít nhất 1 Loại Chứng từ.")
                    else:
                        iso_from = filter_from.strftime("%Y-%m-%d")
                        iso_to = filter_to.strftime("%Y-%m-%d")
                        filtered_valid = base_valid[
                            (base_valid["_iso_date"] >= iso_from)
                            & (base_valid["_iso_date"] <= iso_to)
                            & (base_valid["_loai"].isin(selected_types))
                        ].copy()

                        st.info(
                            f"Sau lọc: **{len(filtered_valid):,}** / {len(base_valid):,} dòng hợp lệ "
                            f"({filtered_valid['_so_ct'].nunique():,} Số CT, từ {fmt_vn_date(iso_from)} đến {fmt_vn_date(iso_to)})."
                        )

                        if not filtered_valid.empty:
                            groups, tagged_df = build_period_groups(filtered_valid, period_mode)
                            st.markdown(f"#### Thiết lập tên Cuốn & Tủ/Ngăn cho **{len(groups)}** nhóm cuốn sau lọc")

                            loc_map = dict(zip(drawers_df["location_label"], drawers_df["drawer_id"]))
                            loc_labels = list(loc_map.keys())

                            binder_configs = []
                            for i, g in groups.iterrows():
                                default_name = f"Cuốn {g['_loai']} ({fmt_vn_date(g['min_d'])} - {fmt_vn_date(g['max_d'])})"
                                c1, c2, c3 = st.columns([2.4, 1.6, 1.0])
                                with c1:
                                    b_name = st.text_input(
                                        f"Tên cuốn [{g['_loai']}] ({g['so_ct_n']} Số CT / {g['dong_n']} dòng):",
                                        value=default_name,
                                        key=f"bname_{i}_{period_mode}_{iso_from}_{iso_to}",
                                    )
                                with c2:
                                    d_choice = st.selectbox(
                                        f"Tủ / Ngăn lưu cuốn #{i+1}:",
                                        loc_labels,
                                        index=i % len(loc_labels),
                                        key=f"bloc_{i}_{period_mode}_{iso_from}_{iso_to}",
                                    )
                                with c3:
                                    st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)
                                    st.caption(f"{fmt_vn_date(g['min_d'])} → {fmt_vn_date(g['max_d'])}")

                                binder_configs.append({
                                    "loai_ct": g["_loai"],
                                    "period_key": g["_period_key"],
                                    "min_d": g["min_d"],
                                    "max_d": g["max_d"],
                                    "binder_name": b_name.strip() or default_name,
                                    "drawer_id": int(loc_map[d_choice]),
                                })

                            if st.button("🚀 Lưu chứng từ đã lọc & Đóng cuốn", type="primary"):
                                conn = get_conn()
                                cur = conn.cursor()

                                key_to_binder = {}
                                for cfg in binder_configs:
                                    cur.execute("SELECT id FROM binders WHERE binder_name = ?", (cfg["binder_name"],))
                                    row = cur.fetchone()
                                    if row:
                                        b_id = row[0]
                                        cur.execute(
                                            "UPDATE binders SET doc_type=?, date_from=?, date_to=?, drawer_id=? WHERE id=?",
                                            (cfg["loai_ct"], cfg["min_d"], cfg["max_d"], cfg["drawer_id"], b_id),
                                        )
                                    else:
                                        cur.execute(
                                            """
                                            INSERT INTO binders (binder_name, doc_type, date_from, date_to, drawer_id)
                                            VALUES (?, ?, ?, ?, ?)
                                            """,
                                            (cfg["binder_name"], cfg["loai_ct"], cfg["min_d"], cfg["max_d"], cfg["drawer_id"]),
                                        )
                                        b_id = cur.lastrowid
                                    key_to_binder[(cfg["loai_ct"], cfg["period_key"])] = b_id

                                rows_to_insert = []
                                for _, r in tagged_df.iterrows():
                                    b_id = key_to_binder.get((r["_loai"], r["_period_key"]))
                                    if not b_id:
                                        continue
                                    stt_val = int(r["STT"]) if "STT" in r and pd.notna(r["STT"]) else None
                                    bp_val = str(r["Bộ phận"]).strip() if "Bộ phận" in r and pd.notna(r["Bộ phận"]) else ""
                                    rows_to_insert.append((stt_val, r["_so_ct"], r["_iso_date"], r["_loai"], bp_val, b_id))

                                cur.executemany(
                                    """
                                    INSERT INTO voucher_lines (stt, so_ct, ngay_ct, loai_ct, bo_phan, binder_id)
                                    VALUES (?, ?, ?, ?, ?, ?)
                                    """,
                                    rows_to_insert,
                                )
                                conn.commit()
                                conn.close()
                                st.success(f"Đã nạp thành công **{len(rows_to_insert):,}** dòng chứng từ vào **{len(binder_configs)}** cuốn!")
                                st.rerun()

# ------------------------------------------
# TAB 3: QUẢN LÝ TỦ, NGĂN & CUỐN
# ------------------------------------------
with tab_setup:
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("Thêm Tủ mới")
        with st.form("add_cab_form", clear_on_submit=True):
            cname = st.text_input("Tên Tủ", placeholder="Ví dụ: Tủ 03")
            cdesc = st.text_input("Mô tả Tủ", placeholder="Ví dụ: Khu vực lưu trữ 2026")
            if st.form_submit_button("Lưu Tủ"):
                if cname.strip():
                    try:
                        conn = get_conn()
                        conn.execute("INSERT INTO cabinets (name, description) VALUES (?, ?)", (cname.strip(), cdesc.strip()))
                        conn.commit()
                        conn.close()
                        st.success(f"Đã thêm {cname.strip()}")
                        st.rerun()
                    except sqlite3.IntegrityError:
                        st.error("Tên Tủ đã tồn tại.")

    with col2:
        st.subheader("Thêm Ngăn vào Tủ")
        conn = get_conn()
        cabs = pd.read_sql_query("SELECT id, name FROM cabinets ORDER BY name", conn)
        conn.close()
        if not cabs.empty:
            with st.form("add_drw_form", clear_on_submit=True):
                c_dict = dict(zip(cabs["name"], cabs["id"]))
                sel_c = st.selectbox("Chọn Tủ", list(c_dict.keys()))
                dname = st.text_input("Tên Ngăn", placeholder="Ví dụ: Ngăn 3")
                ddesc = st.text_input("Mô tả Ngăn", placeholder="Ví dụ: Hồ sơ quý 1")
                if st.form_submit_button("Lưu Ngăn"):
                    if dname.strip():
                        try:
                            conn = get_conn()
                            conn.execute(
                                "INSERT INTO drawers (cabinet_id, name, description) VALUES (?, ?, ?)",
                                (int(c_dict[sel_c]), dname.strip(), ddesc.strip()),
                            )
                            conn.commit()
                            conn.close()
                            st.success(f"Đã thêm {dname.strip()} vào {sel_c}")
                            st.rerun()
                        except sqlite3.IntegrityError:
                            st.error("Ngăn này đã có trong Tủ.")

    st.divider()
    st.subheader("Danh sách các Cuốn chứng từ & vị trí Tủ / Ngăn")
    b_df = get_binders_df()
    drw_df = get_drawers_df()

    if not b_df.empty:
        b_show = b_df[["binder_name", "doc_type", "date_from", "date_to", "cabinet_name", "drawer_name", "so_ct_count", "line_count"]].copy()
        b_show["Từ ngày"] = b_show["date_from"].apply(fmt_vn_date)
        b_show["Đến ngày"] = b_show["date_to"].apply(fmt_vn_date)
        b_show = b_show[["binder_name", "doc_type", "Từ ngày", "Đến ngày", "cabinet_name", "drawer_name", "so_ct_count", "line_count"]].rename(
            columns={
                "binder_name": "Tên Cuốn chứng từ",
                "doc_type": "Loại Chứng từ",
                "cabinet_name": "Tủ",
                "drawer_name": "Ngăn",
                "so_ct_count": "Số lượng Số CT",
                "line_count": "Số dòng chi tiết",
            }
        )
        st.dataframe(b_show, use_container_width=True, hide_index=True)

        b_map = dict(zip(b_df["binder_name"], b_df["binder_id"]))
        b_labels = list(b_map.keys())
        d_map = dict(zip(drw_df["location_label"], drw_df["drawer_id"])) if not drw_df.empty else {}

        st.markdown("#### 1. Chuyển vị trí Cuốn chứng từ sang Tủ / Ngăn khác")
        if d_map:
            m_col1, m_col2, m_col3 = st.columns([2, 2, 1])
            with m_col1:
                pick_b = st.selectbox("Chọn Cuốn:", b_labels, key="move_b_sel")
            with m_col2:
                pick_d = st.selectbox("Chọn Tủ / Ngăn mới:", list(d_map.keys()), key="move_d_sel")
            with m_col3:
                st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)
                if st.button("Cập nhật vị trí"):
                    conn = get_conn()
                    conn.execute("UPDATE binders SET drawer_id = ? WHERE id = ?", (int(d_map[pick_d]), int(b_map[pick_b])))
                    conn.commit()
                    conn.close()
                    st.success("Đã cập nhật vị trí cuốn!")
                    st.rerun()

        st.markdown("#### 2. Gộp nhiều cuốn thành 1 cuốn")
        if len(b_labels) >= 2 and d_map:
            g_col1, g_col2 = st.columns([2, 1])
            with g_col1:
                selected_to_merge = st.multiselect("Chọn ít nhất 2 cuốn cần gộp:", options=b_labels, key="merge_b_multi")
            with g_col2:
                merged_name = st.text_input("Tên cuốn sau khi gộp:", value=b_labels[0], key="merge_b_name")
            g_col3, g_col4, g_col5 = st.columns([2, 1.5, 1])
            with g_col3:
                merged_loc = st.selectbox("Tủ / Ngăn lưu cuốn sau gộp:", list(d_map.keys()), key="merge_b_loc")
            with g_col4:
                st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)
                del_old_after_merge = st.checkbox("Xóa các cuốn nguồn cũ", value=True)
            with g_col5:
                st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)
                if st.button("🔗 Gộp cuốn", type="primary"):
                    try:
                        src_ids = [int(b_map[lbl]) for lbl in selected_to_merge]
                        merge_binders(src_ids, merged_name, int(d_map[merged_loc]), del_old_after_merge)
                        st.success(f"Đã gộp {len(src_ids)} cuốn thành '{merged_name.strip()}'!")
                        st.rerun()
                    except Exception as e:
                        st.error(str(e))

        st.markdown("#### 3. Xóa cuốn chứng từ")
        del_col1, del_col2, del_col3 = st.columns([2.5, 1.5, 1])
        with del_col1:
            pick_del_b = st.selectbox("Chọn cuốn cần xóa (sẽ xóa cả chứng từ thuộc cuốn đó):", b_labels, key="del_b_sel")
        with del_col2:
            st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)
            confirm_del = st.checkbox("Tôi xác nhận xóa cuốn này", key="confirm_del_b")
        with del_col3:
            st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)
            if st.button("🗑️ Xóa cuốn"):
                if not confirm_del:
                    st.warning("Hãy tick xác nhận trước khi xóa cuốn.")
                else:
                    delete_binder(int(b_map[pick_del_b]))
                    st.success(f"Đã xóa cuốn '{pick_del_b}'.")
                    st.rerun()
