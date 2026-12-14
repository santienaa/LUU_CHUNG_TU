import io
import textwrap
from datetime import date, datetime
import duckdb
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Quản Lý & Định Vị Chứng Từ (Excel PC)",
    page_icon="🗄️",
    layout="wide",
)

STANDARD_COLS = [
    "STT",
    "Số CT",
    "Ngày CT",
    "Loại Chứng từ",
    "Bộ phận",
    "Tên Cuốn chứng từ",
    "Tủ",
    "Ngăn",
]


# ==========================================
# 1. HÀM XỬ LÝ NGÀY, DUCKDB & FILE EXCEL
# ==========================================
def parse_vn_date(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s_val = str(val).strip()
    if s_val == "" or s_val.lower() in ("nat", "nan", "none"):
        return None
    if isinstance(val, (datetime, date, pd.Timestamp)):
        return pd.to_datetime(val).strftime("%Y-%m-%d")
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s_val[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    dt = pd.to_datetime(s_val, dayfirst=True, errors="coerce")
    return None if pd.isna(dt) else dt.strftime("%Y-%m-%d")


def fmt_vn_date(iso_str):
    if not iso_str:
        return ""
    s = str(iso_str).strip()
    if not s or s.lower() in ("nat", "nan", "none"):
        return ""
    try:
        return datetime.strptime(s[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return s


def run_duckdb_query(df: pd.DataFrame, sql: str, params: list | None = None) -> pd.DataFrame:
    """Thực thi câu lệnh SQL trên DataFrame thông qua DuckDB in-memory."""
    con = duckdb.connect(database=":memory:")
    try:
        con.register("vouchers", df)
        if params:
            return con.execute(sql, params).df()
        return con.execute(sql).df()
    finally:
        con.close()


def make_template_excel() -> bytes:
    """Tạo file Excel mẫu đúng chuẩn cột."""
    guide_df = pd.DataFrame(
        [
            {
                "STT": 1,
                "Số CT": "BC00001/01",
                "Ngày CT": "01/01/2026",
                "Loại Chứng từ": "BÁO CÓ NGÂN HÀNG",
                "Bộ phận": "ND",
                "Tên Cuốn chứng từ": "Cuốn BÁO CÓ NGÂN HÀNG (01/01/2026 - 31/01/2026)",
                "Tủ": "Tủ 01",
                "Ngăn": "Ngăn 1",
            }
        ]
    )
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        guide_df.to_excel(writer, index=False, sheet_name="chung_tu")
    return buf.getvalue()


def export_data_excel(df: pd.DataFrame) -> bytes:
    out_df = df.copy()
    for col in STANDARD_COLS:
        if col not in out_df.columns:
            out_df[col] = ""
    out_df = out_df[STANDARD_COLS]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out_df.to_excel(writer, index=False, sheet_name="chung_tu")
    return buf.getvalue()


def normalize_uploaded_df(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Chuẩn hóa dữ liệu từ file người dùng upload lên."""
    df = raw_df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    for col in STANDARD_COLS:
        if col not in df.columns:
            df[col] = ""

    df["STT"] = pd.to_numeric(df["STT"], errors="coerce")
    for text_col in ["Số CT", "Loại Chứng từ", "Bộ phận", "Tên Cuốn chứng từ", "Tủ", "Ngăn"]:
        df[text_col] = df[text_col].fillna("").astype(str).str.strip()

    parsed_dt = pd.to_datetime(df["Ngày CT"], dayfirst=True, errors="coerce")
    iso_series = parsed_dt.dt.strftime("%Y-%m-%d").fillna("")
    vn_series = parsed_dt.dt.strftime("%d/%m/%Y")

    raw_str = df["Ngày CT"].fillna("").astype(str).str.strip()
    df["Ngày CT"] = vn_series.where(iso_series != "", raw_str)

    df.loc[df["Tủ"] == "", "Tủ"] = "Chưa phân tủ"
    df.loc[df["Ngăn"] == "", "Ngăn"] = "Chưa phân ngăn"
    df["_iso_date"] = iso_series

    return df[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)


if "voucher_df" not in st.session_state:
    st.session_state.voucher_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
if "source_filename" not in st.session_state:
    st.session_state.source_filename = ""
if "temp_cabinet_map" not in st.session_state:
    st.session_state.temp_cabinet_map = {}


def _norm_key(s: str) -> str:
    return " ".join((s or "").strip().lower().split())


def sync_from_dataframe(df: pd.DataFrame):
    """Nạp danh sách Tủ và các Ngăn thuộc từng Tủ từ file dữ liệu bằng DuckDB."""
    st.session_state.temp_cabinet_map = {}
    if df.empty:
        return

    pairs_df = run_duckdb_query(
        df,
        """
        SELECT DISTINCT
            TRIM("Tủ") AS tu,
            TRIM("Ngăn") AS ngan
        FROM vouchers
        WHERE TRIM(COALESCE("Tủ", '')) <> ''
          AND TRIM("Tủ") <> 'Chưa phân tủ'
        ORDER BY tu, ngan
        """,
    )

    for _, r in pairs_df.iterrows():
        tu = str(r["tu"] or "").strip()
        ngan = str(r["ngan"] or "").strip()
        if not tu:
            continue
        matched_tu = next(
            (existing_tu for existing_tu in st.session_state.temp_cabinet_map if _norm_key(existing_tu) == _norm_key(tu)),
            None,
        )
        if matched_tu is None:
            st.session_state.temp_cabinet_map[tu] = []
            matched_tu = tu
        if ngan and ngan != "Chưa phân ngăn":
            ngan_list = st.session_state.temp_cabinet_map[matched_tu]
            if not any(_norm_key(x) == _norm_key(ngan) for x in ngan_list):
                ngan_list.append(ngan)


def create_temp_cabinet(tu_name: str) -> tuple[bool, str]:
    """Tạo Tủ mới vào danh sách tạm trên app; tên Tủ không được trùng nhau."""
    clean = " ".join((tu_name or "").strip().split())
    if not clean:
        return False, "Vui lòng nhập tên Tủ."
    if clean == "Chưa phân tủ":
        return False, "Tên Tủ không hợp lệ."
    for existing_tu in st.session_state.temp_cabinet_map:
        if _norm_key(existing_tu) == _norm_key(clean):
            return False, f"Tên Tủ '{existing_tu}' đã tồn tại (không được trùng tên Tủ)."
    st.session_state.temp_cabinet_map[clean] = []
    return True, f"Đã tạo tạm Tủ '{clean}' trên app."


def create_temp_drawer(tu_name: str, ngan_name: str) -> tuple[bool, str]:
    """Tạo Ngăn mới thuộc Tủ đã chọn; chỉ kiểm tra không trùng trong cùng 1 Tủ."""
    tu_clean = (tu_name or "").strip()
    ngan_clean = " ".join((ngan_name or "").strip().split())
    if not tu_clean or tu_clean not in st.session_state.temp_cabinet_map:
        return False, "Vui lòng chọn Tủ hợp lệ trước khi tạo Ngăn."
    if not ngan_clean:
        return False, "Vui lòng nhập tên Ngăn."
    if ngan_clean == "Chưa phân ngăn":
        return False, "Tên Ngăn không hợp lệ."

    ngan_list = st.session_state.temp_cabinet_map[tu_clean]
    for existing_ngan in ngan_list:
        if _norm_key(existing_ngan) == _norm_key(ngan_clean):
            return False, f"Ngăn '{existing_ngan}' đã tồn tại trong '{tu_clean}' (các ngăn cùng 1 tủ không được trùng nhau)."

    ngan_list.append(ngan_clean)
    return True, f"Đã tạo tạm Ngăn '{ngan_clean}' thuộc '{tu_clean}' trên app."


def get_temp_cabinets() -> list[str]:
    return list(st.session_state.temp_cabinet_map.keys())


def get_temp_drawers(tu_name: str) -> list[str]:
    if not tu_name or tu_name not in st.session_state.temp_cabinet_map:
        return []
    return list(st.session_state.temp_cabinet_map[tu_name])


# ==========================================
# 2. TRUY VẤN LỌC & MÔ PHỎNG BẰNG DUCKDB
# ==========================================
def filter_by_columns_duckdb(
    df: pd.DataFrame,
    so_ct_q: str,
    loai_ct_q: str,
    tu_ngay_q: str,
    den_ngay_q: str,
    cuon_q: str,
):
    """Lọc dữ liệu bằng DuckDB SQL; trả về (filtered_df, has_any_filter, date_error_msg)."""
    if df.empty:
        return pd.DataFrame(), False, None

    where_clauses = []
    params = []
    has_any_filter = False

    s_ct = (so_ct_q or "").strip().lower()
    if s_ct:
        has_any_filter = True
        where_clauses.append('LOWER(COALESCE("Số CT", \'\')) LIKE ?')
        params.append(f"%{s_ct}%")

    if loai_ct_q and loai_ct_q != "Tất cả":
        has_any_filter = True
        where_clauses.append('COALESCE("Loại Chứng từ", \'\') = ?')
        params.append(loai_ct_q)

    t_raw = (tu_ngay_q or "").strip()
    d_raw = (den_ngay_q or "").strip()
    t_iso = parse_vn_date(t_raw) if t_raw else None
    d_iso = parse_vn_date(d_raw) if d_raw else None

    if t_raw and not t_iso:
        return pd.DataFrame(), True, f"'Từ ngày' không hợp lệ: '{t_raw}' (nhập dạng DD/MM/YYYY hoặc YYYY-MM-DD)."
    if d_raw and not d_iso:
        return pd.DataFrame(), True, f"'Đến ngày' không hợp lệ: '{d_raw}' (nhập dạng DD/MM/YYYY hoặc YYYY-MM-DD)."
    if t_iso and d_iso and t_iso > d_iso:
        return pd.DataFrame(), True, "'Từ ngày' không được lớn hơn 'Đến ngày'."

    if t_iso or d_iso:
        has_any_filter = True
        if t_iso and d_iso:
            where_clauses.append('COALESCE("_iso_date", \'\') <> \'\' AND "_iso_date" >= ? AND "_iso_date" <= ?')
            params.extend([t_iso, d_iso])
        elif t_iso:
            where_clauses.append('COALESCE("_iso_date", \'\') <> \'\' AND "_iso_date" >= ?')
            params.append(t_iso)
        elif d_iso:
            where_clauses.append('COALESCE("_iso_date", \'\') <> \'\' AND "_iso_date" <= ?')
            params.append(d_iso)

    if cuon_q and cuon_q != "Tất cả":
        has_any_filter = True
        where_clauses.append('COALESCE("Tên Cuốn chứng từ", \'\') = ?')
        params.append(cuon_q)

    if not has_any_filter:
        return pd.DataFrame(), False, None

    sql = f"""
        SELECT *
        FROM vouchers
        WHERE {" AND ".join(where_clauses)}
        ORDER BY
            CASE WHEN COALESCE("_iso_date", '') = '' THEN 1 ELSE 0 END,
            "_iso_date" ASC,
            "Loại Chứng từ" ASC,
            "Số CT" ASC,
            "STT" ASC NULLS LAST
    """
    out = run_duckdb_query(df, sql, params)
    return out.reset_index(drop=True), True, None


def render_visual_map(
    df: pd.DataFrame,
    active_cab: str | None = None,
    active_drw: str | None = None,
    active_binder: str | None = None,
    only_active_cab: bool = False,
    only_active_drw: bool = False,
    matched_pairs: set[tuple[str, str]] | None = None,
):
    if df.empty:
        st.info("Chưa có dữ liệu vị trí Tủ – Ngăn để mô phỏng.")
        return

    st.markdown(
        textwrap.dedent("""
        <style>
        .cab-box {
            border: 2px solid #cbd5e1;
            border-radius: 12px;
            padding: 14px;
            margin-bottom: 14px;
            background-color: #f8fafc;
        }
        .cab-box-active {
            border: 2.5px solid #d97706;
            border-radius: 12px;
            padding: 14px;
            margin-bottom: 14px;
            background-color: #fffbeb;
            box-shadow: 0 0 0 3px rgba(245, 158, 11, 0.2);
        }
        .cab-title {
            font-size: 1.05rem;
            font-weight: 700;
            color: #0f172a;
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
            font-size: 0.74rem;
            font-weight: 700;
            margin-left: 6px;
        }
        </style>
        """),
        unsafe_allow_html=True,
    )

    agg_map = run_duckdb_query(
        df,
        """
        SELECT
            COALESCE("Tủ", 'Chưa phân tủ') AS tu,
            COALESCE("Ngăn", 'Chưa phân ngăn') AS ngan,
            CASE
                WHEN TRIM(COALESCE("Tên Cuốn chứng từ", '')) = '' THEN '(Chưa đặt tên cuốn)'
                ELSE TRIM("Tên Cuốn chứng từ")
            END AS binder_show,
            COUNT(DISTINCT "Số CT") AS so_ct_n,
            COUNT(*) AS dong_n
        FROM vouchers
        GROUP BY 1, 2, 3
        ORDER BY 1, 2, 3
        """,
    )

    if agg_map.empty:
        return

    cabs = sorted(agg_map["tu"].unique().tolist())
    if only_active_cab and active_cab:
        cabs = [c for c in cabs if c == active_cab]

    if not cabs:
        return

    cols = st.columns(min(3, len(cabs)))
    for idx, cab_name in enumerate(cabs):
        cab_sub = agg_map[agg_map["tu"] == cab_name]
        is_cab_hit = active_cab is not None and cab_name == active_cab
        box_cls = "cab-box-active" if is_cab_hit else "cab-box"

        drw_names = sorted(cab_sub["ngan"].unique().tolist())
        if only_active_drw and (active_drw is not None or matched_pairs):
            filtered_drws = []
            for d_name in drw_names:
                in_selected = is_cab_hit and active_drw is not None and d_name == active_drw
                in_matched = matched_pairs is not None and (cab_name, d_name) in matched_pairs
                if in_selected or in_matched:
                    filtered_drws.append(d_name)
            drw_names = filtered_drws

        drawers_html = []
        for drw_name in drw_names:
            drw_sub = cab_sub[cab_sub["ngan"] == drw_name]
            is_drw_hit = is_cab_hit and active_drw is not None and drw_name == active_drw
            drw_cls = "drawer-card-active" if is_drw_hit else "drawer-card"
            hit_badge = '<span class="badge-hit">VỊ TRÍ CHỨNG TỪ</span>' if is_drw_hit else ""

            pills = []
            for _, b_row in drw_sub.iterrows():
                b_name = b_row["binder_show"]
                is_b_hit = is_drw_hit and active_binder is not None and b_name == active_binder
                p_cls = "binder-pill-active" if is_b_hit else "binder-pill"
                mark = "📍 " if is_b_hit else "📘 "
                pills.append(
                    f'<span class="{p_cls}">{mark}{b_name} ({int(b_row["so_ct_n"])} Số CT)</span>'
                )

            drawer_block = (
                f'<div class="{drw_cls}">'
                f'<div style="font-weight:700;color:#1e293b;">🗄️ {drw_name}{hit_badge}</div>'
                f'<div style="margin-top:6px;">{"".join(pills)}</div>'
                f"</div>"
            )
            drawers_html.append(drawer_block)

        if only_active_drw and not drawers_html:
            continue

        cab_html = (
            f'<div class="{box_cls}">'
            f'<div class="cab-title">🚪 {cab_name}</div>'
            f'{"".join(drawers_html)}'
            f"</div>"
        )
        with cols[idx % len(cols)]:
            st.markdown(cab_html, unsafe_allow_html=True)


# ==========================================
# 3. THANH TRÊN: TẢI FILE MẪU / UPLOAD / TẢI FILE VỀ PC
# ==========================================
st.title("🗄️ Quản Lý & Định Vị Chứng Từ Lưu Trữ (Làm Việc Với File Excel PC)")

top1, top2, top3 = st.columns([1.4, 2.2, 1.4])

with top1:
    st.download_button(
        "📄 1. Tải file Excel mẫu (.xlsx)",
        data=make_template_excel(),
        file_name="MAU_CHUNG_TU_TU_NGAN.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

with top2:
    uploaded = st.file_uploader(
        "2. Upload file chứng từ từ PC (.xlsx / .xls)",
        type=["xlsx", "xls"],
        label_visibility="collapsed",
    )
    if uploaded is not None:
        file_sig = f"{uploaded.name}_{uploaded.size}"
        if st.session_state.get("_loaded_sig") != file_sig:
            xl = pd.ExcelFile(uploaded)
            sheet_default = (
                "chung_tu"
                if "chung_tu" in xl.sheet_names
                else ("kvct" if "kvct" in xl.sheet_names else xl.sheet_names[0])
            )
            raw = pd.read_excel(uploaded, sheet_name=sheet_default)
            norm_df = normalize_uploaded_df(raw)
            st.session_state.voucher_df = norm_df
            sync_from_dataframe(norm_df)
            st.session_state.source_filename = uploaded.name
            st.session_state["_loaded_sig"] = file_sig
            st.rerun()

with top3:
    cur_df = st.session_state.voucher_df
    out_name = (
        f"CAP_NHAT_{st.session_state.source_filename}"
        if st.session_state.source_filename
        else f"CHUNG_TU_{date.today().strftime('%Y%m%d')}.xlsx"
    )
    st.download_button(
        "💾 3. Tải file về lưu PC (.xlsx)",
        data=export_data_excel(cur_df),
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        disabled=cur_df.empty,
        use_container_width=True,
    )

cur_df = st.session_state.voucher_df
if cur_df.empty:
    st.warning("Chưa có dữ liệu nào được tải lên. Hãy bấm **Tải file Excel mẫu** hoặc **Upload file chứng từ từ PC** để bắt đầu.")
else:
    stats_df = run_duckdb_query(
        cur_df,
        """
        SELECT
            COUNT(*) AS total_rows,
            COUNT(DISTINCT "Số CT") AS total_so_ct,
            COUNT(DISTINCT NULLIF(TRIM(COALESCE("Tên Cuốn chứng từ", '')), '')) AS total_binders
        FROM vouchers
        """,
    )
    st.caption(
        f"Đang làm việc trên **{int(stats_df.loc[0, 'total_rows']):,}** dòng | "
        f"**{int(stats_df.loc[0, 'total_so_ct']):,}** Số CT | "
        f"**{int(stats_df.loc[0, 'total_binders']):,}** Cuốn đã đặt tên (DuckDB) | "
        f"Nguồn: `{st.session_state.source_filename or 'Chưa lưu file'}`"
    )

tab_search, tab_edit, tab_binders = st.tabs([
    "🔍 Tra cứu & Mô phỏng vị trí",
    "✏️ Thêm / Sửa / Xóa chứng từ",
    "📘 Đặt tên cuốn, Tạo Tủ – Ngăn & Gán vị trí",
])

# ------------------------------------------
# TAB 1: TRA CỨU THEO TỪNG CỘT & MÔ PHỎNG
# ------------------------------------------
with tab_search:
    st.subheader("Nhập / chọn thông tin lọc theo từng cột")

    if not cur_df.empty:
        loai_rows = run_duckdb_query(
            cur_df,
            'SELECT DISTINCT TRIM("Loại Chứng từ") AS v FROM vouchers WHERE TRIM(COALESCE("Loại Chứng từ", \'\')) <> \'\' ORDER BY 1',
        )
        cuon_rows = run_duckdb_query(
            cur_df,
            'SELECT DISTINCT TRIM("Tên Cuốn chứng từ") AS v FROM vouchers WHERE TRIM(COALESCE("Tên Cuốn chứng từ", \'\')) <> \'\' ORDER BY 1',
        )
        loai_options = ["Tất cả"] + loai_rows["v"].tolist()
        cuon_options = ["Tất cả"] + cuon_rows["v"].tolist()
    else:
        loai_options = ["Tất cả"]
        cuon_options = ["Tất cả"]

    f1, f2, f3_from, f3_to, f4 = st.columns([1.2, 1.4, 1.0, 1.0, 1.5])
    with f1:
        f_so_ct = st.text_input("Số CT", placeholder="Ví dụ: BC00001/01")
    with f2:
        f_loai_ct = st.selectbox("Loại Chứng từ", options=loai_options, index=0)
    with f3_from:
        f_tu_ngay = st.text_input("Từ ngày", placeholder="01/01/2026")
    with f3_to:
        f_den_ngay = st.text_input("Đến ngày", placeholder="31/01/2026")
    with f4:
        f_cuon = st.selectbox("Tên Cuốn chứng từ", options=cuon_options, index=0)

    o1, o2, o3, _ = st.columns([1.2, 1.3, 1.2, 1.3])
    with o1:
        only_cab = st.checkbox("Chỉ hiện Tủ chứa kết quả", value=True)
    with o2:
        only_drw = st.checkbox("Chỉ hiện Ngăn chứa kết quả", value=False)
    with o3:
        show_all = st.checkbox("Hiện toàn bộ sơ đồ", value=False)

    hit_df, has_filter, date_err = filter_by_columns_duckdb(cur_df, f_so_ct, f_loai_ct, f_tu_ngay, f_den_ngay, f_cuon)

    if date_err:
        st.error(date_err)
    elif has_filter:
        if hit_df.empty:
            st.warning("Không tìm thấy chứng từ nào khớp với điều kiện lọc hiện tại.")
            if show_all:
                render_visual_map(cur_df)
        else:
            hit_stats = run_duckdb_query(
                hit_df,
                'SELECT COUNT(*) AS n_rows, COUNT(DISTINCT "Số CT") AS n_ct FROM vouchers',
            )
            st.success(
                f"Tìm thấy **{int(hit_stats.loc[0, 'n_rows']):,}** dòng thuộc "
                f"**{int(hit_stats.loc[0, 'n_ct']):,}** Số CT."
            )

            pos_grp = run_duckdb_query(
                hit_df,
                """
                SELECT
                    CASE
                        WHEN TRIM(COALESCE("Tên Cuốn chứng từ", '')) = '' THEN '(Chưa đặt tên cuốn)'
                        ELSE TRIM("Tên Cuốn chứng từ")
                    END AS _cuon_label,
                    COALESCE("Tủ", 'Chưa phân tủ') AS "Tủ",
                    COALESCE("Ngăn", 'Chưa phân ngăn') AS "Ngăn",
                    COUNT(DISTINCT "Số CT") AS so_ct_n,
                    COUNT(*) AS dong_n
                FROM vouchers
                GROUP BY 1, 2, 3
                ORDER BY 1, 2, 3
                """,
            )
            pos_options = [
                f"{r['_cuon_label']}  ➔  {r['Tủ']} / {r['Ngăn']} ({int(r['so_ct_n'])} Số CT)"
                for _, r in pos_grp.iterrows()
            ]
            chosen_pos = st.selectbox("🎯 Chọn vị trí để làm nổi bật trên sơ đồ:", pos_options)
            p_row = pos_grp.iloc[pos_options.index(chosen_pos)]
            matched_pairs_set = set(zip(pos_grp["Tủ"].astype(str), pos_grp["Ngăn"].astype(str)))

            m1, m2, m3 = st.columns(3)
            m1.metric("Tủ lưu trữ", p_row["Tủ"])
            m2.metric("Ngăn lưu trữ", p_row["Ngăn"])
            m3.metric("Cuốn chứng từ", p_row["_cuon_label"])

            st.subheader("🗺️ Mô phỏng trực quan vị trí lưu trữ")
            render_visual_map(
                cur_df,
                active_cab=p_row["Tủ"],
                active_drw=p_row["Ngăn"],
                active_binder=p_row["_cuon_label"],
                only_active_cab=only_cab,
                only_active_drw=only_drw,
                matched_pairs=matched_pairs_set,
            )

            st.subheader("📋 Danh sách chứng từ tìm được")
            max_preview_rows = 2000
            if len(hit_df) > max_preview_rows:
                st.caption(f"Hiển thị {max_preview_rows:,} / {len(hit_df):,} dòng đầu tiên để đảm bảo tốc độ mượt. Tải file Excel (.xlsx) để lấy toàn bộ.")
                st.dataframe(hit_df[STANDARD_COLS].head(max_preview_rows), use_container_width=True, hide_index=True)
            else:
                st.dataframe(hit_df[STANDARD_COLS], use_container_width=True, hide_index=True)
    else:
        st.info("Nhập **Số CT**, khoảng **Từ ngày / Đến ngày**, hoặc chọn **Loại Chứng từ** / **Tên Cuốn chứng từ** ở các ô trên để lọc.")
        if show_all:
            render_visual_map(cur_df)

# ------------------------------------------
# TAB 2: THÊM / SỬA / XÓA CHỨNG TỪ
# ------------------------------------------
with tab_edit:
    st.subheader("Thêm chứng từ mới")
    existing_cabs = get_temp_cabinets()
    existing_binders = (
        run_duckdb_query(
            cur_df,
            'SELECT DISTINCT TRIM("Tên Cuốn chứng từ") AS v FROM vouchers WHERE TRIM(COALESCE("Tên Cuốn chứng từ", \'\')) <> \'\' ORDER BY 1',
        )["v"].tolist()
        if not cur_df.empty
        else []
    )

    with st.form("form_add_voucher", clear_on_submit=True):
        a1, a2, a3, a4 = st.columns(4)
        with a1:
            new_so_ct = st.text_input("Số CT (*)")
            new_stt = st.number_input("STT", min_value=0, step=1, value=0)
        with a2:
            new_ngay = st.date_input("Ngày CT (*)", value=date.today())
            new_loai = st.text_input("Loại Chứng từ (*)", placeholder="Ví dụ: BÁO CÓ NGÂN HÀNG")
        with a3:
            new_bp = st.text_input("Bộ phận", placeholder="Ví dụ: ND")
            new_cuon_sel = st.selectbox("Chọn Cuốn có sẵn (hoặc nhập mới bên cạnh)", [""] + existing_binders)
        with a4:
            new_cuon_txt = st.text_input("Tên Cuốn chứng từ mới (để trống nếu chưa đặt)")
            c_t, c_n = st.columns(2)
            with c_t:
                new_tu = st.text_input("Tủ (*)", value=existing_cabs[0] if existing_cabs else "Tủ 01")
            with c_n:
                new_ngan = st.text_input("Ngăn (*)", value="Ngăn 1")

        if st.form_submit_button("➕ Thêm vào danh sách", type="primary"):
            if not new_so_ct.strip() or not new_loai.strip():
                st.error("Cần nhập **Số CT** và **Loại Chứng từ**.")
            else:
                final_cuon = new_cuon_txt.strip() or new_cuon_sel.strip()
                iso_d = new_ngay.strftime("%Y-%m-%d")
                tu_val = new_tu.strip() or "Chưa phân tủ"
                ngan_val = new_ngan.strip() or "Chưa phân ngăn"
                add_row = pd.DataFrame(
                    [
                        {
                            "STT": int(new_stt) if new_stt > 0 else None,
                            "Số CT": new_so_ct.strip(),
                            "Ngày CT": fmt_vn_date(iso_d),
                            "Loại Chứng từ": new_loai.strip(),
                            "Bộ phận": new_bp.strip(),
                            "Tên Cuốn chứng từ": final_cuon,
                            "Tủ": tu_val,
                            "Ngăn": ngan_val,
                            "_iso_date": iso_d,
                        }
                    ]
                )
                merged_df = pd.concat([st.session_state.voucher_df, add_row], ignore_index=True)
                st.session_state.voucher_df = merged_df
                sync_from_dataframe(merged_df)
                st.success(f"Đã thêm chứng từ **{new_so_ct.strip()}**.")
                st.rerun()

    st.divider()
    st.subheader("Chỉnh sửa trực tiếp trên bảng & Xóa dòng")
    if not cur_df.empty:
        if len(cur_df) > 2000:
            st.warning(
                f"Dữ liệu có **{len(cur_df):,}** dòng. Để app không bị chậm khi chỉnh sửa bảng lớn, hãy lọc bớt ở tab **Tra cứu** hoặc dùng tab **Đặt tên cuốn, Tạo Tủ – Ngăn & Gán vị trí** để cập nhật hàng loạt bằng DuckDB."
            )
        edit_view = cur_df[STANDARD_COLS].head(2000).copy()
        edited = st.data_editor(
            edit_view,
            use_container_width=True,
            num_rows="dynamic",
            hide_index=True,
            key="main_voucher_editor",
        )
        if st.button("💾 Áp dụng thay đổi từ bảng"):
            updated = edited.copy()
            parsed_dt = pd.to_datetime(updated["Ngày CT"], dayfirst=True, errors="coerce")
            iso_s = parsed_dt.dt.strftime("%Y-%m-%d").fillna("")
            vn_s = parsed_dt.dt.strftime("%d/%m/%Y")
            raw_d = updated["Ngày CT"].fillna("").astype(str).str.strip()
            updated["Ngày CT"] = vn_s.where(iso_s != "", raw_d)
            updated["_iso_date"] = iso_s
            updated["Tên Cuốn chứng từ"] = updated["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip()
            updated["Tủ"] = updated["Tủ"].fillna("").astype(str).str.strip().replace("", "Chưa phân tủ")
            updated["Ngăn"] = updated["Ngăn"].fillna("").astype(str).str.strip().replace("", "Chưa phân ngăn")

            if len(cur_df) > 2000:
                tail_df = cur_df.iloc[2000:].copy()
                clean_updated = pd.concat([updated[STANDARD_COLS + ["_iso_date"]], tail_df], ignore_index=True)
            else:
                clean_updated = updated[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)

            st.session_state.voucher_df = clean_updated
            sync_from_dataframe(clean_updated)
            st.success("Đã cập nhật bảng dữ liệu! Nhớ bấm **Tải file về lưu PC** khi hoàn tất.")
            st.rerun()

# ------------------------------------------
# TAB 3: ĐẶT TÊN CUỐN, TẠO TỦ – NGĂN & GÁN VỊ TRÍ
# ------------------------------------------
with tab_binders:
    if cur_df.empty:
        st.info("Upload file dữ liệu để đặt tên cuốn, tạo Tủ – Ngăn và gán vị trí.")
    else:
        blank_count = int(
            run_duckdb_query(
                cur_df,
                "SELECT COUNT(*) AS c FROM vouchers WHERE TRIM(COALESCE(\"Tên Cuốn chứng từ\", '')) = ''",
            ).loc[0, "c"]
        )

        # --- PHẦN 1: TỰ ĐỘNG ĐẶT TÊN CUỐN BẰNG DUCKDB (CHỈ CHO DÒNG ĐANG TRỐNG) ---
        st.subheader("1. Tự động đặt tên cuốn (chỉ áp dụng cho dòng còn trống 'Tên Cuốn chứng từ')")
        st.caption(f"Hiện có **{blank_count:,}** dòng đang để trống cột **Tên Cuốn chứng từ**.")

        n_col1, n_col2 = st.columns([2, 1.5])
        with n_col1:
            name_mode = st.selectbox(
                "Kiểu đặt tên theo kỳ phát sinh:",
                ["1 cuốn / Loại CT (từ ngày - đến ngày)", "Theo tháng (MM/YYYY)", "Theo ngày (DD/MM/YYYY)"],
            )
        with n_col2:
            st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
            if st.button("🏷️ Tự động đặt tên cuốn (chỉ dòng trống)", type="primary", disabled=(blank_count == 0)):
                if name_mode == "Theo tháng (MM/YYYY)":
                    sql_gen = """
                        SELECT
                            v.*,
                            CASE
                                WHEN TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) <> '' THEN TRIM(v."Tên Cuốn chứng từ")
                                ELSE
                                    'Cuốn ' || TRIM(COALESCE(v."Loại Chứng từ", '')) || ' (' ||
                                    CASE
                                        WHEN LENGTH(COALESCE(v."_iso_date", '')) >= 7
                                            THEN SUBSTR(v."_iso_date", 6, 2) || '/' || SUBSTR(v."_iso_date", 1, 4)
                                        ELSE 'Không rõ kỳ'
                                    END || ')'
                            END AS new_binder_name
                        FROM vouchers v
                    """
                    df_b = run_duckdb_query(cur_df, sql_gen)
                elif name_mode == "Theo ngày (DD/MM/YYYY)":
                    sql_gen = """
                        SELECT
                            v.*,
                            CASE
                                WHEN TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) <> '' THEN TRIM(v."Tên Cuốn chứng từ")
                                ELSE
                                    'Cuốn ' || TRIM(COALESCE(v."Loại Chứng từ", '')) || ' (' ||
                                    CASE
                                        WHEN LENGTH(COALESCE(v."_iso_date", '')) >= 10
                                            THEN SUBSTR(v."_iso_date", 9, 2) || '/' || SUBSTR(v."_iso_date", 6, 2) || '/' || SUBSTR(v."_iso_date", 1, 4)
                                        ELSE 'Không rõ ngày'
                                    END || ')'
                            END AS new_binder_name
                        FROM vouchers v
                    """
                    df_b = run_duckdb_query(cur_df, sql_gen)
                else:
                    sql_gen = """
                        WITH bounds AS (
                            SELECT
                                TRIM(COALESCE("Loại Chứng từ", '')) AS loai_key,
                                MIN(NULLIF(COALESCE("_iso_date", ''), '')) AS min_iso,
                                MAX(NULLIF(COALESCE("_iso_date", ''), '')) AS max_iso
                            FROM vouchers
                            GROUP BY 1
                        )
                        SELECT
                            v.*,
                            CASE
                                WHEN TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) <> '' THEN TRIM(v."Tên Cuốn chứng từ")
                                ELSE
                                    'Cuốn ' || TRIM(COALESCE(v."Loại Chứng từ", '')) || ' (' ||
                                    COALESCE(
                                        CASE WHEN b.min_iso IS NOT NULL
                                            THEN SUBSTR(b.min_iso, 9, 2) || '/' || SUBSTR(b.min_iso, 6, 2) || '/' || SUBSTR(b.min_iso, 1, 4)
                                            ELSE '' END,
                                        ''
                                    ) || ' - ' ||
                                    COALESCE(
                                        CASE WHEN b.max_iso IS NOT NULL
                                            THEN SUBSTR(b.max_iso, 9, 2) || '/' || SUBSTR(b.max_iso, 6, 2) || '/' || SUBSTR(b.max_iso, 1, 4)
                                            ELSE '' END,
                                        ''
                                    ) || ')'
                            END AS new_binder_name
                        FROM vouchers v
                        LEFT JOIN bounds b ON TRIM(COALESCE(v."Loại Chứng từ", '')) = b.loai_key
                    """
                    df_b = run_duckdb_query(cur_df, sql_gen)

                df_b["Tên Cuốn chứng từ"] = df_b["new_binder_name"]
                df_b = df_b.drop(columns=["new_binder_name"])
                st.session_state.voucher_df = df_b[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)
                st.success(f"Đã tự động đặt tên cuốn cho **{blank_count:,}** dòng còn trống bằng DuckDB!")
                st.rerun()

        st.divider()

        # --- PHẦN 2: TẠO TẠM TỦ & NGĂN TRÊN APP (TRÁI CHỌN/XEM - PHẢI NHẬP/TẠO CÙNG HÀNG, ĐÓNG KHUNG) ---
        st.subheader("2. Tạo danh sách Tủ & Ngăn tạm trên app")
        st.caption(
            "Tên Tủ không được trùng nhau. Tên Ngăn thuộc từng Tủ (chỉ kiểm tra không trùng trong cùng 1 Tủ, có thể trùng tên ngăn ở Tủ khác)."
        )

        st.markdown(
            textwrap.dedent("""
            <style>
            .panel-box-cab {
                border: 1.5px solid #94a3b8;
                border-radius: 10px;
                padding: 12px 14px;
                margin-bottom: 12px;
                background-color: #f8fafc;
            }
            .panel-box-drw {
                border: 1.5px solid #93c5fd;
                border-radius: 10px;
                padding: 12px 14px;
                margin-bottom: 12px;
                background-color: #f0f9ff;
            }
            .panel-title {
                font-weight: 700;
                font-size: 0.98rem;
                color: #0f172a;
                margin-bottom: 8px;
            }
            .scroll-binder-box {
                max-height: 250px;
                overflow-y: auto;
                overflow-x: auto;
                border: 1.5px solid #cbd5e1;
                border-radius: 8px;
                padding: 8px 10px;
                background-color: #ffffff;
            }
            .picked-binder-row {
                background-color: #dcfce7;
                border-left: 4px solid #16a34a;
                color: #14532d;
                padding: 6px 10px;
                margin: 2px 0 6px 0;
                border-radius: 6px;
                font-size: 0.9rem;
                font-weight: 600;
                white-space: nowrap;
                display: inline-block;
                min-width: 100%;
            }
            .unpicked-binder-row {
                background-color: #f8fafc;
                border-left: 3px solid #cbd5e1;
                color: #334155;
                padding: 5px 10px;
                margin: 2px 0 6px 0;
                border-radius: 6px;
                font-size: 0.9rem;
                white-space: nowrap;
                display: inline-block;
                min-width: 100%;
            }
            </style>
            """),
            unsafe_allow_html=True,
        )

        temp_cabs = get_temp_cabinets()

        # Hàng 1: Bên trái chọn/xem Tủ đã có | Bên phải nhập Tủ mới + nút Tạo Tủ
        cab_left, cab_right = st.columns(2)
        with cab_left:
            st.markdown('<div class="panel-box-cab"><div class="panel-title">🚪 Tủ đã có (chọn Tủ để xem Ngăn tương ứng)</div>', unsafe_allow_html=True)
            selected_cab_for_create = st.selectbox(
                "Chọn Tủ:",
                options=temp_cabs if temp_cabs else ["(Chưa có Tủ nào)"],
                key="create_panel_pick_cab",
            )
            st.markdown("</div>", unsafe_allow_html=True)

        with cab_right:
            st.markdown('<div class="panel-box-cab"><div class="panel-title">➕ Tạo Tủ mới (tên Tủ không trùng)</div>', unsafe_allow_html=True)
            c_in, c_btn = st.columns([2.2, 1.0])
            with c_in:
                new_cab_name = st.text_input("Tên Tủ mới:", placeholder="Ví dụ: Tủ 02", key="input_new_cab_name")
            with c_btn:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("Tạo Tủ", key="btn_create_temp_cab", use_container_width=True):
                    ok, msg = create_temp_cabinet(new_cab_name)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)
            st.markdown("</div>", unsafe_allow_html=True)

        # Hàng 2: Bên trái droplist Ngăn đã có của Tủ | Bên phải nhập Ngăn mới + nút Tạo Ngăn
        drw_left, drw_right = st.columns(2)
        drws_of_picked_cab = get_temp_drawers(selected_cab_for_create) if temp_cabs else []

        with drw_left:
            st.markdown(
                f'<div class="panel-box-drw"><div class="panel-title">🗄️ Ngăn đã có thuộc \'{selected_cab_for_create}\'</div>',
                unsafe_allow_html=True,
            )
            st.selectbox(
                "Danh sách Ngăn của Tủ đã chọn:",
                options=drws_of_picked_cab if drws_of_picked_cab else ["(Tủ này chưa có Ngăn nào)"],
                key=f"view_drws_droplist_{selected_cab_for_create}",
            )
            st.markdown("</div>", unsafe_allow_html=True)

        with drw_right:
            st.markdown(
                f'<div class="panel-box-drw"><div class="panel-title">➕ Tạo Ngăn mới thuộc \'{selected_cab_for_create}\'</div>',
                unsafe_allow_html=True,
            )
            d_in, d_btn = st.columns([2.2, 1.0])
            with d_in:
                new_drw_name = st.text_input("Tên Ngăn mới:", placeholder="Ví dụ: Ngăn 1", key="input_new_drw_name")
            with d_btn:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("Tạo Ngăn", key="btn_create_temp_drw", disabled=(not temp_cabs), use_container_width=True):
                    ok, msg = create_temp_drawer(selected_cab_for_create, new_drw_name)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)
            st.markdown("</div>", unsafe_allow_html=True)

        if temp_cabs:
            summary_items = [
                f"**{t}**: {', '.join(get_temp_drawers(t)) if get_temp_drawers(t) else '(chưa có ngăn)'}"
                for t in temp_cabs
            ]
            st.info("🗂️ **Danh sách Tủ – Ngăn tạm hiện có trên app:**  " + "  |  ".join(summary_items))

        st.divider()

        # --- PHẦN 3: KHUNG CHỌN CUỐN BÊN TRÁI (CÓ LỌC + SCROLL DỌC/NGANG) & KHUNG GÁN TỦ-NGĂN BÊN PHẢI ---
        st.subheader("3. Gán Tủ – Ngăn cho 1 hoặc nhiều cuốn chứng từ")

        cuon_summary = run_duckdb_query(
            cur_df,
            """
            SELECT
                TRIM("Tên Cuốn chứng từ") AS "Tên Cuốn chứng từ",
                TRIM(COALESCE("Loại Chứng từ", '')) AS "Loại Chứng từ",
                COUNT(DISTINCT "Số CT") AS so_ct_n,
                STRING_AGG(DISTINCT COALESCE("Tủ", 'Chưa phân tủ'), ', ' ORDER BY COALESCE("Tủ", 'Chưa phân tủ')) AS tu_hien_tai,
                STRING_AGG(DISTINCT COALESCE("Ngăn", 'Chưa phân ngăn'), ', ' ORDER BY COALESCE("Ngăn", 'Chưa phân ngăn')) AS ngan_hien_tai
            FROM vouchers
            WHERE TRIM(COALESCE("Tên Cuốn chứng từ", '')) <> ''
            GROUP BY 1, 2
            ORDER BY 1
            """,
        ).reset_index(drop=True)

        if cuon_summary.empty:
            st.info("Chưa có cuốn nào được đặt tên. Hãy dùng nút **Tự động đặt tên cuốn** ở mục 1.")
        else:
            col_pick_left, col_assign_right = st.columns([1.45, 1.0])

            with col_pick_left:
                st.markdown("**Danh sách cuốn (bên trái — lọc nhanh, cuộn dọc/ngang, tick chọn tô màu xanh)**")
                flt_q_col, flt_t_col = st.columns([1.3, 1.0])
                with flt_q_col:
                    cuon_search_txt = st.text_input("Tìm tên cuốn:", placeholder="Gõ tên cuốn để lọc...", key="binder_filter_txt")
                with flt_t_col:
                    tu_filter_opts = ["Tất cả Tủ"] + (temp_cabs if temp_cabs else ["Chưa phân tủ"])
                    cuon_filter_tu = st.selectbox("Lọc theo Tủ hiện tại:", options=tu_filter_opts, key="binder_filter_tu")

                visible_indices = []
                q_low = (cuon_search_txt or "").strip().lower()
                for idx, r in cuon_summary.iterrows():
                    c_name_low = str(r["Tên Cuốn chứng từ"]).lower()
                    tu_cur_str = str(r["tu_hien_tai"])
                    match_txt = (not q_low) or (q_low in c_name_low)
                    match_tu = (cuon_filter_tu == "Tất cả Tủ") or (cuon_filter_tu in tu_cur_str)
                    if match_txt and match_tu:
                        visible_indices.append(idx)

                all_vis_checked = (
                    len(visible_indices) > 0
                    and all(bool(st.session_state.get(f"chk_cuon_{i}", False)) for i in visible_indices)
                )

                def _on_toggle_visible_all():
                    target_val = bool(st.session_state.get("toggle_select_all_cuon", False))
                    for i in visible_indices:
                        st.session_state[f"chk_cuon_{i}"] = target_val

                st.checkbox(
                    f"Chọn tất cả cuốn đang hiển thị ({len(visible_indices)} cuốn)",
                    value=all_vis_checked,
                    key="toggle_select_all_cuon",
                    on_change=_on_toggle_visible_all,
                )

                with st.container(height=270):
                    st.markdown('<div class="scroll-binder-box">', unsafe_allow_html=True)
                    if not visible_indices:
                        st.caption("Không có cuốn nào khớp bộ lọc hiện tại.")
                    for idx in visible_indices:
                        r = cuon_summary.iloc[idx]
                        c_name = r["Tên Cuốn chứng từ"]
                        chk_key = f"chk_cuon_{idx}"
                        is_checked = bool(st.session_state.get(chk_key, False))

                        row_c1, row_c2 = st.columns([0.08, 0.92])
                        with row_c1:
                            checked_val = st.checkbox(
                                f"Chọn {c_name}",
                                value=is_checked,
                                key=chk_key,
                                label_visibility="collapsed",
                            )
                        with row_c2:
                            row_cls = "picked-binder-row" if checked_val else "unpicked-binder-row"
                            icon = "✅ " if checked_val else ""
                            st.markdown(
                                f'<div class="{row_cls}">{icon}{c_name} '
                                f'<span style="font-weight:400;font-size:0.82rem;">'
                                f'— Hiện tại: {r["tu_hien_tai"]} / {r["ngan_hien_tai"]} ({int(r["so_ct_n"])} Số CT)</span></div>',
                                unsafe_allow_html=True,
                            )
                    st.markdown("</div>", unsafe_allow_html=True)

            selected_cuon_names = [
                cuon_summary.iloc[i]["Tên Cuốn chứng từ"]
                for i in range(len(cuon_summary))
                if bool(st.session_state.get(f"chk_cuon_{i}", False))
            ]

            with col_assign_right:
                st.markdown("**Chọn Tủ & Ngăn đích (bên phải tương ứng)**")
                if not temp_cabs:
                    st.warning("Chưa có Tủ nào trong danh sách tạm. Hãy tạo Tủ ở mục 2 phía trên.")
                else:
                    sel_assign_cab = st.selectbox("Chọn Tủ:", options=temp_cabs, key="assign_pick_cab")
                    drws_of_assign_cab = get_temp_drawers(sel_assign_cab)
                    sel_assign_drw = st.selectbox(
                        f"Chọn Ngăn (thuộc {sel_assign_cab}):",
                        options=drws_of_assign_cab if drws_of_assign_cab else ["(Chưa có Ngăn nào)"],
                        disabled=(len(drws_of_assign_cab) == 0),
                        key=f"assign_pick_drw_{sel_assign_cab}",
                    )

                    st.info(
                        f"📍 **Vị trí đích:** **{sel_assign_cab}** ➔ **{sel_assign_drw if drws_of_assign_cab else '(chưa có ngăn)'}**\n\n"
                        f"📘 **Số cuốn đã chọn:** **{len(selected_cuon_names)}** cuốn"
                    )

                    if st.button("✅ Xác nhận gán Tủ – Ngăn", type="primary", use_container_width=True):
                        if not selected_cuon_names:
                            st.error("Vui lòng tick chọn ít nhất **1 cuốn chứng từ** bên khung trái.")
                        elif not drws_of_assign_cab:
                            st.error(f"'{sel_assign_cab}' chưa có Ngăn nào. Hãy tạo Ngăn ở mục 2 trước.")
                        else:
                            con = duckdb.connect(database=":memory:")
                            try:
                                con.register("vouchers", cur_df)
                                con.register("selected_binders", pd.DataFrame({"c_name": selected_cuon_names}))
                                updated_df = con.execute(
                                    """
                                    SELECT
                                        v."STT",
                                        v."Số CT",
                                        v."Ngày CT",
                                        v."Loại Chứng từ",
                                        v."Bộ phận",
                                        v."Tên Cuốn chứng từ",
                                        CASE WHEN sb.c_name IS NOT NULL THEN ? ELSE v."Tủ" END AS "Tủ",
                                        CASE WHEN sb.c_name IS NOT NULL THEN ? ELSE v."Ngăn" END AS "Ngăn",
                                        v."_iso_date"
                                    FROM vouchers v
                                    LEFT JOIN selected_binders sb
                                        ON TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) = sb.c_name
                                    """,
                                    [sel_assign_cab, sel_assign_drw],
                                ).df()
                            finally:
                                con.close()

                            st.session_state.voucher_df = updated_df[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)
                            st.success(
                                f"Đã gán **{len(selected_cuon_names)}** cuốn vào **{sel_assign_cab} ➔ {sel_assign_drw}**!"
                            )
                            st.rerun()

        st.divider()

        # --- PHẦN 4: TỔNG HỢP CUỐN + DROPLIST LỌC TỦ & NGĂN TƯƠNG ỨNG ---
        st.subheader("Tổng hợp các Cuốn đang có trong dữ liệu")

        sum_b = run_duckdb_query(
            cur_df,
            """
            SELECT
                CASE
                    WHEN TRIM(COALESCE("Tên Cuốn chứng từ", '')) = '' THEN '(Chưa đặt tên cuốn)'
                    ELSE TRIM("Tên Cuốn chứng từ")
                END AS "Tên Cuốn chứng từ",
                COALESCE("Loại Chứng từ", '') AS "Loại Chứng từ",
                MIN(NULLIF(COALESCE("_iso_date", ''), '')) AS min_iso,
                MAX(NULLIF(COALESCE("_iso_date", ''), '')) AS max_iso,
                COALESCE("Tủ", 'Chưa phân tủ') AS "Tủ",
                COALESCE("Ngăn", 'Chưa phân ngăn') AS "Ngăn",
                COUNT(DISTINCT "Số CT") AS "Số lượng Số CT",
                COUNT(*) AS "Số dòng"
            FROM vouchers
            GROUP BY 1, 2, 5, 6
            ORDER BY 5, 6, 1, 2
            """,
        )
        sum_b["Từ ngày"] = sum_b["min_iso"].apply(fmt_vn_date)
        sum_b["Đến ngày"] = sum_b["max_iso"].apply(fmt_vn_date)

        flt_sum1, flt_sum2, _ = st.columns([1.4, 1.4, 2.2])
        sum_cab_opts = ["Tất cả Tủ"] + sorted(sum_b["Tủ"].dropna().unique().tolist())
        with flt_sum1:
            sum_sel_cab = st.selectbox("Chọn Tủ:", options=sum_cab_opts, key="sum_filter_cab")

        if sum_sel_cab == "Tất cả Tủ":
            sum_drw_pool = sorted(sum_b["Ngăn"].dropna().unique().tolist())
        else:
            sum_drw_pool = sorted(sum_b[sum_b["Tủ"] == sum_sel_cab]["Ngăn"].dropna().unique().tolist())
        sum_drw_opts = ["Tất cả Ngăn"] + sum_drw_pool

        with flt_sum2:
            sum_sel_drw = st.selectbox(
                "Chọn Ngăn (tương ứng):",
                options=sum_drw_opts,
                key=f"sum_filter_drw_{sum_sel_cab}",
            )

        filtered_sum_b = sum_b.copy()
        if sum_sel_cab != "Tất cả Tủ":
            filtered_sum_b = filtered_sum_b[filtered_sum_b["Tủ"] == sum_sel_cab]
        if sum_sel_drw != "Tất cả Ngăn":
            filtered_sum_b = filtered_sum_b[filtered_sum_b["Ngăn"] == sum_sel_drw]

        st.dataframe(
            filtered_sum_b[["Tên Cuốn chứng từ", "Loại Chứng từ", "Từ ngày", "Đến ngày", "Tủ", "Ngăn", "Số lượng Số CT", "Số dòng"]],
            use_container_width=True,
            hide_index=True,
        )
