import io
import math
import re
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

LAYOUT_COLS = ["Tủ", "Ngăn", "Cột", "Dòng", "Số cột lưới"]
SPAN_PATTERN = re.compile(r"\(\s*C(\d+)(?:\s*[-–]\s*C?(\d+))?\s*[-–]\s*D(\d+)\s*\)", re.IGNORECASE)


# ==========================================
# 1. DUCKDB ENGINE & HÀM XỬ LÝ DỮ LIỆU
# ==========================================
@st.cache_resource
def get_db_conn():
    """Giữ 1 kết nối DuckDB dùng chung trong phiên làm việc của app."""
    return duckdb.connect(database=":memory:")


def sync_vouchers_to_duckdb(df: pd.DataFrame):
    """Đồng bộ DataFrame hiện tại vào bảng 'vouchers' trong DuckDB."""
    con = get_db_conn()
    if df is None or df.empty:
        empty_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
        empty_df["STT"] = pd.Series(dtype="float64")
        for c in STANDARD_COLS + ["_iso_date"]:
            if c != "STT":
                empty_df[c] = pd.Series(dtype="str")
        con.register("_tmp_vouchers", empty_df)
        con.execute("CREATE OR REPLACE TABLE vouchers AS SELECT * FROM _tmp_vouchers")
        con.unregister("_tmp_vouchers")
        return

    work = df.copy()
    for col in STANDARD_COLS + ["_iso_date"]:
        if col not in work.columns:
            work[col] = ""
    work["STT"] = pd.to_numeric(work["STT"], errors="coerce")
    for c in STANDARD_COLS + ["_iso_date"]:
        if c != "STT":
            work[c] = work[c].fillna("").astype(str)
    work = work[STANDARD_COLS + ["_iso_date"]]

    con.register("_tmp_vouchers", work)
    con.execute("CREATE OR REPLACE TABLE vouchers AS SELECT * FROM _tmp_vouchers")
    con.unregister("_tmp_vouchers")


def query_sql(sql: str, params: list | None = None) -> pd.DataFrame:
    """Truy vấn trực tiếp bảng 'vouchers' trong DuckDB."""
    con = get_db_conn()
    try:
        con.execute("SELECT 1 FROM vouchers LIMIT 1").fetchall()
    except duckdb.CatalogException:
        sync_vouchers_to_duckdb(st.session_state.get("voucher_df", pd.DataFrame()))

    if params:
        return con.execute(sql, params).df()
    return con.execute(sql).df()


def parse_vn_date(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s_val = str(val).strip()
    if not s_val or s_val.lower() in ("nat", "nan", "none"):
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


def read_excel_fast(file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    """Ưu tiên engine calamine nếu có để đọc file Excel lớn nhanh hơn, fallback sang openpyxl."""
    bio = io.BytesIO(file_bytes)
    try:
        return pd.read_excel(bio, sheet_name=sheet_name, engine="calamine")
    except Exception:
        bio.seek(0)
        return pd.read_excel(bio, sheet_name=sheet_name, engine="openpyxl")


# ==========================================
# 2. TRẠNG THÁI PHIÊN & QUẢN LÝ TỦ - NGĂN + SHEET so_do_tu_ngan
# ==========================================
if "voucher_df" not in st.session_state:
    st.session_state.voucher_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
    sync_vouchers_to_duckdb(st.session_state.voucher_df)

if "source_filename" not in st.session_state:
    st.session_state.source_filename = ""

if "temp_cabinet_map" not in st.session_state:
    st.session_state.temp_cabinet_map = {}

if "layout_df" not in st.session_state:
    st.session_state.layout_df = pd.DataFrame(columns=LAYOUT_COLS)

if "cabinet_grid_cols" not in st.session_state:
    st.session_state.cabinet_grid_cols = 2

if "custom_row_specs" not in st.session_state:
    st.session_state.custom_row_specs = [
        "1-6",
        "6",
        "1-3, 4-5, 6",
        "1, 5-6",
    ]


def _norm_key(s: str) -> str:
    return " ".join((s or "").strip().lower().split())


def parse_drawer_span(drawer_label: str) -> tuple[int | None, int | None, int | None]:
    """Trả về (c_start, c_end, d_row) nếu có cú pháp (C1-6-D1) hoặc (C1-D1)."""
    s = str(drawer_label or "").strip()
    m = SPAN_PATTERN.search(s)
    if m:
        c1 = int(m.group(1))
        c2 = int(m.group(2)) if m.group(2) is not None else c1
        d1 = int(m.group(3))
        if c1 >= 1 and c2 >= c1 and d1 >= 1:
            return c1, c2, d1
    return None, None, None


def extract_cd_coords(drawer_label: str) -> tuple[int | None, int | None]:
    """Đọc tọa độ (C<cột bắt đầu>, D<dòng>) từ tên ngăn."""
    c1, _, d1 = parse_drawer_span(drawer_label)
    return c1, d1


def split_drawer_name(drawer_label: str) -> tuple[str, str]:
    """Tách phần tên ngăn phía trước và phần thẻ tọa độ/merge (C...-D...) cố định."""
    s = str(drawer_label or "").strip()
    m = SPAN_PATTERN.search(s)
    if m:
        prefix = s[: m.start()].strip()
        c1 = int(m.group(1))
        c2 = int(m.group(2)) if m.group(2) is not None else c1
        d1 = int(m.group(3))
        coord_tag = f"(C{c1}-D{d1})" if c1 == c2 else f"(C{c1}-{c2}-D{d1})"
        return prefix, coord_tag
    return s, ""


def build_drawer_name(new_prefix: str, coord_tag: str) -> str:
    """Ghép phần tên ngăn mới với phần tọa độ/merge cố định (nếu có)."""
    clean_pre = " ".join((new_prefix or "").strip().split())
    if not clean_pre:
        return ""
    clean_pre = SPAN_PATTERN.sub("", clean_pre).strip()
    if not clean_pre:
        return ""
    if coord_tag:
        return f"{clean_pre} {coord_tag}"
    return clean_pre


def parse_row_spec_to_drawers(spec_text: str, num_cols: int, row_idx: int) -> list[str]:
    """
    Chuyển cấu hình 1 dòng thành danh sách tên ngăn có tọa độ & merge cột:
    - '6' -> 6 ngăn chia đều cột 1..6
    - '1-6' -> 1 ngăn merge cột 1..6 trên dòng row_idx
    - '1-3, 4-5, 6' -> 3 ngăn: cột 1..3, cột 4..5, cột 6 trên dòng row_idx
    - '1, 5-6' -> 2 ngăn: cột 1, cột 5..6 trên dòng row_idx
    """
    txt = (spec_text or "").strip()
    n_col = max(1, int(num_cols))
    if not txt:
        return []

    parts = [p.strip() for p in txt.split(",") if p.strip()]
    if len(parts) == 1 and re.fullmatch(r"\d+", parts[0]):
        cnt = int(parts[0])
        if cnt <= 0:
            return []
        base_w = max(1, n_col // cnt)
        rem = max(0, n_col - base_w * cnt)
        out: list[str] = []
        cur_c = 1
        for i in range(cnt):
            w = base_w + (1 if i < rem else 0)
            c_end = min(n_col, cur_c + w - 1)
            tag = f"(C{cur_c}-D{row_idx})" if cur_c == c_end else f"(C{cur_c}-{c_end}-D{row_idx})"
            out.append(f"Ngăn D{row_idx}.{i + 1} {tag}")
            cur_c = c_end + 1
        return out

    out = []
    for i, part in enumerate(parts):
        m_rng = re.fullmatch(r"(\d+)\s*[-–]\s*(\d+)", part)
        if m_rng:
            c1, c2 = int(m_rng.group(1)), int(m_rng.group(2))
            if c1 > c2:
                c1, c2 = c2, c1
            c1 = max(1, min(n_col, c1))
            c2 = max(c1, min(n_col, c2))
            tag = f"(C{c1}-D{row_idx})" if c1 == c2 else f"(C{c1}-{c2}-D{row_idx})"
            out.append(f"Ngăn D{row_idx}.{i + 1} {tag}")
        elif re.fullmatch(r"\d+", part):
            c1 = max(1, min(n_col, int(part)))
            out.append(f"Ngăn D{row_idx}.{i + 1} (C{c1}-D{row_idx})")
    return out


def get_temp_cabinets() -> list[str]:
    return list(st.session_state.temp_cabinet_map.keys())


def get_temp_drawers(tu_name: str) -> list[str]:
    if not tu_name or tu_name not in st.session_state.temp_cabinet_map:
        return []
    return list(st.session_state.temp_cabinet_map[tu_name])


def _normalize_loaded_layout(raw_layout: pd.DataFrame | None, default_cols: int = 2) -> pd.DataFrame:
    """Chuẩn hóa toàn bộ dữ liệu đọc từ sheet 'so_do_tu_ngan'."""
    if raw_layout is None or raw_layout.empty:
        return pd.DataFrame(columns=LAYOUT_COLS)

    df = raw_layout.copy()
    df.columns = [str(c).strip() for c in df.columns]
    for c in LAYOUT_COLS:
        if c not in df.columns:
            df[c] = ""

    df["Tủ"] = df["Tủ"].fillna("").astype(str).str.strip()
    df["Ngăn"] = df["Ngăn"].fillna("").astype(str).str.strip()
    df["Cột"] = pd.to_numeric(df["Cột"], errors="coerce")
    df["Dòng"] = pd.to_numeric(df["Dòng"], errors="coerce")
    df["Số cột lưới"] = pd.to_numeric(df["Số cột lưới"], errors="coerce")

    df = df[
        (df["Tủ"] != "")
        & (~df["Tủ"].str.lower().isin(["nan", "none"]))
        & (df["Tủ"] != "Chưa phân tủ")
    ].copy()
    if df.empty:
        return pd.DataFrame(columns=LAYOUT_COLS)

    for idx, r in df.iterrows():
        ngan_str = r["Ngăn"]
        if ngan_str.lower() in ("nan", "none") or ngan_str == "Chưa phân ngăn":
            ngan_str = ""
        c1_ex, c2_ex, d_ex = parse_drawer_span(ngan_str)
        c_val = int(r["Cột"]) if pd.notna(r["Cột"]) and int(r["Cột"]) >= 1 else c1_ex
        d_val = int(r["Dòng"]) if pd.notna(r["Dòng"]) and int(r["Dòng"]) >= 1 else d_ex
        if c_val is None:
            c_val = 1
        if d_val is None:
            d_val = 1
        if ngan_str and (c1_ex is None or d_ex is None):
            ngan_str = f"{ngan_str} (C{c_val}-D{d_val})"
        elif ngan_str and c2_ex is not None and c2_ex > c_val:
            ngan_str = build_drawer_name(split_drawer_name(ngan_str)[0], f"(C{c_val}-{c2_ex}-D{d_val})")
        df.at[idx, "Ngăn"] = ngan_str
        df.at[idx, "Cột"] = int(c_val)
        df.at[idx, "Dòng"] = int(d_val)

    max_c_by_tu = df.groupby("Tủ")["Cột"].max().to_dict()
    base_c = max(1, int(default_cols or 2))
    for idx, r in df.iterrows():
        _, c2_ex, _ = parse_drawer_span(r["Ngăn"])
        span_end = max(int(r["Cột"]), int(c2_ex or r["Cột"]))
        grid_c = (
            int(r["Số cột lưới"])
            if pd.notna(r["Số cột lưới"]) and int(r["Số cột lưới"]) >= 1
            else max(base_c, int(max_c_by_tu.get(r["Tủ"], 1)), span_end)
        )
        df.at[idx, "Số cột lưới"] = int(grid_c)

    df["Cột"] = df["Cột"].astype(int)
    df["Dòng"] = df["Dòng"].astype(int)
    df["Số cột lưới"] = df["Số cột lưới"].astype(int)
    return df[LAYOUT_COLS].reset_index(drop=True)


def rebuild_layout_df_from_map(cab_map: dict, default_cols: int = 2) -> pd.DataFrame:
    """Dựng bảng LAYOUT_COLS từ cab_map hiện tại (bao gồm tủ và ngăn chưa có chứng từ)."""
    rows = []
    base_cols = max(1, int(default_cols or 2))
    existing_ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))

    for tu_name, drw_list in (cab_map or {}).items():
        tu_clean = str(tu_name or "").strip()
        if not tu_clean or tu_clean == "Chưa phân tủ":
            continue

        tu_prev_cols = (
            existing_ldf[existing_ldf["Tủ"].map(_norm_key) == _norm_key(tu_clean)]["Số cột lưới"]
            if not existing_ldf.empty
            else pd.Series(dtype="int64")
        )
        prev_grid_c = int(tu_prev_cols.max()) if not tu_prev_cols.empty else base_cols

        parsed = [(d, *parse_drawer_span(d)) for d in (drw_list or [])]
        exp_c = [max(c1, c2) for _, c1, c2, _ in parsed if c1 is not None and c2 is not None]
        exp_r = [r for _, _, _, r in parsed if r is not None]
        unplaced = sum(1 for _, c1, _, r in parsed if c1 is None or r is None)
        max_c = max([prev_grid_c] + exp_c)
        fb_rows = max(1, math.ceil(unplaced / max_c)) if unplaced > 0 else 1
        max_r = max([fb_rows] + exp_r)

        occupied: set[tuple[int, int]] = set()
        for _, c1, c2, r in parsed:
            if c1 is not None and c2 is not None and r is not None:
                for cc in range(c1, min(max_c, c2) + 1):
                    occupied.add((cc, r))

        free_slots = [
            (c, r)
            for r in range(1, max_r + 1)
            for c in range(1, max_c + 1)
            if (c, r) not in occupied
        ]
        free_iter = iter(free_slots)

        if not parsed:
            rows.append(
                {
                    "Tủ": tu_clean,
                    "Ngăn": "",
                    "Cột": 1,
                    "Dòng": 1,
                    "Số cột lưới": int(max_c),
                }
            )
        else:
            for d_name, c1_exp, _, r_exp in parsed:
                if c1_exp is not None and r_exp is not None:
                    c_pos, r_pos = c1_exp, r_exp
                else:
                    c_pos, r_pos = next(free_iter, (1, 1))
                rows.append(
                    {
                        "Tủ": tu_clean,
                        "Ngăn": str(d_name).strip(),
                        "Cột": int(c_pos),
                        "Dòng": int(r_pos),
                        "Số cột lưới": int(max_c),
                    }
                )

    if not rows:
        return pd.DataFrame(columns=LAYOUT_COLS)
    return pd.DataFrame(rows, columns=LAYOUT_COLS).reset_index(drop=True)


def restore_cabinet_map_from_layout_and_db(layout_raw: pd.DataFrame | None = None):
    """Lấy toàn bộ dữ liệu từ sheet 'so_do_tu_ngan' và đồng bộ với dữ liệu trên sheet chứng từ."""
    norm_layout = _normalize_loaded_layout(
        layout_raw,
        default_cols=int(st.session_state.get("cabinet_grid_cols", 2)),
    )
    st.session_state.temp_cabinet_map = {}
    max_cols_seen = int(st.session_state.get("cabinet_grid_cols", 2))

    if not norm_layout.empty:
        max_cols_seen = max(max_cols_seen, int(norm_layout["Số cột lưới"].max()))
        for _, r in norm_layout.iterrows():
            tu = str(r["Tủ"]).strip()
            matched_tu = next(
                (ex_tu for ex_tu in st.session_state.temp_cabinet_map if _norm_key(ex_tu) == _norm_key(tu)),
                None,
            )
            if matched_tu is None:
                st.session_state.temp_cabinet_map[tu] = []
                matched_tu = tu

            ngan = str(r["Ngăn"]).strip()
            if ngan and ngan != "Chưa phân ngăn":
                ngan_list = st.session_state.temp_cabinet_map[matched_tu]
                if not any(_norm_key(x) == _norm_key(ngan) for x in ngan_list):
                    ngan_list.append(ngan)

    pairs_df = query_sql(
        """
        SELECT DISTINCT
            TRIM("Tủ") AS tu,
            TRIM("Ngăn") AS ngan
        FROM vouchers
        WHERE TRIM(COALESCE("Tủ", '')) <> ''
          AND TRIM("Tủ") <> 'Chưa phân tủ'
        ORDER BY tu, ngan
        """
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

    st.session_state.cabinet_grid_cols = max(1, min(8, max_cols_seen))

    rebuilt = rebuild_layout_df_from_map(
        st.session_state.temp_cabinet_map,
        default_cols=st.session_state.cabinet_grid_cols,
    )
    if norm_layout.empty:
        st.session_state.layout_df = rebuilt
    else:
        combined = pd.concat([norm_layout, rebuilt], ignore_index=True)
        combined["_k_tu"] = combined["Tủ"].map(_norm_key)
        combined["_k_ngan"] = combined["Ngăn"].map(_norm_key)
        combined = combined.drop_duplicates(subset=["_k_tu", "_k_ngan"], keep="first")
        combined = combined.drop(columns=["_k_tu", "_k_ngan"])[LAYOUT_COLS].reset_index(drop=True)
        st.session_state.layout_df = combined


@st.cache_data(show_spinner=False)
def make_template_excel() -> bytes:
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
                "Ngăn": "Ngăn 1 (C1-D1)",
            }
        ]
    )
    layout_guide_df = rebuild_layout_df_from_map({"Tủ 01": ["Ngăn 1 (C1-D1)"]}, default_cols=2)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        guide_df.to_excel(writer, index=False, sheet_name="chung_tu")
        layout_guide_df.to_excel(writer, index=False, sheet_name="so_do_tu_ngan")
    return buf.getvalue()


def export_data_excel(df: pd.DataFrame, layout_df: pd.DataFrame, cab_map: dict, default_cols: int = 2) -> bytes:
    """Lưu ngược dữ liệu chứng từ vào sheet 'chung_tu' và toàn bộ cấu hình tủ/ngăn vào sheet 'so_do_tu_ngan'."""
    out_df = df.copy()
    for col in STANDARD_COLS:
        if col not in out_df.columns:
            out_df[col] = ""
    out_df = out_df[STANDARD_COLS]

    if layout_df is not None and not layout_df.empty:
        out_layout = layout_df.copy()
        for c in LAYOUT_COLS:
            if c not in out_layout.columns:
                out_layout[c] = ""
        out_layout = out_layout[LAYOUT_COLS]
    else:
        out_layout = rebuild_layout_df_from_map(cab_map, default_cols=default_cols)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out_df.to_excel(writer, index=False, sheet_name="chung_tu")
        out_layout.to_excel(writer, index=False, sheet_name="so_do_tu_ngan")
    return buf.getvalue()


def normalize_uploaded_df(raw_df: pd.DataFrame) -> pd.DataFrame:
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


def _apply_df_update(updated_df: pd.DataFrame):
    clean_u = updated_df[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)
    st.session_state.voucher_df = clean_u
    sync_vouchers_to_duckdb(clean_u)


def _refresh_layout_df():
    st.session_state.layout_df = rebuild_layout_df_from_map(
        st.session_state.temp_cabinet_map,
        default_cols=int(st.session_state.get("cabinet_grid_cols", 2)),
    )


def create_cabinet_with_drawers(
    tu_name: str,
    num_drawers: int,
    num_cols: int = 2,
    custom_row_specs: list[str] | None = None,
) -> tuple[bool, str]:
    """Tạo Tủ mới: hỗ trợ chia đều theo số ngăn hoặc tùy biến từng dòng + merge cột."""
    clean_tu = " ".join((tu_name or "").strip().split())
    if not clean_tu:
        return False, "Vui lòng nhập tên Tủ."
    if clean_tu == "Chưa phân tủ":
        return False, "Tên Tủ không hợp lệ."
    for existing_tu in st.session_state.temp_cabinet_map:
        if _norm_key(existing_tu) == _norm_key(clean_tu):
            return False, f"Tên Tủ '{existing_tu}' đã tồn tại (không được trùng tên Tủ)."

    n_col = max(1, int(num_cols))
    created_drawers: list[str] = []

    if custom_row_specs is not None:
        for row_i, spec_txt in enumerate(custom_row_specs, start=1):
            row_drws = parse_row_spec_to_drawers(spec_txt, n_col, row_i)
            for d_lbl in row_drws:
                if not any(_norm_key(x) == _norm_key(d_lbl) for x in created_drawers):
                    created_drawers.append(d_lbl)
    else:
        n_drw = max(0, int(num_drawers))
        n_row = max(1, math.ceil(n_drw / n_col)) if n_drw > 0 else 0
        for idx in range(n_drw):
            c_idx = idx // n_row
            r_idx = idx % n_row
            created_drawers.append(f"Ngăn {idx + 1} (C{c_idx + 1}-D{r_idx + 1})")

    st.session_state.temp_cabinet_map[clean_tu] = created_drawers
    st.session_state.cabinet_grid_cols = max(int(st.session_state.get("cabinet_grid_cols", 2)), n_col)
    _refresh_layout_df()
    return True, f"Đã tạo Tủ '{clean_tu}' với {len(created_drawers)} ngăn (bố trí {n_col} cột)."


def add_single_drawer(
    tu_name: str,
    ngan_name: str,
    col_idx: int = 1,
    row_idx: int = 1,
    col_end: int | None = None,
) -> tuple[bool, str]:
    tu_clean = (tu_name or "").strip()
    if not tu_clean or tu_clean not in st.session_state.temp_cabinet_map:
        return False, "Vui lòng chọn Tủ hợp lệ trước khi thêm Ngăn."

    raw_ngan = " ".join((ngan_name or "").strip().split())
    if not raw_ngan or raw_ngan == "Chưa phân ngăn":
        return False, "Tên Ngăn không hợp lệ."

    c1_p, c2_p, r_p = parse_drawer_span(raw_ngan)
    c1_final = c1_p if c1_p is not None else max(1, int(col_idx))
    r_final = r_p if r_p is not None else max(1, int(row_idx))
    c2_raw = c2_p if c2_p is not None else (int(col_end) if col_end is not None else c1_final)
    c2_final = max(c1_final, c2_raw)

    coord_tag = f"(C{c1_final}-D{r_final})" if c2_final == c1_final else f"(C{c1_final}-{c2_final}-D{r_final})"
    ngan_clean = build_drawer_name(raw_ngan, coord_tag)

    ngan_list = st.session_state.temp_cabinet_map[tu_clean]
    if any(_norm_key(x) == _norm_key(ngan_clean) for x in ngan_list):
        return False, f"Ngăn '{ngan_clean}' đã tồn tại trong '{tu_clean}'."

    ngan_list.append(ngan_clean)
    st.session_state.cabinet_grid_cols = max(int(st.session_state.get("cabinet_grid_cols", 2)), c2_final)
    _refresh_layout_df()
    return True, f"Đã thêm Ngăn '{ngan_clean}' vào '{tu_clean}'."


def rename_cabinet(old_tu: str, new_tu: str) -> tuple[bool, str]:
    old_clean = (old_tu or "").strip()
    new_clean = " ".join((new_tu or "").strip().split())
    if not old_clean or old_clean not in st.session_state.temp_cabinet_map:
        return False, "Tủ cần đổi tên không tồn tại."
    if not new_clean or new_clean == "Chưa phân tủ":
        return False, "Tên Tủ mới không hợp lệ."
    for existing_tu in st.session_state.temp_cabinet_map:
        if existing_tu != old_clean and _norm_key(existing_tu) == _norm_key(new_clean):
            return False, f"Tên Tủ '{new_clean}' đã tồn tại."

    new_map = {}
    for k, v in st.session_state.temp_cabinet_map.items():
        new_map[new_clean if k == old_clean else k] = v
    st.session_state.temp_cabinet_map = new_map

    ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
    if not ldf.empty:
        l_mask = ldf["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(old_clean)
        ldf.loc[l_mask, "Tủ"] = new_clean
        st.session_state.layout_df = ldf.reset_index(drop=True)

    df = st.session_state.voucher_df.copy()
    if not df.empty:
        mask = df["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(old_clean)
        df.loc[mask, "Tủ"] = new_clean
        _apply_df_update(df)
    return True, f"Đã đổi tên Tủ '{old_clean}' ➔ '{new_clean}'."


def delete_cabinet(tu_name: str) -> tuple[bool, str]:
    tu_clean = (tu_name or "").strip()
    if not tu_clean or tu_clean not in st.session_state.temp_cabinet_map:
        return False, "Tủ cần xóa không tồn tại."
    del st.session_state.temp_cabinet_map[tu_clean]

    ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
    if not ldf.empty:
        keep_mask = ldf["Tủ"].astype(str).str.strip().map(_norm_key) != _norm_key(tu_clean)
        st.session_state.layout_df = ldf[keep_mask].reset_index(drop=True)

    df = st.session_state.voucher_df.copy()
    if not df.empty:
        mask = df["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(tu_clean)
        df.loc[mask, "Tủ"] = "Chưa phân tủ"
        df.loc[mask, "Ngăn"] = "Chưa phân ngăn"
        _apply_df_update(df)
    return True, f"Đã xóa Tủ '{tu_clean}' và chuyển các chứng từ liên quan về 'Chưa phân tủ / Chưa phân ngăn'."


def rename_drawer_prefix(tu_name: str, old_ngan: str, new_prefix: str) -> tuple[bool, str]:
    """Chỉ sửa phần tên ngăn phía trước, giữ nguyên phần tọa độ / merge cột cố định."""
    tu_clean = (tu_name or "").strip()
    old_clean = (old_ngan or "").strip()
    if not tu_clean or tu_clean not in st.session_state.temp_cabinet_map:
        return False, "Tủ không tồn tại."
    ngan_list = st.session_state.temp_cabinet_map[tu_clean]
    if old_clean not in ngan_list:
        return False, "Ngăn cần đổi tên không tồn tại trong Tủ này."

    _, coord_tag = split_drawer_name(old_clean)
    new_clean = build_drawer_name(new_prefix, coord_tag)
    if not new_clean or new_clean == "Chưa phân ngăn":
        return False, "Tên Ngăn phía trước không được để trống."

    for item in ngan_list:
        if item != old_clean and _norm_key(item) == _norm_key(new_clean):
            return False, f"Ngăn '{new_clean}' đã tồn tại trong '{tu_clean}'."

    st.session_state.temp_cabinet_map[tu_clean] = [new_clean if x == old_clean else x for x in ngan_list]

    ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
    if not ldf.empty:
        l_mask = (
            (ldf["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(tu_clean))
            & (ldf["Ngăn"].astype(str).str.strip().map(_norm_key) == _norm_key(old_clean))
        )
        ldf.loc[l_mask, "Ngăn"] = new_clean
        st.session_state.layout_df = ldf.reset_index(drop=True)

    df = st.session_state.voucher_df.copy()
    if not df.empty:
        mask = (
            (df["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(tu_clean))
            & (df["Ngăn"].astype(str).str.strip().map(_norm_key) == _norm_key(old_clean))
        )
        df.loc[mask, "Ngăn"] = new_clean
        _apply_df_update(df)
    return True, f"Đã đổi tên Ngăn '{old_clean}' ➔ '{new_clean}' (giữ nguyên tọa độ {coord_tag or 'mặc định'})."


def delete_drawer(tu_name: str, ngan_name: str) -> tuple[bool, str]:
    tu_clean = (tu_name or "").strip()
    ngan_clean = (ngan_name or "").strip()
    if not tu_clean or tu_clean not in st.session_state.temp_cabinet_map:
        return False, "Tủ không tồn tại."
    ngan_list = st.session_state.temp_cabinet_map[tu_clean]
    if ngan_clean not in ngan_list:
        return False, "Ngăn cần xóa không tồn tại trong Tủ này."
    st.session_state.temp_cabinet_map[tu_clean] = [x for x in ngan_list if x != ngan_clean]

    ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
    if not ldf.empty:
        drop_mask = (
            (ldf["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(tu_clean))
            & (ldf["Ngăn"].astype(str).str.strip().map(_norm_key) == _norm_key(ngan_clean))
        )
        st.session_state.layout_df = ldf[~drop_mask].reset_index(drop=True)

    df = st.session_state.voucher_df.copy()
    if not df.empty:
        mask = (
            (df["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(tu_clean))
            & (df["Ngăn"].astype(str).str.strip().map(_norm_key) == _norm_key(ngan_clean))
        )
        df.loc[mask, "Ngăn"] = "Chưa phân ngăn"
        empty_tu_mask = mask & (df["Tủ"].astype(str).str.strip().isin(["", "Chưa phân tủ"]))
        df.loc[empty_tu_mask, "Tủ"] = "Chưa phân tủ"
        _apply_df_update(df)
    return True, f"Đã xóa Ngăn '{ngan_clean}' khỏi '{tu_clean}' và chuyển các chứng từ sang 'Chưa phân ngăn'."


# ==========================================
# 3. LỌC & MÔ PHỎNG TRỰC QUAN ĐÚNG TỌA ĐỘ & MERGE CỘT
# ==========================================
def filter_by_columns_duckdb(
    so_ct_q: str,
    loai_ct_q: str,
    tu_ngay_q: str,
    den_ngay_q: str,
    cuon_q: str,
):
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
    out = query_sql(sql, params)
    return out.reset_index(drop=True), True, None


def render_visual_map(
    active_cab: str | None = None,
    active_drw: str | None = None,
    active_binder: str | None = None,
    only_active_cab: bool = False,
    only_active_drw: bool = False,
    matched_pairs: set[tuple[str, str]] | None = None,
    num_cols_grid: int | None = None,
):
    agg_map = query_sql(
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
        """
    )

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
        .cab-box:hover, .cab-box-active:hover {
            border-color: #2563eb;
            background-color: #eff6ff;
            box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.16);
            transition: all .15s ease-in-out;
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
            font-size: 1.08rem;
            font-weight: 700;
            color: #0f172a;
            margin-bottom: 10px;
            text-align: center;
            padding-bottom: 6px;
            border-bottom: 1.5px solid #cbd5e1;
        }
        .drawer-table-grid {
            display: grid;
            gap: 8px;
        }
        .drawer-card {
            border: 1.5px solid #94a3b8;
            border-radius: 8px;
            padding: 9px 11px;
            background-color: #e2e8f0;
        }
        .drawer-card:hover, .drawer-card-active:hover {
            border-color: #2563eb;
            background-color: #dbeafe;
            box-shadow: 0 3px 10px rgba(37, 99, 235, 0.18);
            transition: all .15s ease-in-out;
        }
        .drawer-card-active {
            border: 2.5px solid #dc2626;
            border-radius: 8px;
            padding: 9px 11px;
            background-color: #fef2f2;
            box-shadow: 0 4px 12px rgba(220, 38, 38, 0.16);
        }
        .binder-pill {
            display: inline-block;
            padding: 2px 7px;
            margin: 3px 4px 0 0;
            border-radius: 6px;
            font-size: 0.8rem;
            background-color: #ffffff;
            color: #1e293b;
            font-weight: 500;
        }
        .binder-pill:hover, .binder-pill-active:hover {
            background-color: #bfdbfe;
            color: #1d4ed8;
            outline: 2px solid #60a5fa;
            cursor: pointer;
            transition: all .15s ease-in-out;
        }
        .binder-pill-active {
            display: inline-block;
            padding: 2px 7px;
            margin: 3px 4px 0 0;
            border-radius: 6px;
            font-size: 0.8rem;
            background-color: #fee2e2;
            color: #991b1b;
            border: 1px solid #ef4444;
            font-weight: 700;
        }
        .badge-hit {
            background-color: #dc2626;
            color: #ffffff;
            padding: 2px 6px;
            border-radius: 999px;
            font-size: 0.7rem;
            font-weight: 700;
            margin-left: 5px;
        }
        </style>
        """),
        unsafe_allow_html=True,
    )

    cabs_db = set(agg_map["tu"].unique().tolist()) if not agg_map.empty else set()
    cabs_cfg = set(get_temp_cabinets())
    ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
    cabs_ldf = set(ldf["Tủ"].dropna().unique().tolist()) if not ldf.empty else set()
    cabs = sorted(cabs_db | cabs_cfg | cabs_ldf)

    if only_active_cab and active_cab:
        cabs = [c for c in cabs if c == active_cab]

    if not cabs:
        st.info("Chưa có dữ liệu vị trí Tủ – Ngăn để mô phỏng.")
        return

    base_cols_ui = max(1, int(num_cols_grid or st.session_state.get("cabinet_grid_cols", 2)))
    outer_cols = st.columns(min(2, len(cabs)))

    for idx, cab_name in enumerate(cabs):
        cab_sub = agg_map[agg_map["tu"] == cab_name] if not agg_map.empty else pd.DataFrame()
        cab_ldf = ldf[ldf["Tủ"].map(_norm_key) == _norm_key(cab_name)] if not ldf.empty else pd.DataFrame()
        is_cab_hit = active_cab is not None and cab_name == active_cab
        box_cls = "cab-box-active" if is_cab_hit else "cab-box"

        span_lookup: dict[str, tuple[int, int, int]] = {}
        cab_grid_cols = base_cols_ui
        if not cab_ldf.empty:
            cab_grid_cols = max(
                cab_grid_cols,
                int(pd.to_numeric(cab_ldf["Số cột lưới"], errors="coerce").max() or base_cols_ui),
            )
            for _, lr in cab_ldf.iterrows():
                d_lbl = str(lr.get("Ngăn", "") or "").strip()
                if d_lbl and d_lbl != "Chưa phân ngăn":
                    c1_p, c2_p, d_p = parse_drawer_span(d_lbl)
                    c1_n = max(1, int(pd.to_numeric(lr.get("Cột", 1), errors="coerce") or 1))
                    d_n = max(1, int(pd.to_numeric(lr.get("Dòng", 1), errors="coerce") or 1))
                    c2_n = max(c1_n, int(c2_p or c1_n))
                    if c1_p is not None and d_p is not None:
                        c1_n, d_n = c1_p, d_p
                    span_lookup[d_lbl] = (c1_n, c2_n, d_n)

        cfg_drws = get_temp_drawers(cab_name)
        ldf_drws = list(span_lookup.keys())
        db_drws = sorted(cab_sub["ngan"].unique().tolist()) if not cab_sub.empty else []

        ordered_drws: list[str] = []
        for d in ldf_drws + cfg_drws + db_drws:
            if d and d != "Chưa phân ngăn" and d not in ordered_drws:
                ordered_drws.append(d)

        if only_active_drw and (active_drw is not None or matched_pairs):
            filtered_drws = []
            for d_name in ordered_drws:
                in_selected = is_cab_hit and active_drw is not None and d_name == active_drw
                in_matched = matched_pairs is not None and (cab_name, d_name) in matched_pairs
                if in_selected or in_matched:
                    filtered_drws.append(d_name)
            ordered_drws = filtered_drws

        if only_active_drw and not ordered_drws:
            continue

        resolved_spans: list[tuple[int | None, int | None, int | None]] = []
        for d in ordered_drws:
            if d in span_lookup:
                resolved_spans.append(span_lookup[d])
            else:
                c1_p, c2_p, d_p = parse_drawer_span(d)
                resolved_spans.append((c1_p, c2_p, d_p))

        explicit_cols = [max(c1, c2) for c1, c2, _ in resolved_spans if c1 is not None and c2 is not None]
        explicit_rows = [r for _, _, r in resolved_spans if r is not None]
        unplaced_count = sum(1 for c1, _, r in resolved_spans if c1 is None or r is None)
        max_c = max([cab_grid_cols] + explicit_cols)
        fallback_rows = max(1, math.ceil(unplaced_count / max_c)) if unplaced_count > 0 else 1
        max_r = max([fallback_rows] + explicit_rows)

        occupied: set[tuple[int, int]] = set()
        for c1_v, c2_v, r_v in resolved_spans:
            if c1_v is not None and c2_v is not None and r_v is not None:
                for cc in range(c1_v, min(max_c, c2_v) + 1):
                    occupied.add((cc, r_v))

        free_slots = [
            (c_i, r_i)
            for r_i in range(1, max_r + 1)
            for c_i in range(1, max_c + 1)
            if (c_i, r_i) not in occupied
        ]
        free_iter = iter(free_slots)

        cells_html = []
        for drw_name, (c1_exp, c2_exp, r_exp) in zip(ordered_drws, resolved_spans):
            if c1_exp is not None and c2_exp is not None and r_exp is not None:
                c1_pos = min(max_c, c1_exp)
                c2_pos = min(max_c, max(c1_pos, c2_exp))
                r_pos = r_exp
            else:
                c1_pos, r_pos = next(free_iter, (1, 1))
                c2_pos = c1_pos

            grid_col_css = f"{c1_pos} / {c2_pos + 1}" if c2_pos > c1_pos else f"{c1_pos}"
            display_drw_name, _ = split_drawer_name(drw_name)
            if not display_drw_name:
                display_drw_name = drw_name

            drw_sub = cab_sub[cab_sub["ngan"] == drw_name] if not cab_sub.empty else pd.DataFrame()
            is_drw_hit = is_cab_hit and active_drw is not None and drw_name == active_drw
            drw_cls = "drawer-card-active" if is_drw_hit else "drawer-card"
            hit_badge = '<span class="badge-hit">VỊ TRÍ CHỨNG TỪ</span>' if is_drw_hit else ""

            pills = []
            if not drw_sub.empty:
                for _, b_row in drw_sub.iterrows():
                    b_name = b_row["binder_show"]
                    is_b_hit = is_drw_hit and active_binder is not None and b_name == active_binder
                    p_cls = "binder-pill-active" if is_b_hit else "binder-pill"
                    mark = "📍 " if is_b_hit else "📘 "
                    pills.append(
                        f'<span class="{p_cls}">{mark}{b_name} ({int(b_row["so_ct_n"])} Số CT)</span>'
                    )
            else:
                pills.append('<span class="binder-pill" style="color:#64748b;">(Trống)</span>')

            cells_html.append(
                f'<div class="{drw_cls}" style="grid-column:{grid_col_css};grid-row:{r_pos};">'
                f'<div style="font-weight:700;color:#0f172a;">🗄️ {display_drw_name}{hit_badge}</div>'
                f'<div style="margin-top:6px;">{"".join(pills)}</div>'
                f"</div>"
            )

        cab_html = (
            f'<div class="{box_cls}">'
            f'<div class="cab-title">🚪 {cab_name}</div>'
            f'<div class="drawer-table-grid" style="grid-template-columns:repeat({max_c}, minmax(0, 1fr));">'
            f'{"".join(cells_html)}'
            f"</div>"
            f"</div>"
        )
        with outer_cols[idx % len(outer_cols)]:
            st.markdown(cab_html, unsafe_allow_html=True)


# ==========================================
# 4. THANH TRÊN: TẢI FILE MẪU / UPLOAD / TẢI FILE VỀ PC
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
            file_bytes = uploaded.getvalue()
            xl = pd.ExcelFile(io.BytesIO(file_bytes))
            sheet_default = (
                "chung_tu"
                if "chung_tu" in xl.sheet_names
                else ("kvct" if "kvct" in xl.sheet_names else xl.sheet_names[0])
            )
            raw = read_excel_fast(file_bytes, sheet_default)
            norm_df = normalize_uploaded_df(raw)
            st.session_state.voucher_df = norm_df
            sync_vouchers_to_duckdb(norm_df)

            layout_raw = None
            if "so_do_tu_ngan" in xl.sheet_names:
                layout_raw = read_excel_fast(file_bytes, "so_do_tu_ngan")
            restore_cabinet_map_from_layout_and_db(layout_raw)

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
        data=export_data_excel(
            cur_df,
            st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS)),
            st.session_state.get("temp_cabinet_map", {}),
            default_cols=int(st.session_state.get("cabinet_grid_cols", 2)),
        ),
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

cur_df = st.session_state.voucher_df
if cur_df.empty:
    st.warning("Chưa có dữ liệu nào được tải lên. Hãy bấm **Tải file Excel mẫu** hoặc **Upload file chứng từ từ PC** để bắt đầu.")
else:
    stats_df = query_sql(
        """
        SELECT
            COUNT(*) AS total_rows,
            COUNT(DISTINCT "Số CT") AS total_so_ct,
            COUNT(DISTINCT NULLIF(TRIM(COALESCE("Tên Cuốn chứng từ", '')), '')) AS total_binders
        FROM vouchers
        """
    )
    st.caption(
        f"Đang làm việc trên **{int(stats_df.loc[0, 'total_rows']):,}** dòng | "
        f"**{int(stats_df.loc[0, 'total_so_ct']):,}** Số CT | "
        f"**{int(stats_df.loc[0, 'total_binders']):,}** Cuốn đã đặt tên (DuckDB) | "
        f"Nguồn: `{st.session_state.source_filename or 'Chưa lưu file'}`"
    )

tab_search, tab_binders = st.tabs([
    "🔍 Tra cứu & Mô phỏng vị trí",
    "📘 Đặt tên cuốn, Tạo Tủ – Ngăn & Gán vị trí",
])

# ------------------------------------------
# TAB 1: TRA CỨU THEO TỪNG CỘT & MÔ PHỎNG
# ------------------------------------------
with tab_search:
    st.subheader("Nhập / chọn thông tin lọc theo từng cột")

    if not cur_df.empty:
        loai_rows = query_sql(
            """
            SELECT DISTINCT TRIM("Loại Chứng từ") AS v
            FROM vouchers
            WHERE TRIM(COALESCE("Loại Chứng từ", '')) <> ''
            ORDER BY 1
            """
        )
        cuon_rows = query_sql(
            """
            SELECT DISTINCT TRIM("Tên Cuốn chứng từ") AS v
            FROM vouchers
            WHERE TRIM(COALESCE("Tên Cuốn chứng từ", '')) <> ''
            ORDER BY 1
            """
        )
        loai_options = ["Tất cả"] + loai_rows["v"].tolist()
        cuon_options = ["Tất cả"] + cuon_rows["v"].tolist()
    else:
        loai_options = ["Tất cả"]
        cuon_options = ["Tất cả"]

    f1, f2, f3_from, f3_to, f4 = st.columns([1.2, 1.4, 1.0, 1.0, 1.5])
    with f1:
        f_so_ct = st.text_input("Số CT", placeholder="Ví dụ: BC00001/01", key="search_so_ct")
    with f2:
        f_loai_ct = st.selectbox("Loại Chứng từ", options=loai_options, index=0, key="search_loai_ct")
    with f3_from:
        f_tu_ngay = st.text_input("Từ ngày", placeholder="01/01/2026", key="search_tu_ngay")
    with f3_to:
        f_den_ngay = st.text_input("Đến ngày", placeholder="31/01/2026", key="search_den_ngay")
    with f4:
        f_cuon = st.selectbox("Tên Cuốn chứng từ", options=cuon_options, index=0, key="search_cuon")

    opt_col1, opt_col2 = st.columns([1.0, 3.0])
    with opt_col1:
        show_all = st.checkbox("Hiện toàn bộ sơ đồ", value=True, key="show_all_map")
    with opt_col2:
        search_clicked = st.button("🔍 TRA CỨU", type="primary", use_container_width=True, key="btn_run_search")

    if search_clicked:
        result_df, has_filter, date_err = filter_by_columns_duckdb(
            f_so_ct, f_loai_ct, f_tu_ngay, f_den_ngay, f_cuon
        )
        st.session_state.search_result_df = result_df
        st.session_state.search_has_filter = has_filter
        st.session_state.search_date_err = date_err
        st.session_state.search_executed = True
        st.session_state.selected_map_binder = None

    if "search_result_df" not in st.session_state:
        st.session_state.search_result_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
        st.session_state.search_has_filter = False
        st.session_state.search_date_err = None
        st.session_state.search_executed = False
        st.session_state.selected_map_binder = None

    hit_df = st.session_state.search_result_df
    date_err = st.session_state.search_date_err
    has_filter = st.session_state.search_has_filter

    # Sơ đồ toàn bộ độc lập với nút Tra cứu; nếu đã tra cứu thì đánh dấu vị trí khớp.
    has_valid_hits = st.session_state.search_executed and has_filter and not date_err and not hit_df.empty
    if show_all or has_valid_hits:
        if show_all:
            st.subheader("🗺️ Sơ đồ lưu trữ toàn bộ")
        else:
            st.subheader("🗺️ Sơ đồ vị trí khớp điều kiện tra cứu")
        active_cab = active_drw = None
        if has_valid_hits:
            pos_tmp = hit_df.copy()
            pos_tmp["Tủ"] = pos_tmp["Tủ"].fillna("Chưa phân tủ")
            pos_tmp["Ngăn"] = pos_tmp["Ngăn"].fillna("Chưa phân ngăn")
            first = pos_tmp.iloc[0]
            active_cab, active_drw = str(first["Tủ"]), str(first["Ngăn"])
        render_visual_map(active_cab=active_cab, active_drw=active_drw)

    if not st.session_state.search_executed:
        st.info("Nhập điều kiện lọc rồi nhấn **TRA CỨU**. Sơ đồ toàn bộ có thể bật/tắt độc lập bằng tùy chọn phía trên.")
    elif date_err:
        st.error(date_err)
    elif not has_filter:
        st.warning("Bạn chưa nhập hoặc chọn điều kiện lọc. Hãy nhập ít nhất một điều kiện rồi nhấn TRA CỨU.")
    elif hit_df.empty:
        st.warning("Không tìm thấy chứng từ nào khớp với điều kiện lọc hiện tại.")
    else:
        n_rows_hit = len(hit_df)
        n_ct_hit = hit_df["Số CT"].nunique()
        st.success(f"Tìm thấy **{n_rows_hit:,}** dòng thuộc **{n_ct_hit:,}** Số CT.")

        con = get_db_conn()
        con.register("_hit_tmp", hit_df)
        pos_grp = con.execute(
            """
            SELECT
                CASE WHEN TRIM(COALESCE("Tên Cuốn chứng từ", '')) = '' THEN '(Chưa đặt tên cuốn)'
                     ELSE TRIM("Tên Cuốn chứng từ") END AS _cuon_label,
                COALESCE("Tủ", 'Chưa phân tủ') AS "Tủ",
                COALESCE("Ngăn", 'Chưa phân ngăn') AS "Ngăn",
                COUNT(DISTINCT "Số CT") AS so_ct_n,
                COUNT(*) AS dong_n
            FROM _hit_tmp
            GROUP BY 1, 2, 3
            ORDER BY 1, 2, 3
            """
        ).df()
        con.unregister("_hit_tmp")

        st.markdown("**Các cuốn chứng từ trong kết quả — nhấp vào tên cuốn để xem danh sách chứng từ:**")
        binder_cols = st.columns(3)
        for i, bname in enumerate(pos_grp["_cuon_label"].drop_duplicates().tolist()):
            with binder_cols[i % 3]:
                if st.button(f"📘 {bname}", key=f"hit_binder_{i}_{hash(bname)}", use_container_width=True):
                    st.session_state.selected_map_binder = bname

        selected_binder = st.session_state.get("selected_map_binder")
        if selected_binder:
            detail_df = hit_df.copy()
            detail_df["_binder_label"] = detail_df["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip()
            detail_df.loc[detail_df["_binder_label"] == "", "_binder_label"] = "(Chưa đặt tên cuốn)"
            detail_df = detail_df[detail_df["_binder_label"] == selected_binder]
            st.subheader(f"📋 Chứng từ trong cuốn: {selected_binder}")
            st.dataframe(detail_df[STANDARD_COLS], use_container_width=True, hide_index=True)

        st.subheader("📋 Danh sách chứng từ tìm được")
        pg1, pg2, pg3 = st.columns([1.2, 1.0, 2.8])
        with pg1:
            rows_per_page = int(st.number_input(
                "Số dòng hiển thị mỗi trang:", min_value=1, max_value=max(1, n_rows_hit),
                value=min(100, n_rows_hit), step=50, key="search_rows_per_page"
            ))
        total_pages = max(1, math.ceil(n_rows_hit / rows_per_page))
        with pg2:
            page_num = int(st.selectbox(
                "Chọn trang:", options=list(range(1, total_pages + 1)), index=0,
                key=f"search_page_num_{rows_per_page}_{n_rows_hit}"
            ))
        start_idx = (page_num - 1) * rows_per_page
        end_idx = min(start_idx + rows_per_page, n_rows_hit)
        with pg3:
            st.caption(f"Trang **{page_num}/{total_pages}** — Hiển thị dòng **{start_idx + 1:,} – {end_idx:,}** / **{n_rows_hit:,}** dòng.")
        st.dataframe(hit_df[STANDARD_COLS].iloc[start_idx:end_idx], use_container_width=True, hide_index=True)

    # Chọn cuốn trực tiếp trong danh mục sơ đồ toàn bộ cũng mở danh sách chứng từ tương ứng.
    if show_all and not cur_df.empty:
        all_binders = sorted(x for x in cur_df["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip().unique() if x)
        if all_binders:
            st.divider()
            st.markdown("**Chọn một cuốn trên sơ đồ để xem danh sách chứng từ trong cuốn:**")
            all_bcols = st.columns(4)
            for i, bname in enumerate(all_binders):
                with all_bcols[i % 4]:
                    if st.button(f"📘 {bname}", key=f"all_map_binder_{i}", use_container_width=True):
                        st.session_state.selected_map_binder = bname
            chosen = st.session_state.get("selected_map_binder")
            if chosen in all_binders:
                st.subheader(f"📋 Danh sách chứng từ trong cuốn: {chosen}")
                detail = cur_df[cur_df["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip() == chosen]
                st.dataframe(detail[STANDARD_COLS], use_container_width=True, hide_index=True)

# ------------------------------------------
# TAB 2: ĐẶT TÊN CUỐN, TẠO TỦ – NGĂN & GÁN VỊ TRÍ
# ------------------------------------------
with tab_binders:
    if cur_df.empty:
        st.info("Upload file dữ liệu để đặt tên cuốn, tạo Tủ – Ngăn và gán vị trí.")
    else:
        blank_count = int(
            query_sql(
                "SELECT COUNT(*) AS c FROM vouchers WHERE TRIM(COALESCE(\"Tên Cuốn chứng từ\", '')) = ''"
            ).loc[0, "c"]
        )

        # --- PHẦN 1: TỰ ĐỘNG ĐẶT TÊN CUỐN BẰNG DUCKDB ---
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
                df_b = query_sql(sql_gen)
                df_b["Tên Cuốn chứng từ"] = df_b["new_binder_name"]
                df_b = df_b.drop(columns=["new_binder_name"])[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)
                st.session_state.voucher_df = df_b
                sync_vouchers_to_duckdb(df_b)
                st.success(f"Đã tự động đặt tên cuốn cho **{blank_count:,}** dòng còn trống bằng DuckDB!")
                st.rerun()

        st.divider()

        # --- PHẦN 2: TẠO, ĐỔI TÊN, XÓA TỦ & NGĂN (GIỮ CỐ ĐỊNH TỌA ĐỘ & MERGE CỘT) ---
        st.subheader("2. Tạo, Đổi tên & Xóa Tủ – Ngăn (đồng bộ trực tiếp sheet so_do_tu_ngan)")
        st.caption(
            "Phần (C...-D...) / (C1-6-D1) xác định vị trí cột, merge cột và dòng nên được giữ cố định; khi đổi tên ngăn chỉ sửa phần tên phía trước."
        )

        st.markdown(
            textwrap.dedent("""
            <style>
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

        with st.container(border=True):
            st.markdown("**➕ Tạo Tủ mới**")
            t_c1, t_c2 = st.columns([3.0, 1.0])
            with t_c1:
                new_cab_name = st.text_input("Tên Tủ mới:", placeholder="Ví dụ: TỦ B", key="input_new_cab_name")
            with t_c2:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                create_clicked = st.button("Tạo Tủ", type="primary", key="btn_create_temp_cab", use_container_width=True)

            st.caption("Tủ mới được tạo ở trạng thái chưa có ngăn. Dùng mục ‘Thêm Ngăn’ bên dưới để khai báo từng ngăn và tọa độ.")
            if create_clicked:
                ok, msg = create_cabinet_with_drawers(new_cab_name, 0, 2)
                if ok:
                    st.success(msg)
                    st.rerun()
                else:
                    st.error(msg)

        mgmt_left, mgmt_right = st.columns(2, border=True)

        with mgmt_left:
            st.markdown("**🚪 Quản lý Tủ (Chọn / Đổi tên / Xóa Tủ)**")
            selected_cab = st.selectbox(
                "Chọn Tủ:",
                options=temp_cabs if temp_cabs else ["(Chưa có Tủ nào)"],
                key="mgmt_pick_cab",
            )
            r_in1, r_btn1, d_btn1 = st.columns([2.0, 1.0, 0.9])
            with r_in1:
                rename_cab_val = st.text_input(
                    "Tên Tủ mới:",
                    value=selected_cab if temp_cabs else "",
                    key=f"rename_cab_input_{selected_cab}",
                )
            with r_btn1:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("Đổi tên Tủ", disabled=(not temp_cabs), key="btn_rename_cab", use_container_width=True):
                    ok, msg = rename_cabinet(selected_cab, rename_cab_val)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)
            with d_btn1:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("🗑️ Xóa Tủ", disabled=(not temp_cabs), key="btn_del_cab", use_container_width=True):
                    ok, msg = delete_cabinet(selected_cab)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

        with mgmt_right:
            st.markdown(f"**🗄️ Quản lý Ngăn thuộc '{selected_cab}' (Thêm / Đổi tên phần trước / Xóa Ngăn)**")
            drws_of_cab = get_temp_drawers(selected_cab) if temp_cabs else []

            add_d_in, add_c_in, add_c2_in, add_r_in, add_d_btn = st.columns([1.6, 0.65, 0.75, 0.65, 1.0])
            with add_d_in:
                add_drw_name = st.text_input(
                    "Tên ngăn mới:",
                    placeholder="Ví dụ: Ngăn 5",
                    key="input_add_single_drw",
                )
            with add_c_in:
                add_col_num = int(
                    st.number_input("Từ cột:", min_value=1, max_value=8, value=1, step=1, key="input_add_drw_col")
                )
            with add_c2_in:
                add_col2_num = int(
                    st.number_input("Đến cột:", min_value=1, max_value=8, value=1, step=1, key="input_add_drw_col2")
                )
            with add_r_in:
                add_row_num = int(
                    st.number_input("Dòng (D):", min_value=1, max_value=20, value=1, step=1, key="input_add_drw_row")
                )
            with add_d_btn:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("➕ Thêm Ngăn", disabled=(not temp_cabs), key="btn_add_single_drw", use_container_width=True):
                    ok, msg = add_single_drawer(selected_cab, add_drw_name, add_col_num, add_row_num, col_end=add_col2_num)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

            selected_drw = st.selectbox(
                "Chọn Ngăn để đổi tên hoặc xóa:",
                options=drws_of_cab if drws_of_cab else ["(Tủ này chưa có Ngăn nào)"],
                key=f"mgmt_pick_drw_{selected_cab}",
            )
            cur_prefix, cur_coord_tag = split_drawer_name(selected_drw if drws_of_cab else "")

            rn_pre_col, rn_tag_col, rn_d_btn, dl_d_btn = st.columns([1.5, 0.95, 0.95, 0.85])
            with rn_pre_col:
                rename_prefix_val = st.text_input(
                    "Tên ngăn (chỉ sửa phần này):",
                    value=cur_prefix,
                    key=f"rename_drw_prefix_{selected_cab}_{selected_drw}",
                )
            with rn_tag_col:
                st.text_input(
                    "Tọa độ (khóa):",
                    value=cur_coord_tag or "(Mặc định)",
                    disabled=True,
                    key=f"locked_drw_coord_{selected_cab}_{selected_drw}",
                )
            with rn_d_btn:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("Đổi tên", disabled=(not drws_of_cab), key="btn_rename_drw", use_container_width=True):
                    ok, msg = rename_drawer_prefix(selected_cab, selected_drw, rename_prefix_val)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)
            with dl_d_btn:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("🗑️ Xóa", disabled=(not drws_of_cab), key="btn_del_drw", use_container_width=True):
                    ok, msg = delete_drawer(selected_cab, selected_drw)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

        st.divider()

        # --- PHẦN 3: KHUNG CHỌN CUỐN BÊN TRÁI & KHUNG GÁN TỦ-NGĂN BÊN PHẢI ---
        st.subheader("3. Gán Tủ – Ngăn cho 1 hoặc nhiều cuốn chứng từ")

        cuon_summary = query_sql(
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
            """
        ).reset_index(drop=True)

        if cuon_summary.empty:
            st.info("Chưa có cuốn nào được đặt tên. Hãy dùng nút **Tự động đặt tên cuốn** ở mục 1.")
        else:
            col_pick_left, col_assign_right = st.columns([1.45, 1.0], border=True)

            with col_pick_left:
                st.markdown("**Danh sách cuốn (lọc nhanh, cuộn dọc/ngang, tick chọn tô màu xanh)**")
                flt_q_col, flt_t_col = st.columns([1.25, 1.05])
                with flt_q_col:
                    cuon_search_txt = st.text_input("Tìm tên cuốn:", placeholder="Gõ tên cuốn để lọc...", key="binder_filter_txt")
                with flt_t_col:
                    other_cabs = [c for c in (temp_cabs if temp_cabs else []) if c != "Chưa phân tủ"]
                    tu_filter_opts = ["Tất cả Tủ", "Chưa phân tủ"] + other_cabs
                    cuon_filter_tu = st.selectbox("Lọc theo Tủ hiện tại:", options=tu_filter_opts, key="binder_filter_tu")

                visible_indices = []
                q_low = (cuon_search_txt or "").strip().lower()
                for idx, r in cuon_summary.iterrows():
                    c_name_low = str(r["Tên Cuốn chứng từ"]).lower()
                    tu_cur_str = str(r["tu_hien_tai"])
                    cur_tu_parts = [p.strip() for p in tu_cur_str.split(",") if p.strip()]
                    match_txt = (not q_low) or (q_low in c_name_low)
                    if cuon_filter_tu == "Tất cả Tủ":
                        match_tu = True
                    elif cuon_filter_tu == "Chưa phân tủ":
                        match_tu = ("Chưa phân tủ" in cur_tu_parts) or (tu_cur_str.strip() == "Chưa phân tủ")
                    else:
                        match_tu = cuon_filter_tu in cur_tu_parts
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

            selected_cuon_names = [
                cuon_summary.iloc[i]["Tên Cuốn chứng từ"]
                for i in range(len(cuon_summary))
                if bool(st.session_state.get(f"chk_cuon_{i}", False))
            ]

            with col_assign_right:
                st.markdown("**Chọn Tủ & Ngăn đích**")
                if not temp_cabs:
                    st.warning("Chưa có Tủ nào trong danh sách. Hãy tạo Tủ ở mục 2 phía trên.")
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
                            con = get_db_conn()
                            con.register("_sel_binders", pd.DataFrame({"c_name": selected_cuon_names}))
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
                                LEFT JOIN _sel_binders sb
                                    ON TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) = sb.c_name
                                """,
                                [sel_assign_cab, sel_assign_drw],
                            ).df()
                            con.unregister("_sel_binders")

                            _apply_df_update(updated_df)
                            st.success(
                                f"Đã gán **{len(selected_cuon_names)}** cuốn vào **{sel_assign_cab} ➔ {sel_assign_drw}**!"
                            )
                            st.rerun()

        st.divider()

        # --- PHẦN 4: TỔNG HỢP CUỐN + DROPLIST LỌC TỦ & NGĂN TƯƠNG ỨNG ---
        st.subheader("Tổng hợp các Cuốn đang có trong dữ liệu")

        sum_b = query_sql(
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
            """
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
