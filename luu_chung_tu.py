import io
import math
import os
import re
import textwrap
from datetime import date, datetime
import duckdb
import pandas as pd
import streamlit as st
import streamlit.components.v1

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
ROW_SPAN_PATTERN = re.compile(r"\(\s*C(\d+)(?:\s*[-–]\s*C?(\d+))?\s*[-–]\s*D(\d+)(?:\s*[-–]\s*D?(\d+))?\s*\)", re.IGNORECASE)


def parse_drawer_box(drawer_label: str) -> tuple[int | None, int | None, int | None, int | None]:
    """Trả về (c_start, c_end, d_start, d_end) hỗ trợ cả gộp ngang (C1-6-D1) và gộp dọc (C1-D1-4)."""
    s = str(drawer_label or "").strip()
    m = ROW_SPAN_PATTERN.search(s)
    if m:
        c1 = int(m.group(1))
        c2 = int(m.group(2)) if m.group(2) is not None else c1
        d1 = int(m.group(3))
        d2 = int(m.group(4)) if m.group(4) is not None else d1
        if c1 >= 1 and c2 >= c1 and d1 >= 1 and d2 >= d1:
            return c1, c2, d1, d2
    return None, None, None, None


def infer_rows_from_col_specs(custom_col_specs: list[str] | None, fallback_rows: int = 4) -> int:
    """Tự suy ra số dòng tối đa từ cấu hình từng cột."""
    if not custom_col_specs:
        return max(1, int(fallback_rows or 4))
    max_r = 1
    for txt in custom_col_specs:
        s = (txt or "").strip()
        if not s:
            continue
        parts = [p.strip() for p in s.split(",") if p.strip()]
        if len(parts) == 1 and re.fullmatch(r"\d+", parts[0]):
            max_r = max(max_r, int(parts[0]))
        for part in parts:
            m_rng = re.fullmatch(r"(\d+)\s*[-–]\s*(\d+)", part)
            if m_rng:
                max_r = max(max_r, int(m_rng.group(1)), int(m_rng.group(2)))
            elif re.fullmatch(r"\d+", part):
                max_r = max(max_r, int(part))
    return max(1, min(20, max_r))


def parse_col_spec_to_drawers(spec_text: str, num_rows: int, col_idx: int) -> list[str]:
    """
    Chuyển cấu hình 1 cột thành danh sách tên ngăn có tọa độ & merge dọc (D...):
    - '4' -> 4 ngăn chia đều dòng 1..4 trên cột col_idx
    - '1-4' -> 1 ngăn merge dòng 1..4 trên cột col_idx -> '(C{col_idx}-D1-4)'
    - '1-2, 3-4' -> 2 ngăn trên cột col_idx: dòng 1–2 và dòng 3–4
    - '1, 3-4' -> ngăn dòng 1 và ngăn merge dòng 3–4 trên cột col_idx
    """
    txt = (spec_text or "").strip()
    n_row = max(1, int(num_rows))
    if not txt:
        return []

    parts = [p.strip() for p in txt.split(",") if p.strip()]
    if len(parts) == 1 and re.fullmatch(r"\d+", parts[0]):
        cnt = int(parts[0])
        if cnt <= 0:
            return []
        base_h = max(1, n_row // cnt)
        rem = max(0, n_row - base_h * cnt)
        out: list[str] = []
        cur_r = 1
        for i in range(cnt):
            h = base_h + (1 if i < rem else 0)
            r_end = min(n_row, cur_r + h - 1)
            tag = f"(C{col_idx}-D{cur_r})" if cur_r == r_end else f"(C{col_idx}-D{cur_r}-{r_end})"
            out.append(f"Ngăn C{col_idx}.{i + 1} {tag}")
            cur_r = r_end + 1
        return out

    out = []
    for i, part in enumerate(parts):
        m_rng = re.fullmatch(r"(\d+)\s*[-–]\s*(\d+)", part)
        if m_rng:
            r1, r2 = int(m_rng.group(1)), int(m_rng.group(2))
            if r1 > r2:
                r1, r2 = r2, r1
            r1 = max(1, min(n_row, r1))
            r2 = max(r1, min(n_row, r2))
            tag = f"(C{col_idx}-D{r1})" if r1 == r2 else f"(C{col_idx}-D{r1}-{r2})"
            out.append(f"Ngăn C{col_idx}.{i + 1} {tag}")
        elif re.fullmatch(r"\d+", part):
            r1 = max(1, min(n_row, int(part)))
            out.append(f"Ngăn C{col_idx}.{i + 1} (C{col_idx}-D{r1})")
    return out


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
if "custom_col_specs" not in st.session_state:
    st.session_state.custom_col_specs = [
        "1-4",
        "4",
        "1-2, 3-4",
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


def infer_cols_from_specs(custom_row_specs: list[str] | None, fallback_cols: int = 6) -> int:
    """Tự suy ra số cột lưới từ cấu hình từng dòng."""
    if not custom_row_specs:
        return max(1, int(fallback_cols or 6))
    max_c = 1
    for txt in custom_row_specs:
        s = (txt or "").strip()
        if not s:
            continue
        parts = [p.strip() for p in s.split(",") if p.strip()]
        if len(parts) == 1 and re.fullmatch(r"\d+", parts[0]):
            max_c = max(max_c, int(parts[0]))
        for part in parts:
            m_rng = re.fullmatch(r"(\d+)\s*[-–]\s*(\d+)", part)
            if m_rng:
                max_c = max(max_c, int(m_rng.group(1)), int(m_rng.group(2)))
            elif re.fullmatch(r"\d+", part):
                max_c = max(max_c, int(part))
    return max(1, min(12, max_c))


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


def _extract_gsheet_id(sheet_url_or_id: str) -> str:
    """Lấy Spreadsheet ID từ link Google Sheets hoặc chuỗi ID trực tiếp."""
    s = (sheet_url_or_id or "").strip()
    if not s:
        raise ValueError("Vui lòng nhập link hoặc ID Google Sheets.")
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", s)
    if m:
        return m.group(1)
    if re.fullmatch(r"[a-zA-Z0-9-_]{20,}", s):
        return s
    raise ValueError("Link Google Sheets không hợp lệ (không tìm thấy ID).")


@st.cache_resource(show_spinner=False)
def get_gspread_client():
    """Khởi tạo gspread client từ st.secrets['gcp_service_account'] hoặc file JSON cục bộ."""
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError as exc:
        raise RuntimeError("Thiếu thư viện gspread hoặc google-auth. Hãy cài: pip install gspread google-auth") from exc

    if "gcp_service_account" in st.secrets:
        sa_info = dict(st.secrets["gcp_service_account"])
        creds = Credentials.from_service_account_info(sa_info, scopes=scopes)
        return gspread.authorize(creds)

    local_key_candidates = [
        os.path.join(os.path.dirname(__file__), "service_account.json"),
        os.path.join(os.path.dirname(__file__), "credentials.json"),
    ]
    for key_path in local_key_candidates:
        if os.path.exists(key_path):
            creds = Credentials.from_service_account_file(key_path, scopes=scopes)
            return gspread.authorize(creds)

    raise FileNotFoundError(
        "Chưa cấu hình Service Account. Hãy thêm [gcp_service_account] vào .streamlit/secrets.toml "
        "hoặc đặt file service_account.json cạnh file code."
    )


def _worksheet_to_df(ws) -> pd.DataFrame:
    """Chuyển nội dung 1 worksheet Google Sheets thành DataFrame."""
    values = ws.get_all_values()
    if not values:
        return pd.DataFrame()
    headers = [str(h).strip() for h in values[0]]
    rows = values[1:]
    if not rows:
        return pd.DataFrame(columns=headers)
    norm_rows = []
    for r in rows:
        if len(r) < len(headers):
            r = r + [""] * (len(headers) - len(r))
        elif len(r) > len(headers):
            r = r[: len(headers)]
        norm_rows.append(r)
    return pd.DataFrame(norm_rows, columns=headers)


def _df_to_worksheet(sh, tab_name: str, df: pd.DataFrame):
    """Ghi đè toàn bộ DataFrame lên worksheet tab_name (tạo mới nếu chưa có)."""
    try:
        ws = sh.worksheet(tab_name)
    except Exception:
        ws = sh.add_worksheet(title=tab_name, rows=max(100, len(df) + 20), cols=max(10, len(df.columns) + 5))

    safe_df = df.fillna("").copy()
    for c in safe_df.columns:
        safe_df[c] = safe_df[c].apply(
            lambda v: "" if pd.isna(v) else (v.strftime("%d/%m/%Y") if isinstance(v, (datetime, date, pd.Timestamp)) else str(v))
        )

    payload = [list(safe_df.columns)] + safe_df.values.tolist()
    needed_rows = max(1, len(payload))
    needed_cols = max(1, len(safe_df.columns))
    if ws.row_count < needed_rows:
        ws.resize(rows=needed_rows + 50, cols=max(ws.col_count, needed_cols))
    if ws.col_count < needed_cols:
        ws.resize(rows=ws.row_count, cols=needed_cols + 5)

    ws.clear()
    ws.update(range_name="A1", values=payload, value_input_option="USER_ENTERED")


def load_from_google_sheet(sheet_url_or_id: str) -> tuple[pd.DataFrame, pd.DataFrame | None, str]:
    """Đọc sheet 'chung_tu' (hoặc sheet đầu) và 'so_do_tu_ngan' trực tiếp từ Google Sheets."""
    sheet_id = _extract_gsheet_id(sheet_url_or_id)
    gc = get_gspread_client()
    sh = gc.open_by_key(sheet_id)
    ws_titles = [w.title for w in sh.worksheets()]
    if not ws_titles:
        raise ValueError("File Google Sheets không có sheet nào.")

    main_tab = "chung_tu" if "chung_tu" in ws_titles else ("kvct" if "kvct" in ws_titles else ws_titles[0])
    raw_main = _worksheet_to_df(sh.worksheet(main_tab))
    norm_df = normalize_uploaded_df(raw_main)

    layout_raw = None
    if "so_do_tu_ngan" in ws_titles:
        layout_raw = _worksheet_to_df(sh.worksheet("so_do_tu_ngan"))

    return norm_df, layout_raw, sh.title


def save_to_google_sheet(
    sheet_url_or_id: str,
    df: pd.DataFrame,
    layout_df: pd.DataFrame,
    cab_map: dict,
    default_cols: int = 2,
) -> str:
    """Ghi trực tiếp dữ liệu chứng từ ('chung_tu') và sơ đồ tủ ngăn ('so_do_tu_ngan') lên Google Sheets."""
    sheet_id = _extract_gsheet_id(sheet_url_or_id)
    gc = get_gspread_client()
    sh = gc.open_by_key(sheet_id)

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

    _df_to_worksheet(sh, "chung_tu", out_df)
    _df_to_worksheet(sh, "so_do_tu_ngan", out_layout)
    return sh.title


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


def _init_grid_builder_state(n_rows: int = 6, n_cols: int = 5):
    """Khởi tạo ma trận ô kiểu bảng Word: mỗi ô (r, c) thuộc về 1 vùng (group_id) có bounds (r1, c1, r2, c2)."""
    n_rows = max(1, min(20, int(n_rows)))
    n_cols = max(1, min(12, int(n_cols)))
    regions = {}
    grid_owner = []
    gid = 1
    for r in range(1, n_rows + 1):
        row_owners = []
        for c in range(1, n_cols + 1):
            label = f"Ngăn {gid}"
            regions[gid] = {
                "id": gid,
                "r1": r,
                "c1": c,
                "r2": r,
                "c2": c,
                "label": label,
            }
            row_owners.append(gid)
            gid += 1
        grid_owner.append(row_owners)

    st.session_state.word_grid_rows = n_rows
    st.session_state.word_grid_cols = n_cols
    st.session_state.word_grid_regions = regions
    st.session_state.word_grid_owner = grid_owner
    st.session_state.word_grid_selected_cells = []


def _recompute_regions_from_owner():
    """Tính lại bounding box (r1, c1, r2, c2) của từng vùng sau khi gộp/tách ô."""
    owner = st.session_state.get("word_grid_owner", [])
    old_regions = st.session_state.get("word_grid_regions", {})
    n_rows = len(owner)
    n_cols = len(owner[0]) if n_rows else 0

    coords_by_id: dict[int, list[tuple[int, int]]] = {}
    for r_idx in range(n_rows):
        for c_idx in range(n_cols):
            gid = int(owner[r_idx][c_idx])
            coords_by_id.setdefault(gid, []).append((r_idx + 1, c_idx + 1))

    new_regions = {}
    for idx_order, gid in enumerate(sorted(coords_by_id.keys()), start=1):
        pts = coords_by_id[gid]
        rs = [p[0] for p in pts]
        cs = [p[1] for p in pts]
        prev = old_regions.get(gid, {})
        lbl = str(prev.get("label") or f"Ngăn {idx_order}").strip()
        new_regions[gid] = {
            "id": gid,
            "r1": min(rs),
            "c1": min(cs),
            "r2": max(rs),
            "c2": max(cs),
            "label": lbl,
        }
    st.session_state.word_grid_regions = new_regions


def _merge_selected_word_cells() -> tuple[bool, str]:
    """Gộp các ô đang chọn thành 1 ngăn hình chữ nhật (kiểm tra tính liền mạch & không đè vùng khác)."""
    selected = sorted(set(st.session_state.get("word_grid_selected_cells", [])))
    if len(selected) < 2:
        return False, "Hãy chọn ít nhất 2 ô liền kề để gộp (Merge)."

    rs = [p[0] for p in selected]
    cs = [p[1] for p in selected]
    r1, r2 = min(rs), max(rs)
    c1, c2 = min(cs), max(cs)

    expected_cells = {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
    if set(selected) != expected_cells:
        return False, "Chỉ có thể gộp các ô tạo thành hình chữ nhật kín (không có ô trống ở giữa)."

    owner = st.session_state.get("word_grid_owner", [])
    regions = st.session_state.get("word_grid_regions", {})
    involved_gids = {int(owner[r - 1][c - 1]) for (r, c) in expected_cells}

    for gid in involved_gids:
        reg = regions.get(gid)
        if reg:
            for rr in range(reg["r1"], reg["r2"] + 1):
                for cc in range(reg["c1"], reg["c2"] + 1):
                    if (rr, cc) not in expected_cells:
                        return False, f"Vùng '{reg['label']}' đang nằm tràn ra ngoài vùng chọn; hãy chọn toàn bộ vùng đó."

    keep_gid = min(involved_gids)
    first_label = regions.get(keep_gid, {}).get("label", "Ngăn gộp")
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            owner[r - 1][c - 1] = keep_gid

    st.session_state.word_grid_owner = owner
    _recompute_regions_from_owner()
    st.session_state.word_grid_regions[keep_gid]["label"] = first_label
    st.session_state.word_grid_selected_cells = []
    return True, f"Đã gộp vùng D{r1}..D{r2}, C{c1}..C{c2} thành '{first_label}'."


def _unmerge_selected_word_cells() -> tuple[bool, str]:
    """Tách các ô đang chọn trở lại thành từng ô đơn lẻ."""
    selected = set(st.session_state.get("word_grid_selected_cells", []))
    if not selected:
        return False, "Hãy chọn ít nhất 1 ô để tách (Unmerge)."

    owner = st.session_state.get("word_grid_owner", [])
    regions = st.session_state.get("word_grid_regions", {})
    max_existing_gid = max(
        [0] + [int(x) for row in owner for x in row] + [int(k) for k in regions.keys()]
    )

    involved_gids = {int(owner[r - 1][c - 1]) for (r, c) in selected}
    next_gid = max_existing_gid + 1
    counter = 1

    for gid in sorted(involved_gids):
        reg = regions.get(gid, {})
        base_lbl = split_drawer_name(reg.get("label", f"Ngăn {gid}"))[0] or f"Ngăn {gid}"
        for r in range(reg.get("r1", 1), reg.get("r2", 1) + 1):
            for c in range(reg.get("c1", 1), reg.get("c2", 1) + 1):
                if (r, c) in selected:
                    owner[r - 1][c - 1] = next_gid
                    regions[next_gid] = {
                        "id": next_gid,
                        "r1": r,
                        "c1": c,
                        "r2": r,
                        "c2": c,
                        "label": f"{base_lbl} ({counter})",
                    }
                    next_gid += 1
                    counter += 1

    st.session_state.word_grid_owner = owner
    st.session_state.word_grid_regions = regions
    _recompute_regions_from_owner()
    st.session_state.word_grid_selected_cells = []
    return True, "Đã tách các ô đã chọn thành từng ô riêng biệt."


def _build_drawers_from_word_grid() -> tuple[list[str], int]:
    """Chuyển danh sách vùng đã merge thành danh sách tên ngăn chuẩn có tọa độ (C...-D...)."""
    _recompute_regions_from_owner()
    regions = st.session_state.get("word_grid_regions", {})
    n_cols = max(1, int(st.session_state.get("word_grid_cols", 1)))

    sorted_regs = sorted(regions.values(), key=lambda x: (x["r1"], x["c1"], x["id"]))
    drawers: list[str] = []
    for idx, reg in enumerate(sorted_regs, start=1):
        c1, c2 = int(reg["c1"]), int(reg["c2"])
        r1, r2 = int(reg["r1"]), int(reg["r2"])
        raw_lbl = str(reg.get("label") or f"Ngăn {idx}").strip()
        prefix, _ = split_drawer_name(raw_lbl)
        clean_prefix = prefix or f"Ngăn {idx}"

        if c1 == c2 and r1 == r2:
            tag = f"(C{c1}-D{r1})"
        elif c2 > c1 and r1 == r2:
            tag = f"(C{c1}-{c2}-D{r1})"
        elif c1 == c2 and r2 > r1:
            tag = f"(C{c1}-D{r1}-{r2})"
        else:
            tag = f"(C{c1}-{c2}-D{r1}-{r2})"

        drawers.append(f"{clean_prefix} {tag}")
    return drawers, n_cols


def create_cabinet_with_drawers(
    tu_name: str,
    num_drawers: int,
    num_cols: int = 2,
    custom_row_specs: list[str] | None = None,
    custom_col_specs: list[str] | None = None,
) -> tuple[bool, str]:
    """Tạo Tủ mới: hỗ trợ chia đều, tùy biến theo từng dòng (merge ngang) hoặc theo từng cột (merge dọc)."""
    clean_tu = " ".join((tu_name or "").strip().split())
    if not clean_tu:
        return False, "Vui lòng nhập tên Tủ."
    if clean_tu == "Chưa phân tủ":
        return False, "Tên Tủ không hợp lệ."
    for existing_tu in st.session_state.temp_cabinet_map:
        if _norm_key(existing_tu) == _norm_key(clean_tu):
            return False, f"Tên Tủ '{existing_tu}' đã tồn tại (không được trùng tên Tủ)."

    created_drawers: list[str] = []

    if custom_col_specs is not None:
        n_col = max(1, len(custom_col_specs))
        n_row = infer_rows_from_col_specs(custom_col_specs, fallback_rows=4)
        for col_i, spec_txt in enumerate(custom_col_specs, start=1):
            col_drws = parse_col_spec_to_drawers(spec_txt, n_row, col_i)
            for d_lbl in col_drws:
                if not any(_norm_key(x) == _norm_key(d_lbl) for x in created_drawers):
                    created_drawers.append(d_lbl)
    elif custom_row_specs is not None:
        n_col = max(1, int(num_cols))
        for row_i, spec_txt in enumerate(custom_row_specs, start=1):
            row_drws = parse_row_spec_to_drawers(spec_txt, n_col, row_i)
            for d_lbl in row_drws:
                if not any(_norm_key(x) == _norm_key(d_lbl) for x in created_drawers):
                    created_drawers.append(d_lbl)
    else:
        n_col = max(1, int(num_cols))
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
UNASSIGNED_CAB_TITLE = "CHƯA PHÂN TỦ, NGĂN"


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
    highlight_binders: set[str] | None = None,
    show_unassigned_cabinet: bool = False,
    show_assigned_cabinets: bool = True,
):
    """Sơ đồ giữ nguyên tọa độ Cột/Dòng/merge từ layout_df; hỗ trợ hiển thị tủ ảo CHƯA PHÂN TỦ, NGĂN và kéo thả nhiều cuốn."""
    agg_map = query_sql(
        """
        SELECT
            COALESCE(NULLIF(TRIM("Tủ"), ''), 'Chưa phân tủ') AS tu,
            COALESCE(NULLIF(TRIM("Ngăn"), ''), 'Chưa phân ngăn') AS ngan,
            CASE WHEN TRIM(COALESCE("Tên Cuốn chứng từ", '')) = ''
                 THEN '(Chưa đặt tên cuốn)' ELSE TRIM("Tên Cuốn chứng từ") END AS binder_show,
            COUNT(DISTINCT NULLIF(TRIM(COALESCE("Số CT", '')), '')) AS so_ct_n
        FROM vouchers
        GROUP BY 1, 2, 3
        ORDER BY 1, 2, 3
        """
    )
    cabinets_payload = []

    if show_assigned_cabinets:
        ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
        cabs_db = set(agg_map["tu"].unique().tolist()) if not agg_map.empty else set()
        cabs_cfg = set(get_temp_cabinets())
        cabs_ldf = set(ldf["Tủ"].dropna().astype(str).tolist()) if not ldf.empty else set()
        cabs = sorted(cabs_db | cabs_cfg | cabs_ldf)
        if only_active_cab and active_cab:
            cabs = [c for c in cabs if c == active_cab]

        base_cols_ui = max(1, int(num_cols_grid or st.session_state.get("cabinet_grid_cols", 2)))
        for cab_name in cabs:
            if cab_name == "Chưa phân tủ":
                continue

            cab_sub = agg_map[agg_map["tu"] == cab_name] if not agg_map.empty else pd.DataFrame()
            cab_ldf = ldf[ldf["Tủ"].astype(str).map(_norm_key) == _norm_key(cab_name)] if not ldf.empty else pd.DataFrame()
            is_cab_hit = active_cab is not None and cab_name == active_cab
            span_lookup: dict[str, tuple[int, int, int]] = {}
            cab_grid_cols = base_cols_ui
            if not cab_ldf.empty:
                cab_grid_cols = max(cab_grid_cols, int(pd.to_numeric(cab_ldf["Số cột lưới"], errors="coerce").max() or base_cols_ui))
                for _, lr in cab_ldf.iterrows():
                    d_lbl = str(lr.get("Ngăn", "") or "").strip()
                    if d_lbl and d_lbl != "Chưa phân ngăn":
                        c1_p, c2_p, d_p, _ = parse_drawer_box(d_lbl)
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
                ordered_drws = [
                    d for d in ordered_drws
                    if (is_cab_hit and active_drw is not None and d == active_drw)
                    or (matched_pairs is not None and (cab_name, d) in matched_pairs)
                ]
            if only_active_drw and not ordered_drws:
                continue

            resolved_boxes = [span_lookup[d] if d in span_lookup else parse_drawer_box(d)[:3] for d in ordered_drws]
            explicit_cols = [max(c1, c2) for c1, c2, _ in resolved_boxes if c1 is not None and c2 is not None]
            explicit_rows = []
            for d_name, (_, _, r_v) in zip(ordered_drws, resolved_boxes):
                _, _, d1_b, d2_b = parse_drawer_box(d_name)
                if d2_b is not None:
                    explicit_rows.append(d2_b)
                elif r_v is not None:
                    explicit_rows.append(r_v)

            unplaced_count = sum(1 for c1, _, r in resolved_boxes if c1 is None or r is None)
            max_c = max([cab_grid_cols] + explicit_cols)
            fallback_rows = max(1, math.ceil(unplaced_count / max_c)) if unplaced_count > 0 else 1
            max_r = max([fallback_rows] + explicit_rows)

            occupied: set[tuple[int, int]] = set()
            for d_name, (c1_v, c2_v, r_v) in zip(ordered_drws, resolved_boxes):
                _, _, d1_b, d2_b = parse_drawer_box(d_name)
                r_start = d1_b if d1_b is not None else r_v
                r_end = d2_b if d2_b is not None else r_start
                if c1_v is not None and c2_v is not None and r_start is not None and r_end is not None:
                    for cc in range(c1_v, min(max_c, c2_v) + 1):
                        for rr in range(r_start, min(max_r, r_end) + 1):
                            occupied.add((cc, rr))

            free_slots = [(c_i, r_i) for r_i in range(1, max_r + 1) for c_i in range(1, max_c + 1) if (c_i, r_i) not in occupied]
            free_iter = iter(free_slots)
            drawers_payload = []
            for drw_name, (c1_exp, c2_exp, r_exp) in zip(ordered_drws, resolved_boxes):
                _, _, d1_b, d2_b = parse_drawer_box(drw_name)
                r1_eff = d1_b if d1_b is not None else r_exp
                r2_eff = d2_b if d2_b is not None else r1_eff
                if c1_exp is not None and c2_exp is not None and r1_eff is not None and r2_eff is not None:
                    c1_pos = min(max_c, c1_exp)
                    c2_pos = min(max_c, max(c1_pos, c2_exp))
                    r_pos = r1_eff
                    r2_pos = max(r_pos, r2_eff)
                else:
                    c1_pos, r_pos = next(free_iter, (1, 1))
                    c2_pos = c1_pos
                    r2_pos = r_pos
                display_drw_name, _ = split_drawer_name(drw_name)
                if not display_drw_name:
                    display_drw_name = drw_name
                drw_sub = cab_sub[cab_sub["ngan"] == drw_name] if not cab_sub.empty else pd.DataFrame()
                binders = []
                if not drw_sub.empty:
                    for _, b_row in drw_sub.iterrows():
                        b_name = str(b_row["binder_show"])
                        binders.append({"name": b_name, "hit": bool(highlight_binders and b_name in highlight_binders)})
                drawers_payload.append({
                    "name": drw_name,
                    "label": display_drw_name,
                    "colStart": c1_pos,
                    "colEnd": c2_pos,
                    "row": r_pos,
                    "rowEnd": r2_pos,
                    "binders": binders,
                })
            cabinets_payload.append({"name": cab_name, "cols": max_c, "drawers": drawers_payload})

    if show_unassigned_cabinet and not agg_map.empty:
        unassigned_sub = agg_map[
            (agg_map["tu"] == "Chưa phân tủ") | (agg_map["ngan"] == "Chưa phân ngăn")
        ]
        if not unassigned_sub.empty:
            unassigned_binders = []
            for b_name in sorted(unassigned_sub["binder_show"].unique().tolist()):
                unassigned_binders.append({
                    "name": str(b_name),
                    "hit": bool(highlight_binders and b_name in highlight_binders),
                })
            cabinets_payload.append({
                "name": UNASSIGNED_CAB_TITLE,
                "cols": 1,
                "drawers": [
                    {
                        "name": "Chưa phân ngăn",
                        "label": "Các cuốn chưa có tủ, ngăn",
                        "colStart": 1,
                        "colEnd": 1,
                        "row": 1,
                        "rowEnd": 1,
                        "binders": unassigned_binders,
                    }
                ],
            })

    if not cabinets_payload:
        st.info("Chưa có dữ liệu vị trí Tủ – Ngăn để mô phỏng.")
        return

    component_dir = os.path.join(os.path.dirname(__file__), "cabinet_map_component")
    map_component = st.components.v1.declare_component("cabinet_map_interactive", path=component_dir)
    event = map_component(
        data={
            "cabinets": cabinets_payload,
            "selected": {
                "binder": st.session_state.get("selected_map_binder"),
                "cabinet": st.session_state.get("selected_map_cabinet"),
                "drawer": st.session_state.get("selected_map_drawer"),
            },
        },
        key="cabinet_map_interactive_v2",
        default=None,
    )
    if not isinstance(event, dict):
        return
    event_id = event.get("eventId")
    if not event_id or st.session_state.get("_cabinet_map_last_event") == event_id:
        return
    st.session_state["_cabinet_map_last_event"] = event_id
    action = event.get("action")

    if action == "clear_select":
        st.session_state.selected_map_binder = None
        st.session_state.selected_map_cabinet = None
        st.session_state.selected_map_drawer = None
        st.rerun()
    elif action == "select":
        st.session_state.selected_map_binder = event.get("binder")
        st.session_state.selected_map_cabinet = event.get("cabinet")
        st.session_state.selected_map_drawer = event.get("drawer")
        st.rerun()
    elif action == "move":
        binder_name = str(event.get("binder", ""))
        old_cab = str(event.get("fromCabinet", ""))
        old_drawer = str(event.get("fromDrawer", ""))
        new_cab = str(event.get("toCabinet", ""))
        new_drawer = str(event.get("toDrawer", ""))
        if binder_name and new_cab and new_drawer and (old_cab, old_drawer) != (new_cab, new_drawer):
            df_now = st.session_state.get("voucher_df", pd.DataFrame()).copy()
            b_series = df_now["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip().eq(binder_name)
            tu_series = df_now["Tủ"].fillna("").astype(str).str.strip().replace("", "Chưa phân tủ")
            ngan_series = df_now["Ngăn"].fillna("").astype(str).str.strip().replace("", "Chưa phân ngăn")
            if old_cab == UNASSIGNED_CAB_TITLE:
                mask = b_series & ((tu_series == "Chưa phân tủ") | (ngan_series == "Chưa phân ngăn"))
            else:
                mask = b_series & tu_series.eq(old_cab) & ngan_series.eq(old_drawer)

            if mask.any():
                target_tu = "Chưa phân tủ" if new_cab == UNASSIGNED_CAB_TITLE else new_cab
                target_ngan = "Chưa phân ngăn" if new_cab == UNASSIGNED_CAB_TITLE else new_drawer
                df_now.loc[mask, "Tủ"] = target_tu
                df_now.loc[mask, "Ngăn"] = target_ngan
                st.session_state.voucher_df = df_now
                sync_vouchers_to_duckdb(df_now)
                st.session_state.selected_map_binder = binder_name
                st.session_state.selected_map_cabinet = new_cab
                st.session_state.selected_map_drawer = target_ngan
                st.rerun()
    elif action == "move_batch":
        items = event.get("items") or []
        new_cab = str(event.get("toCabinet", ""))
        new_drawer = str(event.get("toDrawer", ""))
        if items and new_cab and new_drawer:
            df_now = st.session_state.get("voucher_df", pd.DataFrame()).copy()
            b_col = df_now["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip()
            tu_col = df_now["Tủ"].fillna("").astype(str).str.strip().replace("", "Chưa phân tủ")
            ngan_col = df_now["Ngăn"].fillna("").astype(str).str.strip().replace("", "Chưa phân ngăn")
            target_tu = "Chưa phân tủ" if new_cab == UNASSIGNED_CAB_TITLE else new_cab
            target_ngan = "Chưa phân ngăn" if new_cab == UNASSIGNED_CAB_TITLE else new_drawer
            changed = False
            for it in items:
                b_name = str(it.get("binder", ""))
                old_cab = str(it.get("fromCabinet", ""))
                old_drawer = str(it.get("fromDrawer", ""))
                if not b_name or (old_cab, old_drawer) == (new_cab, new_drawer):
                    continue
                if old_cab == UNASSIGNED_CAB_TITLE:
                    mask = b_col.eq(b_name) & ((tu_col == "Chưa phân tủ") | (ngan_col == "Chưa phân ngăn"))
                else:
                    mask = b_col.eq(b_name) & tu_col.eq(old_cab) & ngan_col.eq(old_drawer)
                if mask.any():
                    df_now.loc[mask, "Tủ"] = target_tu
                    df_now.loc[mask, "Ngăn"] = target_ngan
                    changed = True
            if changed:
                st.session_state.voucher_df = df_now
                sync_vouchers_to_duckdb(df_now)
                st.session_state.selected_map_binder = None
                st.session_state.selected_map_cabinet = None
                st.session_state.selected_map_drawer = None
                st.rerun()


# ==========================================
# 4. THANH TRÊN: TẢI FILE MẪU / UPLOAD (GHI ĐÈ & GHÉP TIẾP) / TẢI FILE VỀ PC
# ==========================================
st.title("🗄️ Quản Lý & Định Vị Chứng Từ Lưu Trữ")

secret_sheet_url = ""
try:
    secret_sheet_url = str(st.secrets.get("default_sheet_url", "") or "").strip()
except Exception:
    secret_sheet_url = ""

query_sheet_url = str(st.query_params.get("sheet", "") or "").strip()
default_gs_url = query_sheet_url or secret_sheet_url

if "gsheet_url" not in st.session_state or not str(st.session_state.gsheet_url).strip():
    st.session_state.gsheet_url = default_gs_url

if "data_source_mode" not in st.session_state:
    st.session_state.data_source_mode = "Google Sheets"

mode_col, dl_tmpl_col = st.columns([2.6, 1.4])
with mode_col:
    source_mode = st.radio(
        "Nguồn dữ liệu làm việc:",
        ["Google Sheets", "File Excel trên PC"],
        horizontal=True,
        key="data_source_mode",
    )
with dl_tmpl_col:
    st.download_button(
        "📄 Tải file Excel mẫu (.xlsx)",
        data=make_template_excel(),
        file_name="MAU_CHUNG_TU_TU_NGAN.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

cur_df = st.session_state.voucher_df

if source_mode == "Google Sheets":
    if (
        cur_df.empty
        and st.session_state.gsheet_url
        and not st.session_state.get("_auto_gsheet_loaded", False)
    ):
        st.session_state["_auto_gsheet_loaded"] = True
        try:
            with st.spinner("Đang tự động tải dữ liệu từ Google Sheets..."):
                norm_df, layout_raw, sh_title = load_from_google_sheet(st.session_state.gsheet_url)
                st.session_state.voucher_df = norm_df
                sync_vouchers_to_duckdb(norm_df)
                restore_cabinet_map_from_layout_and_db(layout_raw)
                st.session_state.source_filename = f"[GSheet] {sh_title}"
                cur_df = norm_df
                st.rerun()
        except Exception as e:
            st.warning(f"Chưa tự tải được từ link mặc định: {e}")

    gs1, gs2, gs3 = st.columns([2.6, 1.0, 1.2])
    with gs1:
        gs_input = st.text_input(
            "Link hoặc ID Google Sheets:",
            value=st.session_state.gsheet_url,
            placeholder="https://docs.google.com/spreadsheets/d/...",
            label_visibility="collapsed",
            key="gsheet_url_input",
        )
    with gs2:
        load_gs_clicked = st.button("☁️ Tải từ Sheet", use_container_width=True, key="btn_load_gsheet")
    with gs3:
        save_gs_clicked = st.button(
            "💾 Lưu lên Sheet",
            type="primary",
            disabled=cur_df.empty,
            use_container_width=True,
            key="btn_save_gsheet",
        )

    if load_gs_clicked:
        try:
            with st.spinner("Đang đọc dữ liệu từ Google Sheets..."):
                norm_df, layout_raw, sh_title = load_from_google_sheet(gs_input)
                st.session_state.voucher_df = norm_df
                sync_vouchers_to_duckdb(norm_df)
                restore_cabinet_map_from_layout_and_db(layout_raw)
                st.session_state.gsheet_url = gs_input.strip()
                st.session_state.source_filename = f"[GSheet] {sh_title}"
                st.session_state["_auto_gsheet_loaded"] = True
                st.success(f"Đã tải dữ liệu từ Google Sheets: **{sh_title}**!")
                st.rerun()
        except Exception as e:
            st.error(f"Lỗi tải từ Google Sheets: {e}")

    if save_gs_clicked:
        try:
            with st.spinner("Đang cập nhật trực tiếp lên Google Sheets..."):
                target_url = (gs_input or st.session_state.gsheet_url).strip()
                sh_title = save_to_google_sheet(
                    target_url,
                    cur_df,
                    st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS)),
                    st.session_state.get("temp_cabinet_map", {}),
                    default_cols=int(st.session_state.get("cabinet_grid_cols", 2)),
                )
                st.session_state.gsheet_url = target_url
                st.success(f"Đã cập nhật trực tiếp 2 sheet `chung_tu` & `so_do_tu_ngan` lên **{sh_title}**!")
        except Exception as e:
            st.error(f"Lỗi khi lưu lên Google Sheets: {e}")

else:
    up_col, exp_col = st.columns([2.6, 1.4])
    with up_col:
        merge_mode = "Ghi đè dữ liệu hiện tại"
        dedup_on_append = False
        if not cur_df.empty:
            m_c1, m_c2 = st.columns([1.6, 1.4])
            with m_c1:
                merge_mode = st.radio(
                    "Cách nạp file mới:",
                    ["Ghi đè dữ liệu hiện tại", "Ghép tiếp vào dữ liệu đang có"],
                    horizontal=True,
                    key="excel_merge_mode",
                )
            with m_c2:
                if merge_mode == "Ghép tiếp vào dữ liệu đang có":
                    dedup_on_append = st.checkbox(
                        "Bỏ dòng trùng khi ghép",
                        value=True,
                        key="excel_dedup_append",
                    )

        uploaded = st.file_uploader(
            "Upload file chứng từ từ PC (.xlsx / .xls)",
            type=["xlsx", "xls"],
            label_visibility="collapsed",
        )
        if uploaded is not None:
            file_sig = f"{uploaded.name}_{uploaded.size}_{merge_mode}_{dedup_on_append}"
            if st.session_state.get("_loaded_sig") != file_sig:
                file_bytes = uploaded.getvalue()
                xl = pd.ExcelFile(io.BytesIO(file_bytes))
                sheet_default = (
                    "chung_tu"
                    if "chung_tu" in xl.sheet_names
                    else ("kvct" if "kvct" in xl.sheet_names else xl.sheet_names[0])
                )
                raw = read_excel_fast(file_bytes, sheet_default)
                new_df = normalize_uploaded_df(raw)

                layout_raw_new = None
                if "so_do_tu_ngan" in xl.sheet_names:
                    layout_raw_new = read_excel_fast(file_bytes, "so_do_tu_ngan")

                if merge_mode == "Ghép tiếp vào dữ liệu đang có" and not cur_df.empty:
                    combined_df = pd.concat([cur_df, new_df], ignore_index=True)
                    if dedup_on_append:
                        subset_cols = [
                            "Số CT",
                            "Ngày CT",
                            "Loại Chứng từ",
                            "Bộ phận",
                            "Tên Cuốn chứng từ",
                            "Tủ",
                            "Ngăn",
                        ]
                        combined_df = combined_df.drop_duplicates(
                            subset=subset_cols, keep="first"
                        ).reset_index(drop=True)
                    combined_df["STT"] = range(1, len(combined_df) + 1)

                    _apply_df_update(combined_df)

                    old_layout = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
                    norm_new_layout = _normalize_loaded_layout(
                        layout_raw_new,
                        default_cols=int(st.session_state.get("cabinet_grid_cols", 2)),
                    )
                    if not norm_new_layout.empty:
                        merged_layout = pd.concat([old_layout, norm_new_layout], ignore_index=True)
                        merged_layout["_k_tu"] = merged_layout["Tủ"].map(_norm_key)
                        merged_layout["_k_ngan"] = merged_layout["Ngăn"].map(_norm_key)
                        merged_layout = (
                            merged_layout.drop_duplicates(subset=["_k_tu", "_k_ngan"], keep="first")
                            .drop(columns=["_k_tu", "_k_ngan"])[LAYOUT_COLS]
                            .reset_index(drop=True)
                        )
                        restore_cabinet_map_from_layout_and_db(merged_layout)
                    else:
                        restore_cabinet_map_from_layout_and_db(old_layout)

                    st.session_state.source_filename = f"GOP_{uploaded.name}"
                    st.toast(
                        f"Đã ghép thêm {len(new_df):,} dòng (tổng {len(combined_df):,} dòng).",
                        icon="✅",
                    )
                else:
                    _apply_df_update(new_df)
                    restore_cabinet_map_from_layout_and_db(layout_raw_new)
                    st.session_state.source_filename = uploaded.name

                st.session_state["_loaded_sig"] = file_sig
                st.rerun()

    with exp_col:
        out_name = (
            f"CAP_NHAT_{st.session_state.source_filename}"
            if st.session_state.source_filename
            else f"CHUNG_TU_{date.today().strftime('%Y%m%d')}.xlsx"
        )
        st.download_button(
            "💾 Tải file về lưu PC (.xlsx)",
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
        loai_rows = query_sql("""SELECT DISTINCT TRIM("Loại Chứng từ") AS v FROM vouchers WHERE TRIM(COALESCE("Loại Chứng từ", '')) <> '' ORDER BY 1""")
        cuon_rows = query_sql("""SELECT DISTINCT TRIM("Tên Cuốn chứng từ") AS v FROM vouchers WHERE TRIM(COALESCE("Tên Cuốn chứng từ", '')) <> '' ORDER BY 1""")
        loai_options = ["Tất cả"] + loai_rows["v"].tolist()
        cuon_options = ["Tất cả"] + cuon_rows["v"].tolist()
    else:
        loai_options = cuon_options = ["Tất cả"]

    f1, f2, f3_from, f3_to, f4 = st.columns([1.2, 1.4, 1.0, 1.0, 1.5])
    with f1: f_so_ct = st.text_input("Số CT", placeholder="Ví dụ: BC00001/01", key="search_so_ct")
    with f2: f_loai_ct = st.selectbox("Loại Chứng từ", loai_options, key="search_loai_ct")
    with f3_from: f_tu_ngay = st.text_input("Từ ngày", placeholder="01/01/2026", key="search_tu_ngay")
    with f3_to: f_den_ngay = st.text_input("Đến ngày", placeholder="31/01/2026", key="search_den_ngay")
    with f4: f_cuon = st.selectbox("Tên Cuốn chứng từ", cuon_options, key="search_cuon")

    o1, o2, o3 = st.columns([0.85, 1.25, 1.4])
    with o1:
        show_all = st.checkbox("Hiện toàn bộ sơ đồ", value=True, key="show_all_map")
    with o2:
        show_unassigned_binders = st.checkbox(
            "Hiện cuốn chưa có tủ, ngăn",
            value=False,
            key="show_unassigned_binders",
        )
    with o3:
        search_clicked = st.button("🔍 TRA CỨU", type="primary", use_container_width=True, key="btn_run_search")

    if search_clicked:
        result_df, has_filter, date_err = filter_by_columns_duckdb(f_so_ct, f_loai_ct, f_tu_ngay, f_den_ngay, f_cuon)
        st.session_state.search_result_df = result_df
        st.session_state.search_has_filter = has_filter
        st.session_state.search_date_err = date_err
        st.session_state.search_executed = True
        st.session_state.selected_map_binder = None
        st.session_state.selected_map_cabinet = None
        st.session_state.selected_map_drawer = None

    if "search_result_df" not in st.session_state:
        st.session_state.search_result_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
        st.session_state.search_has_filter = False
        st.session_state.search_date_err = None
        st.session_state.search_executed = False
        st.session_state.selected_map_binder = None
        st.session_state.selected_map_cabinet = None
        st.session_state.selected_map_drawer = None

    hit_df = st.session_state.search_result_df
    date_err = st.session_state.search_date_err
    has_filter = st.session_state.search_has_filter
    has_valid_hits = st.session_state.search_executed and has_filter and not date_err and not hit_df.empty

    if st.session_state.search_executed and date_err:
        st.error(date_err)
    elif st.session_state.search_executed and not has_filter:
        st.warning("Bạn chưa nhập hoặc chọn điều kiện lọc. Hãy nhập ít nhất một điều kiện rồi nhấn TRA CỨU.")
    elif st.session_state.search_executed and has_filter and hit_df.empty:
        st.warning("Không tìm thấy chứng từ nào khớp với điều kiện lọc hiện tại.")

    if show_all or show_unassigned_binders or has_valid_hits:
        st.subheader("🗺️ Sơ đồ lưu trữ" if (show_all or show_unassigned_binders) else "🗺️ Sơ đồ vị trí khớp điều kiện tra cứu")
        matched_binders = None
        if has_valid_hits:
            matched_binders = set(
                hit_df["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip().replace("", "(Chưa đặt tên cuốn)").unique().tolist()
            )
        render_visual_map(
            highlight_binders=matched_binders,
            show_unassigned_cabinet=show_unassigned_binders,
            show_assigned_cabinets=(show_all or has_valid_hits),
        )

        selected_binder = st.session_state.get("selected_map_binder")
        if selected_binder:
            source_df = hit_df if has_valid_hits else cur_df
            detail = source_df.copy()
            detail["_binder_label"] = detail["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip()
            detail.loc[detail["_binder_label"] == "", "_binder_label"] = "(Chưa đặt tên cuốn)"
            detail["_cabinet_label"] = detail["Tủ"].fillna("").astype(str).str.strip().replace("", "Chưa phân tủ")
            detail["_drawer_label"] = detail["Ngăn"].fillna("").astype(str).str.strip().replace("", "Chưa phân ngăn")
            sel_cab_now = str(st.session_state.get("selected_map_cabinet"))
            sel_drw_now = str(st.session_state.get("selected_map_drawer"))
            if sel_cab_now == UNASSIGNED_CAB_TITLE:
                detail = detail[
                    (detail["_binder_label"] == selected_binder)
                    & ((detail["_cabinet_label"] == "Chưa phân tủ") | (detail["_drawer_label"] == "Chưa phân ngăn"))
                ]
            else:
                detail = detail[
                    (detail["_binder_label"] == selected_binder)
                    & (detail["_cabinet_label"] == sel_cab_now)
                    & (detail["_drawer_label"] == sel_drw_now)
                ]
            st.divider()
            st.subheader(f"📋 Chứng từ trong cuốn: {selected_binder}")
            if detail.empty:
                st.info("Cuốn này không có chứng từ thuộc điều kiện tra cứu hiện tại.")
            else:
                st.caption(f"Có **{len(detail):,}** dòng chứng từ trong cuốn.")
                st.dataframe(detail[STANDARD_COLS], use_container_width=True, hide_index=True)

    if not st.session_state.search_executed:
        st.info("Nhập điều kiện lọc rồi nhấn **TRA CỨU**. Tùy chọn Hiện toàn bộ sơ đồ hoạt động độc lập.")
    elif has_valid_hits:
        st.success(f"Tìm thấy **{len(hit_df):,}** dòng thuộc **{hit_df['Số CT'].nunique():,}** Số CT.")
        st.subheader("📋 Danh sách chứng từ tìm được")
        n_rows_hit = len(hit_df)
        pg1, pg2, pg3 = st.columns([1.2, 1.0, 2.8])
        with pg1:
            rows_per_page = int(st.number_input("Số dòng hiển thị mỗi trang:", min_value=1, max_value=max(1, n_rows_hit), value=min(100, n_rows_hit), step=50, key="search_rows_per_page"))
        total_pages = max(1, math.ceil(n_rows_hit / rows_per_page))
        with pg2:
            page_num = int(st.selectbox("Chọn trang:", list(range(1, total_pages + 1)), key=f"search_page_num_{rows_per_page}_{n_rows_hit}"))
        start_idx = (page_num - 1) * rows_per_page
        end_idx = min(start_idx + rows_per_page, n_rows_hit)
        with pg3:
            st.caption(f"Trang **{page_num}/{total_pages}** — Hiển thị dòng **{start_idx + 1:,} – {end_idx:,}** / **{n_rows_hit:,}** dòng.")
        st.dataframe(hit_df[STANDARD_COLS].iloc[start_idx:end_idx], use_container_width=True, hide_index=True)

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
        if "word_grid_owner" not in st.session_state:
            _init_grid_builder_state(n_rows=6, n_cols=5)

        with st.container(border=True):
            st.markdown("**➕ Tạo Tủ mới (Thao tác lưới Dòng × Cột & Gộp ô giống Microsoft Word)**")
            t_c1, t_c2 = st.columns([3.0, 1.2])
            with t_c1:
                new_cab_name = st.text_input("Tên Tủ mới:", placeholder="Ví dụ: TỦ 01", key="input_new_cab_name")
            with t_c2:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                create_clicked = st.button("💾 Tạo Tủ từ lưới", type="primary", key="btn_create_temp_cab", use_container_width=True)

            use_word_builder = st.checkbox(
                "Mở bảng lưới trực quan (chọn số dòng & số cột, gộp/tách ô như Word)",
                value=True,
                key="chk_use_word_builder",
            )

            if use_word_builder:
                g_c1, g_c2, g_c3, g_c4 = st.columns([1.2, 1.2, 1.4, 1.2])
                with g_c1:
                    init_r = int(
                        st.number_input(
                            "Tổng số dòng:",
                            min_value=1,
                            max_value=20,
                            value=int(st.session_state.get("word_grid_rows", 6)),
                            step=1,
                            key="wg_input_rows",
                        )
                    )
                with g_c2:
                    init_c = int(
                        st.number_input(
                            "Tổng số cột:",
                            min_value=1,
                            max_value=12,
                            value=int(st.session_state.get("word_grid_cols", 5)),
                            step=1,
                            key="wg_input_cols",
                        )
                    )
                with g_c3:
                    st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                    if st.button("📐 Dựng lại bảng lưới", key="btn_wg_rebuild", use_container_width=True):
                        _init_grid_builder_state(init_r, init_c)
                        st.rerun()
                with g_c4:
                    st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                    if st.button("🔄 Bỏ chọn ô", key="btn_wg_clear_sel", use_container_width=True):
                        st.session_state.word_grid_selected_cells = []
                        st.rerun()

                cur_r_cnt = len(st.session_state.word_grid_owner)
                cur_c_cnt = len(st.session_state.word_grid_owner[0]) if cur_r_cnt else 1
                with st.expander("⚡ Chọn nhanh vùng ô (kiểu kéo chuột bôi đen trong Word)", expanded=False):
                    q_r1, q_c1, q_r2, q_c2, q_btn = st.columns([1, 1, 1, 1, 1.3])
                    with q_r1:
                        sr1 = int(st.number_input("Từ dòng:", 1, cur_r_cnt, 1, key="wg_q_r1"))
                    with q_c1:
                        sc1 = int(st.number_input("Từ cột:", 1, cur_c_cnt, 1, key="wg_q_c1"))
                    with q_r2:
                        sr2 = int(st.number_input("Đến dòng:", 1, cur_r_cnt, cur_r_cnt, key="wg_q_r2"))
                    with q_c2:
                        sc2 = int(st.number_input("Đến cột:", 1, cur_c_cnt, 1, key="wg_q_c2"))
                    with q_btn:
                        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                        if st.button("Chọn vùng này", key="btn_wg_pick_rect", use_container_width=True):
                            lo_r, hi_r = min(sr1, sr2), max(sr1, sr2)
                            lo_c, hi_c = min(sc1, sc2), max(sc1, sc2)
                            st.session_state.word_grid_selected_cells = [
                                (r, c) for r in range(lo_r, hi_r + 1) for c in range(lo_c, hi_c + 1)
                            ]
                            st.rerun()

                m_b1, m_b2, m_info = st.columns([1.3, 1.3, 2.6])
                with m_b1:
                    if st.button("🔀 Gộp ô đã chọn (Merge)", type="secondary", key="btn_wg_merge", use_container_width=True):
                        ok_m, msg_m = _merge_selected_word_cells()
                        if ok_m:
                            st.success(msg_m)
                        else:
                            st.warning(msg_m)
                        st.rerun()
                with m_b2:
                    if st.button("⏹️ Tách ô đã chọn (Unmerge)", key="btn_wg_unmerge", use_container_width=True):
                        ok_u, msg_u = _unmerge_selected_word_cells()
                        if ok_u:
                            st.success(msg_u)
                        else:
                            st.warning(msg_u)
                        st.rerun()

                sel_set = set(st.session_state.get("word_grid_selected_cells", []))
                with m_info:
                    st.caption(f"Đang chọn **{len(sel_set)}** ô trên bảng lưới.")

                owner = st.session_state.word_grid_owner
                regions = st.session_state.word_grid_regions
                new_sel_set = set(sel_set)

                for r_i in range(cur_r_cnt):
                    cols_ui = st.columns(cur_c_cnt, gap="small")
                    for c_i in range(cur_c_cnt):
                        gid = int(owner[r_i][c_i])
                        reg = regions.get(gid, {})
                        coord_pos = (r_i + 1, c_i + 1)
                        is_top_left = (reg.get("r1") == r_i + 1) and (reg.get("c1") == c_i + 1)
                        span_h = int(reg.get("r2", r_i + 1)) - int(reg.get("r1", r_i + 1)) + 1
                        span_w = int(reg.get("c2", c_i + 1)) - int(reg.get("c1", c_i + 1)) + 1
                        span_badge = ""
                        if span_h > 1 or span_w > 1:
                            span_badge = f" [{span_h}D×{span_w}C]"

                        cell_title = (
                            f"{reg.get('label', f'Ngăn {gid}')}{span_badge}"
                            if is_top_left
                            else f"↳ {reg.get('label', f'Ngăn {gid}')} (D{r_i+1},C{c_i+1})"
                        )
                        with cols_ui[c_i]:
                            picked = st.checkbox(
                                cell_title,
                                value=(coord_pos in sel_set),
                                key=f"wg_cell_{r_i}_{c_i}_{gid}",
                            )
                            if picked:
                                new_sel_set.add(coord_pos)
                            else:
                                new_sel_set.discard(coord_pos)

                st.session_state.word_grid_selected_cells = sorted(new_sel_set)

                st.markdown("**✏️ Đặt tên cho từng ngăn trên bảng lưới:**")
                _recompute_regions_from_owner()
                sorted_regs = sorted(
                    st.session_state.word_grid_regions.values(),
                    key=lambda x: (x["r1"], x["c1"], x["id"]),
                )
                for idx_reg, reg in enumerate(sorted_regs):
                    gid = reg["id"]
                    r1, c1, r2, c2 = reg["r1"], reg["c1"], reg["r2"], reg["c2"]
                    pos_desc = (
                        f"Dòng {r1}, Cột {c1}"
                        if (r1 == r2 and c1 == c2)
                        else f"Dòng {r1}–{r2}, Cột {c1}–{c2}"
                    )
                    n_c1, n_c2 = st.columns([2.2, 2.8])
                    with n_c1:
                        st.caption(f"**Vùng {idx_reg + 1}:** {pos_desc}")
                    with n_c2:
                        edited_lbl = st.text_input(
                            f"Tên vùng {idx_reg + 1}",
                            value=str(reg.get("label") or f"Ngăn {idx_reg + 1}"),
                            key=f"wg_reg_label_{gid}",
                            label_visibility="collapsed",
                        )
                        st.session_state.word_grid_regions[gid]["label"] = edited_lbl

            else:
                st.caption("Tủ mới được tạo ở trạng thái chưa có ngăn. Dùng mục ‘Thêm Ngăn’ bên dưới để khai báo từng ngăn và tọa độ.")

            if create_clicked:
                if use_word_builder:
                    drawers_from_grid, grid_cols_cnt = _build_drawers_from_word_grid()
                    clean_tu = " ".join((new_cab_name or "").strip().split())
                    if not clean_tu:
                        st.error("Vui lòng nhập tên Tủ.")
                    elif clean_tu == "Chưa phân tủ":
                        st.error("Tên Tủ không hợp lệ.")
                    elif any(_norm_key(ex) == _norm_key(clean_tu) for ex in st.session_state.temp_cabinet_map):
                        st.error(f"Tên Tủ '{clean_tu}' đã tồn tại.")
                    else:
                        st.session_state.temp_cabinet_map[clean_tu] = drawers_from_grid
                        st.session_state.cabinet_grid_cols = max(
                            int(st.session_state.get("cabinet_grid_cols", 2)),
                            grid_cols_cnt,
                        )
                        _refresh_layout_df()
                        st.success(
                            f"Đã tạo Tủ '{clean_tu}' với {len(drawers_from_grid)} ngăn từ bảng lưới ({cur_r_cnt} dòng × {grid_cols_cnt} cột)."
                        )
                        st.rerun()
                else:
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
