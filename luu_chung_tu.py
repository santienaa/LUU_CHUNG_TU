import io
import math
import os
import re
import threading
from datetime import date, datetime
import duckdb
import pandas as pd
import streamlit as st
import streamlit.components.v1

st.set_page_config(
    page_title="Quản Lý & Định Vị Chứng Từ Lưu Trữ",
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
UNASSIGNED_CAB_TITLE = "CHƯA PHÂN TỦ, NGĂN"

_DB_LOCK = threading.Lock()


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
    return duckdb.connect(database=":memory:")


def sync_vouchers_to_duckdb(df: pd.DataFrame):
    con = get_db_conn()
    with _DB_LOCK:
        cur = con.cursor()
        try:
            if df is None or df.empty:
                empty_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
                empty_df["STT"] = pd.Series(dtype="float64")
                for c in STANDARD_COLS + ["_iso_date"]:
                    if c != "STT":
                        empty_df[c] = pd.Series(dtype="str")
                cur.register("_tmp_vouchers", empty_df)
                cur.execute("CREATE OR REPLACE TABLE vouchers AS SELECT * FROM _tmp_vouchers")
                cur.unregister("_tmp_vouchers")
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
            cur.register("_tmp_vouchers", work)
            cur.execute("CREATE OR REPLACE TABLE vouchers AS SELECT * FROM _tmp_vouchers")
            cur.unregister("_tmp_vouchers")
        finally:
            cur.close()


def query_sql(sql: str, params: list | None = None) -> pd.DataFrame:
    con = get_db_conn()
    with _DB_LOCK:
        cur = con.cursor()
        try:
            try:
                cur.execute("SELECT 1 FROM vouchers LIMIT 1").fetchall()
            except duckdb.CatalogException:
                df_src = st.session_state.get("voucher_df", pd.DataFrame())
                if df_src is None or df_src.empty:
                    empty_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
                    empty_df["STT"] = pd.Series(dtype="float64")
                    for c in STANDARD_COLS + ["_iso_date"]:
                        if c != "STT":
                            empty_df[c] = pd.Series(dtype="str")
                    cur.register("_tmp_vouchers", empty_df)
                    cur.execute("CREATE OR REPLACE TABLE vouchers AS SELECT * FROM _tmp_vouchers")
                    cur.unregister("_tmp_vouchers")
                else:
                    work = df_src.copy()
                    for col in STANDARD_COLS + ["_iso_date"]:
                        if col not in work.columns:
                            work[col] = ""
                    work["STT"] = pd.to_numeric(work["STT"], errors="coerce")
                    for c in STANDARD_COLS + ["_iso_date"]:
                        if c != "STT":
                            work[c] = work[c].fillna("").astype(str)
                    work = work[STANDARD_COLS + ["_iso_date"]]
                    cur.register("_tmp_vouchers", work)
                    cur.execute("CREATE OR REPLACE TABLE vouchers AS SELECT * FROM _tmp_vouchers")
                    cur.unregister("_tmp_vouchers")
            if params:
                return cur.execute(sql, params).df()
            return cur.execute(sql).df()
        finally:
            cur.close()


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
    bio = io.BytesIO(file_bytes)
    try:
        return pd.read_excel(bio, sheet_name=sheet_name, engine="calamine")
    except Exception:
        bio.seek(0)
        return pd.read_excel(bio, sheet_name=sheet_name, engine="openpyxl")


# ==========================================
# 2. TRẠNG THÁI PHIÊN & QUẢN LÝ TỦ - NGĂN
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
    st.session_state.custom_row_specs = ["1-6", "6", "1-3, 4-5, 6", "1, 5-6"]
if "custom_col_specs" not in st.session_state:
    st.session_state.custom_col_specs = ["1-4", "4", "1-2, 3-4"]
if "table_view_mode" not in st.session_state:
    st.session_state.table_view_mode = "none"


def _norm_key(s: str) -> str:
    return " ".join((s or "").strip().lower().split())


def parse_drawer_span(drawer_label: str) -> tuple[int | None, int | None, int | None]:
    s = str(drawer_label or "").strip()
    m = SPAN_PATTERN.search(s)
    if m:
        c1 = int(m.group(1))
        c2 = int(m.group(2)) if m.group(2) is not None else c1
        d1 = int(m.group(3))
        if c1 >= 1 and c2 >= c1 and d1 >= 1:
            return c1, c2, d1
    return None, None, None


def split_drawer_name(drawer_label: str) -> tuple[str, str]:
    s = str(drawer_label or "").strip()
    m = ROW_SPAN_PATTERN.search(s)
    if m:
        prefix = s[: m.start()].strip()
        c1 = int(m.group(1))
        c2 = int(m.group(2)) if m.group(2) is not None else c1
        d1 = int(m.group(3))
        d2 = int(m.group(4)) if m.group(4) is not None else d1
        if c1 == c2 and d1 == d2:
            coord_tag = f"(C{c1}-D{d1})"
        elif c1 != c2 and d1 == d2:
            coord_tag = f"(C{c1}-{c2}-D{d1})"
        elif c1 == c2 and d1 != d2:
            coord_tag = f"(C{c1}-D{d1}-{d2})"
        else:
            coord_tag = f"(C{c1}-{c2}-D{d1}-{d2})"
        return prefix, coord_tag
    return s, ""


def build_drawer_name(new_prefix: str, coord_tag: str) -> str:
    clean_pre = " ".join((new_prefix or "").strip().split())
    if not clean_pre:
        return ""
    clean_pre = ROW_SPAN_PATTERN.sub("", clean_pre).strip()
    if not clean_pre:
        return ""
    return f"{clean_pre} {coord_tag}" if coord_tag else clean_pre


def parse_row_spec_to_drawers(spec_text: str, num_cols: int, row_idx: int) -> list[str]:
    txt = (spec_text or "").strip()
    n_col = max(1, int(num_cols))
    if not txt:
        return []
    parts = [p.strip() for p in txt.split(",") if p.strip()]
    if len(parts) == 1 and re.fullmatch(r"\d+", parts[0]):
        cnt = int(parts[0])
        if cnt <= 0:
            return []
        base_h = max(1, n_col // cnt)
        rem = max(0, n_col - base_h * cnt)
        out: list[str] = []
        cur_c = 1
        for i in range(cnt):
            h = base_h + (1 if i < rem else 0)
            c_end = min(n_col, cur_c + h - 1)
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
    df = df[(df["Tủ"] != "") & (~df["Tủ"].str.lower().isin(["nan", "none"])) & (df["Tủ"] != "Chưa phân tủ")].copy()
    if df.empty:
        return pd.DataFrame(columns=LAYOUT_COLS)
    for idx, r in df.iterrows():
        ngan_str = r["Ngăn"]
        if ngan_str.lower() in ("nan", "none") or ngan_str == "Chưa phân ngăn":
            ngan_str = ""
        c1_ex, c2_ex, d1_ex, d2_ex = parse_drawer_box(ngan_str)
        c_val = int(r["Cột"]) if pd.notna(r["Cột"]) and int(r["Cột"]) >= 1 else c1_ex
        d_val = int(r["Dòng"]) if pd.notna(r["Dòng"]) and int(r["Dòng"]) >= 1 else d1_ex
        c_val = c_val if c_val is not None else 1
        d_val = d_val if d_val is not None else 1
        if ngan_str and (c1_ex is None or d1_ex is None):
            ngan_str = f"{ngan_str} (C{c_val}-D{d_val})"
        elif ngan_str and c2_ex is not None and d2_ex is not None and (c2_ex > c_val or d2_ex > d_val):
            prefix = split_drawer_name(ngan_str)[0]
            if c2_ex > c_val and d2_ex == d_val:
                tag = f"(C{c_val}-{c2_ex}-D{d_val})"
            elif c2_ex == c_val and d2_ex > d_val:
                tag = f"(C{c_val}-D{d_val}-{d2_ex})"
            else:
                tag = f"(C{c_val}-{c2_ex}-D{d_val}-{d2_ex})"
            ngan_str = build_drawer_name(prefix, tag)
        df.at[idx, "Ngăn"] = ngan_str
        df.at[idx, "Cột"] = int(c_val)
        df.at[idx, "Dòng"] = int(d_val)
    max_c_by_tu = df.groupby("Tủ")["Cột"].max().to_dict()
    base_c = max(1, int(default_cols or 2))
    for idx, r in df.iterrows():
        _, c2_ex, _, _ = parse_drawer_box(r["Ngăn"])
        span_end = max(int(r["Cột"]), int(c2_ex or r["Cột"]))
        grid_c = int(r["Số cột lưới"]) if pd.notna(r["Số cột lưới"]) and int(r["Số cột lưới"]) >= 1 else max(base_c, int(max_c_by_tu.get(r["Tủ"], 1)), span_end)
        df.at[idx, "Số cột lưới"] = int(grid_c)
    df["Cột"] = df["Cột"].astype(int)
    df["Dòng"] = df["Dòng"].astype(int)
    df["Số cột lưới"] = df["Số cột lưới"].astype(int)
    return df[LAYOUT_COLS].reset_index(drop=True)


def rebuild_layout_df_from_map(cab_map: dict, default_cols: int = 2) -> pd.DataFrame:
    rows = []
    base_cols = max(1, int(default_cols or 2))
    existing_ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
    for tu_name, drw_list in (cab_map or {}).items():
        tu_clean = str(tu_name or "").strip()
        if not tu_clean or tu_clean == "Chưa phân tủ":
            continue
        tu_prev_cols = existing_ldf[existing_ldf["Tủ"].map(_norm_key) == _norm_key(tu_clean)]["Số cột lưới"] if not existing_ldf.empty else pd.Series(dtype="int64")
        prev_grid_c = int(tu_prev_cols.max()) if not tu_prev_cols.empty else base_cols
        parsed = [(d, *parse_drawer_box(d)) for d in (drw_list or [])]
        exp_c = [max(c1, c2) for _, c1, c2, _, _ in parsed if c1 is not None and c2 is not None]
        exp_r = [max(r1, r2) for _, _, _, r1, r2 in parsed if r1 is not None and r2 is not None]
        unplaced = sum(1 for _, c1, _, r1, _ in parsed if c1 is None or r1 is None)
        max_c = max([prev_grid_c] + exp_c)
        fb_rows = max(1, math.ceil(unplaced / max_c)) if unplaced > 0 else 1
        max_r = max([fb_rows] + exp_r)
        occupied = {
            (cc, rr)
            for _, c1, c2, r1, r2 in parsed
            if c1 is not None and c2 is not None and r1 is not None and r2 is not None
            for cc in range(c1, min(max_c, c2) + 1)
            for rr in range(r1, min(max_r, r2) + 1)
        }
        free_iter = iter([(c, r) for r in range(1, max_r + 1) for c in range(1, max_c + 1) if (c, r) not in occupied])
        if not parsed:
            rows.append({"Tủ": tu_clean, "Ngăn": "", "Cột": 1, "Dòng": 1, "Số cột lưới": int(max_c)})
        else:
            for d_name, c1_exp, _, r1_exp, _ in parsed:
                c_pos, r_pos = (c1_exp, r1_exp) if (c1_exp is not None and r1_exp is not None) else next(free_iter, (1, 1))
                rows.append({"Tủ": tu_clean, "Ngăn": str(d_name).strip(), "Cột": int(c_pos), "Dòng": int(r_pos), "Số cột lưới": int(max_c)})
    return pd.DataFrame(rows, columns=LAYOUT_COLS).reset_index(drop=True) if rows else pd.DataFrame(columns=LAYOUT_COLS)


def restore_cabinet_map_from_layout_and_db(layout_raw: pd.DataFrame | None = None):
    norm_layout = _normalize_loaded_layout(layout_raw, default_cols=int(st.session_state.get("cabinet_grid_cols", 2)))
    st.session_state.temp_cabinet_map = {}
    max_cols_seen = int(st.session_state.get("cabinet_grid_cols", 2))
    if not norm_layout.empty:
        max_cols_seen = max(max_cols_seen, int(norm_layout["Số cột lưới"].max()))
        for _, r in norm_layout.iterrows():
            tu = str(r["Tủ"]).strip()
            matched_tu = next((ex_tu for ex_tu in st.session_state.temp_cabinet_map if _norm_key(ex_tu) == _norm_key(tu)), None)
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
        SELECT DISTINCT TRIM("Tủ") AS tu, TRIM("Ngăn") AS ngan
        FROM vouchers
        WHERE TRIM(COALESCE("Tủ", '')) <> '' AND TRIM("Tủ") <> 'Chưa phân tủ'
        ORDER BY tu, ngan
        """
    )
    for _, r in pairs_df.iterrows():
        tu = str(r["tu"] or "").strip()
        ngan = str(r["ngan"] or "").strip()
        if not tu:
            continue
        matched_tu = next((existing_tu for existing_tu in st.session_state.temp_cabinet_map if _norm_key(existing_tu) == _norm_key(tu)), None)
        if matched_tu is None:
            st.session_state.temp_cabinet_map[tu] = []
            matched_tu = tu
        if ngan and ngan != "Chưa phân ngăn":
            ngan_list = st.session_state.temp_cabinet_map[matched_tu]
            if not any(_norm_key(x) == _norm_key(ngan) for x in ngan_list):
                ngan_list.append(ngan)
    st.session_state.cabinet_grid_cols = max(1, min(8, max_cols_seen))
    rebuilt = rebuild_layout_df_from_map(st.session_state.temp_cabinet_map, default_cols=st.session_state.cabinet_grid_cols)
    if norm_layout.empty:
        st.session_state.layout_df = rebuilt
    else:
        combined = pd.concat([norm_layout, rebuilt], ignore_index=True)
        combined["_k_tu"] = combined["Tủ"].map(_norm_key)
        combined["_k_ngan"] = combined["Ngăn"].map(_norm_key)
        combined = combined.drop_duplicates(subset=["_k_tu", "_k_ngan"], keep="first").drop(columns=["_k_tu", "_k_ngan"])[LAYOUT_COLS].reset_index(drop=True)
        st.session_state.layout_df = combined


@st.cache_data(show_spinner=False)
def make_template_excel() -> bytes:
    guide_df = pd.DataFrame([{
        "STT": 1,
        "Số CT": "BC00001/01",
        "Ngày CT": "01/01/2026",
        "Loại Chứng từ": "BÁO CÓ NGÂN HÀNG",
        "Bộ phận": "ND",
        "Tên Cuốn chứng từ": "Cuốn BÁO CÓ NGÂN HÀNG (01/01/2026 - 31/01/2026)",
        "Tủ": "Tủ 01",
        "Ngăn": "Ngăn 1 (C1-D1)",
    }])
    layout_guide_df = rebuild_layout_df_from_map({"Tủ 01": ["Ngăn 1 (C1-D1)"]}, default_cols=2)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        guide_df.to_excel(writer, index=False, sheet_name="chung_tu")
        layout_guide_df.to_excel(writer, index=False, sheet_name="so_do_tu_ngan")
    return buf.getvalue()


def export_data_excel(df: pd.DataFrame, layout_df: pd.DataFrame, cab_map: dict, default_cols: int = 2) -> bytes:
    out_df = df.copy()
    for col in STANDARD_COLS:
        if col not in out_df.columns:
            out_df[col] = ""
    out_df = out_df[STANDARD_COLS]
    out_layout = layout_df.copy() if (layout_df is not None and not layout_df.empty) else rebuild_layout_df_from_map(cab_map, default_cols=default_cols)
    for c in LAYOUT_COLS:
        if c not in out_layout.columns:
            out_layout[c] = ""
    out_layout = out_layout[LAYOUT_COLS]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out_df.to_excel(writer, index=False, sheet_name="chung_tu")
        out_layout.to_excel(writer, index=False, sheet_name="so_do_tu_ngan")
    return buf.getvalue()


def _extract_gsheet_id(sheet_url_or_id: str) -> str:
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
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    import gspread
    from google.oauth2.service_account import Credentials
    if "gcp_service_account" in st.secrets:
        creds = Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=scopes)
        return gspread.authorize(creds)
    for fname in ("service_account.json", "credentials.json"):
        p = os.path.join(os.path.dirname(__file__), fname)
        if os.path.exists(p):
            creds = Credentials.from_service_account_file(p, scopes=scopes)
            return gspread.authorize(creds)
    raise FileNotFoundError("Chưa cấu hình Service Account.")


def _worksheet_to_df(ws) -> pd.DataFrame:
    values = ws.get_all_values()
    if not values:
        return pd.DataFrame()
    headers = [str(h).strip() for h in values[0]]
    rows = [r + [""] * (len(headers) - len(r)) if len(r) < len(headers) else r[: len(headers)] for r in values[1:]]
    return pd.DataFrame(rows, columns=headers)


def _df_to_worksheet(sh, tab_name: str, df: pd.DataFrame):
    try:
        ws = sh.worksheet(tab_name)
    except Exception:
        ws = sh.add_worksheet(title=tab_name, rows=max(100, len(df) + 20), cols=max(10, len(df.columns) + 5))
    safe_df = df.fillna("").copy()
    for c in safe_df.columns:
        safe_df[c] = safe_df[c].apply(lambda v: "" if pd.isna(v) else (v.strftime("%d/%m/%Y") if isinstance(v, (datetime, date, pd.Timestamp)) else str(v)))
    payload = [list(safe_df.columns)] + safe_df.values.tolist()
    needed_rows, needed_cols = max(1, len(payload)), max(1, len(safe_df.columns))
    if ws.row_count < needed_rows or ws.col_count < needed_cols:
        ws.resize(rows=max(ws.row_count, needed_rows + 50), cols=max(ws.col_count, needed_cols + 5))
    ws.clear()
    ws.update(range_name="A1", values=payload, value_input_option="USER_ENTERED")


def load_from_google_sheet(sheet_url_or_id: str):
    sheet_id = _extract_gsheet_id(sheet_url_or_id)
    sh = get_gspread_client().open_by_key(sheet_id)
    ws_titles = [w.title for w in sh.worksheets()]
    main_tab = "chung_tu" if "chung_tu" in ws_titles else ("kvct" if "kvct" in ws_titles else ws_titles[0])
    norm_df = normalize_uploaded_df(_worksheet_to_df(sh.worksheet(main_tab)))
    layout_raw = _worksheet_to_df(sh.worksheet("so_do_tu_ngan")) if "so_do_tu_ngan" in ws_titles else None
    return norm_df, layout_raw, sh.title


def save_to_google_sheet(sheet_url_or_id: str, df: pd.DataFrame, layout_df: pd.DataFrame, cab_map: dict, default_cols: int = 2) -> str:
    sheet_id = _extract_gsheet_id(sheet_url_or_id)
    sh = get_gspread_client().open_by_key(sheet_id)
    out_df = df.copy()
    for col in STANDARD_COLS:
        if col not in out_df.columns:
            out_df[col] = ""
    out_layout = layout_df.copy() if (layout_df is not None and not layout_df.empty) else rebuild_layout_df_from_map(cab_map, default_cols=default_cols)
    for c in LAYOUT_COLS:
        if c not in out_layout.columns:
            out_layout[c] = ""
    _df_to_worksheet(sh, "chung_tu", out_df[STANDARD_COLS])
    _df_to_worksheet(sh, "so_do_tu_ngan", out_layout[LAYOUT_COLS])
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
    raw_str = df["Ngày CT"].fillna("").astype(str).str.strip()
    df["Ngày CT"] = parsed_dt.dt.strftime("%d/%m/%Y").where(iso_series != "", raw_str)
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
    regions, grid_owner, gid = {}, [], 1
    for r in range(1, max(1, min(20, int(n_rows))) + 1):
        row_owners = []
        for c in range(1, max(1, min(12, int(n_cols))) + 1):
            regions[gid] = {"id": gid, "r1": r, "c1": c, "r2": r, "c2": c, "label": f"Ngăn {gid}"}
            row_owners.append(gid)
            gid += 1
        grid_owner.append(row_owners)
    st.session_state.word_grid_rows = len(grid_owner)
    st.session_state.word_grid_cols = len(grid_owner[0]) if grid_owner else 1
    st.session_state.word_grid_regions = regions
    st.session_state.word_grid_owner = grid_owner
    st.session_state.word_grid_selected_cells = []


def _recompute_regions_from_owner():
    owner = st.session_state.get("word_grid_owner", [])
    old_regions = st.session_state.get("word_grid_regions", {})
    coords = {}
    for r_i, row in enumerate(owner):
        for c_i, gid in enumerate(row):
            coords.setdefault(int(gid), []).append((r_i + 1, c_i + 1))
    st.session_state.word_grid_regions = {
        gid: {
            "id": gid,
            "r1": min(p[0] for p in pts),
            "c1": min(p[1] for p in pts),
            "r2": max(p[0] for p in pts),
            "c2": max(p[1] for p in pts),
            "label": str(old_regions.get(gid, {}).get("label") or f"Ngăn {idx}").strip(),
        }
        for idx, (gid, pts) in enumerate(sorted(coords.items()), start=1)
    }


def _merge_selected_word_cells():
    selected = sorted(set(st.session_state.get("word_grid_selected_cells", [])))
    if len(selected) < 2:
        return False, "Hãy chọn ít nhất 2 ô liền kề để gộp."
    r1, r2 = min(p[0] for p in selected), max(p[0] for p in selected)
    c1, c2 = min(p[1] for p in selected), max(p[1] for p in selected)
    expected = {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
    if set(selected) != expected:
        return False, "Chỉ có thể gộp vùng hình chữ nhật kín."
    owner, regions = st.session_state.word_grid_owner, st.session_state.word_grid_regions
    involved = {int(owner[r - 1][c - 1]) for r, c in expected}
    for gid in involved:
        reg = regions.get(gid)
        if reg and any((rr, cc) not in expected for rr in range(reg["r1"], reg["r2"] + 1) for cc in range(reg["c1"], reg["c2"] + 1)):
            return False, f"Vùng '{reg['label']}' nằm tràn ra ngoài vùng chọn."
    keep_gid = min(involved)
    lbl = regions.get(keep_gid, {}).get("label", "Ngăn gộp")
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            owner[r - 1][c - 1] = keep_gid
    _recompute_regions_from_owner()
    st.session_state.word_grid_regions[keep_gid]["label"] = lbl
    st.session_state.word_grid_selected_cells = []
    return True, f"Đã gộp thành '{lbl}'."


def _unmerge_selected_word_cells():
    selected = set(st.session_state.get("word_grid_selected_cells", []))
    if not selected:
        return False, "Hãy chọn ít nhất 1 ô để tách."
    owner, regions = st.session_state.word_grid_owner, st.session_state.word_grid_regions
    next_gid = max([0] + [int(x) for row in owner for x in row] + [int(k) for k in regions]) + 1
    for gid in sorted({int(owner[r - 1][c - 1]) for r, c in selected}):
        reg = regions.get(gid, {})
        base = split_drawer_name(reg.get("label", f"Ngăn {gid}"))[0] or f"Ngăn {gid}"
        cnt = 1
        for r in range(reg.get("r1", 1), reg.get("r2", 1) + 1):
            for c in range(reg.get("c1", 1), reg.get("c2", 1) + 1):
                if (r, c) in selected:
                    owner[r - 1][c - 1] = next_gid
                    regions[next_gid] = {"id": next_gid, "r1": r, "c1": c, "r2": r, "c2": c, "label": f"{base} ({cnt})"}
                    next_gid += 1
                    cnt += 1
    _recompute_regions_from_owner()
    st.session_state.word_grid_selected_cells = []
    return True, "Đã tách ô."


def _build_drawers_from_word_grid():
    _recompute_regions_from_owner()
    regions = st.session_state.word_grid_regions
    n_cols = max(1, int(st.session_state.get("word_grid_cols", 1)))
    drawers = []
    for idx, reg in enumerate(sorted(regions.values(), key=lambda x: (x["r1"], x["c1"], x["id"])), start=1):
        c1, c2, r1, r2 = reg["c1"], reg["c2"], reg["r1"], reg["r2"]
        prefix = split_drawer_name(reg.get("label") or f"Ngăn {idx}")[0] or f"Ngăn {idx}"
        tag = (
            f"(C{c1}-D{r1})"
            if (c1 == c2 and r1 == r2)
            else (
                f"(C{c1}-{c2}-D{r1})"
                if r1 == r2
                else (f"(C{c1}-D{r1}-{r2})" if c1 == c2 else f"(C{c1}-{c2}-D{r1}-{r2})")
            )
        )
        drawers.append(f"{prefix} {tag}")
    return drawers, n_cols


def add_single_drawer(tu_name, ngan_name, col_idx=1, row_idx=1, col_end=None, row_end=None):
    tu_clean = (tu_name or "").strip()
    if tu_clean not in st.session_state.temp_cabinet_map:
        return False, "Vui lòng chọn Tủ hợp lệ."
    raw_ngan = " ".join((ngan_name or "").strip().split())
    if not raw_ngan or raw_ngan == "Chưa phân ngăn":
        return False, "Tên Ngăn không hợp lệ."
    c1_p, c2_p, r1_p, r2_p = parse_drawer_box(raw_ngan)
    c1_f = c1_p if c1_p is not None else max(1, int(col_idx))
    r1_f = r1_p if r1_p is not None else max(1, int(row_idx))
    c2_f = max(c1_f, c2_p if c2_p is not None else (int(col_end) if col_end is not None else c1_f))
    r2_f = max(r1_f, r2_p if r2_p is not None else (int(row_end) if row_end is not None else r1_f))
    if c2_f > c1_f and r2_f == r1_f:
        tag = f"(C{c1_f}-{c2_f}-D{r1_f})"
    elif c2_f == c1_f and r2_f > r1_f:
        tag = f"(C{c1_f}-D{r1_f}-{r2_f})"
    elif c2_f > c1_f and r2_f > r1_f:
        tag = f"(C{c1_f}-{c2_f}-D{r1_f}-{r2_f})"
    else:
        tag = f"(C{c1_f}-D{r1_f})"
    ngan_clean = build_drawer_name(raw_ngan, tag)
    if any(_norm_key(x) == _norm_key(ngan_clean) for x in st.session_state.temp_cabinet_map[tu_clean]):
        return False, f"Ngăn '{ngan_clean}' đã tồn tại."
    st.session_state.temp_cabinet_map[tu_clean].append(ngan_clean)
    st.session_state.cabinet_grid_cols = max(int(st.session_state.get("cabinet_grid_cols", 2)), c2_f)
    _refresh_layout_df()
    return True, f"Đã thêm Ngăn '{ngan_clean}'."


def rename_cabinet(old_tu, new_tu):
    old_c, new_c = (old_tu or "").strip(), " ".join((new_tu or "").strip().split())
    if old_c not in st.session_state.temp_cabinet_map or not new_c or new_c == "Chưa phân tủ":
        return False, "Tên Tủ không hợp lệ."
    st.session_state.temp_cabinet_map = {(new_c if k == old_c else k): v for k, v in st.session_state.temp_cabinet_map.items()}
    ldf = st.session_state.layout_df.copy()
    if not ldf.empty:
        ldf.loc[ldf["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(old_c), "Tủ"] = new_c
        st.session_state.layout_df = ldf
    df = st.session_state.voucher_df.copy()
    if not df.empty:
        df.loc[df["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(old_c), "Tủ"] = new_c
        _apply_df_update(df)
    return True, f"Đã đổi tên Tủ '{old_c}' -> '{new_c}'."


def delete_cabinet(tu_name):
    tu_c = (tu_name or "").strip()
    if tu_c not in st.session_state.temp_cabinet_map:
        return False, "Tủ không tồn tại."
    del st.session_state.temp_cabinet_map[tu_c]
    ldf = st.session_state.layout_df
    if not ldf.empty:
        st.session_state.layout_df = ldf[ldf["Tủ"].astype(str).str.strip().map(_norm_key) != _norm_key(tu_c)].reset_index(drop=True)
    df = st.session_state.voucher_df.copy()
    if not df.empty:
        m = df["Tủ"].astype(str).str.strip().map(_norm_key) == _norm_key(tu_c)
        df.loc[m, ["Tủ", "Ngăn"]] = ["Chưa phân tủ", "Chưa phân ngăn"]
        _apply_df_update(df)
    return True, f"Đã xóa Tủ '{tu_c}'."


def rename_drawer_prefix(tu_name, old_ngan, new_prefix):
    tu_c, old_c = (tu_name or "").strip(), (old_ngan or "").strip()
    if tu_c not in st.session_state.temp_cabinet_map or old_c not in st.session_state.temp_cabinet_map[tu_c]:
        return False, "Ngăn không tồn tại."
    _, tag = split_drawer_name(old_c)
    new_c = build_drawer_name(new_prefix, tag)
    if not new_c:
        return False, "Tên Ngăn trống."
    st.session_state.temp_cabinet_map[tu_c] = [new_c if x == old_c else x for x in st.session_state.temp_cabinet_map[tu_c]]
    ldf = st.session_state.layout_df.copy()
    if not ldf.empty:
        m = (ldf["Tủ"].map(_norm_key) == _norm_key(tu_c)) & (ldf["Ngăn"].map(_norm_key) == _norm_key(old_c))
        ldf.loc[m, "Ngăn"] = new_c
        st.session_state.layout_df = ldf
    df = st.session_state.voucher_df.copy()
    if not df.empty:
        m = (df["Tủ"].map(_norm_key) == _norm_key(tu_c)) & (df["Ngăn"].map(_norm_key) == _norm_key(old_c))
        df.loc[m, "Ngăn"] = new_c
        _apply_df_update(df)
    return True, f"Đã đổi tên Ngăn -> '{new_c}'."


def delete_drawer(tu_name, ngan_name):
    tu_c, ngan_c = (tu_name or "").strip(), (ngan_name or "").strip()
    if tu_c not in st.session_state.temp_cabinet_map:
        return False, "Tủ không tồn tại."
    st.session_state.temp_cabinet_map[tu_c] = [x for x in st.session_state.temp_cabinet_map[tu_c] if x != ngan_c]
    ldf = st.session_state.layout_df
    if not ldf.empty:
        m = (ldf["Tủ"].map(_norm_key) == _norm_key(tu_c)) & (ldf["Ngăn"].map(_norm_key) == _norm_key(ngan_c))
        st.session_state.layout_df = ldf[~m].reset_index(drop=True)
    df = st.session_state.voucher_df.copy()
    if not df.empty:
        m = (df["Tủ"].map(_norm_key) == _norm_key(tu_c)) & (df["Ngăn"].map(_norm_key) == _norm_key(ngan_c))
        df.loc[m, "Ngăn"] = "Chưa phân ngăn"
        _apply_df_update(df)
    return True, f"Đã xóa Ngăn '{ngan_c}'."


# ==========================================
# 3. LỌC & MÔ PHỎNG TRỰC QUAN
# ==========================================
def filter_by_columns_duckdb(so_ct_q, loai_ct_q, tu_ngay_q, den_ngay_q, cuon_q):
    where_clauses, params, has_any = [], [], False
    if (so_ct_q or "").strip():
        has_any = True
        where_clauses.append("""LOWER(COALESCE("Số CT", '')) LIKE ?""")
        params.append(f"%{so_ct_q.strip().lower()}%")
    if loai_ct_q and loai_ct_q != "Tất cả":
        has_any = True
        where_clauses.append("""COALESCE("Loại Chứng từ", '') = ?""")
        params.append(loai_ct_q)
    t_raw, d_raw = (tu_ngay_q or "").strip(), (den_ngay_q or "").strip()
    t_iso = parse_vn_date(t_raw) if t_raw else None
    d_iso = parse_vn_date(d_raw) if d_raw else None
    if t_raw and not t_iso:
        return pd.DataFrame(), True, f"'Từ ngày' không hợp lệ: '{t_raw}'."
    if d_raw and not d_iso:
        return pd.DataFrame(), True, f"'Đến ngày' không hợp lệ: '{d_raw}'."
    if t_iso and d_iso and t_iso > d_iso:
        return pd.DataFrame(), True, "'Từ ngày' không được lớn hơn 'Đến ngày'."
    if t_iso or d_iso:
        has_any = True
        if t_iso and d_iso:
            where_clauses.append("""COALESCE("_iso_date", '') <> '' AND "_iso_date" >= ? AND "_iso_date" <= ?""")
            params.extend([t_iso, d_iso])
        elif t_iso:
            where_clauses.append("""COALESCE("_iso_date", '') <> '' AND "_iso_date" >= ?""")
            params.append(t_iso)
        else:
            where_clauses.append("""COALESCE("_iso_date", '') <> '' AND "_iso_date" <= ?""")
            params.append(d_iso)
    if cuon_q and cuon_q != "Tất cả":
        has_any = True
        where_clauses.append("""COALESCE("Tên Cuốn chứng từ", '') = ?""")
        params.append(cuon_q)
    if not has_any:
        return pd.DataFrame(), False, None
    sql = f"""
        SELECT * FROM vouchers
        WHERE {" AND ".join(where_clauses)}
        ORDER BY "_iso_date" ASC, "Số CT" ASC
    """
    out = query_sql(sql, params)
    return out.reset_index(drop=True), True, None


def _build_cabinet_payload(cab_name, agg_map, ldf, base_cols_ui):
    cab_sub = agg_map[agg_map["tu"] == cab_name] if not agg_map.empty else pd.DataFrame()
    cab_ldf = ldf[ldf["Tủ"].astype(str).map(_norm_key) == _norm_key(cab_name)] if not ldf.empty else pd.DataFrame()
    span_lookup, cab_grid_cols = {}, base_cols_ui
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
    ordered_drws = []
    for d in list(span_lookup.keys()) + get_temp_drawers(cab_name) + (sorted(cab_sub["ngan"].unique().tolist()) if not cab_sub.empty else []):
        if d and d != "Chưa phân ngăn" and d not in ordered_drws:
            ordered_drws.append(d)
    resolved = [span_lookup[d] if d in span_lookup else parse_drawer_box(d)[:3] for d in ordered_drws]
    max_c = max([cab_grid_cols] + [max(c1, c2) for c1, c2, _ in resolved if c1 is not None and c2 is not None])
    exp_r = [parse_drawer_box(dn)[3] or rv for dn, (_, _, rv) in zip(ordered_drws, resolved) if (parse_drawer_box(dn)[3] or rv) is not None]
    unplaced = sum(1 for c1, _, r in resolved if c1 is None or r is None)
    max_r = max([max(1, math.ceil(unplaced / max_c)) if unplaced > 0 else 1] + exp_r)
    occupied = {
        (cc, rr)
        for dn, (c1v, c2v, rv) in zip(ordered_drws, resolved)
        for rs, re_row in [(parse_drawer_box(dn)[2] or rv, parse_drawer_box(dn)[3] or parse_drawer_box(dn)[2] or rv)]
        if c1v is not None and c2v is not None and rs is not None
        for cc in range(c1v, min(max_c, c2v) + 1)
        for rr in range(rs, min(max_r, re_row) + 1)
    }
    free_iter = iter([(ci, ri) for ri in range(1, max_r + 1) for ci in range(1, max_c + 1) if (ci, ri) not in occupied])
    drawers_payload = []
    for drw_name, (c1_e, c2_e, r_e) in zip(ordered_drws, resolved):
        _, _, d1_b, d2_b = parse_drawer_box(drw_name)
        r1_eff = d1_b if d1_b is not None else r_e
        r2_eff = d2_b if d2_b is not None else r1_eff
        if c1_e is not None and c2_e is not None and r1_eff is not None and r2_eff is not None:
            c1_pos, c2_pos, r_pos, r2_pos = min(max_c, c1_e), min(max_c, max(c1_e, c2_e)), r1_eff, max(r1_eff, r2_eff)
        else:
            c1_pos, r_pos = next(free_iter, (1, 1))
            c2_pos = r2_pos = c1_pos
        drw_sub = cab_sub[cab_sub["ngan"] == drw_name] if not cab_sub.empty else pd.DataFrame()
        binders = [{"name": str(br["binder_show"]), "hit": False} for _, br in drw_sub.iterrows()] if not drw_sub.empty else []
        drawers_payload.append({
            "name": drw_name,
            "label": split_drawer_name(drw_name)[0] or drw_name,
            "colStart": c1_pos,
            "colEnd": c2_pos,
            "row": r_pos,
            "rowEnd": r2_pos,
            "binders": binders,
        })
    return {"name": cab_name, "cols": max_c, "drawers": drawers_payload}


def _norm_cab_value(val: str) -> str:
    s = " ".join(str(val or "").strip().split())
    if not s or s.lower() in {"nan", "none", "chưa phân tủ", "chưa phân tủ, ngăn"}:
        return "Chưa phân tủ"
    return s


def _norm_drawer_value(val: str) -> str:
    s = " ".join(str(val or "").strip().split())
    if not s or s.lower() in {"nan", "none", "chưa phân ngăn"}:
        return "Chưa phân ngăn"
    return s


def _apply_moves(moves: list[dict], new_cab: str, new_drawer: str):
    """Chuyển một hoặc nhiều cuốn; khớp theo tên + tủ + ngăn (chuẩn hóa)."""
    df_now = st.session_state.get("voucher_df", pd.DataFrame()).copy()
    if df_now.empty or not moves:
        return

    b_norm = df_now["Tên Cuốn chứng từ"].fillna("").astype(str).map(_norm_key)
    tu_norm = df_now["Tủ"].fillna("").astype(str).map(_norm_cab_value).map(_norm_key)
    ngan_norm = df_now["Ngăn"].fillna("").astype(str).map(_norm_drawer_value).map(_norm_key)

    target_tu = "Chưa phân tủ" if new_cab == UNASSIGNED_CAB_TITLE else _norm_cab_value(new_cab)
    target_ngan = "Chưa phân ngăn" if new_cab == UNASSIGNED_CAB_TITLE else _norm_drawer_value(new_drawer)
    if not target_tu or not target_ngan:
        return

    target_tu_k = _norm_key(target_tu)
    target_ngan_k = _norm_key(target_ngan)

    changed_mask = pd.Series(False, index=df_now.index)
    seen = set()

    for item in moves:
        if not isinstance(item, dict):
            continue
        raw_binder = item.get("binder") if item.get("binder") is not None else item.get("name")
        b_name = " ".join(str(raw_binder or "").strip().split())
        if not b_name or b_name == "(Chưa đặt tên cuốn)":
            continue

        raw_old_cab = item.get("fromCabinet") if "fromCabinet" in item else item.get("cabinet")
        raw_old_drw = item.get("fromDrawer") if "fromDrawer" in item else item.get("drawer")
        old_cab = UNASSIGNED_CAB_TITLE if str(raw_old_cab or "").strip() == UNASSIGNED_CAB_TITLE else _norm_cab_value(raw_old_cab)
        old_drawer = _norm_drawer_value(raw_old_drw)

        src_key = (_norm_key(b_name), _norm_key(old_cab), _norm_key(old_drawer))
        if src_key in seen:
            continue
        seen.add(src_key)

        if old_cab == UNASSIGNED_CAB_TITLE or _norm_key(old_cab) == _norm_key("Chưa phân tủ"):
            source_mask = b_norm.eq(_norm_key(b_name)) & (
                tu_norm.eq(_norm_key("Chưa phân tủ")) | ngan_norm.eq(_norm_key("Chưa phân ngăn"))
            )
        else:
            source_mask = (
                b_norm.eq(_norm_key(b_name))
                & tu_norm.eq(_norm_key(old_cab))
                & ngan_norm.eq(_norm_key(old_drawer))
            )

        if old_cab != UNASSIGNED_CAB_TITLE and (_norm_key(old_cab), _norm_key(old_drawer)) == (target_tu_k, target_ngan_k):
            continue
        changed_mask |= source_mask

    if changed_mask.any():
        df_now.loc[changed_mask, "Tủ"] = target_tu
        df_now.loc[changed_mask, "Ngăn"] = target_ngan
        _apply_df_update(df_now)
        st.session_state.selected_map_binder = None
        st.session_state.selected_map_cabinet = None
        st.session_state.selected_map_drawer = None
        if st.session_state.get("table_view_mode") == "binder":
            st.session_state.table_view_mode = "none"
        st.rerun()


def render_visual_map(
    active_cab: str | None = None,
    highlight_binders: set[str] | None = None,
    show_unassigned_cabinet: bool = False,
    show_assigned_cabinets: bool = True,
    selected_cabinets: list[str] | None = None,
    num_cols_grid: int | None = None,
):
    agg_map = query_sql(
        """
        SELECT COALESCE(NULLIF(TRIM("Tủ"), ''), 'Chưa phân tủ') AS tu,
               COALESCE(NULLIF(TRIM("Ngăn"), ''), 'Chưa phân ngăn') AS ngan,
               CASE WHEN TRIM(COALESCE("Tên Cuốn chứng từ", '')) = '' THEN '(Chưa đặt tên cuốn)' ELSE TRIM("Tên Cuốn chứng từ") END AS binder_show
        FROM vouchers GROUP BY 1, 2, 3 ORDER BY 1, 2, 3
        """
    )
    ldf = st.session_state.get("layout_df", pd.DataFrame(columns=LAYOUT_COLS))
    base_cols_ui = max(1, int(num_cols_grid or st.session_state.get("cabinet_grid_cols", 2)))
    cabinets_payload = []

    if show_assigned_cabinets:
        cabs = sorted(
            (set(agg_map["tu"].unique().tolist()) if not agg_map.empty else set())
            | set(get_temp_cabinets())
            | (set(ldf["Tủ"].dropna().astype(str).tolist()) if not ldf.empty else set())
        )
        cabs = [c for c in cabs if c != "Chưa phân tủ"]
        if selected_cabinets is not None:
            sel_set = set(selected_cabinets)
            cabs = [c for c in cabs if c in sel_set]
        elif active_cab:
            cabs = [c for c in cabs if c == active_cab]
        for cab_name in cabs:
            payload = _build_cabinet_payload(cab_name, agg_map, ldf, base_cols_ui)
            for dr in payload["drawers"]:
                for b in dr["binders"]:
                    b["hit"] = bool(highlight_binders and b["name"] in highlight_binders)
            cabinets_payload.append(payload)

    if show_unassigned_cabinet and not agg_map.empty:
        un_sub = agg_map[(agg_map["tu"] == "Chưa phân tủ") | (agg_map["ngan"] == "Chưa phân ngăn")]
        if not un_sub.empty:
            cabinets_payload.append({
                "name": UNASSIGNED_CAB_TITLE,
                "cols": 1,
                "drawers": [{
                    "name": "Chưa phân ngăn",
                    "label": "Các cuốn chưa có tủ, ngăn",
                    "colStart": 1, "colEnd": 1, "row": 1, "rowEnd": 1,
                    "binders": [
                        {"name": str(bn), "hit": bool(highlight_binders and bn in highlight_binders)}
                        for bn in sorted(un_sub["binder_show"].unique().tolist())
                    ],
                }],
            })

    if not cabinets_payload:
        st.info("Chưa có dữ liệu vị trí Tủ – Ngăn để mô phỏng.")
        return

    map_component = st.components.v1.declare_component(
        "cabinet_map_interactive",
        path=os.path.join(os.path.dirname(__file__), "cabinet_map_component"),
    )
    event = map_component(
        data={
            "cabinets": cabinets_payload,
            "selected": {
                "binder": st.session_state.get("selected_map_binder"),
                "cabinet": st.session_state.get("selected_map_cabinet"),
                "drawer": st.session_state.get("selected_map_drawer"),
            },
        },
        key="cabinet_map_interactive_v6",
        default=None,
    )
    if not isinstance(event, dict) or not event.get("eventId") or st.session_state.get("_cabinet_map_last_event") == event["eventId"]:
        return
    st.session_state["_cabinet_map_last_event"] = event["eventId"]
    action = event.get("action")
    if action == "clear_select":
        st.session_state.selected_map_binder = None
        st.session_state.selected_map_cabinet = None
        st.session_state.selected_map_drawer = None
        if st.session_state.get("table_view_mode") == "binder":
            st.session_state.table_view_mode = "none"
        st.rerun()
    elif action == "select":
        st.session_state.selected_map_binder = event.get("binder")
        st.session_state.selected_map_cabinet = event.get("cabinet")
        st.session_state.selected_map_drawer = event.get("drawer")
        # Xả kết quả TRA CỨU trước đó để chuyển sang xem chi tiết cuốn
        st.session_state.search_executed = False
        st.session_state.search_has_filter = False
        st.session_state.search_date_err = None
        st.session_state.search_result_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
        st.session_state.table_view_mode = "binder"
        st.rerun()
    elif action == "move":
        _apply_moves(
            [{"binder": event.get("binder"), "fromCabinet": event.get("fromCabinet"), "fromDrawer": event.get("fromDrawer")}],
            str(event.get("toCabinet", "")),
            str(event.get("toDrawer", "")),
        )
    elif action == "move_batch":
        _apply_moves(
            event.get("items") or [],
            str(event.get("toCabinet", "")),
            str(event.get("toDrawer", "")),
        )


# ==========================================
# 4. THANH TRÊN: GOOGLE SHEETS / EXCEL PC
# ==========================================
st.title("🗄️ Quản Lý & Định Vị Chứng Từ Lưu Trữ")

secret_sheet_url = str(st.secrets.get("default_sheet_url", "") or "").strip() if "default_sheet_url" in st.secrets else ""
default_gs_url = str(st.query_params.get("sheet", "") or "").strip() or secret_sheet_url
if "gsheet_url" not in st.session_state or not str(st.session_state.gsheet_url).strip():
    st.session_state.gsheet_url = default_gs_url
if "data_source_mode" not in st.session_state:
    st.session_state.data_source_mode = "Google Sheets"

mode_col, dl_tmpl_col = st.columns([2.6, 1.4])
with mode_col:
    source_mode = st.radio("Nguồn dữ liệu làm việc:", ["Google Sheets", "File Excel trên PC"], horizontal=True, key="data_source_mode")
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
    if cur_df.empty and st.session_state.gsheet_url and not st.session_state.get("_auto_gsheet_loaded", False):
        st.session_state["_auto_gsheet_loaded"] = True
        try:
            norm_df, layout_raw, sh_title = load_from_google_sheet(st.session_state.gsheet_url)
            _apply_df_update(norm_df)
            restore_cabinet_map_from_layout_and_db(layout_raw)
            st.session_state.source_filename = f"[GSheet] {sh_title}"
            cur_df = norm_df
            st.rerun()
        except Exception as e:
            st.warning(f"Chưa tự tải được từ link mặc định: {e}")

    gs1, gs2, gs3 = st.columns([2.6, 1.0, 1.2])
    with gs1:
        gs_input = st.text_input("Link hoặc ID Google Sheets:", value=st.session_state.gsheet_url, placeholder="https://docs.google.com/spreadsheets/d/...", label_visibility="collapsed", key="gsheet_url_input")
    with gs2:
        load_gs_clicked = st.button("☁️ Tải từ Sheet", use_container_width=True, key="btn_load_gsheet")
    with gs3:
        save_gs_clicked = st.button("💾 Lưu lên Sheet", type="primary", disabled=cur_df.empty, use_container_width=True, key="btn_save_gsheet")

    if load_gs_clicked:
        try:
            norm_df, layout_raw, sh_title = load_from_google_sheet(gs_input)
            _apply_df_update(norm_df)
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
            target_url = (gs_input or st.session_state.gsheet_url).strip()
            sh_title = save_to_google_sheet(target_url, cur_df, st.session_state.layout_df, st.session_state.temp_cabinet_map, int(st.session_state.get("cabinet_grid_cols", 2)))
            st.session_state.gsheet_url = target_url
            st.success(f"Đã cập nhật 2 sheet `chung_tu` & `so_do_tu_ngan` lên **{sh_title}**!")
        except Exception as e:
            st.error(f"Lỗi khi lưu lên Google Sheets: {e}")
else:
    up_col, exp_col = st.columns([2.6, 1.4])
    with up_col:
        merge_mode, dedup_on_append = "Ghi đè dữ liệu hiện tại", False
        if not cur_df.empty:
            m_c1, m_c2 = st.columns([1.6, 1.4])
            with m_c1:
                merge_mode = st.radio("Cách nạp file mới:", ["Ghi đè dữ liệu hiện tại", "Ghép tiếp vào dữ liệu đang có"], horizontal=True, key="excel_merge_mode")
            with m_c2:
                if merge_mode == "Ghép tiếp vào dữ liệu đang có":
                    dedup_on_append = st.checkbox("Bỏ dòng trùng khi ghép", value=True, key="excel_dedup_append")
        uploaded = st.file_uploader("Upload file chứng từ từ PC (.xlsx / .xls)", type=["xlsx", "xls"], label_visibility="collapsed")
        if uploaded is not None:
            file_sig = f"{uploaded.name}_{uploaded.size}_{merge_mode}_{dedup_on_append}"
            if st.session_state.get("_loaded_sig") != file_sig:
                file_bytes = uploaded.getvalue()
                xl = pd.ExcelFile(io.BytesIO(file_bytes))
                sheet_default = "chung_tu" if "chung_tu" in xl.sheet_names else ("kvct" if "kvct" in xl.sheet_names else xl.sheet_names[0])
                new_df = normalize_uploaded_df(read_excel_fast(file_bytes, sheet_default))
                layout_raw_new = read_excel_fast(file_bytes, "so_do_tu_ngan") if "so_do_tu_ngan" in xl.sheet_names else None
                if merge_mode == "Ghép tiếp vào dữ liệu đang có" and not cur_df.empty:
                    combined_df = pd.concat([cur_df, new_df], ignore_index=True)
                    if dedup_on_append:
                        combined_df = combined_df.drop_duplicates(subset=["Số CT", "Ngày CT", "Loại Chứng từ", "Bộ phận", "Tên Cuốn chứng từ", "Tủ", "Ngăn"], keep="first").reset_index(drop=True)
                    combined_df["STT"] = range(1, len(combined_df) + 1)
                    _apply_df_update(combined_df)
                    old_layout = st.session_state.layout_df
                    norm_new_layout = _normalize_loaded_layout(layout_raw_new, int(st.session_state.get("cabinet_grid_cols", 2)))
                    if not norm_new_layout.empty:
                        merged_layout = pd.concat([old_layout, norm_new_layout], ignore_index=True)
                        merged_layout["_kt"], merged_layout["_kn"] = merged_layout["Tủ"].map(_norm_key), merged_layout["Ngăn"].map(_norm_key)
                        merged_layout = merged_layout.drop_duplicates(subset=["_kt", "_kn"], keep="first").drop(columns=["_kt", "_kn"])[LAYOUT_COLS].reset_index(drop=True)
                        restore_cabinet_map_from_layout_and_db(merged_layout)
                    else:
                        restore_cabinet_map_from_layout_and_db(old_layout)
                    st.session_state.source_filename = f"GOP_{uploaded.name}"
                else:
                    _apply_df_update(new_df)
                    restore_cabinet_map_from_layout_and_db(layout_raw_new)
                    st.session_state.source_filename = uploaded.name
                st.session_state["_loaded_sig"] = file_sig
                st.rerun()
    with exp_col:
        out_name = f"CAP_NHAT_{st.session_state.source_filename}" if st.session_state.source_filename else f"CHUNG_TU_{date.today().strftime('%Y%m%d')}.xlsx"
        st.download_button(
            "💾 Tải file về lưu PC (.xlsx)",
            data=export_data_excel(cur_df, st.session_state.layout_df, st.session_state.temp_cabinet_map, int(st.session_state.get("cabinet_grid_cols", 2))),
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

tab_search, tab_binders = st.tabs(["🔍 Tra cứu & Mô phỏng vị trí", "📘 Đặt tên cuốn, Tạo Tủ – Ngăn & Gán vị trí"])

with tab_search:
    st.subheader("Nhập / chọn thông tin lọc theo từng cột")
    if not cur_df.empty:
        loai_options = ["Tất cả"] + query_sql("""SELECT DISTINCT TRIM("Loại Chứng từ") AS v FROM vouchers WHERE TRIM(COALESCE("Loại Chứng từ", '')) <> '' ORDER BY 1""")["v"].tolist()
        cuon_options = ["Tất cả"] + query_sql("""SELECT DISTINCT TRIM("Tên Cuốn chứng từ") AS v FROM vouchers WHERE TRIM(COALESCE("Tên Cuốn chứng từ", '')) <> '' ORDER BY 1""")["v"].tolist()
    else:
        loai_options = cuon_options = ["Tất cả"]

    f1, f2, f3_from, f3_to, f4 = st.columns([1.2, 1.4, 1.0, 1.0, 1.5])
    with f1: f_so_ct = st.text_input("Số CT", placeholder="Ví dụ: BC00001/01", key="search_so_ct")
    with f2: f_loai_ct = st.selectbox("Loại Chứng từ", loai_options, key="search_loai_ct")
    with f3_from: f_tu_ngay = st.text_input("Từ ngày", placeholder="01/01/2026", key="search_tu_ngay")
    with f3_to: f_den_ngay = st.text_input("Đến ngày", placeholder="31/01/2026", key="search_den_ngay")
    with f4: f_cuon = st.selectbox("Tên Cuốn chứng từ", cuon_options, key="search_cuon")

    cab_choices = sorted((set(get_temp_cabinets()) | (set(st.session_state.layout_df["Tủ"].dropna().astype(str).tolist()) if not st.session_state.layout_df.empty else set())) - {"Chưa phân tủ"})

    o1, o2, o3, o4 = st.columns([0.9, 1.2, 1.0, 1.3])
    with o1: show_all = st.checkbox("Hiện toàn bộ sơ đồ", value=True, key="show_all_map")
    with o2: show_unassigned_binders = st.checkbox("Hiện cuốn chưa có tủ, ngăn", value=False, key="show_unassigned_binders")
    with o3: show_specific_cab = st.checkbox("Hiện tủ chỉ định", value=False, key="show_specific_cab")
    with o4: search_clicked = st.button("🔍 TRA CỨU", type="primary", use_container_width=True, key="btn_run_search")

    selected_cabs = None
    if show_specific_cab:
        selected_cabs = st.multiselect("Chọn 1 hoặc nhiều tủ chỉ định:", options=cab_choices, default=cab_choices[:1], key="specific_cab_picks")

    if search_clicked:
        result_df, has_filter, date_err = filter_by_columns_duckdb(f_so_ct, f_loai_ct, f_tu_ngay, f_den_ngay, f_cuon)
        has_hits_now = bool(has_filter and not date_err and not result_df.empty)
        st.session_state.update({
            "search_result_df": result_df,
            "search_has_filter": has_filter,
            "search_date_err": date_err,
            "search_executed": True,
            # Xả cuốn đã chọn trước đó để không lẫn với bảng TRA CỨU
            "selected_map_binder": None,
            "selected_map_cabinet": None,
            "selected_map_drawer": None,
            "table_view_mode": "search" if has_hits_now else "none",
        })

    hit_df = st.session_state.get("search_result_df", pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"]))
    date_err = st.session_state.get("search_date_err")
    has_filter = st.session_state.get("search_has_filter", False)
    search_exec = st.session_state.get("search_executed", False)
    has_valid_hits = search_exec and has_filter and not date_err and not hit_df.empty

    if search_exec and date_err:
        st.error(date_err)
    elif search_exec and not has_filter:
        st.warning("Bạn chưa nhập hoặc chọn điều kiện lọc.")
    elif search_exec and has_filter and hit_df.empty:
        st.warning("Không tìm thấy chứng từ nào khớp điều kiện lọc.")

    table_mode = st.session_state.get("table_view_mode", "none")
    selected_binder = st.session_state.get("selected_map_binder")

    if show_all or show_unassigned_binders or show_specific_cab or has_valid_hits:
        st.subheader("🗺️ Sơ đồ lưu trữ")
        matched_binders = (
            set(
                hit_df["Tên Cuốn chứng từ"]
                .fillna("")
                .astype(str)
                .str.strip()
                .replace("", "(Chưa đặt tên cuốn)")
                .unique()
                .tolist()
            )
            if (table_mode == "search" and has_valid_hits)
            else None
        )
        render_visual_map(
            highlight_binders=matched_binders,
            show_unassigned_cabinet=show_unassigned_binders,
            show_assigned_cabinets=(show_all or show_specific_cab or has_valid_hits),
            selected_cabinets=(selected_cabs if show_specific_cab else None),
        )

        if table_mode == "binder" and selected_binder:
            detail = cur_df.copy()
            detail["_b"] = detail["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip().replace("", "(Chưa đặt tên cuốn)")
            detail["_t"] = detail["Tủ"].map(_norm_cab_value).map(_norm_key)
            detail["_n"] = detail["Ngăn"].map(_norm_drawer_value).map(_norm_key)
            sel_c = str(st.session_state.get("selected_map_cabinet") or "")
            sel_d = _norm_key(_norm_drawer_value(str(st.session_state.get("selected_map_drawer") or "")))
            detail = detail[
                (detail["_b"] == selected_binder)
                & (
                    ((detail["_t"] == _norm_key("Chưa phân tủ")) | (detail["_n"] == _norm_key("Chưa phân ngăn")))
                    if sel_c == UNASSIGNED_CAB_TITLE
                    else ((detail["_t"] == _norm_key(_norm_cab_value(sel_c))) & (detail["_n"] == sel_d))
                )
            ]
            st.divider()
            st.subheader(f"📋 Chứng từ trong cuốn: {selected_binder}")
            st.dataframe(detail[STANDARD_COLS], use_container_width=True, hide_index=True)

    if table_mode == "search" and has_valid_hits:
        st.divider()
        st.success(f"Tìm thấy **{len(hit_df):,}** dòng thuộc **{hit_df['Số CT'].nunique():,}** Số CT.")
        st.dataframe(hit_df[STANDARD_COLS], use_container_width=True, hide_index=True)

with tab_binders:
    if cur_df.empty:
        st.info("Upload file dữ liệu để đặt tên cuốn, tạo Tủ – Ngăn và gán vị trí.")
    else:
        blank_count = int(query_sql("""SELECT COUNT(*) AS c FROM vouchers WHERE TRIM(COALESCE("Tên Cuốn chứng từ", '')) = ''""").loc[0, "c"])
        st.subheader("1. Tự động đặt tên cuốn")
        n_col1, n_col2 = st.columns([2, 1.5])
        with n_col1:
            name_mode = st.selectbox("Kiểu đặt tên:", ["1 cuốn / Loại CT (từ ngày - đến ngày)", "Theo tháng (MM/YYYY)", "Theo ngày (DD/MM/YYYY)"])
        with n_col2:
            st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
            if st.button("🏷️ Tự động đặt tên cuốn (chỉ dòng trống)", type="primary", disabled=(blank_count == 0)):
                if name_mode == "Theo tháng (MM/YYYY)":
                    sql_gen = """
                        SELECT v.*,
                               CASE WHEN TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) <> '' THEN TRIM(v."Tên Cuốn chứng từ")
                                    ELSE 'Cuốn ' || TRIM(COALESCE(v."Loại Chứng từ", '')) || ' (' || COALESCE(NULLIF(SUBSTR(v."_iso_date", 6, 2) || '/' || SUBSTR(v."_iso_date", 1, 4), '/'), 'Không rõ kỳ') || ')'
                               END AS new_binder_name
                        FROM vouchers v
                    """
                elif name_mode == "Theo ngày (DD/MM/YYYY)":
                    sql_gen = """
                        SELECT v.*,
                               CASE WHEN TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) <> '' THEN TRIM(v."Tên Cuốn chứng từ")
                                    ELSE 'Cuốn ' || TRIM(COALESCE(v."Loại Chứng từ", '')) || ' (' || COALESCE(NULLIF(SUBSTR(v."_iso_date", 9, 2) || '/' || SUBSTR(v."_iso_date", 6, 2) || '/' || SUBSTR(v."_iso_date", 1, 4), '//'), 'Không rõ ngày') || ')'
                               END AS new_binder_name
                        FROM vouchers v
                    """
                else:
                    sql_gen = """
                        WITH bounds AS (
                            SELECT TRIM(COALESCE("Loại Chứng từ", '')) AS loai_key,
                                   MIN(NULLIF(COALESCE("_iso_date", ''), '')) AS min_iso,
                                   MAX(NULLIF(COALESCE("_iso_date", ''), '')) AS max_iso
                            FROM vouchers GROUP BY 1
                        )
                        SELECT v.*,
                               CASE WHEN TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) <> '' THEN TRIM(v."Tên Cuốn chứng từ")
                                    ELSE 'Cuốn ' || TRIM(COALESCE(v."Loại Chứng từ", '')) || ' (' || COALESCE(SUBSTR(b.min_iso, 9, 2) || '/' || SUBSTR(b.min_iso, 6, 2) || '/' || SUBSTR(b.min_iso, 1, 4), '') || ' - ' || COALESCE(SUBSTR(b.max_iso, 9, 2) || '/' || SUBSTR(b.max_iso, 6, 2) || '/' || SUBSTR(b.max_iso, 1, 4), '') || ')'
                               END AS new_binder_name
                        FROM vouchers v
                        LEFT JOIN bounds b ON TRIM(COALESCE(v."Loại Chứng từ", '')) = b.loai_key
                    """
                df_b = query_sql(sql_gen)
                df_b["Tên Cuốn chứng từ"] = df_b["new_binder_name"]
                _apply_df_update(df_b.drop(columns=["new_binder_name"]))
                st.rerun()

        st.divider()
        st.subheader("2. Tạo, Đổi tên & Xóa Tủ – Ngăn")
        temp_cabs = get_temp_cabinets()
        if "word_grid_owner" not in st.session_state:
            _init_grid_builder_state(6, 5)

        with st.container(border=True):
            t_c1, t_c2 = st.columns([3.0, 1.2])
            with t_c1: new_cab_name = st.text_input("Tên Tủ mới:", placeholder="Ví dụ: TỦ 01", key="input_new_cab_name")
            with t_c2:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                create_clicked = st.button("💾 Tạo Tủ từ lưới", type="primary", key="btn_create_temp_cab", use_container_width=True)
            g_c1, g_c2, g_c3, g_c4 = st.columns([1.2, 1.2, 1.4, 1.2])
            with g_c1: init_r = int(st.number_input("Số dòng:", 1, 20, int(st.session_state.get("word_grid_rows", 6)), key="wg_input_rows"))
            with g_c2: init_c = int(st.number_input("Số cột:", 1, 12, int(st.session_state.get("word_grid_cols", 5)), key="wg_input_cols"))
            with g_c3:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("📐 Dựng lại lưới", key="btn_wg_rebuild", use_container_width=True):
                    _init_grid_builder_state(init_r, init_c); st.rerun()
            with g_c4:
                st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
                if st.button("🔄 Bỏ chọn ô", key="btn_wg_clear_sel", use_container_width=True):
                    st.session_state.word_grid_selected_cells = []; st.rerun()
            m_b1, m_b2, _ = st.columns([1.3, 1.3, 2.6])
            with m_b1:
                if st.button("🔀 Gộp ô (Merge)", key="btn_wg_merge", use_container_width=True):
                    ok_m, msg_m = _merge_selected_word_cells()
                    (st.success if ok_m else st.warning)(msg_m); st.rerun()
            with m_b2:
                if st.button("⏹️ Tách ô (Unmerge)", key="btn_wg_unmerge", use_container_width=True):
                    ok_u, msg_u = _unmerge_selected_word_cells()
                    (st.success if ok_u else st.warning)(msg_u); st.rerun()
            owner, regions = st.session_state.word_grid_owner, st.session_state.word_grid_regions
            sel_set = set(st.session_state.word_grid_selected_cells)
            new_sel = set(sel_set)
            for r_i, row in enumerate(owner):
                cols_ui = st.columns(len(row), gap="small")
                for c_i, gid in enumerate(row):
                    reg = regions.get(int(gid), {})
                    pos = (r_i + 1, c_i + 1)
                    with cols_ui[c_i]:
                        if st.checkbox(f"{reg.get('label', f'Ngăn {gid}')}", value=(pos in sel_set), key=f"wg_{r_i}_{c_i}_{gid}"):
                            new_sel.add(pos)
                        else:
                            new_sel.discard(pos)
            st.session_state.word_grid_selected_cells = sorted(new_sel)
            if create_clicked:
                drws, gcols = _build_drawers_from_word_grid()
                clean_tu = " ".join((new_cab_name or "").strip().split())
                if not clean_tu:
                    st.error("Vui lòng nhập tên Tủ.")
                else:
                    st.session_state.temp_cabinet_map[clean_tu] = drws
                    st.session_state.cabinet_grid_cols = max(int(st.session_state.get("cabinet_grid_cols", 2)), gcols)
                    _refresh_layout_df(); st.rerun()

        mgmt_l, mgmt_r = st.columns(2, border=True)
        with mgmt_l:
            selected_cab = st.selectbox("Chọn Tủ:", options=temp_cabs or ["(Chưa có Tủ)"], key="mgmt_pick_cab")
            rename_cab_val = st.text_input("Tên Tủ mới:", value=selected_cab if temp_cabs else "", key=f"rc_{selected_cab}")
            b1, b2 = st.columns(2)
            if b1.button("Đổi tên Tủ", disabled=not temp_cabs, use_container_width=True):
                ok, msg = rename_cabinet(selected_cab, rename_cab_val); (st.success if ok else st.error)(msg); st.rerun()
            if b2.button("🗑️ Xóa Tủ", disabled=not temp_cabs, use_container_width=True):
                ok, msg = delete_cabinet(selected_cab); (st.success if ok else st.error)(msg); st.rerun()
        with mgmt_r:
            drws_cab = get_temp_drawers(selected_cab) if temp_cabs else []
            ac1, ac2, ac3, ac4 = st.columns([1.6, 0.7, 0.7, 1.0])
            add_d = ac1.text_input("Ngăn mới:", key="add_d_in")
            add_c = int(ac2.number_input("Cột:", 1, 8, 1, key="add_c_in"))
            add_r = int(ac3.number_input("Dòng:", 1, 20, 1, key="add_r_in"))
            ac4.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
            if ac4.button("➕ Thêm", disabled=not temp_cabs, use_container_width=True):
                ok, msg = add_single_drawer(selected_cab, add_d, add_c, add_r); (st.success if ok else st.error)(msg); st.rerun()
            selected_drw = st.selectbox("Chọn Ngăn:", options=drws_cab or ["(Trống)"], key=f"pick_d_{selected_cab}")
            cur_pre, _ = split_drawer_name(selected_drw if drws_cab else "")
            rn_v = st.text_input("Tên ngăn (trước tọa độ):", value=cur_pre, key=f"rn_d_{selected_cab}_{selected_drw}")
            d1, d2 = st.columns(2)
            if d1.button("Đổi tên Ngăn", disabled=not drws_cab, use_container_width=True):
                ok, msg = rename_drawer_prefix(selected_cab, selected_drw, rn_v); (st.success if ok else st.error)(msg); st.rerun()
            if d2.button("🗑️ Xóa Ngăn", disabled=not drws_cab, use_container_width=True):
                ok, msg = delete_drawer(selected_cab, selected_drw); (st.success if ok else st.error)(msg); st.rerun()

        st.divider()
        st.subheader("3. Gán Tủ – Ngăn hàng loạt")
        cuon_summary = query_sql("""SELECT TRIM("Tên Cuốn chứng từ") AS "Tên Cuốn chứng từ", COUNT(DISTINCT "Số CT") AS so_ct_n FROM vouchers WHERE TRIM(COALESCE("Tên Cuốn chứng từ", '')) <> '' GROUP BY 1 ORDER BY 1""")
        if not cuon_summary.empty and temp_cabs:
            pl, pr = st.columns([1.4, 1.0], border=True)
            selected_names = []
            with pl:
                for i, r in cuon_summary.iterrows():
                    if st.checkbox(f"{r['Tên Cuốn chứng từ']} ({int(r['so_ct_n'])} Số CT)", key=f"bulk_c_{i}"):
                        selected_names.append(r["Tên Cuốn chứng từ"])
            with pr:
                sc = st.selectbox("Tủ đích:", options=temp_cabs, key="bulk_cab")
                sd_list = get_temp_drawers(sc)
                sd = st.selectbox("Ngăn đích:", options=sd_list or ["(Trống)"], key=f"bulk_drw_{sc}")
                if st.button("✅ Gán hàng loạt", type="primary", use_container_width=True, disabled=(not selected_names or not sd_list)):
                    con = get_db_conn()
                    with _DB_LOCK:
                        cur = con.cursor()
                        try:
                            cur.register("_sb", pd.DataFrame({"c": sorted(set(selected_names))}))
                            upd = cur.execute(
                                """
                                SELECT v."STT", v."Số CT", v."Ngày CT", v."Loại Chứng từ", v."Bộ phận", v."Tên Cuốn chứng từ",
                                       CASE WHEN sb.c IS NOT NULL THEN ? ELSE v."Tủ" END AS "Tủ",
                                       CASE WHEN sb.c IS NOT NULL THEN ? ELSE v."Ngăn" END AS "Ngăn",
                                       v."_iso_date"
                                FROM vouchers v
                                LEFT JOIN _sb sb ON TRIM(COALESCE(v."Tên Cuốn chứng từ", '')) = sb.c
                                """,
                                [sc, sd],
                            ).df()
                            cur.unregister("_sb")
                        finally:
                            cur.close()
                    _apply_df_update(upd)
                    st.session_state.selected_map_binder = None
                    st.session_state.selected_map_cabinet = None
                    st.session_state.selected_map_drawer = None
                    if st.session_state.get("table_view_mode") == "binder":
                        st.session_state.table_view_mode = "none"
                    st.rerun()
