import io
import textwrap
from datetime import date, datetime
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
# 1. HÀM XỬ LÝ NGÀY & TẠO FILE MẪU
# ==========================================
def parse_vn_date(val):
    if pd.isna(val) or str(val).strip() == "":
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


def fmt_vn_date(iso_str):
    if not iso_str or pd.isna(iso_str):
        return ""
    try:
        return datetime.strptime(str(iso_str)[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return str(iso_str)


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
    """Chuẩn hóa dữ liệu từ file người dùng upload lên (giữ nguyên trống nếu Tên Cuốn chứng từ trống)."""
    df = raw_df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    for col in STANDARD_COLS:
        if col not in df.columns:
            df[col] = ""

    df["STT"] = pd.to_numeric(df["STT"], errors="coerce")
    df["Số CT"] = df["Số CT"].fillna("").astype(str).str.strip()
    df["Loại Chứng từ"] = df["Loại Chứng từ"].fillna("").astype(str).str.strip()
    df["Bộ phận"] = df["Bộ phận"].fillna("").astype(str).str.strip()
    df["Tên Cuốn chứng từ"] = df["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip()
    df["Tủ"] = df["Tủ"].fillna("").astype(str).str.strip()
    df["Ngăn"] = df["Ngăn"].fillna("").astype(str).str.strip()

    iso_dates = df["Ngày CT"].apply(parse_vn_date)
    clean_dates = []
    for raw_d, iso_d in zip(raw_df["Ngày CT"], iso_dates):
        if iso_d:
            clean_dates.append(fmt_vn_date(iso_d))
        else:
            clean_dates.append("" if pd.isna(raw_d) else str(raw_d).strip())
    df["Ngày CT"] = clean_dates

    df.loc[df["Tủ"] == "", "Tủ"] = "Chưa phân tủ"
    df.loc[df["Ngăn"] == "", "Ngăn"] = "Chưa phân ngăn"

    df["_iso_date"] = iso_dates
    return df[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)


if "voucher_df" not in st.session_state:
    st.session_state.voucher_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
if "source_filename" not in st.session_state:
    st.session_state.source_filename = ""

# Danh sách Tủ & Ngăn tạm trên app: {ten_tu: [ten_ngan_1, ten_ngan_2, ...]}
if "temp_cabinet_map" not in st.session_state:
    st.session_state.temp_cabinet_map = {}


def _norm_key(s: str) -> str:
    return " ".join((s or "").strip().lower().split())


def sync_from_dataframe(df: pd.DataFrame):
    """Nạp danh sách Tủ và các Ngăn thuộc từng Tủ từ file dữ liệu vào danh sách tạm trên app."""
    st.session_state.temp_cabinet_map = {}
    if df.empty:
        return
    for _, r in df.iterrows():
        tu = str(r.get("Tủ", "") or "").strip()
        ngan = str(r.get("Ngăn", "") or "").strip()
        if tu and tu != "Chưa phân tủ":
            matched_tu = next(
                (existing_tu for existing_tu in st.session_state.temp_cabinet_map if _norm_key(existing_tu) == _norm_key(tu)),
                None,
            )
            if matched_tu is None:
                st.session_state.temp_cabinet_map[tu] = []
                matched_tu = tu
            if ngan and ngan != "Chưa phân ngăn":
                existing_ngans = st.session_state.temp_cabinet_map[matched_tu]
                if not any(_norm_key(x) == _norm_key(ngan) for x in existing_ngans):
                    existing_ngans.append(ngan)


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
# 2. LỌC THEO TỪNG CỘT & MÔ PHỎNG TỦ - NGĂN
# ==========================================
def filter_by_columns(
    df: pd.DataFrame,
    so_ct_q: str,
    loai_ct_q: str,
    tu_ngay_q: str,
    den_ngay_q: str,
    cuon_q: str,
):
    """Trả về (filtered_df, has_any_filter, date_error_msg)."""
    if df.empty:
        return pd.DataFrame(), False, None

    mask = pd.Series(True, index=df.index)
    has_any_filter = False

    s_ct = (so_ct_q or "").strip().lower()
    if s_ct:
        has_any_filter = True
        mask &= df["Số CT"].astype(str).str.lower().str.contains(s_ct, na=False, regex=False)

    if loai_ct_q and loai_ct_q != "Tất cả":
        has_any_filter = True
        mask &= df["Loại Chứng từ"].astype(str) == loai_ct_q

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
        row_iso = df["_iso_date"].fillna("")
        if t_iso and d_iso:
            mask &= (row_iso != "") & (row_iso >= t_iso) & (row_iso <= d_iso)
        elif t_iso:
            mask &= (row_iso != "") & (row_iso >= t_iso)
        elif d_iso:
            mask &= (row_iso != "") & (row_iso <= d_iso)

    if cuon_q and cuon_q != "Tất cả":
        has_any_filter = True
        mask &= df["Tên Cuốn chứng từ"].astype(str) == cuon_q

    if not has_any_filter:
        return pd.DataFrame(), False, None

    out = df[mask].copy()
    return out.sort_values(["_iso_date", "Loại Chứng từ", "Số CT", "STT"], na_position="last").reset_index(drop=True), True, None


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

    cabs = sorted(df["Tủ"].dropna().unique().tolist())
    if only_active_cab and active_cab:
        cabs = [c for c in cabs if c == active_cab]

    if not cabs:
        return

    cols = st.columns(min(3, len(cabs)))
    for idx, cab_name in enumerate(cabs):
        cab_sub = df[df["Tủ"] == cab_name]
        is_cab_hit = active_cab is not None and cab_name == active_cab
        box_cls = "cab-box-active" if is_cab_hit else "cab-box"

        drw_names = sorted(cab_sub["Ngăn"].dropna().unique().tolist())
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
            drw_sub = cab_sub[cab_sub["Ngăn"] == drw_name]
            is_drw_hit = is_cab_hit and active_drw is not None and drw_name == active_drw
            drw_cls = "drawer-card-active" if is_drw_hit else "drawer-card"
            hit_badge = '<span class="badge-hit">VỊ TRÍ CHỨNG TỪ</span>' if is_drw_hit else ""

            drw_with_binder = drw_sub.copy()
            drw_with_binder["_binder_show"] = drw_with_binder["Tên Cuốn chứng từ"].apply(
                lambda x: x if str(x).strip() else "(Chưa đặt tên cuốn)"
            )
            binder_grp = (
                drw_with_binder.groupby("_binder_show", as_index=False)
                .agg(so_ct_n=("Số CT", "nunique"), dong_n=("Số CT", "count"))
            )
            pills = []
            for _, b_row in binder_grp.iterrows():
                b_name = b_row["_binder_show"]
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
    named_binders_count = cur_df["Tên Cuốn chứng từ"].astype(str).str.strip().replace("", pd.NA).nunique()
    st.caption(
        f"Đang làm việc trên **{len(cur_df):,}** dòng | **{cur_df['Số CT'].nunique():,}** Số CT | "
        f"**{named_binders_count:,}** Cuốn đã đặt tên | Nguồn: `{st.session_state.source_filename or 'Chưa lưu file'}`"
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

    loai_options = ["Tất cả"] + sorted([x for x in cur_df["Loại Chứng từ"].dropna().unique() if str(x).strip() != ""]) if not cur_df.empty else ["Tất cả"]
    cuon_options = ["Tất cả"] + sorted([x for x in cur_df["Tên Cuốn chứng từ"].dropna().unique() if str(x).strip() != ""]) if not cur_df.empty else ["Tất cả"]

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

    hit_df, has_filter, date_err = filter_by_columns(cur_df, f_so_ct, f_loai_ct, f_tu_ngay, f_den_ngay, f_cuon)

    if date_err:
        st.error(date_err)
    elif has_filter:
        if hit_df.empty:
            st.warning("Không tìm thấy chứng từ nào khớp với điều kiện lọc hiện tại.")
            if show_all:
                render_visual_map(cur_df)
        else:
            st.success(f"Tìm thấy **{len(hit_df):,}** dòng thuộc **{hit_df['Số CT'].nunique():,}** Số CT.")

            pos_src = hit_df.copy()
            pos_src["_cuon_label"] = pos_src["Tên Cuốn chứng từ"].apply(
                lambda x: x if str(x).strip() else "(Chưa đặt tên cuốn)"
            )
            pos_grp = (
                pos_src.groupby(["_cuon_label", "Tủ", "Ngăn"], as_index=False)
                .agg(so_ct_n=("Số CT", "nunique"), dong_n=("Số CT", "count"))
            )
            pos_options = [
                f"{r['_cuon_label']}  ➔  {r['Tủ']} / {r['Ngăn']} ({int(r['so_ct_n'])} Số CT)"
                for _, r in pos_grp.iterrows()
            ]
            chosen_pos = st.selectbox("🎯 Chọn vị trí để làm nổi bật trên sơ đồ:", pos_options)
            p_row = pos_grp.iloc[pos_options.index(chosen_pos)]
            matched_pairs_set = set(zip(pos_src["Tủ"].astype(str), pos_src["Ngăn"].astype(str)))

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
    existing_binders = sorted([b for b in cur_df["Tên Cuốn chứng từ"].unique() if b]) if not cur_df.empty else []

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
        edit_view = cur_df[STANDARD_COLS].copy()
        edited = st.data_editor(
            edit_view,
            use_container_width=True,
            num_rows="dynamic",
            hide_index=True,
            key="main_voucher_editor",
        )
        if st.button("💾 Áp dụng thay đổi từ bảng"):
            updated = edited.copy()
            updated["_iso_date"] = updated["Ngày CT"].apply(parse_vn_date)
            updated["Ngày CT"] = updated.apply(
                lambda r: fmt_vn_date(r["_iso_date"]) if r["_iso_date"] else str(r["Ngày CT"] or "").strip(),
                axis=1,
            )
            updated["Tên Cuốn chứng từ"] = updated["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip()
            updated["Tủ"] = updated["Tủ"].fillna("").astype(str).str.strip().replace("", "Chưa phân tủ")
            updated["Ngăn"] = updated["Ngăn"].fillna("").astype(str).str.strip().replace("", "Chưa phân ngăn")
            clean_updated = updated[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)
            st.session_state.voucher_df = clean_updated
            sync_from_dataframe(clean_updated)
            st.success("Đã cập nhật bảng dữ liệu! Nhớ bấm **Tải file về lưu PC** khi hoàn tất.")
            st.rerun()

# ------------------------------------------
# TAB 3: ĐẶT TÊN CUỐN, TẠO TỦ – NGĂN RIÊNG & GÁN VỊ TRÍ
# ------------------------------------------
with tab_binders:
    if cur_df.empty:
        st.info("Upload file dữ liệu để đặt tên cuốn, tạo Tủ – Ngăn và gán vị trí.")
    else:
        blank_mask = cur_df["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip() == ""
        blank_count = int(blank_mask.sum())

        # --- PHẦN 1: TỰ ĐỘNG ĐẶT TÊN CUỐN (CHỈ CHO DÒNG ĐANG TRỐNG) ---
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
                df_b = st.session_state.voucher_df.copy()
                iso_s = df_b["_iso_date"].fillna("")

                if name_mode == "Theo tháng (MM/YYYY)":
                    ky = iso_s.apply(lambda x: f"{x[5:7]}/{x[0:4]}" if len(x) >= 7 else "Không rõ kỳ")
                elif name_mode == "Theo ngày (DD/MM/YYYY)":
                    ky = iso_s.apply(lambda x: fmt_vn_date(x) if len(x) >= 10 else "Không rõ ngày")
                else:
                    min_map = df_b.groupby("Loại Chứng từ")["_iso_date"].min().to_dict()
                    max_map = df_b.groupby("Loại Chứng từ")["_iso_date"].max().to_dict()
                    ky = df_b["Loại Chứng từ"].apply(
                        lambda t: f"{fmt_vn_date(min_map.get(t))} - {fmt_vn_date(max_map.get(t))}"
                    )

                generated_names = "Cuốn " + df_b["Loại Chứng từ"].astype(str).str.strip() + " (" + ky + ")"
                target_blank = df_b["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip() == ""
                df_b.loc[target_blank, "Tên Cuốn chứng từ"] = generated_names[target_blank]

                st.session_state.voucher_df = df_b
                st.success(f"Đã tự động đặt tên cuốn cho **{int(target_blank.sum()):,}** dòng còn trống!")
                st.rerun()

        st.divider()

        # --- PHẦN 2: TẠO TẠM TỦ & NGĂN TRÊN APP (TÁCH RIÊNG) ---
        st.subheader("2. Tạo danh sách Tủ & Ngăn tạm trên app")
        st.caption(
            "Tên Tủ không được trùng nhau. Tên Ngăn thuộc từng Tủ (chỉ kiểm tra không trùng trong cùng 1 Tủ, có thể trùng tên ngăn ở Tủ khác)."
        )

        temp_cabs = get_temp_cabinets()
        c_create_cab, c_create_drw = st.columns(2)

        with c_create_cab:
            st.markdown("**Tạo Tủ mới** *(xem các Tủ đã có trong droplist)*")
            st.selectbox("Danh sách Tủ đã có:", options=temp_cabs if temp_cabs else ["(Chưa có Tủ nào)"], disabled=True, key="view_existing_cabs")
            new_cab_name = st.text_input("Nhập tên Tủ mới:", placeholder="Ví dụ: Tủ 02", key="input_new_cab_name")
            if st.button("➕ Tạo Tủ", key="btn_create_temp_cab"):
                ok, msg = create_temp_cabinet(new_cab_name)
                if ok:
                    st.success(msg)
                    st.rerun()
                else:
                    st.error(msg)

        with c_create_drw:
            st.markdown("**Tạo Ngăn mới thuộc Tủ** *(chọn Tủ để xem Ngăn đã có của Tủ đó)*")
            if not temp_cabs:
                st.info("Hãy tạo ít nhất 1 Tủ ở bên trái trước.")
            else:
                pick_cab_for_new_drw = st.selectbox("Chọn Tủ:", options=temp_cabs, key="pick_cab_for_new_drw")
                drws_of_picked_cab = get_temp_drawers(pick_cab_for_new_drw)
                st.selectbox(
                    f"Ngăn đã có của '{pick_cab_for_new_drw}':",
                    options=drws_of_picked_cab if drws_of_picked_cab else ["(Tủ này chưa có Ngăn nào)"],
                    disabled=True,
                    key="view_existing_drws_of_cab",
                )
                new_drw_name = st.text_input("Nhập tên Ngăn mới:", placeholder="Ví dụ: Ngăn 1", key="input_new_drw_name")
                if st.button("➕ Tạo Ngăn", key="btn_create_temp_drw"):
                    ok, msg = create_temp_drawer(pick_cab_for_new_drw, new_drw_name)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

        if temp_cabs:
            summary_items = [
                f"**{t}**: {', '.join(get_temp_drawers(t)) if get_temp_drawers(t) else '(chưa có ngăn)'}"
                for t in temp_cabs
            ]
            st.info("🗂️ **Danh sách Tủ – Ngăn tạm hiện có trên app:**  " + "  |  ".join(summary_items))

        st.divider()

        # --- PHẦN 3: CHỌN CUỐN (TÔ MÀU DỌC) & CHỌN TỦ – NGĂN ĐỂ GÁN ---
        st.subheader("3. Gán Tủ – Ngăn cho 1 hoặc nhiều cuốn chứng từ")

        cuon_summary = (
            cur_df[cur_df["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip() != ""]
            .groupby("Tên Cuốn chứng từ", as_index=False)
            .agg(
                so_ct_n=("Số CT", "nunique"),
                tu_hien_tai=("Tủ", lambda s: ", ".join(sorted(set(x for x in s if x)))),
                ngan_hien_tai=("Ngăn", lambda s: ", ".join(sorted(set(x for x in s if x)))),
            )
            .sort_values("Tên Cuốn chứng từ")
            .reset_index(drop=True)
        )

        if cuon_summary.empty:
            st.info("Chưa có cuốn nào được đặt tên. Hãy dùng nút **Tự động đặt tên cuốn** ở mục 1.")
        else:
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
                }
                .unpicked-binder-row {
                    background-color: #f8fafc;
                    border-left: 3px solid #cbd5e1;
                    color: #334155;
                    padding: 5px 10px;
                    margin: 2px 0 6px 0;
                    border-radius: 6px;
                    font-size: 0.9rem;
                }
                </style>
                """),
                unsafe_allow_html=True,
            )

            st.markdown("**Danh sách cuốn (tick 1 hoặc nhiều cuốn theo chiều dọc — cuốn được chọn sẽ tô màu xanh nổi bật):**")

            btn_s1, btn_s2, _ = st.columns([1.0, 1.0, 4.0])
            with btn_s1:
                if st.button("☑️ Chọn tất cả", key="btn_pick_all_cuon"):
                    for i in range(len(cuon_summary)):
                        st.session_state[f"chk_cuon_{i}"] = True
                    st.rerun()
            with btn_s2:
                if st.button("⬜ Bỏ chọn tất cả", key="btn_unpick_all_cuon"):
                    for i in range(len(cuon_summary)):
                        st.session_state[f"chk_cuon_{i}"] = False
                    st.rerun()

            selected_cuon_names: list[str] = []
            with st.container(height=240):
                for idx, r in cuon_summary.iterrows():
                    c_name = r["Tên Cuốn chứng từ"]
                    chk_key = f"chk_cuon_{idx}"
                    is_checked = bool(st.session_state.get(chk_key, False))

                    col_chk, col_lbl = st.columns([0.06, 0.94])
                    with col_chk:
                        checked_val = st.checkbox(
                            f"Chọn {c_name}",
                            value=is_checked,
                            key=chk_key,
                            label_visibility="collapsed",
                        )
                    with col_lbl:
                        row_cls = "picked-binder-row" if checked_val else "unpicked-binder-row"
                        icon = "✅ " if checked_val else ""
                        st.markdown(
                            f'<div class="{row_cls}">{icon}{c_name} '
                            f'<span style="font-weight:400;font-size:0.82rem;">'
                            f'— Hiện tại: {r["tu_hien_tai"]} / {r["ngan_hien_tai"]} ({int(r["so_ct_n"])} Số CT)</span></div>',
                            unsafe_allow_html=True,
                        )
                    if checked_val:
                        selected_cuon_names.append(c_name)

            if not temp_cabs:
                st.warning("Chưa có Tủ nào trong danh sách tạm. Hãy tạo Tủ ở mục 2 phía trên.")
            else:
                g_cab_col, g_drw_col = st.columns(2)
                with g_cab_col:
                    sel_assign_cab = st.selectbox("Chọn Tủ:", options=temp_cabs, key="assign_pick_cab")
                drws_of_assign_cab = get_temp_drawers(sel_assign_cab)
                with g_drw_col:
                    sel_assign_drw = st.selectbox(
                        f"Chọn Ngăn (thuộc {sel_assign_cab}):",
                        options=drws_of_assign_cab if drws_of_assign_cab else ["(Chưa có Ngăn nào)"],
                        disabled=(len(drws_of_assign_cab) == 0),
                        key="assign_pick_drw",
                    )

                st.info(
                    f"📍 **Vị trí đích:** **{sel_assign_cab}** ➔ **{sel_assign_drw if drws_of_assign_cab else '(chưa có ngăn)'}**  |  "
                    f"**Số cuốn đã chọn:** **{len(selected_cuon_names)}** cuốn"
                )

                if st.button("✅ Xác nhận gán Tủ – Ngăn", type="primary"):
                    if not selected_cuon_names:
                        st.error("Vui lòng tick chọn ít nhất **1 cuốn chứng từ**.")
                    elif not drws_of_assign_cab:
                        st.error(f"'{sel_assign_cab}' chưa có Ngăn nào. Hãy tạo Ngăn ở mục 2 trước.")
                    else:
                        df_u = st.session_state.voucher_df.copy()
                        m_cuon = df_u["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip().isin(selected_cuon_names)
                        df_u.loc[m_cuon, "Tủ"] = sel_assign_cab
                        df_u.loc[m_cuon, "Ngăn"] = sel_assign_drw
                        st.session_state.voucher_df = df_u
                        st.success(
                            f"Đã xác nhận gán **{len(selected_cuon_names)}** cuốn ({int(m_cuon.sum()):,} dòng) "
                            f"vào **{sel_assign_cab} ➔ {sel_assign_drw}**!"
                        )
                        st.rerun()

        st.divider()
        st.subheader("Tổng hợp các Cuốn đang có trong dữ liệu")
        sum_src = cur_df.copy()
        sum_src["_cuon_hien_thi"] = sum_src["Tên Cuốn chứng từ"].apply(
            lambda x: x if str(x).strip() else "(Chưa đặt tên cuốn)"
        )
        sum_b = (
            sum_src.groupby(["_cuon_hien_thi", "Loại Chứng từ", "Tủ", "Ngăn"], as_index=False)
            .agg(
                tu_ngay=("_iso_date", "min"),
                den_ngay=("_iso_date", "max"),
                so_ct_n=("Số CT", "nunique"),
                dong_n=("Số CT", "count"),
            )
        )
        sum_b["Từ ngày"] = sum_b["tu_ngay"].apply(fmt_vn_date)
        sum_b["Đến ngày"] = sum_b["den_ngay"].apply(fmt_vn_date)
        st.dataframe(
            sum_b[["_cuon_hien_thi", "Loại Chứng từ", "Từ ngày", "Đến ngày", "Tủ", "Ngăn", "so_ct_n", "dong_n"]].rename(
                columns={
                    "_cuon_hien_thi": "Tên Cuốn chứng từ",
                    "so_ct_n": "Số lượng Số CT",
                    "dong_n": "Số dòng",
                }
            ),
            use_container_width=True,
            hide_index=True,
        )
