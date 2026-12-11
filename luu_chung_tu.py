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
if "custom_cabinets" not in st.session_state:
    st.session_state.custom_cabinets = []
if "custom_drawers" not in st.session_state:
    st.session_state.custom_drawers = {}


def register_cabinet_drawer(tu_name: str, ngan_name: str | None = None):
    tu_clean = (tu_name or "").strip()
    if not tu_clean or tu_clean == "Chưa phân tủ":
        return
    if tu_clean not in st.session_state.custom_cabinets:
        st.session_state.custom_cabinets.append(tu_clean)
    st.session_state.custom_drawers.setdefault(tu_clean, [])
    ngan_clean = (ngan_name or "").strip()
    if ngan_clean and ngan_clean != "Chưa phân ngăn":
        if ngan_clean not in st.session_state.custom_drawers[tu_clean]:
            st.session_state.custom_drawers[tu_clean].append(ngan_clean)


def get_available_cabinets(df: pd.DataFrame) -> list[str]:
    cabs = set(st.session_state.custom_cabinets)
    if not df.empty:
        for c in df["Tủ"].fillna("").astype(str).str.strip().unique():
            if c and c != "Chưa phân tủ":
                cabs.add(c)
    return sorted(cabs)


def get_available_drawers(df: pd.DataFrame, tu_name: str | None = None) -> list[str]:
    drws = set()
    if tu_name:
        drws.update(st.session_state.custom_drawers.get(tu_name, []))
        if not df.empty:
            sub = df[df["Tủ"].fillna("").astype(str).str.strip() == tu_name]
            for d in sub["Ngăn"].fillna("").astype(str).str.strip().unique():
                if d and d != "Chưa phân ngăn":
                    drws.add(d)
    else:
        for lst in st.session_state.custom_drawers.values():
            drws.update(lst)
        if not df.empty:
            for d in df["Ngăn"].fillna("").astype(str).str.strip().unique():
                if d and d != "Chưa phân ngăn":
                    drws.add(d)
    return sorted(drws)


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
            st.session_state.voucher_df = normalize_uploaded_df(raw)
            for _, r in st.session_state.voucher_df.iterrows():
                register_cabinet_drawer(r["Tủ"], r["Ngăn"])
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
    "📘 Tự động đặt tên cuốn & Gán Tủ – Ngăn",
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
    existing_cabs = get_available_cabinets(cur_df)
    existing_drws = get_available_drawers(cur_df)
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
                new_ngan = st.text_input("Ngăn (*)", value=existing_drws[0] if existing_drws else "Ngăn 1")

        if st.form_submit_button("➕ Thêm vào danh sách", type="primary"):
            if not new_so_ct.strip() or not new_loai.strip():
                st.error("Cần nhập **Số CT** và **Loại Chứng từ**.")
            else:
                final_cuon = new_cuon_txt.strip() or new_cuon_sel.strip()
                iso_d = new_ngay.strftime("%Y-%m-%d")
                tu_val = new_tu.strip() or "Chưa phân tủ"
                ngan_val = new_ngan.strip() or "Chưa phân ngăn"
                register_cabinet_drawer(tu_val, ngan_val)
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
                st.session_state.voucher_df = pd.concat([st.session_state.voucher_df, add_row], ignore_index=True)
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
            for _, r in updated.iterrows():
                register_cabinet_drawer(r["Tủ"], r["Ngăn"])
            st.session_state.voucher_df = updated[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)
            st.success("Đã cập nhật bảng dữ liệu! Nhớ bấm **Tải file về lưu PC** khi hoàn tất.")
            st.rerun()

# ------------------------------------------
# TAB 3: ĐẶT TÊN CUỐN, TẠO TỦ – NGĂN & GÁN HÀNG LOẠT
# ------------------------------------------
with tab_binders:
    if cur_df.empty:
        st.info("Upload file dữ liệu để đặt tên cuốn và gán Tủ – Ngăn.")
    else:
        blank_mask = cur_df["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip() == ""
        blank_count = int(blank_mask.sum())

        # --- KHỐI 1: NÚT TỰ ĐỘNG ĐẶT TÊN CUỐN (CHỈ CHO DÒNG ĐANG TRỐNG) ---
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

        # --- KHỐI 2: TẠO TỦ – NGĂN & CHỌN CUỐN DỌC CÓ TÔ MÀU ---
        st.subheader("2. Tạo Tủ – Ngăn & Gán cho 1 hoặc nhiều cuốn chứng từ")

        with st.expander("➕ Tạo nhanh Tủ mới hoặc Ngăn mới", expanded=False):
            q_col1, q_col2 = st.columns(2)
            with q_col1:
                new_cab_input = st.text_input("Tên Tủ mới:", placeholder="Ví dụ: Tủ 02, Tủ Kế Toán...")
                if st.button("Tạo Tủ mới"):
                    if new_cab_input.strip():
                        register_cabinet_drawer(new_cab_input.strip(), None)
                        st.success(f"Đã thêm **{new_cab_input.strip()}** vào danh sách chọn Tủ.")
                        st.rerun()
                    else:
                        st.warning("Vui lòng nhập tên Tủ.")
            with q_col2:
                cabs_for_drw = get_available_cabinets(cur_df)
                target_cab_for_drw = st.selectbox(
                    "Thuộc Tủ:",
                    options=cabs_for_drw if cabs_for_drw else ["Tủ 01"],
                    key="quick_drw_cab",
                )
                new_drw_input = st.text_input("Tên Ngăn mới:", placeholder="Ví dụ: Ngăn 1, Ngăn 2...")
                if st.button("Tạo Ngăn mới"):
                    if new_drw_input.strip():
                        register_cabinet_drawer(target_cab_for_drw, new_drw_input.strip())
                        st.success(f"Đã thêm **{new_drw_input.strip()}** vào **{target_cab_for_drw}**.")
                        st.rerun()
                    else:
                        st.warning("Vui lòng nhập tên Ngăn.")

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
            st.info("Chưa có cuốn nào được đặt tên. Hãy dùng nút **Tự động đặt tên cuốn** ở trên.")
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
            with st.container(height=250):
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

            all_cabs = get_available_cabinets(cur_df)
            if not all_cabs:
                all_cabs = ["Tủ 01"]

            g_cab_col, g_drw_col = st.columns(2)
            with g_cab_col:
                cab_choices = all_cabs + ["+ Nhập tên Tủ mới..."]
                sel_cab_opt = st.selectbox("Chọn Tủ lưu trữ:", options=cab_choices)
                final_cab = (
                    st.text_input("Nhập tên Tủ mới:", placeholder="Ví dụ: Tủ 02", key="assign_new_cab")
                    if sel_cab_opt == "+ Nhập tên Tủ mới..."
                    else sel_cab_opt
                )

            cab_for_drw_lookup = (final_cab or "").strip() if sel_cab_opt == "+ Nhập tên Tủ mới..." else sel_cab_opt
            drws_in_cab = get_available_drawers(cur_df, cab_for_drw_lookup)
            if not drws_in_cab:
                drws_in_cab = get_available_drawers(cur_df)
            if not drws_in_cab:
                drws_in_cab = ["Ngăn 1"]

            with g_drw_col:
                drw_choices = drws_in_cab + ["+ Nhập tên Ngăn mới..."]
                sel_drw_opt = st.selectbox("Chọn Ngăn lưu trữ:", options=drw_choices)
                final_drw = (
                    st.text_input("Nhập tên Ngăn mới:", placeholder="Ví dụ: Ngăn 2", key="assign_new_drw")
                    if sel_drw_opt == "+ Nhập tên Ngăn mới..."
                    else sel_drw_opt
                )

            cab_clean = (final_cab or "").strip()
            drw_clean = (final_drw or "").strip()

            st.info(
                f"📍 **Vị trí đích:** **{cab_clean or '(chưa chọn Tủ)'}** ➔ **{drw_clean or '(chưa chọn Ngăn)'}**  |  "
                f"**Số cuốn đã chọn:** **{len(selected_cuon_names)}** cuốn"
            )

            if st.button("✅ Xác nhận gán Tủ – Ngăn", type="primary"):
                if not selected_cuon_names:
                    st.error("Vui lòng tick chọn ít nhất **1 cuốn chứng từ**.")
                elif not cab_clean or not drw_clean:
                    st.error("Vui lòng chọn hoặc nhập đầy đủ **Tủ** và **Ngăn**.")
                else:
                    register_cabinet_drawer(cab_clean, drw_clean)
                    df_u = st.session_state.voucher_df.copy()
                    m_cuon = df_u["Tên Cuốn chứng từ"].fillna("").astype(str).str.strip().isin(selected_cuon_names)
                    df_u.loc[m_cuon, "Tủ"] = cab_clean
                    df_u.loc[m_cuon, "Ngăn"] = drw_clean
                    st.session_state.voucher_df = df_u

                    st.success(
                        f"Đã xác nhận gán **{len(selected_cuon_names)}** cuốn ({int(m_cuon.sum()):,} dòng) "
                        f"vào **{cab_clean} ➔ {drw_clean}**!"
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
