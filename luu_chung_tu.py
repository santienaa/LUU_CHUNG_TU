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
    """Tạo file Excel mẫu trống đúng chuẩn cột (kèm 1 dòng hướng dẫn dễ xóa)."""
    guide_df = pd.DataFrame(
        [
            {
                "STT": 1,
                "Số CT": "BC00001/01",
                "Ngày CT": "01/01/2026",
                "Loại Chứng từ": "BÁO CÓ NGÂN HÀNG",
                "Bộ phận": "ND",
                "Tên Cuốn chứng từ": "Cuốn BC T01/2026 (01/01/2026 - 31/01/2026)",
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
    """Chuẩn hóa dữ liệu từ file người dùng upload lên (không thêm dữ liệu có sẵn)."""
    df = raw_df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Tương thích nếu file cũ dùng 'kvct' không có cột Tủ / Ngăn / Tên Cuốn chứng từ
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
    df["Ngày CT"] = iso_dates.apply(lambda x: fmt_vn_date(x) if x else str(df.loc[iso_dates[iso_dates.isna()].index, "Ngày CT"]) if False else "")
    # Gán chuẩn lại Ngày CT theo từng dòng an toàn
    clean_dates = []
    for raw_d, iso_d in zip(raw_df["Ngày CT"], iso_dates):
        if iso_d:
            clean_dates.append(fmt_vn_date(iso_d))
        else:
            clean_dates.append("" if pd.isna(raw_d) else str(raw_d).strip())
    df["Ngày CT"] = clean_dates

    # Gợi ý tên cuốn nếu cột Tên Cuốn chứng từ đang trống
    mask_empty_binder = (df["Tên Cuốn chứng từ"] == "") & (df["Loại Chứng từ"] != "")
    df.loc[mask_empty_binder, "Tên Cuốn chứng từ"] = (
        "Cuốn " + df.loc[mask_empty_binder, "Loại Chứng từ"]
    )
    df.loc[df["Tủ"] == "", "Tủ"] = "Chưa phân tủ"
    df.loc[df["Ngăn"] == "", "Ngăn"] = "Chưa phân ngăn"

    df["_iso_date"] = iso_dates
    return df[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)


if "voucher_df" not in st.session_state:
    st.session_state.voucher_df = pd.DataFrame(columns=STANDARD_COLS + ["_iso_date"])
if "source_filename" not in st.session_state:
    st.session_state.source_filename = ""


# ==========================================
# 2. TÌM KIẾM & MÔ PHỎNG TRỰC QUAN TỦ - NGĂN
# ==========================================
def search_in_memory(df: pd.DataFrame, query_text: str) -> pd.DataFrame:
    q = (query_text or "").strip()
    if not q or df.empty:
        return pd.DataFrame()

    ql = q.lower()
    parsed_iso = parse_vn_date(q)

    m_so_ct = df["Số CT"].astype(str).str.lower().str.contains(ql, na=False, regex=False)
    m_loai = df["Loại Chứng từ"].astype(str).str.lower().str.contains(ql, na=False, regex=False)
    m_cuon = df["Tên Cuốn chứng từ"].astype(str).str.lower().str.contains(ql, na=False, regex=False)
    m_ngay_vn = df["Ngày CT"].astype(str).str.lower().str.contains(ql, na=False, regex=False)
    m_ngay_iso = (
        df["_iso_date"].fillna("").astype(str).str.contains(parsed_iso if parsed_iso else q, na=False, regex=False)
    )

    out = df[m_so_ct | m_loai | m_cuon | m_ngay_vn | m_ngay_iso].copy()
    return out.sort_values(["_iso_date", "Loại Chứng từ", "Số CT", "STT"], na_position="last").reset_index(drop=True)


def render_visual_map(df: pd.DataFrame, active_cab: str | None = None, active_drw: str | None = None, active_binder: str | None = None, only_active_cab: bool = False):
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

        drawers_html = []
        for drw_name in sorted(cab_sub["Ngăn"].dropna().unique().tolist()):
            drw_sub = cab_sub[cab_sub["Ngăn"] == drw_name]
            is_drw_hit = is_cab_hit and active_drw is not None and drw_name == active_drw
            drw_cls = "drawer-card-active" if is_drw_hit else "drawer-card"
            hit_badge = '<span class="badge-hit">VỊ TRÍ CHỨNG TỪ</span>' if is_drw_hit else ""

            binder_grp = (
                drw_sub.groupby("Tên Cuốn chứng từ", as_index=False)
                .agg(so_ct_n=("Số CT", "nunique"), dong_n=("Số CT", "count"))
            )
            pills = []
            for _, b_row in binder_grp.iterrows():
                b_name = b_row["Tên Cuốn chứng từ"]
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
            sheet_default = "chung_tu" if "chung_tu" in xl.sheet_names else ("kvct" if "kvct" in xl.sheet_names else xl.sheet_names[0])
            raw = pd.read_excel(uploaded, sheet_name=sheet_default)
            st.session_state.voucher_df = normalize_uploaded_df(raw)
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
    st.caption(
        f"Đang làm việc trên **{len(cur_df):,}** dòng | **{cur_df['Số CT'].nunique():,}** Số CT | "
        f"**{cur_df['Tên Cuốn chứng từ'].nunique():,}** Cuốn | Nguồn: `{st.session_state.source_filename or 'Chưa lưu file'}`"
    )

tab_search, tab_edit, tab_binders = st.tabs([
    "🔍 Tra cứu & Mô phỏng vị trí",
    "✏️ Thêm / Sửa / Xóa chứng từ",
    "📘 Đóng cuốn & Gán Tủ – Ngăn hàng loạt",
])

# ------------------------------------------
# TAB 1: TRA CỨU & MÔ PHỎNG TRỰC QUAN
# ------------------------------------------
with tab_search:
    c_q, c_o1, c_o2 = st.columns([2.6, 1.2, 1.2])
    with c_q:
        q_val = st.text_input(
            "Gõ 1 thông tin: Số CT, Loại Chứng từ, hoặc Ngày CT",
            placeholder="Ví dụ: BC00001/01  |  BÁO CÓ NGÂN HÀNG  |  01/01/2026",
        )
    with c_o1:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        only_cab = st.checkbox("Chỉ hiện Tủ chứa kết quả", value=True)
    with c_o2:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        show_all = st.checkbox("Hiện toàn bộ sơ đồ", value=False)

    if q_val.strip():
        hit_df = search_in_memory(cur_df, q_val)
        if hit_df.empty:
            st.warning(f"Không tìm thấy chứng từ nào khớp với **'{q_val.strip()}'**.")
            if show_all:
                render_visual_map(cur_df)
        else:
            st.success(f"Tìm thấy **{len(hit_df):,}** dòng thuộc **{hit_df['Số CT'].nunique():,}** Số CT.")

            pos_grp = (
                hit_df.groupby(["Tên Cuốn chứng từ", "Tủ", "Ngăn"], as_index=False)
                .agg(so_ct_n=("Số CT", "nunique"), dong_n=("Số CT", "count"))
            )
            pos_options = [
                f"{r['Tên Cuốn chứng từ']}  ➔  {r['Tủ']} / {r['Ngăn']} ({int(r['so_ct_n'])} Số CT)"
                for _, r in pos_grp.iterrows()
            ]
            chosen_pos = st.selectbox("🎯 Chọn vị trí để làm nổi bật trên sơ đồ:", pos_options)
            chosen_idx = pos_options.index(chosen_pos)
            p_row = pos_grp.iloc[chosen_idx]

            m1, m2, m3 = st.columns(3)
            m1.metric("Tủ lưu trữ", p_row["Tủ"])
            m2.metric("Ngăn lưu trữ", p_row["Ngăn"])
            m3.metric("Cuốn chứng từ", p_row["Tên Cuốn chứng từ"])

            st.subheader("🗺️ Mô phỏng trực quan vị trí lưu trữ")
            render_visual_map(
                cur_df,
                active_cab=p_row["Tủ"],
                active_drw=p_row["Ngăn"],
                active_binder=p_row["Tên Cuốn chứng từ"],
                only_active_cab=only_cab,
            )

            st.subheader("📋 Danh sách chứng từ tìm được")
            st.dataframe(hit_df[STANDARD_COLS], use_container_width=True, hide_index=True)
    else:
        st.info("Nhập **Số CT**, **Loại Chứng từ**, hoặc **Ngày CT** để xác định Cuốn, Tủ và Ngăn.")
        if show_all:
            render_visual_map(cur_df)

# ------------------------------------------
# TAB 2: THÊM / SỬA / XÓA CHỨNG TỪ
# ------------------------------------------
with tab_edit:
    st.subheader("Thêm chứng từ mới")
    existing_cabs = sorted([c for c in cur_df["Tủ"].unique() if c and c != "Chưa phân tủ"]) if not cur_df.empty else []
    existing_drws = sorted([d for d in cur_df["Ngăn"].unique() if d and d != "Chưa phân ngăn"]) if not cur_df.empty else []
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
            new_cuon_txt = st.text_input("Tên Cuốn chứng từ mới (nếu có)")
            c_t, c_n = st.columns(2)
            with c_t:
                new_tu = st.text_input("Tủ (*)", value=existing_cabs[0] if existing_cabs else "Tủ 01")
            with c_n:
                new_ngan = st.text_input("Ngăn (*)", value=existing_drws[0] if existing_drws else "Ngăn 1")

        if st.form_submit_button("➕ Thêm vào danh sách", type="primary"):
            if not new_so_ct.strip() or not new_loai.strip():
                st.error("Cần nhập **Số CT** và **Loại Chứng từ**.")
            else:
                final_cuon = new_cuon_txt.strip() or new_cuon_sel.strip() or f"Cuốn {new_loai.strip()}"
                iso_d = new_ngay.strftime("%Y-%m-%d")
                add_row = pd.DataFrame(
                    [
                        {
                            "STT": int(new_stt) if new_stt > 0 else None,
                            "Số CT": new_so_ct.strip(),
                            "Ngày CT": fmt_vn_date(iso_d),
                            "Loại Chứng từ": new_loai.strip(),
                            "Bộ phận": new_bp.strip(),
                            "Tên Cuốn chứng từ": final_cuon,
                            "Tủ": new_tu.strip() or "Chưa phân tủ",
                            "Ngăn": new_ngan.strip() or "Chưa phân ngăn",
                            "_iso_date": iso_d,
                        }
                    ]
                )
                st.session_state.voucher_df = pd.concat([st.session_state.voucher_df, add_row], ignore_index=True)
                st.success(f"Đã thêm chứng từ **{new_so_ct.strip()}** vào **{new_tu.strip()} - {new_ngan.strip()}**.")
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
            st.session_state.voucher_df = updated[STANDARD_COLS + ["_iso_date"]].reset_index(drop=True)
            st.success("Đã cập nhật bảng dữ liệu! Nhớ bấm **Tải file về lưu PC** khi hoàn tất.")
            st.rerun()

# ------------------------------------------
# TAB 3: ĐÓNG CUỐN & GÁN TỦ – NGĂN HÀNG LOẠT
# ------------------------------------------
with tab_binders:
    if cur_df.empty:
        st.info("Upload file dữ liệu để đóng cuốn và phân bổ Tủ – Ngăn.")
    else:
        st.subheader("Tự động đóng cuốn theo Loại Chứng từ & kỳ phát sinh")
        b_col1, b_col2, b_col3 = st.columns(3)
        with b_col1:
            mode = st.selectbox(
                "Kiểu chia cuốn:",
                ["1 cuốn / Loại CT", "Theo tháng (MM/YYYY)", "Theo ngày (DD/MM/YYYY)"],
            )
        with b_col2:
            batch_tu = st.text_input("Gán Tủ cho các cuốn mới tạo:", value=existing_cabs[0] if existing_cabs else "Tủ 01")
        with b_col3:
            batch_ngan = st.text_input("Gán Ngăn cho các cuốn mới tạo:", value=existing_drws[0] if existing_drws else "Ngăn 1")

        if st.button("📦 Tự động đặt tên Cuốn & gán Tủ – Ngăn", type="primary"):
            df_b = st.session_state.voucher_df.copy()
            iso_s = df_b["_iso_date"].fillna("")

            if mode == "Theo tháng (MM/YYYY)":
                ky = iso_s.apply(lambda x: f"{x[5:7]}/{x[0:4]}" if len(x) >= 7 else "Không rõ kỳ")
            elif mode == "Theo ngày (DD/MM/YYYY)":
                ky = iso_s.apply(lambda x: fmt_vn_date(x) if len(x) >= 10 else "Không rõ ngày")
            else:
                # Lấy khoảng min..max theo từng Loại Chứng từ
                min_map = df_b.groupby("Loại Chứng từ")["_iso_date"].min().to_dict()
                max_map = df_b.groupby("Loại Chứng từ")["_iso_date"].max().to_dict()
                ky = df_b["Loại Chứng từ"].apply(
                    lambda t: f"{fmt_vn_date(min_map.get(t))} - {fmt_vn_date(max_map.get(t))}"
                )

            df_b["Tên Cuốn chứng từ"] = "Cuốn " + df_b["Loại Chứng từ"] + " (" + ky + ")"
            if batch_tu.strip():
                df_b["Tủ"] = batch_tu.strip()
            if batch_ngan.strip():
                df_b["Ngăn"] = batch_ngan.strip()

            st.session_state.voucher_df = df_b
            st.success("Đã cập nhật tên Cuốn và vị trí Tủ – Ngăn!")
            st.rerun()

        st.divider()
        st.subheader("Tổng hợp các Cuốn đang có trong dữ liệu")
        sum_b = (
            cur_df.groupby(["Tên Cuốn chứng từ", "Loại Chứng từ", "Tủ", "Ngăn"], as_index=False)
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
            sum_b[["Tên Cuốn chứng từ", "Loại Chứng từ", "Từ ngày", "Đến ngày", "Tủ", "Ngăn", "so_ct_n", "dong_n"]].rename(
                columns={"so_ct_n": "Số lượng Số CT", "dong_n": "Số dòng"}
            ),
            use_container_width=True,
            hide_index=True,
        )
