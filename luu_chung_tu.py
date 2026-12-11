import streamlit as st
import sqlite3
import pandas as pd
from datetime import datetime, date
import io

# --- CẤU HÌNH TRANG ---
st.set_page_config(
    page_title="Quản Lý Lưu Trữ Chứng Từ",
    page_icon="🗄️",
    layout="wide"
)

DB_FILE = "chung_tu_archive.db"

# --- KHỞI TẠO & KẾT NỐI DATABASE ---
def get_connection():
    return sqlite3.connect(DB_FILE, check_same_thread=False)

def init_db():
    conn = get_connection()
    c = conn.cursor()
    # Bảng Tủ
    c.execute('''
        CREATE TABLE IF NOT EXISTS cabinets (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            description TEXT
        )
    ''')
    # Bảng Ngăn
    c.execute('''
        CREATE TABLE IF NOT EXISTS drawers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cabinet_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            description TEXT,
            FOREIGN KEY (cabinet_id) REFERENCES cabinets(id) ON DELETE CASCADE,
            UNIQUE(cabinet_id, name)
        )
    ''')
    # Bảng Chứng từ
    c.execute('''
        CREATE TABLE IF NOT EXISTS documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            doc_code TEXT,
            doc_name TEXT NOT NULL,
            doc_date TEXT NOT NULL,
            drawer_id INTEGER NOT NULL,
            note TEXT,
            created_at TEXT,
            FOREIGN KEY (drawer_id) REFERENCES drawers(id) ON DELETE RESTRICT
        )
    ''')
    
    # Tạo dữ liệu mẫu nếu database đang trống
    c.execute("SELECT COUNT(*) FROM cabinets")
    if c.fetchone()[0] == 0:
        c.execute("INSERT INTO cabinets (name, description) VALUES ('Tủ A', 'Chứng từ kế toán năm 2026'), ('Tủ B', 'Hợp đồng & Hồ sơ pháp lý')")
        c.execute("INSERT INTO drawers (cabinet_id, name, description) VALUES (1, 'Ngăn 1', 'Quý 1'), (1, 'Ngăn 2', 'Quý 2'), (2, 'Ngăn 1', 'Hợp đồng dịch vụ')")
        c.execute("""
            INSERT INTO documents (doc_code, doc_name, doc_date, drawer_id, note, created_at)
            VALUES 
            ('PC-001', 'Phiếu chi thanh toán tiền điện tháng 11', '2026-11-15', 1, 'Bản gốc kèm hóa đơn', '2026-11-16 09:00:00'),
            ('HD-2026/09', 'Hợp đồng nguyên tắc vận chuyển', '2026-10-20', 3, 'Đã đóng dấu giáp lai', '2026-10-21 14:30:00')
        """)
    conn.commit()
    conn.close()

init_db()

# --- CÁC HÀM TRUY VẤN DỮ LIỆU ---
def load_documents():
    conn = get_connection()
    query = """
        SELECT 
            d.id AS "ID",
            d.doc_date AS "Ngày chứng từ",
            d.doc_code AS "Số hiệu",
            d.doc_name AS "Tên chứng từ",
            c.name AS "Tủ",
            dr.name AS "Ngăn",
            d.note AS "Ghi chú",
            d.drawer_id AS "drawer_id"
        FROM documents d
        JOIN drawers dr ON d.drawer_id = dr.id
        JOIN cabinets c ON dr.cabinet_id = c.id
        ORDER BY d.doc_date DESC, d.id DESC
    """
    df = pd.read_sql_query(query, conn)
    conn.close()
    return df

def load_locations():
    conn = get_connection()
    query = """
        SELECT 
            dr.id AS drawer_id,
            c.id AS cabinet_id,
            c.name AS cabinet_name,
            dr.name AS drawer_name,
            c.name || ' ➔ ' || dr.name AS full_location,
            dr.description AS drawer_desc
        FROM drawers dr
        JOIN cabinets c ON dr.cabinet_id = c.id
        ORDER BY c.name, dr.name
    """
    df = pd.read_sql_query(query, conn)
    conn.close()
    return df

# --- GIAO DIỆN CHÍNH ---
st.title("🗄️ Hệ Thống Quản Lý & Định Vị Chứng Từ Lưu Trữ")

tab_search, tab_add, tab_manage, tab_backup = st.tabs([
    "🔍 Tra cứu vị trí",
    "➕ Nhập chứng từ mới",
    "🏗️ Quản lý Tủ & Ngăn",
    "💾 Sao lưu / Khôi phục Excel"
])

# ==========================================
# TAB 1: TRA CỨU & ĐỊNH VỊ VỊ TRÍ LƯU TRỮ
# ==========================================
with tab_search:
    st.subheader("Tìm kiếm nhanh chứng từ theo Tên, Số hiệu hoặc Ngày")
    
    col1, col2, col3 = st.columns([2, 1.5, 1])
    with col1:
        keyword = st.text_input("🔎 Nhập tên chứng từ, số hiệu hoặc ghi chú:", placeholder="Ví dụ: Phiếu chi, HĐ-2026...")
    with col2:
        filter_date_mode = st.selectbox("Lọc theo thời gian:", ["Tất cả ngày", "Chọn 1 ngày cụ thể", "Khoảng thời gian"])
    with col3:
        df_locs = load_locations()
        cab_list = ["Tất cả tủ"] + sorted(df_locs["cabinet_name"].unique().tolist())
        selected_cab = st.selectbox("Lọc theo Tủ:", cab_list)

    # Bộ lọc ngày chi tiết
    target_date = None
    start_date, end_date = None, None
    if filter_date_mode == "Chọn 1 ngày cụ thể":
        target_date = st.date_input("Chọn ngày chứng từ:", value=date.today())
    elif filter_date_mode == "Khoảng thời gian":
        d_col1, d_col2 = st.columns(2)
        with d_col1:
            start_date = st.date_input("Từ ngày:", value=date(2026, 1, 1))
        with d_col2:
            end_date = st.date_input("Đến ngày:", value=date.today())

    # Lọc dữ liệu
    df_docs = load_documents()
    filtered_df = df_docs.copy()

    if keyword.strip():
        kw = keyword.strip().lower()
        filtered_df = filtered_df[
            filtered_df["Tên chứng từ"].str.lower().str.contains(kw, na=False) |
            filtered_df["Số hiệu"].fillna("").str.lower().str.contains(kw, na=False) |
            filtered_df["Ghi chú"].fillna("").str.lower().str.contains(kw, na=False)
        ]

    if selected_cab != "Tất cả tủ":
        filtered_df = filtered_df[filtered_df["Tủ"] == selected_cab]

    if filter_date_mode == "Chọn 1 ngày cụ thể" and target_date:
        filtered_df = filtered_df[filtered_df["Ngày chứng từ"] == target_date.strftime("%Y-%m-%d")]
    elif filter_date_mode == "Khoảng thời gian" and start_date and end_date:
        filtered_df = filtered_df[
            (filtered_df["Ngày chứng từ"] >= start_date.strftime("%Y-%m-%d")) &
            (filtered_df["Ngày chứng từ"] <= end_date.strftime("%Y-%m-%d"))
        ]

    st.divider()

    # Hiển thị thẻ định vị nổi bật cho các kết quả tìm thấy
    if len(filtered_df) == 0:
        st.warning("Không tìm thấy chứng từ nào khớp với điều kiện tìm kiếm.")
    else:
        st.success(f"Tìm thấy **{len(filtered_df)}** chứng từ. Vị trí lưu trữ chi tiết bên dưới:")
        
        # Hiển thị 3 kết quả đầu tiên dưới dạng thẻ định vị trực quan
        if keyword.strip() or filter_date_mode != "Tất cả ngày":
            top_results = filtered_df.head(6)
            cols = st.columns(3)
            for idx, (_, row) in enumerate(top_results.iterrows()):
                with cols[idx % 3]:
                    st.info(
                        f"**📄 {row['Tên chứng từ']}**\n\n"
                        f"📅 Ngày: `{row['Ngày chứng từ']}` | 🔖 Số: `{row['Số hiệu'] or 'Không có'}`\n\n"
                        f"📍 **VỊ TRÍ: {row['Tủ']} ➔ {row['Ngăn']}**"
                    )

        # Bảng danh sách đầy đủ
        display_df = filtered_df.drop(columns=["drawer_id"])
        st.dataframe(display_df, use_container_width=True, hide_index=True)

        # Chức năng xóa chứng từ nhầm
        with st.expander("🗑️ Xóa chứng từ"):
            del_id = st.number_input("Nhập ID chứng từ cần xóa:", min_value=1, step=1)
            if st.button("Xác nhận xóa chứng từ", type="secondary"):
                conn = get_connection()
                cur = conn.cursor()
                cur.execute("DELETE FROM documents WHERE id = ?", (del_id,))
                conn.commit()
                if cur.rowcount > 0:
                    st.success(f"Đã xóa chứng từ ID {del_id}!")
                    st.rerun()
                else:
                    st.error("Không tìm thấy ID này.")
                conn.close()

# ==========================================
# TAB 2: NHẬP CHỨNG TỪ MỚI
# ==========================================
with tab_add:
    st.subheader("Thêm chứng từ vào Tủ & Ngăn")
    df_locs = load_locations()
    
    if df_locs.empty:
        st.error("⚠️ Chưa có Tủ và Ngăn nào. Vui lòng sang tab **'Quản lý Tủ & Ngăn'** để tạo trước.")
    else:
        with st.form("form_add_doc", clear_on_submit=True):
            c1, c2 = st.columns(2)
            with c1:
                doc_name = st.text_input("Tên chứng từ (*):", placeholder="Ví dụ: Hóa đơn GTGT số 0012345 - Công ty ABC")
                doc_code = st.text_input("Số hiệu / Mã chứng từ:", placeholder="Ví dụ: HD-0012345")
            with c2:
                doc_date = st.date_input("Ngày chứng từ (*):", value=date.today())
                location_options = dict(zip(df_locs["full_location"], df_locs["drawer_id"]))
                selected_loc = st.selectbox("Chọn vị trí lưu trữ (Tủ ➔ Ngăn) (*):", list(location_options.keys()))
            
            note = st.text_area("Ghi chú thêm (tập hồ sơ, màu bìa, tình trạng...):", height=80)
            submitted = st.form_submit_button("💾 Lưu chứng từ", type="primary")
            
            if submitted:
                if not doc_name.strip():
                    st.error("Vui lòng nhập Tên chứng từ!")
                else:
                    conn = get_connection()
                    conn.execute(
                        """
                        INSERT INTO documents (doc_code, doc_name, doc_date, drawer_id, note, created_at)
                        VALUES (?, ?, ?, ?, ?, ?)
                        """,
                        (
                            doc_code.strip(),
                            doc_name.strip(),
                            doc_date.strftime("%Y-%m-%d"),
                            int(location_options[selected_loc]),
                            note.strip(),
                            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        )
                    )
                    conn.commit()
                    conn.close()
                    st.success(f"✅ Đã lưu **{doc_name}** vào **{selected_loc}**!")

# ==========================================
# TAB 3: QUẢN LÝ TỦ & NGĂN
# ==========================================
with tab_manage:
    col_cab, col_drawer = st.columns(2)
    
    # Cột 1: Tạo Tủ mới
    with col_cab:
        st.subheader("1. Thêm Tủ mới")
        with st.form("form_add_cabinet", clear_on_submit=True):
            cab_name = st.text_input("Tên Tủ (*):", placeholder="Ví dụ: Tủ C, Tủ Kế Toán 01...")
            cab_desc = st.text_input("Mô tả vị trí/nội dung tủ:", placeholder="Ví dụ: Đặt tại phòng hành chính")
            if st.form_submit_button("➕ Tạo Tủ"):
                if cab_name.strip():
                    try:
                        conn = get_connection()
                        conn.execute("INSERT INTO cabinets (name, description) VALUES (?, ?)", (cab_name.strip(), cab_desc.strip()))
                        conn.commit()
                        conn.close()
                        st.success(f"Đã tạo {cab_name}!")
                        st.rerun()
                    except sqlite3.IntegrityError:
                        st.error("Tên tủ này đã tồn tại!")
                else:
                    st.error("Vui lòng nhập tên tủ.")

    # Cột 2: Tạo Ngăn mới trong Tủ
    with col_drawer:
        st.subheader("2. Thêm Ngăn vào Tủ")
        conn = get_connection()
        cabs_df = pd.read_sql_query("SELECT id, name FROM cabinets ORDER BY name", conn)
        conn.close()
        
        if cabs_df.empty:
            st.info("Hãy tạo ít nhất 1 Tủ ở cột bên trái trước.")
        else:
            with st.form("form_add_drawer", clear_on_submit=True):
                cab_dict = dict(zip(cabs_df["name"], cabs_df["id"]))
                target_cab = st.selectbox("Chọn Tủ:", list(cab_dict.keys()))
                drawer_name = st.text_input("Tên Ngăn (*):", placeholder="Ví dụ: Ngăn 1, Ngăn 2, Hộc trên...")
                drawer_desc = st.text_input("Mô tả ngăn:", placeholder="Ví dụ: Lưu phiếu thu chi")
                if st.form_submit_button("➕ Thêm Ngăn"):
                    if drawer_name.strip():
                        try:
                            conn = get_connection()
                            conn.execute(
                                "INSERT INTO drawers (cabinet_id, name, description) VALUES (?, ?, ?)",
                                (int(cab_dict[target_cab]), drawer_name.strip(), drawer_desc.strip())
                            )
                            conn.commit()
                            conn.close()
                            st.success(f"Đã thêm {drawer_name} vào {target_cab}!")
                            st.rerun()
                        except sqlite3.IntegrityError:
                            st.error("Ngăn này đã tồn tại trong tủ được chọn!")
                    else:
                        st.error("Vui lòng nhập tên ngăn.")

    st.divider()
    st.subheader("📋 Sơ đồ Tủ & Ngăn hiện có")
    df_locs = load_locations()
    df_docs = load_documents()
    
    if not df_locs.empty:
        # Đếm số chứng từ trong từng ngăn
        doc_counts = df_docs.groupby("drawer_id").size().reset_index(name="Số chứng từ đang lưu")
        summary_df = pd.merge(df_locs, doc_counts, on="drawer_id", how="left")
        summary_df["Số chứng từ đang lưu"] = summary_df["Số chứng từ đang lưu"].fillna(0).astype(int)
        
        st.dataframe(
            summary_df[["cabinet_name", "drawer_name", "drawer_desc", "Số chứng từ đang lưu"]].rename(columns={
                "cabinet_name": "Tên Tủ",
                "drawer_name": "Tên Ngăn",
                "drawer_desc": "Mô tả ngăn"
            }),
            use_container_width=True,
            hide_index=True
        )

# ==========================================
# TAB 4: SAO LƯU & KHÔI PHỤC DỮ LIỆU EXCEL
# ==========================================
with tab_backup:
    st.subheader("Xuất dữ liệu ra Excel để lưu trữ an toàn")
    st.info("💡 **Lưu ý khi chạy trên Streamlit Cloud:** Hệ thống đám mây miễn phí có thể reset file cục bộ khi ứng dụng ngủ đông hoặc cập nhật code. Bạn nên tải file Excel sao lưu về máy sau mỗi lần nhập liệu nhiều.")
    
    # Xuất Excel
    df_export = load_documents().drop(columns=["ID", "drawer_id"])
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_export.to_excel(writer, index=False, sheet_name="DanhSachChungTu")
    
    st.download_button(
        label="📥 Tải xuống toàn bộ danh sách (.xlsx)",
        data=buffer.getvalue(),
        file_name=f"Sao_luu_chung_tu_{date.today().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )
    
    st.divider()
    st.subheader("Nhập hàng loạt từ file Excel")
    st.markdown("File Excel tải lên cần có các cột: `Ngày chứng từ` (YYYY-MM-DD), `Số hiệu`, `Tên chứng từ`, `Tủ`, `Ngăn`, `Ghi chú`. Hệ thống sẽ tự động tạo Tủ/Ngăn nếu chưa có.")
    
    uploaded_file = st.file_uploader("Chọn file Excel (.xlsx)", type=["xlsx"])
    if uploaded_file is not None:
        if st.button("🚀 Tiến hành nhập dữ liệu từ Excel"):
            try:
                df_in = pd.read_excel(uploaded_file)
                required_cols = {"Ngày chứng từ", "Tên chứng từ", "Tủ", "Ngăn"}
                if not required_cols.issubset(set(df_in.columns)):
                    st.error(f"File Excel thiếu cột bắt buộc: {required_cols - set(df_in.columns)}")
                else:
                    conn = get_connection()
                    cur = conn.cursor()
                    count = 0
                    for _, row in df_in.iterrows():
                        cab = str(row["Tủ"]).strip()
                        drw = str(row["Ngăn"]).strip()
                        d_name = str(row["Tên chứng từ"]).strip()
                        d_date = str(row["Ngày chứng từ"])[:10]
                        d_code = str(row.get("Số hiệu", "")).strip() if pd.notna(row.get("Số hiệu")) else ""
                        d_note = str(row.get("Ghi chú", "")).strip() if pd.notna(row.get("Ghi chú")) else ""
                        
                        # Tự động tạo tủ nếu chưa có
                        cur.execute("INSERT OR IGNORE INTO cabinets (name) VALUES (?)", (cab,))
                        cur.execute("SELECT id FROM cabinets WHERE name = ?", (cab,))
                        cab_id = cur.fetchone()[0]
                        
                        # Tự động tạo ngăn nếu chưa có
                        cur.execute("INSERT OR IGNORE INTO drawers (cabinet_id, name) VALUES (?, ?)", (cab_id, drw))
                        cur.execute("SELECT id FROM drawers WHERE cabinet_id = ? AND name = ?", (cab_id, drw))
                        drw_id = cur.fetchone()[0]
                        
                        cur.execute(
                            "INSERT INTO documents (doc_code, doc_name, doc_date, drawer_id, note, created_at) VALUES (?, ?, ?, ?, ?, ?)",
                            (d_code, d_name, d_date, drw_id, d_note, datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
                        )
                        count += 1
                    conn.commit()
                    conn.close()
                    st.success(f"🎉 Đã nhập thành công {count} chứng từ từ Excel!")
            except Exception as e:
                st.error(f"Lỗi khi đọc file: {e}")