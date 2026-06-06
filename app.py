import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, timedelta
import os


# Cấu hình trang
st.set_page_config(
    page_title="Dashboard Báo cáo Phòng Ban",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- CSS LIGHT THEME MỚI MẺ, DỄ NHÌN ---
st.markdown("""
<style>
    /* Tổng quan nền sáng */
    .stApp {
        background: #f8fafc;
        color: #1e293b;
    }
    
    /* Ẩn main menu và footer */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {background-color: transparent !important;}

    /* Styling cho thẻ Card trắng */
    .glass-card {
        background: #ffffff;
        border: 1px solid rgba(0, 0, 0, 0.05);
        border-radius: 16px;
        padding: 24px;
        box-shadow: 0 4px 20px 0 rgba(0, 0, 0, 0.05);
        margin-bottom: 20px;
        transition: transform 0.3s ease, box-shadow 0.3s ease;
    }
    
    .glass-card:hover {
        transform: translateY(-5px);
        box-shadow: 0 8px 30px 0 rgba(0, 0, 0, 0.1);
        border: 1px solid rgba(0, 0, 0, 0.1);
    }

    /* Tiêu đề thẻ */
    .card-title {
        font-size: 1.1rem;
        color: #64748b;
        font-weight: 600;
        margin-bottom: 8px;
        text-transform: uppercase;
        letter-spacing: 1px;
    }

    /* Giá trị trong thẻ */
    .card-value {
        font-size: 2.2rem;
        font-weight: 700;
        background: linear-gradient(to right, #2563eb, #7c3aed);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin: 0;
    }
    
    .card-value-2 {
        background: linear-gradient(to right, #059669, #2563eb);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }

    /* Tiêu đề trang */
    .main-title {
        font-size: 2.8rem;
        font-weight: 800;
        color: #0f172a;
        margin-bottom: 5px;
        text-align: center;
    }
    
    .sub-title {
        text-align: center;
        color: #64748b;
        font-size: 1.2rem;
        margin-bottom: 30px;
    }
    
    /* Styling cho dataframe */
    [data-testid="stDataFrame"] {
        background: #ffffff;
        border-radius: 12px;
        padding: 10px;
        box-shadow: 0 2px 10px 0 rgba(0, 0, 0, 0.05);
    }
    
    /* Thu nhỏ các khoảng trắng thừa */
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }
    
    /* Căn giữa tiêu đề bảng HTML */
    .custom-table th {
        text-align: center !important;
    }
</style>
""", unsafe_allow_html=True)

# --- LOAD DATA ---
@st.cache_data
def load_khung_data(file_source):
    if not os.path.exists(file_source):
        return pd.DataFrame()
    try:
        df = pd.read_excel(file_source, sheet_name="HĐ Khung chuyển đổi TC")
        df.columns = df.columns.str.strip()
        df['Ngày ký HĐ'] = pd.to_datetime(df['Ngày ký HĐ'], errors='coerce')
        df = df.dropna(subset=['Ngày ký HĐ'])
        df['Doanh số đã chuyển đổi sang thi công'] = pd.to_numeric(df['Doanh số đã chuyển đổi sang thi công'], errors='coerce').fillna(0)
        return df
    except Exception as e:
        return pd.DataFrame()

@st.cache_data
def load_data(file_source):
    if not os.path.exists(file_source):
        return pd.DataFrame()
    try:
        df = pd.read_excel(file_source, sheet_name="Data Doanh số")
        
        # Tiền xử lý tên cột
        df.columns = df.columns.str.strip()
        
        # Điền các Phòng ban trống (nếu có)
        df['Phòng ban'] = df['Phòng ban'].fillna('Khác')
        
        # Chuyển đổi 'Ngày ký HĐ' sang datetime, xử lý lỗi nếu có
        df['Ngày ký HĐ'] = pd.to_datetime(df['Ngày ký HĐ'], errors='coerce')
        
        # Chỉ giữ lại các dòng có 'Ngày ký HĐ' hợp lệ và có Doanh số
        df = df.dropna(subset=['Ngày ký HĐ'])
        
        # Đảm bảo 'Doanh số trước VAT' là số
        df['Doanh số trước VAT'] = pd.to_numeric(df['Doanh số trước VAT'], errors='coerce').fillna(0)
        
        return df
    except Exception as e:
        st.error(f"Lỗi khi đọc dữ liệu doanh số: {e}")
        return pd.DataFrame()


@st.cache_data
def load_kpi_data(file_source):
    if not os.path.exists(file_source):
        return pd.DataFrame()
    try:
        xls = pd.ExcelFile(file_source)
        target_sheet = None
        
        # Thử tìm sheet chứa dữ liệu KPI theo thứ tự ưu tiên
        if "KPI Nhân sự" in xls.sheet_names:
            target_sheet = "KPI Nhân sự"
        elif "Sheet1" in xls.sheet_names:
            target_sheet = "Sheet1"
        else:
            # Tìm kiếm thông minh theo từ khóa
            for name in xls.sheet_names:
                name_upper = name.strip().upper()
                if "KPI" in name_upper or "NHÂN SỰ" in name_upper or "NHAN SU" in name_upper:
                    target_sheet = name
                    break
                    
        if target_sheet:
            df = pd.read_excel(file_source, sheet_name=target_sheet)
            # Chuẩn hóa tên cột
            df.columns = df.columns.str.strip()
            # Loại bỏ dòng không có BU hoặc dòng Tổng cộng của bảng
            df = df.dropna(subset=['BU'])
            df = df[df['BU'].astype(str).str.strip().str.upper() != 'TỔNG']
            
            # Chuẩn hóa các cột Tháng
            for col in df.columns:
                if "Tháng" in col:
                    df[col] = df[col].astype(str).str.replace('\xa0', '', regex=True).str.strip()
                    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0)
            return df
        else:
            return pd.DataFrame()
    except Exception as e:
        st.error(f"Lỗi khi đọc dữ liệu KPI: {e}")
        return pd.DataFrame()


# --- BỘ LỌC DỮ LIỆU TẠI MAIN TOP ---
st.markdown("<div class='main-title'>BÁO CÁO KẾT QUẢ KINH DOANH</div>", unsafe_allow_html=True)
st.markdown("<div class='sub-title'>PHÂN TÍCH HIỆU SUẤT THEO TỪNG PHÒNG BAN</div>", unsafe_allow_html=True)

# --- TẢI LÊN FILE EXCEL BÁO CÁO ---
DEFAULT_PATH = r"c:\Users\FF-PC06\OneDrive - Cong ty CP Flexfit -HNIM00441\Desktop\AI\Quản lý đơn hàng\FF Báo cáo doanh số 2026.xlsx"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PERSISTENT_PATH = os.path.join(BASE_DIR, "uploaded_sales_data.xlsx")

with st.expander("📁 TẢI LÊN FILE EXCEL BÁO CÁO CỦA BẠN", expanded=False):
    uploaded_file = st.file_uploader(
        "Kéo thả hoặc nhấn để tải lên file Excel báo cáo doanh số `.xlsx` của bạn (hệ thống sẽ tự động đọc sheet 'Data Doanh số'). File tải lên sẽ được lưu trữ cục bộ để duy trì dữ liệu khi làm mới trang (F5).",
        type=["xlsx"],
        key="sales_excel_uploader"
    )
    
    # Xử lý lưu file persistent khi upload
    if uploaded_file is not None:
        try:
            with open(PERSISTENT_PATH, "wb") as f:
                f.write(uploaded_file.getbuffer())
            st.cache_data.clear()  # Xóa cache để buộc load dữ liệu mới
            st.success("Tải lên và lưu file thành công!")
        except Exception as e:
            st.error(f"Lỗi khi lưu file: {e}")
            
    # Hiển thị trạng thái nguồn dữ liệu hiện tại và nút khôi phục
    if os.path.exists(PERSISTENT_PATH):
        st.markdown("<span style='color: #16a34a; font-weight: 500;'>🟢 Đang hiển thị dữ liệu từ file bạn đã tải lên.</span>", unsafe_allow_html=True)
        st.markdown("<div style='margin-bottom: 10px;'>Dữ liệu sẽ được lưu trữ cố định kể cả khi bạn F5 làm mới trang.</div>", unsafe_allow_html=True)
        if st.button("🔄 Khôi phục dữ liệu mặc định từ hệ thống"):
            try:
                os.remove(PERSISTENT_PATH)
                st.cache_data.clear()
                st.success("Đã khôi phục dữ liệu gốc thành công! Vui lòng chờ tải lại...")
                st.rerun()
            except Exception as e:
                st.error(f"Lỗi khi khôi phục: {e}")
    else:
        st.markdown("<span style='color: #2563eb; font-weight: 500;'>🔵 Đang hiển thị dữ liệu mặc định của hệ thống.</span>", unsafe_allow_html=True)

# Quyết định nguồn dữ liệu để load
data_source = PERSISTENT_PATH if os.path.exists(PERSISTENT_PATH) else DEFAULT_PATH
df_raw = load_data(data_source)
df_khung_raw = load_khung_data(data_source)

if df_raw.empty:
    st.warning("Không thể tải dữ liệu hoặc dữ liệu trống. Vui lòng kiểm tra lại file Excel của bạn.")
    st.stop()

st.markdown("<h4 style='color: #334155; font-size: 1rem; margin-bottom: 10px;'>⚙️ BỘ LỌC DỮ LIỆU</h4>", unsafe_allow_html=True)


# Lấy chế độ lọc hiện tại từ session state (mặc định ban đầu là "Theo Tuần / Tháng / Quý")
if 'filter_type_widget' not in st.session_state:
    st.session_state.filter_type_widget = "Theo Tuần / Tháng / Quý"
filter_type = st.session_state.filter_type_widget

df_filtered = df_raw.copy()
df_khung_filtered = df_khung_raw.copy()

if filter_type == "Theo Tuần / Tháng / Quý":
    # 5 cột đều nhau cho chế độ chọn Tuần/Tháng/Quý/Năm
    col_opt, col_f1, col_f2, col_f3, col_f4 = st.columns([1.5, 1.5, 1.5, 1.5, 1.5])
    with col_opt:
        st.selectbox("Chế độ lọc:", ["Theo Tuần / Tháng / Quý", "Khoảng thời gian"], key="filter_type_widget")
        
    years = sorted(df_raw['Ngày ký HĐ'].dt.year.unique().tolist())
    with col_f1:
        selected_year = st.selectbox("Năm", ["Tất cả"] + years)
    if selected_year != "Tất cả":
        df_filtered = df_filtered[df_filtered['Ngày ký HĐ'].dt.year == selected_year]
        if not df_khung_filtered.empty: df_khung_filtered = df_khung_filtered[df_khung_filtered['Ngày ký HĐ'].dt.year == selected_year]
        
    quarters = sorted(df_filtered['Ngày ký HĐ'].dt.quarter.unique().tolist())
    with col_f2:
        selected_quarter = st.selectbox("Quý", ["Tất cả"] + [f"Quý {q}" for q in quarters])
    if selected_quarter != "Tất cả":
        q_val = int(selected_quarter.split(" ")[1])
        df_filtered = df_filtered[df_filtered['Ngày ký HĐ'].dt.quarter == q_val]
        if not df_khung_filtered.empty: df_khung_filtered = df_khung_filtered[df_khung_filtered['Ngày ký HĐ'].dt.quarter == q_val]
        
    months = sorted(df_filtered['Ngày ký HĐ'].dt.month.unique().tolist())
    with col_f3:
        selected_month = st.selectbox("Tháng", ["Tất cả"] + [f"Tháng {m}" for m in months])
    if selected_month != "Tất cả":
        m_val = int(selected_month.split(" ")[1])
        df_filtered = df_filtered[df_filtered['Ngày ký HĐ'].dt.month == m_val]
        if not df_khung_filtered.empty: df_khung_filtered = df_khung_filtered[df_khung_filtered['Ngày ký HĐ'].dt.month == m_val]
        
    # Sử dụng trực tiếp cột 'Tuần' có trong file (W1, W2, W3...)
    if 'Tuần' in df_raw.columns:
        weeks = sorted([w for w in df_filtered['Tuần'].unique() if pd.notna(w)])
        with col_f4:
            selected_week = st.selectbox("Tuần", ["Tất cả"] + weeks)
        if selected_week != "Tất cả":
            df_filtered = df_filtered[df_filtered['Tuần'] == selected_week]
            if not df_khung_filtered.empty and 'Tuần' in df_khung_filtered.columns: df_khung_filtered = df_khung_filtered[df_khung_filtered['Tuần'] == selected_week]
    else:
        with col_f4:
            st.selectbox("Tuần", ["Tất cả"])

else:
    # Chỉ chia làm 3 cột rộng rãi: Chế độ lọc (20%), Từ ngày (40%), Đến ngày (40%) để hiển thị ngang hoàn hảo
    col_opt, col_start, col_end = st.columns([1.5, 3.0, 3.0])
    with col_opt:
        st.selectbox("Chế độ lọc:", ["Theo Tuần / Tháng / Quý", "Khoảng thời gian"], key="filter_type_widget")
        
    min_date = df_raw['Ngày ký HĐ'].min().date()
    max_date = df_raw['Ngày ký HĐ'].max().date()
    with col_start:
        start_date = st.date_input("Từ ngày", min_date, min_value=min_date, max_value=max_date)
    with col_end:
        end_date = st.date_input("Đến ngày", max_date, min_value=min_date, max_value=max_date)
    
    if start_date > end_date:
        st.error("Lỗi: 'Từ ngày' phải nhỏ hơn hoặc bằng 'Đến ngày'")
    else:
        mask = (df_filtered['Ngày ký HĐ'].dt.date >= start_date) & (df_filtered['Ngày ký HĐ'].dt.date <= end_date)
        df_filtered = df_filtered.loc[mask]
        if not df_khung_filtered.empty:
            mask_k = (df_khung_filtered['Ngày ký HĐ'].dt.date >= start_date) & (df_khung_filtered['Ngày ký HĐ'].dt.date <= end_date)
            df_khung_filtered = df_khung_filtered.loc[mask_k]

st.markdown("<hr style='margin-top: 10px; margin-bottom: 25px;'>", unsafe_allow_html=True)

# --- XỬ LÝ DỮ LIỆU SAU KHI LỌC ---
if df_filtered.empty:
    st.warning("Không có dữ liệu cho khoảng thời gian này.")
    st.stop()

# --- TẠO TABS GIAO DIỆN ---
tab1, tab2, tab3 = st.tabs(["📊 Báo cáo Tổng quan & Phòng ban", "👥 Báo cáo Nhân sự", "🔄 Báo cáo Chuyển đổi"])

with tab1:

    # Xác định danh sách các tháng được lọc để tính toán KPI
    covered_months = []
    if filter_type == "Theo Tuần / Tháng / Quý":
        if selected_month != "Tất cả":
            covered_months = [int(selected_month.split(" ")[1])]
        elif selected_quarter != "Tất cả":
            q_val = int(selected_quarter.split(" ")[1])
            covered_months = [3 * q_val - 2, 3 * q_val - 1, 3 * q_val]
        else:
            covered_months = list(range(1, 13))
    else:
        s_m = start_date.month
        e_m = end_date.month
        covered_months = list(range(s_m, e_m + 1))

    # Tải dữ liệu KPI nhân sự từ Excel
    df_kpi_raw = load_kpi_data(data_source)
    kpi_by_bu = {}

    show_kpi_tab1 = True
    if filter_type == "Theo Tuần / Tháng / Quý":
        try:
            if selected_week != "Tất cả":
                show_kpi_tab1 = False
        except NameError:
            pass

    if show_kpi_tab1 and not df_kpi_raw.empty and covered_months:
        kpi_cols = [f"Tháng {m}" for m in covered_months if f"Tháng {m}" in df_kpi_raw.columns]
        if kpi_cols:
            df_kpi_temp = df_kpi_raw.copy()
            df_kpi_temp['Total_KPI'] = df_kpi_temp[kpi_cols].sum(axis=1)
            df_kpi_temp['BU_clean'] = df_kpi_temp['BU'].astype(str).str.strip().str.upper()
            kpi_by_bu = df_kpi_temp.groupby('BU_clean')['Total_KPI'].sum().to_dict()

    # Trích xuất số lượng đơn hàng B2B và B2C
    if 'Loại đơn hàng' in df_filtered.columns:
        df_filtered['Loại đơn hàng_clean'] = df_filtered['Loại đơn hàng'].astype(str).str.strip().str.upper()
        df_filtered['Đơn B2B'] = (df_filtered['Loại đơn hàng_clean'] == 'B2B').astype(int)
        df_filtered['Đơn B2C'] = (df_filtered['Loại đơn hàng_clean'] == 'B2C').astype(int)
    else:
        df_filtered['Đơn B2B'] = 0
        df_filtered['Đơn B2C'] = 0

    # Tổng hợp theo Phòng ban
    df_summary = df_filtered.groupby('Phòng ban').agg(
        Doanh_so=('Doanh số trước VAT', 'sum'),
        So_don=('Mã HĐ', 'count'),
        So_don_B2B=('Đơn B2B', 'sum'),
        So_don_B2C=('Đơn B2C', 'sum')
    ).reset_index()

    # Bổ sung TẤT CẢ các phòng ban có trong file (để hiển thị dù doanh số = 0)
    all_bus = [bu for bu in df_raw['Phòng ban'].unique() if pd.notna(bu) and str(bu).strip() != '' and str(bu).strip().upper() != 'TỔNG']
    df_all_bus = pd.DataFrame({'Phòng ban': all_bus})
    df_summary = pd.merge(df_all_bus, df_summary, on='Phòng ban', how='left')
    df_summary.fillna({'Doanh_so': 0, 'So_don': 0, 'So_don_B2B': 0, 'So_don_B2C': 0}, inplace=True)

    if show_kpi_tab1:
        # Thêm cột KPI (VNĐ)
        def get_bu_kpi(row):
            pb = str(row['Phòng ban']).strip().upper()
            return kpi_by_bu.get(pb, 0.0)

        df_summary['KPI (VNĐ)'] = df_summary.apply(get_bu_kpi, axis=1)

        # Thêm cột Tỷ lệ hoàn thành (%)
        def get_completion_rate(row):
            kpi = row['KPI (VNĐ)']
            rev = row['Doanh_so']
            if kpi > 0:
                return (rev / kpi) * 100.0
            else:
                return float('nan')

        df_summary['Tỷ lệ hoàn thành (%)'] = df_summary.apply(get_completion_rate, axis=1)

    # Đổi tên cột cho đẹp
    df_summary.rename(columns={
        'Doanh_so': 'Doanh số trước VAT (VNĐ)', 
        'So_don': 'Số lượng đơn'
    }, inplace=True)

    # Sắp xếp lại thứ tự cột để trình bày khoa học
    if show_kpi_tab1:
        column_order = [
            'Phòng ban', 
            'KPI (VNĐ)', 
            'Số lượng đơn', 
            'Doanh số trước VAT (VNĐ)', 
            'Tỷ lệ hoàn thành (%)'
        ]
    else:
        column_order = [
            'Phòng ban', 
            'Số lượng đơn', 
            'Doanh số trước VAT (VNĐ)'
        ]
        
    df_summary = df_summary[column_order]

    # Sắp xếp theo doanh số giảm dần
    df_summary = df_summary.sort_values(by='Doanh số trước VAT (VNĐ)', ascending=False)

    # Tính tổng
    total_revenue = df_summary['Doanh số trước VAT (VNĐ)'].sum()
    total_orders = df_summary['Số lượng đơn'].sum()
    
    if show_kpi_tab1:
        total_kpi = df_summary['KPI (VNĐ)'].sum()
        total_completion_rate = (total_revenue / total_kpi * 100.0) if total_kpi > 0 else float('nan')
    else:
        total_kpi = 0
        total_completion_rate = 0

    # Hàm định dạng tiền tệ
    def format_currency(val):
        if val >= 1_000_000_000:
            # Giữ định dạng chấm thập phân cho viết tắt dạng Tỷ, ví dụ: 25.40 Tỷ
            return f"{val / 1_000_000_000:,.2f} Tỷ"
        elif val >= 1_000_000:
            return f"{val / 1_000_000:,.0f}".replace(',', '.') + " Tr"
        else:
            return f"{val:,.0f}".replace(',', '.')

    # --- MAIN UI ---
    # KPI Cards
    c1, c2 = st.columns(2)

    with c1:
        st.markdown(f"""
        <div class='glass-card'>
            <div class='card-title'>TỔNG DOANH SỐ TRƯỚC VAT</div>
            <div class='card-value'>{format_currency(total_revenue)}</div>
        </div>
        """, unsafe_allow_html=True)

    with c2:
        st.markdown(f"""
        <div class='glass-card'>
            <div class='card-title'>TỔNG SỐ LƯỢNG ĐƠN HÀNG</div>
            <div class='card-value card-value-2'>{f"{total_orders:,}".replace(',', '.')} Đơn</div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Chart & Table
    col_chart, col_table = st.columns([1.5, 1.2])

    with col_chart:
        st.markdown("<h3 style='color: #0f172a; font-weight: 600;'>Biểu đồ Doanh số theo Phòng ban</h3>", unsafe_allow_html=True)

        # Tính giới hạn trục x rộng hơn giá trị tối đa 35% để không bao giờ bị cắt nhãn số
        max_val = df_summary['Doanh số trước VAT (VNĐ)'].max() if not df_summary.empty else 1_000_000
        xaxis_limit = max_val * 1.35

        # Biểu đồ cột ngang nền sáng
        fig = px.bar(
            df_summary, 
            y='Phòng ban', 
            x='Doanh số trước VAT (VNĐ)',
            orientation='h',
            text='Doanh số trước VAT (VNĐ)',
            color='Doanh số trước VAT (VNĐ)',
            color_continuous_scale=px.colors.sequential.Teal
        )

        fig.update_traces(
            texttemplate='%{text:,.0f}', 
            textposition='outside',
            cliponaxis=False,
            marker_line_width=0,
            opacity=0.9
        )

        fig.update_layout(
            height=310,  # Cân đối chiều cao biểu đồ ngang bằng với bảng số liệu chi tiết
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(color='#334155'),
            margin=dict(l=0, r=80, t=25, b=0), # Lề phải rộng rãi để hiển thị nhãn số đầy đủ
            xaxis=dict(
                showgrid=True, 
                gridcolor='rgba(0,0,0,0.05)', 
                title='Doanh số (VNĐ)',
                range=[0, xaxis_limit]  # Giới hạn trục x tự động nới rộng
            ),
            yaxis=dict(title=''),
            coloraxis_showscale=False,
            yaxis_categoryorder='total ascending',
            separators=',.'  # Thay dấu , bằng dấu . phân cách hàng nghìn
        )

        st.plotly_chart(fig, use_container_width=True, config={'displayModeBar': False})

    with col_table:
        st.markdown("<h3 style='color: #0f172a; font-weight: 600;'>Bảng chi tiết số liệu</h3>", unsafe_allow_html=True)
        # Spacer dịch chuyển riêng bảng số liệu (widget) thấp xuống một chút để cân đối hoàn hảo với trục đồ thị
        st.markdown("<div style='height: 20px;'></div>", unsafe_allow_html=True)

        # Tạo dòng tổng cộng
        total_dict = {
            'Phòng ban': 'Tổng cộng',
            'Số lượng đơn': total_orders,
            'Doanh số trước VAT (VNĐ)': total_revenue
        }
        if show_kpi_tab1:
            total_dict['KPI (VNĐ)'] = total_kpi
            total_dict['Tỷ lệ hoàn thành (%)'] = total_completion_rate
            
        df_total = pd.DataFrame([total_dict])
        df_summary_with_total = pd.concat([df_summary, df_total], ignore_index=True)

        # Định dạng trực tiếp các cột thành chuỗi trước khi hiển thị để đồng bộ và tránh lỗi hiển thị None của Streamlit
        df_summary_with_total['Doanh số trước VAT (VNĐ)'] = df_summary_with_total['Doanh số trước VAT (VNĐ)'].apply(
            lambda x: f"{x:,.0f}".replace(',', '.') if pd.notna(x) else "-"
        )
        if show_kpi_tab1:
            df_summary_with_total['KPI (VNĐ)'] = df_summary_with_total['KPI (VNĐ)'].apply(
                lambda x: f"{x:,.0f}".replace(',', '.') if (pd.notna(x) and x > 0) else "-"
            )
            df_summary_with_total['Tỷ lệ hoàn thành (%)'] = df_summary_with_total['Tỷ lệ hoàn thành (%)'].apply(
                lambda x: f"{x:.1f}%" if (pd.notna(x) and not pd.isna(x)) else "-"
            )
            
        df_summary_with_total['Số lượng đơn'] = df_summary_with_total['Số lượng đơn'].apply(
            lambda x: f"{x:,.0f}".replace(',', '.') if pd.notna(x) else "0"
        )

        cols = list(df_summary_with_total.columns)

        # Render bảng bằng HTML thuần để đảm bảo căn chỉnh hoàn toàn chính xác
        header_cells = ""
        for col in cols:
            # Căn giữa tất cả tiêu đề cột theo yêu cầu của người dùng (sử dụng !important)
            header_cells += f"<th style='text-align:center !important; padding: 8px 10px; border-bottom: 2px solid #e2e8f0; font-size:0.8rem; color:#475569; font-weight:600; white-space:nowrap;'>{col}</th>"

        rows_html = ""
        total_rows = len(df_summary_with_total)
        for i, row in df_summary_with_total.iterrows():
            is_total = row['Phòng ban'] == 'Tổng cộng'
            row_style = "font-weight:700; background:#f8fafc; border-top: 2px solid #e2e8f0;" if is_total else ("background:#ffffff;" if i % 2 == 0 else "background:#f8fafc;")
            cells = ""
            for col in cols:
                # Căn giữa tất cả các ô dữ liệu theo yêu cầu của người dùng (sử dụng !important)
                cells += f"<td style='text-align:center !important; padding: 7px 10px; border-bottom:1px solid #e2e8f0; font-size:0.82rem; white-space:nowrap;'>{row[col]}</td>"
            rows_html += f"<tr style='{row_style}'>{cells}</tr>"

        html_table = f"""
        <div style='overflow-x:auto; border-radius:8px; border:1px solid #e2e8f0; margin-top:4px;'>
        <style>
            .custom-table th, .custom-table td {{
                text-align: center !important;
            }}
        </style>
        <table class='custom-table' style='width:100%; border-collapse:collapse; font-family:inherit;'>
            <thead><tr style='background:#f1f5f9;'>{header_cells}</tr></thead>
            <tbody>{rows_html}</tbody>
        </table>
        </div>
        """
        st.markdown(html_table, unsafe_allow_html=True)


    # --- PHẦN BÁO CÁO PHÂN TÍCH ĐƠN HÀNG B2B VÀ B2C ---
    st.markdown("<hr style='margin: 40px 0 30px 0; border-color: #e2e8f0;'>", unsafe_allow_html=True)
    st.markdown("<div class='main-title' style='font-size: 2rem; text-align: left; margin-bottom: 25px;'>📊 Báo cáo doanh số theo loại đơn hàng</div>", unsafe_allow_html=True)

    # Chuẩn hóa cột Loại đơn hàng
    df_order_type = df_filtered.copy()
    if 'Loại đơn hàng' in df_order_type.columns:
        df_order_type['Loại đơn hàng_clean'] = df_order_type['Loại đơn hàng'].astype(str).str.strip().str.upper()
        df_order_type['Loại đơn hàng_clean'] = df_order_type['Loại đơn hàng_clean'].apply(lambda x: x if x in ['B2B', 'B2C'] else 'Khác')
    else:
        df_order_type['Loại đơn hàng_clean'] = 'Không xác định'

    # 1. Tổng quan & Biểu đồ tròn
    col_pie, col_type_table = st.columns([1.5, 1.2])

    # Tính toán số liệu tổng quan B2B/B2C
    type_summary = df_order_type.groupby('Loại đơn hàng_clean').agg(
        Doanh_so=('Doanh số trước VAT', 'sum'),
        So_don=('Mã HĐ', 'count')
    ).reset_index()

    # Đảm bảo có cả B2B và B2C hiển thị
    all_types = pd.DataFrame({'Loại đơn hàng_clean': ['B2B', 'B2C']})
    type_summary = pd.merge(all_types, type_summary, on='Loại đơn hàng_clean', how='outer').fillna(0)
    type_summary = type_summary[type_summary['Loại đơn hàng_clean'].isin(['B2B', 'B2C', 'Khác'])]

    total_type_rev = type_summary['Doanh_so'].sum()
    total_type_orders = type_summary['So_don'].sum()

    type_summary['Tỷ trọng (%)'] = type_summary['Doanh_so'].apply(lambda x: (x / total_type_rev * 100) if total_type_rev > 0 else 0)

    with col_pie:
        st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px; text-align: center;'>Tỷ trọng doanh số theo loại đơn hàng</h4>", unsafe_allow_html=True)
        if total_type_rev > 0:
            fig_pie = px.pie(
                type_summary,
                names='Loại đơn hàng_clean',
                values='Doanh_so',
                color='Loại đơn hàng_clean',
                color_discrete_map={'B2B': '#2563eb', 'B2C': '#059669', 'Khác': '#64748b'},
                hole=0.4
            )
            fig_pie.update_traces(
                textinfo='percent+label',
                textposition='inside',
                hovertemplate="<b>%{label}</b><br>Doanh số: %{value:,.0f} VNĐ<br>Tỷ trọng: %{percent}<extra></extra>"
            )
            fig_pie.update_layout(
                height=280,
                margin=dict(l=10, r=10, t=10, b=10),
                showlegend=True,
                legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5)
            )
            st.plotly_chart(fig_pie, use_container_width=True, config={'displayModeBar': False})
        else:
            st.info("Không có dữ liệu doanh số để hiển thị biểu đồ tròn.")

    with col_type_table:
        st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px;'>Bảng tổng hợp Loại đơn hàng</h4>", unsafe_allow_html=True)

        # Định dạng hiển thị bảng
        type_table_display = type_summary.copy()
        type_table_display['Doanh số trước VAT (VNĐ)'] = type_table_display['Doanh_so'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
        type_table_display['Số lượng đơn'] = type_table_display['So_don'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
        type_table_display['Tỷ trọng (%)'] = type_table_display['Tỷ trọng (%)'].apply(lambda x: f"{x:.1f}%")
        type_table_display.rename(columns={'Loại đơn hàng_clean': 'Loại đơn hàng'}, inplace=True)

        # Dòng tổng cộng cho bảng loại đơn hàng
        type_total_row = pd.DataFrame([{
            'Loại đơn hàng': 'Tổng cộng',
            'Doanh số trước VAT (VNĐ)': f"{total_type_rev:,.0f}".replace(',', '.'),
            'Số lượng đơn': f"{total_type_orders:,.0f}".replace(',', '.'),
            'Tỷ trọng (%)': '100.0%'
        }])
        type_table_display = pd.concat([type_table_display[['Loại đơn hàng', 'Số lượng đơn', 'Doanh số trước VAT (VNĐ)', 'Tỷ trọng (%)']], type_total_row], ignore_index=True)

        # Render bảng HTML
        type_cols = list(type_table_display.columns)
        type_header = ""
        for col in type_cols:
            type_header += f"<th style='text-align:center !important; padding: 8px 10px; border-bottom: 2px solid #e2e8f0; font-size:0.8rem; color:#475569; font-weight:600; white-space:nowrap;'>{col}</th>"

        type_rows_html = ""
        for i, row in type_table_display.iterrows():
            is_total = row['Loại đơn hàng'] == 'Tổng cộng'
            row_style = "font-weight:700; background:#f8fafc; border-top: 2px solid #e2e8f0;" if is_total else ("background:#ffffff;" if i % 2 == 0 else "background:#f8fafc;")
            cells = ""
            for col in type_cols:
                cells += f"<td style='text-align:center !important; padding: 8px 10px; border-bottom:1px solid #e2e8f0; font-size:0.82rem; white-space:nowrap;'>{row[col]}</td>"
            type_rows_html += f"<tr style='{row_style}'>{cells}</tr>"

        html_type_table = f"""
        <div style='overflow-x:auto; border-radius:8px; border:1px solid #e2e8f0; margin-top:10px;'>
        <style>
            .custom-table th, .custom-table td {{
                text-align: center !important;
            }}
        </style>
        <table class='custom-table' style='width:100%; border-collapse:collapse; font-family:inherit;'>
            <thead><tr style='background:#f1f5f9;'>{type_header}</tr></thead>
            <tbody>{type_rows_html}</tbody>
        </table>
        </div>
        """
        st.markdown(html_type_table, unsafe_allow_html=True)

    # --- PHẦN BÁO CÁO PHÂN TÍCH THEO NGUỒN ĐƠN HÀNG ---
    st.markdown("<hr style='margin: 40px 0 30px 0; border-color: #e2e8f0;'>", unsafe_allow_html=True)
    st.markdown("<div class='main-title' style='font-size: 2rem; text-align: left; margin-bottom: 25px;'>📊 Báo cáo doanh số theo nguồn đơn hàng</div>", unsafe_allow_html=True)

    # Chuẩn hóa cột Nguồn đơn hàng
    df_source = df_filtered.copy()
    if 'Nguồn đơn hàng' in df_source.columns:
        df_source['Nguồn đơn hàng_clean'] = df_source['Nguồn đơn hàng'].astype(str).str.strip()
        df_source.loc[df_source['Nguồn đơn hàng_clean'].str.lower() == 'nan', 'Nguồn đơn hàng_clean'] = 'Không xác định'
        df_source.loc[df_source['Nguồn đơn hàng_clean'] == '', 'Nguồn đơn hàng_clean'] = 'Không xác định'

        # Gom nhóm MKT
        mkt_sources = ['facebook', 'zalo', 'hotline', 'website', 'walkin']
        df_source['Nhóm nguồn'] = df_source['Nguồn đơn hàng_clean'].apply(
            lambda x: 'Nguồn MKT' if str(x).lower() in mkt_sources else x
        )
    else:
        df_source['Nguồn đơn hàng_clean'] = 'Không xác định'
        df_source['Nhóm nguồn'] = 'Không xác định'

    col_pie_src, col_src_table = st.columns([1.5, 1.2])

    # 1. Tính toán số liệu TỔNG QUAN theo Nhóm Nguồn (dùng cho Biểu đồ & Bảng chính)
    group_summary = df_source.groupby('Nhóm nguồn').agg(
        Doanh_so=('Doanh số trước VAT', 'sum'),
        So_don=('Mã HĐ', 'count')
    ).reset_index()

    total_src_rev = group_summary['Doanh_so'].sum()
    total_src_orders = group_summary['So_don'].sum()

    group_summary['Tỷ trọng (%)'] = group_summary['Doanh_so'].apply(lambda x: (x / total_src_rev * 100) if total_src_rev > 0 else 0)

    with col_pie_src:
        st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px; text-align: center;'>Tỷ trọng Doanh số theo Nhóm Nguồn</h4>", unsafe_allow_html=True)
        if total_src_rev > 0:
            fig_pie_src = px.pie(
                group_summary,
                names='Nhóm nguồn',
                values='Doanh_so',
                hole=0.4
            )
            fig_pie_src.update_traces(
                textinfo='percent+label',
                textposition='inside',
                hovertemplate="<b>%{label}</b><br>Doanh số: %{value:,.0f} VNĐ<br>Tỷ trọng: %{percent}<extra></extra>"
            )
            fig_pie_src.update_layout(
                height=350,
                margin=dict(l=10, r=10, t=10, b=10),
                showlegend=False
            )
            st.plotly_chart(fig_pie_src, use_container_width=True, config={'displayModeBar': False})
        else:
            st.info("Không có dữ liệu doanh số để hiển thị biểu đồ.")

    with col_src_table:
        st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px;'>Bảng tổng hợp Nhóm Nguồn</h4>", unsafe_allow_html=True)

        # BẢNG CHÍNH: Hiển thị Nhóm Nguồn
        src_table_display = group_summary.copy()
        src_table_display = src_table_display.sort_values('Doanh_so', ascending=False)
        src_table_display['Doanh số trước VAT (VNĐ)'] = src_table_display['Doanh_so'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
        src_table_display['Số lượng đơn'] = src_table_display['So_don'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
        src_table_display['Tỷ trọng (%)'] = src_table_display['Tỷ trọng (%)'].apply(lambda x: f"{x:.1f}%")

        src_total_row = pd.DataFrame([{
            'Nhóm nguồn': 'Tổng cộng',
            'Doanh số trước VAT (VNĐ)': f"{total_src_rev:,.0f}".replace(',', '.'),
            'Số lượng đơn': f"{total_src_orders:,.0f}".replace(',', '.'),
            'Tỷ trọng (%)': '100.0%'
        }])
        src_table_display = pd.concat([src_table_display[['Nhóm nguồn', 'Số lượng đơn', 'Doanh số trước VAT (VNĐ)', 'Tỷ trọng (%)']], src_total_row], ignore_index=True)

        src_cols = list(src_table_display.columns)
        src_header = ""
        for col in src_cols:
            src_header += f"<th style='text-align:center !important; padding: 8px 10px; border-bottom: 2px solid #e2e8f0; font-size:0.8rem; color:#475569; font-weight:600; white-space:nowrap;'>{col}</th>"

        src_rows_html = ""
        for i, row in src_table_display.iterrows():
            is_total = row['Nhóm nguồn'] == 'Tổng cộng'
            row_style = "font-weight:700; background:#f8fafc; border-top: 2px solid #e2e8f0;" if is_total else ("background:#ffffff;" if i % 2 == 0 else "background:#f8fafc;")
            cells = ""
            for col in src_cols:
                cells += f"<td style='text-align:center !important; padding: 8px 10px; border-bottom:1px solid #e2e8f0; font-size:0.82rem; white-space:nowrap;'>{row[col]}</td>"
            src_rows_html += f"<tr style='{row_style}'>{cells}</tr>"

        html_src_table = f"""
        <div style='overflow-x:auto; border-radius:8px; border:1px solid #e2e8f0; margin-bottom: 15px;'>
        <style>
            .custom-table th, .custom-table td {{
                text-align: center !important;
            }}
        </style>
        <table class='custom-table' style='width:100%; border-collapse:collapse; font-family:inherit;'>
            <thead><tr style='background:#f1f5f9;'>{src_header}</tr></thead>
            <tbody>{src_rows_html}</tbody>
        </table>
        </div>
        """
        st.markdown(html_src_table, unsafe_allow_html=True)

        # 2. BẢNG PHỤ: Chi tiết trong Nguồn MKT (dùng st.expander)
        df_mkt = df_source[df_source['Nhóm nguồn'] == 'Nguồn MKT']
        if not df_mkt.empty:
            with st.expander("Xem chi tiết các kênh trong Nguồn MKT", expanded=False):
                mkt_summary = df_mkt.groupby('Nguồn đơn hàng_clean').agg(
                    Doanh_so=('Doanh số trước VAT', 'sum'),
                    So_don=('Mã HĐ', 'count')
                ).reset_index()

                mkt_rev = mkt_summary['Doanh_so'].sum()
                mkt_orders = mkt_summary['So_don'].sum()
                mkt_summary['Tỷ trọng trong MKT (%)'] = mkt_summary['Doanh_so'].apply(lambda x: (x / mkt_rev * 100) if mkt_rev > 0 else 0)

                mkt_table = mkt_summary.sort_values('Doanh_so', ascending=False).copy()
                mkt_table['Doanh số trước VAT (VNĐ)'] = mkt_table['Doanh_so'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
                mkt_table['Số lượng đơn'] = mkt_table['So_don'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
                mkt_table['Tỷ trọng (%)'] = mkt_table['Tỷ trọng trong MKT (%)'].apply(lambda x: f"{x:.1f}%")
                mkt_table.rename(columns={'Nguồn đơn hàng_clean': 'Kênh MKT'}, inplace=True)

                mkt_total_row = pd.DataFrame([{
                    'Kênh MKT': 'Tổng MKT',
                    'Doanh số trước VAT (VNĐ)': f"{mkt_rev:,.0f}".replace(',', '.'),
                    'Số lượng đơn': f"{mkt_orders:,.0f}".replace(',', '.'),
                    'Tỷ trọng (%)': '100.0%'
                }])
                mkt_table = pd.concat([mkt_table[['Kênh MKT', 'Số lượng đơn', 'Doanh số trước VAT (VNĐ)', 'Tỷ trọng (%)']], mkt_total_row], ignore_index=True)

                mkt_cols = list(mkt_table.columns)
                mkt_header = ""
                for col in mkt_cols:
                    mkt_header += f"<th style='text-align:center !important; padding: 6px 8px; border-bottom: 2px solid #e2e8f0; font-size:0.75rem; color:#475569; font-weight:600; white-space:nowrap;'>{col}</th>"

                mkt_rows_html = ""
                for i, row in mkt_table.iterrows():
                    is_total = row['Kênh MKT'] == 'Tổng MKT'
                    row_style = "font-weight:700; background:#f8fafc; border-top: 2px solid #e2e8f0;" if is_total else ("background:#ffffff;" if i % 2 == 0 else "background:#f8fafc;")
                    cells = ""
                    for col in mkt_cols:
                        cells += f"<td style='text-align:center !important; padding: 6px 8px; border-bottom:1px solid #e2e8f0; font-size:0.78rem; white-space:nowrap;'>{row[col]}</td>"
                    mkt_rows_html += f"<tr style='{row_style}'>{cells}</tr>"

                html_mkt_table = f"""
                <div style='overflow-x:auto; border-radius:6px; border:1px solid #e2e8f0; margin-bottom: 5px;'>
                <table class='custom-table' style='width:100%; border-collapse:collapse; font-family:inherit;'>
                    <thead><tr style='background:#f1f5f9;'>{mkt_header}</tr></thead>
                    <tbody>{mkt_rows_html}</tbody>
                </table>
                </div>
                """
                st.markdown(html_mkt_table, unsafe_allow_html=True)

    # --- PHẦN BÁO CÁO PHÂN TÍCH THEO LOẠI HỢP ĐỒNG ---
    st.markdown("<hr style='margin: 40px 0 30px 0; border-color: #e2e8f0;'>", unsafe_allow_html=True)
    st.markdown("<div class='main-title' style='font-size: 2rem; text-align: left; margin-bottom: 25px;'>📊 Báo cáo doanh số theo loại hợp đồng</div>", unsafe_allow_html=True)

    df_contract = df_filtered.copy()
    if 'Loại hợp đồng' in df_contract.columns:
        df_contract['Loại hợp đồng_clean'] = df_contract['Loại hợp đồng'].astype(str).str.strip()
        df_contract.loc[df_contract['Loại hợp đồng_clean'].str.lower() == 'nan', 'Loại hợp đồng_clean'] = 'Không xác định'
        df_contract.loc[df_contract['Loại hợp đồng_clean'] == '', 'Loại hợp đồng_clean'] = 'Không xác định'
    else:
        df_contract['Loại hợp đồng_clean'] = 'Không xác định'

    col_pie_contract, col_contract_table = st.columns([1.5, 1.2])

    contract_summary = df_contract.groupby('Loại hợp đồng_clean').agg(
        Doanh_so=('Doanh số trước VAT', 'sum'),
        So_don=('Mã HĐ', 'count')
    ).reset_index()

    total_contract_rev = contract_summary['Doanh_so'].sum()
    total_contract_orders = contract_summary['So_don'].sum()

    contract_summary['Tỷ trọng (%)'] = contract_summary['Doanh_so'].apply(lambda x: (x / total_contract_rev * 100) if total_contract_rev > 0 else 0)

    with col_pie_contract:
        st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px; text-align: center;'>Tỷ trọng Doanh số theo Loại hợp đồng</h4>", unsafe_allow_html=True)
        if total_contract_rev > 0:
            fig_pie_contract = px.pie(
                contract_summary,
                names='Loại hợp đồng_clean',
                values='Doanh_so',
                hole=0.4
            )
            fig_pie_contract.update_traces(
                textinfo='percent+label',
                textposition='inside',
                hovertemplate="<b>%{label}</b><br>Doanh số: %{value:,.0f} VNĐ<br>Tỷ trọng: %{percent}<extra></extra>"
            )
            fig_pie_contract.update_layout(
                height=350,
                margin=dict(l=10, r=10, t=10, b=10),
                showlegend=False
            )
            st.plotly_chart(fig_pie_contract, use_container_width=True, config={'displayModeBar': False})
        else:
            st.info("Không có dữ liệu doanh số để hiển thị biểu đồ tròn.")

    with col_contract_table:
        st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px;'>Bảng tổng hợp Loại hợp đồng</h4>", unsafe_allow_html=True)

        contract_table_display = contract_summary.copy()
        contract_table_display = contract_table_display.sort_values('Doanh_so', ascending=False)
        contract_table_display['Doanh số trước VAT (VNĐ)'] = contract_table_display['Doanh_so'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
        contract_table_display['Số lượng đơn'] = contract_table_display['So_don'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
        contract_table_display['Tỷ trọng (%)'] = contract_table_display['Tỷ trọng (%)'].apply(lambda x: f"{x:.1f}%")
        contract_table_display.rename(columns={'Loại hợp đồng_clean': 'Loại hợp đồng'}, inplace=True)

        contract_total_row = pd.DataFrame([{
            'Loại hợp đồng': 'Tổng cộng',
            'Doanh số trước VAT (VNĐ)': f"{total_contract_rev:,.0f}".replace(',', '.'),
            'Số lượng đơn': f"{total_contract_orders:,.0f}".replace(',', '.'),
            'Tỷ trọng (%)': '100.0%'
        }])
        contract_table_display = pd.concat([contract_table_display[['Loại hợp đồng', 'Số lượng đơn', 'Doanh số trước VAT (VNĐ)', 'Tỷ trọng (%)']], contract_total_row], ignore_index=True)

        contract_cols = list(contract_table_display.columns)
        contract_header = ""
        for col in contract_cols:
            contract_header += f"<th style='text-align:center !important; padding: 8px 10px; border-bottom: 2px solid #e2e8f0; font-size:0.8rem; color:#475569; font-weight:600; white-space:nowrap;'>{col}</th>"

        contract_rows_html = ""
        for i, row in contract_table_display.iterrows():
            is_total = row['Loại hợp đồng'] == 'Tổng cộng'
            row_style = "font-weight:700; background:#f8fafc; border-top: 2px solid #e2e8f0;" if is_total else ("background:#ffffff;" if i % 2 == 0 else "background:#f8fafc;")
            cells = ""
            for col in contract_cols:
                cells += f"<td style='text-align:center !important; padding: 8px 10px; border-bottom:1px solid #e2e8f0; font-size:0.82rem; white-space:nowrap;'>{row[col]}</td>"
            contract_rows_html += f"<tr style='{row_style}'>{cells}</tr>"

        html_contract_table = f"""
        <div style='overflow-x:auto; border-radius:8px; border:1px solid #e2e8f0; margin-top:10px;'>
        <style>
            .custom-table th, .custom-table td {{
                text-align: center !important;
            }}
        </style>
        <table class='custom-table' style='width:100%; border-collapse:collapse; font-family:inherit;'>
            <thead><tr style='background:#f1f5f9;'>{contract_header}</tr></thead>
            <tbody>{contract_rows_html}</tbody>
        </table>
        </div>
        """
        st.markdown(html_contract_table, unsafe_allow_html=True)

    # --- PHẦN BÁO CÁO GROSS PROFIT TẠM TÍNH ---
    st.markdown("<hr style='margin: 40px 0 30px 0; border-color: #e2e8f0;'>", unsafe_allow_html=True)
    st.markdown("<div class='main-title' style='font-size: 2rem; text-align: left; margin-bottom: 25px;'>📊 Báo cáo Gross Profit (Lợi nhuận gộp) của từng Phòng ban</div>", unsafe_allow_html=True)

    # Tính toán KPI tự động dựa trên thời gian đang lọc (sử dụng biến covered_months)
    kpi_target_per_bu = 0
    for m in covered_months:
        if m in [1, 2, 3]: kpi_target_per_bu += 600_000_000
        elif m in [4, 5, 6]: kpi_target_per_bu += 800_000_000
        elif m in [7, 8, 9]: kpi_target_per_bu += 900_000_000
        elif m in [10, 11, 12]: kpi_target_per_bu += 1_000_000_000

    # Lọc data 4 BU
    target_bus = ['BU HCM', 'BU 1', 'BU 2', 'BU 3']
    df_gp = df_filtered[df_filtered['Phòng ban'].isin(target_bus)].copy()

    gp_col = 'Gross Profit\n(Lợi nhuận gộp)'
    if gp_col in df_gp.columns:
        df_gp[gp_col] = pd.to_numeric(df_gp[gp_col], errors='coerce').fillna(0)
    else:
        df_gp[gp_col] = 0

    gp_summary = df_gp.groupby('Phòng ban').agg(
        Gross_Profit=(gp_col, 'sum'),
        So_don=('Mã HĐ', 'count')
    ).reset_index()

    all_bus_df = pd.DataFrame({'Phòng ban': target_bus})
    gp_summary = pd.merge(all_bus_df, gp_summary, on='Phòng ban', how='left').fillna(0)

    if show_kpi_tab1:
        gp_summary['KPI (VNĐ)'] = kpi_target_per_bu
        gp_summary['Tỷ lệ hoàn thành (%)'] = gp_summary.apply(lambda x: (x['Gross_Profit'] / x['KPI (VNĐ)'] * 100) if x['KPI (VNĐ)'] > 0 else 0, axis=1)

    col_gp_chart, col_gp_table = st.columns([1.5, 1.2])

    with col_gp_chart:
        if show_kpi_tab1:
            st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px;'>Biểu đồ Gross Profit vs KPI</h4>", unsafe_allow_html=True)
        else:
            st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px;'>Biểu đồ Gross Profit Tạm tính</h4>", unsafe_allow_html=True)
            
        fig_gp = go.Figure()

        # Cột KPI
        if show_kpi_tab1:
            fig_gp.add_trace(go.Bar(
                x=gp_summary['Phòng ban'],
                y=gp_summary['KPI (VNĐ)'],
                name='KPI',
                marker_color='#e2e8f0',
                hovertemplate="<b>%{x}</b><br>KPI: %{y:,.0f} VNĐ<extra></extra>"
            ))

        # Cột Gross Profit
        if show_kpi_tab1:
            text_gp = gp_summary['Tỷ lệ hoàn thành (%)'].apply(lambda x: f"{x:.1f}%")
            hover_gp = "<b>%{x}</b><br>Gross Profit Tạm tính: %{y:,.0f} VNĐ<br>Hoàn thành: %{text}<extra></extra>"
        else:
            text_gp = gp_summary['Gross_Profit'].apply(lambda x: f"{x / 1_000_000:,.0f} Tr" if x > 0 else "")
            hover_gp = "<b>%{x}</b><br>Gross Profit Tạm tính: %{y:,.0f} VNĐ<extra></extra>"

        fig_gp.add_trace(go.Bar(
            x=gp_summary['Phòng ban'],
            y=gp_summary['Gross_Profit'],
            name='Gross Profit Tạm tính',
            marker_color='#0ea5e9', # Xanh dương nhạt
            text=text_gp,
            textposition='outside',
            hovertemplate=hover_gp
        ))

        # Layout cho bar chart
        fig_gp.update_layout(
            barmode='group',
            height=320,
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(color='#334155'),
            margin=dict(l=0, r=0, t=10, b=0),
            yaxis=dict(showgrid=True, gridcolor='rgba(0,0,0,0.05)', title='VNĐ'),
            xaxis=dict(title=''),
            showlegend=show_kpi_tab1,
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1) if show_kpi_tab1 else None
        )
        st.plotly_chart(fig_gp, use_container_width=True, config={'displayModeBar': False})

    with col_gp_table:
        st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-bottom: 15px;'>Bảng chi tiết số liệu GP</h4>", unsafe_allow_html=True)

        gp_table_display = gp_summary.copy()
        gp_table_display = gp_table_display.sort_values('Gross_Profit', ascending=False)

        total_gp = gp_table_display['Gross_Profit'].sum()
        total_gp_orders = gp_table_display['So_don'].sum()
        
        if show_kpi_tab1:
            total_kpi_all_bus = gp_table_display['KPI (VNĐ)'].sum()
            total_gp_completion = (total_gp / total_kpi_all_bus * 100) if total_kpi_all_bus > 0 else 0

        gp_table_display['Gross_Profit'] = gp_table_display['Gross_Profit'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
        gp_table_display.rename(columns={'Gross_Profit': 'Gross Profit Tạm tính (VNĐ)'}, inplace=True)

        gp_total_dict = {
            'Phòng ban': 'Tổng cộng',
            'Gross Profit Tạm tính (VNĐ)': f"{total_gp:,.0f}".replace(',', '.')
        }
        
        if show_kpi_tab1:
            gp_table_display['KPI (VNĐ)'] = gp_table_display['KPI (VNĐ)'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
            gp_table_display['Tỷ lệ hoàn thành (%)'] = gp_table_display['Tỷ lệ hoàn thành (%)'].apply(lambda x: f"{x:.1f}%")
            
            gp_total_dict['KPI (VNĐ)'] = f"{total_kpi_all_bus:,.0f}".replace(',', '.')
            gp_total_dict['Tỷ lệ hoàn thành (%)'] = f"{total_gp_completion:.1f}%"
            
            display_cols = ['Phòng ban', 'KPI (VNĐ)', 'Gross Profit Tạm tính (VNĐ)', 'Tỷ lệ hoàn thành (%)']
        else:
            display_cols = ['Phòng ban', 'Gross Profit Tạm tính (VNĐ)']

        gp_total_row = pd.DataFrame([gp_total_dict])
        gp_table_display = pd.concat([gp_table_display[display_cols], gp_total_row], ignore_index=True)

        gp_cols = list(gp_table_display.columns)
        gp_header = "".join([f"<th style='text-align:center !important; padding: 8px 10px; border-bottom: 2px solid #e2e8f0; font-size:0.8rem; color:#475569; font-weight:600; white-space:nowrap;'>{col}</th>" for col in gp_cols])

        gp_rows_html = ""
        for i, row in gp_table_display.iterrows():
            is_total = row['Phòng ban'] == 'Tổng cộng'
            row_style = "font-weight:700; background:#f8fafc; border-top: 2px solid #e2e8f0;" if is_total else ("background:#ffffff;" if i % 2 == 0 else "background:#f8fafc;")
            cells = "".join([f"<td style='text-align:center !important; padding: 8px 10px; border-bottom:1px solid #e2e8f0; font-size:0.82rem; white-space:nowrap;'>{row[col]}</td>" for col in gp_cols])
            gp_rows_html += f"<tr style='{row_style}'>{cells}</tr>"

        html_gp_table = f"""
        <div style='overflow-x:auto; border-radius:8px; border:1px solid #e2e8f0; margin-top:20px;'>
        <style>
            .custom-table th, .custom-table td {{
                text-align: center !important;
            }}
        </style>
        <table class='custom-table' style='width:100%; border-collapse:collapse; font-family:inherit;'>
            <thead><tr style='background:#f1f5f9;'>{gp_header}</tr></thead>
            <tbody>{gp_rows_html}</tbody>
        </table>
        </div>
        """
        st.markdown(html_gp_table, unsafe_allow_html=True)

    st.markdown("<br><hr style='border-color: rgba(255,255,255,0.1);'><center style='color: #64748b; font-size: 0.9rem;'>Cập nhật tự động từ hệ thống báo cáo Flexfit</center>", unsafe_allow_html=True)


with tab2:
    st.markdown("<div class='main-title' style='font-size: 2rem; text-align: left; margin-bottom: 25px;'>👥 Báo cáo Doanh số theo Nhân sự</div>", unsafe_allow_html=True)
    
    if df_filtered.empty:
        st.warning("Không có dữ liệu trong khoảng thời gian này.")
    else:
        # 1. Process df_filtered for (A), (B), (C), (D), (E), (F)
        df_p = df_filtered.copy()
        df_p['Loại hợp đồng'] = df_p['Loại hợp đồng'].astype(str).str.strip().str.title()
        
        # Determine A, B, C, D
        df_p['A_ThietKe'] = (df_p['Loại hợp đồng'] == 'Thiết Kế').astype(int)
        df_p['B_ThiCong'] = (df_p['Loại hợp đồng'] == 'Thi Công').astype(int)
        df_p['C_Khung'] = (df_p['Loại hợp đồng'] == 'Hợp Đồng Khung').astype(int)
        df_p['D_Khac'] = (~df_p['Loại hợp đồng'].isin(['Thiết Kế', 'Thi Công', 'Hợp Đồng Khung', 'Nan'])).astype(int)
        # Note: we should ensure NaN doesn't count as 'Khác' if we don't want to. Actually let's just use the exact logic from Excel: I111 = COUNTIFS("<>Thi công", "<>Thiết kế", "<>Hợp đồng khung"). So any non-empty other type is D.
        # Let's refine D:
        df_p['D_Khac'] = ((~df_p['Loại hợp đồng'].isin(['Thiết Kế', 'Thi Công', 'Hợp Đồng Khung'])) & (df_p['Loại hợp đồng'] != 'Nan') & (df_p['Loại hợp đồng'] != '')).astype(int)
        
        # Determine E, F
        df_p['Doanh số trước VAT'] = pd.to_numeric(df_p['Doanh số trước VAT'], errors='coerce').fillna(0)
        df_p['Doanh số HĐ Khung'] = pd.to_numeric(df_p['Doanh số HĐ Khung'], errors='coerce').fillna(0)
        
        df_p['E_DoanhSoGhiNhan'] = df_p['Doanh số trước VAT']
        df_p['F_DoanhSoKyKhung'] = df_p['Doanh số HĐ Khung']
        
        # Group by BU and Nhân viên
        df_p['Phòng ban'] = df_p['Phòng ban'].fillna('Khác').astype(str).str.strip()
        df_p['Nhân viên kinh doanh'] = df_p['Nhân viên kinh doanh'].fillna('Khác').astype(str).str.strip()
        
        sum_main = df_p.groupby(['Phòng ban', 'Nhân viên kinh doanh']).agg(
            A=('A_ThietKe', 'sum'),
            B=('B_ThiCong', 'sum'),
            C=('C_Khung', 'sum'),
            D=('D_Khac', 'sum'),
            E=('E_DoanhSoGhiNhan', 'sum'),
            F=('F_DoanhSoKyKhung', 'sum')
        ).reset_index()
        
        # 2. Process df_khung_filtered for (G), (H)
        sum_tc = pd.DataFrame()
        if not df_khung_filtered.empty:
            df_k = df_khung_filtered.copy()
            df_k['Phòng ban'] = df_k['Phòng ban'].fillna('Khác').astype(str).str.strip()
            df_k['Nhân viên kinh doanh'] = df_k['Nhân viên kinh doanh'].fillna('Khác').astype(str).str.strip()
            df_k['Doanh số trước VAT'] = pd.to_numeric(df_k['Doanh số trước VAT'], errors='coerce').fillna(0)
            
            df_k['G_Count'] = 1
            # Lũy kế năm thì KHÔNG tính 2026. Lũy kế tháng/quý thì TÍNH 2026.
            is_yearly_view = False
            if filter_type == "Theo Tuần / Tháng / Quý":
                if selected_quarter == "Tất cả" and selected_month == "Tất cả" and selected_week == "Tất cả":
                    is_yearly_view = True
            else:
                # Nếu lọc theo khoảng thời gian cả năm
                if start_date.month == 1 and start_date.day == 1 and end_date.month == 12 and end_date.day == 31:
                    is_yearly_view = True
                    
            def calc_h(row):
                val = row['Doanh số trước VAT']
                nam_ky = pd.to_numeric(row.get('Năm ký HĐ Khung', 0), errors='coerce')
                if is_yearly_view:
                    return val if nam_ky == 2025 else 0
                else:
                    return val if nam_ky in [2025, 2026] else 0
            
            df_k['H_DoanhSo'] = df_k.apply(calc_h, axis=1)
            
            sum_tc = df_k.groupby(['Phòng ban', 'Nhân viên kinh doanh']).agg(
                G=('G_Count', 'sum'),
                H=('H_DoanhSo', 'sum')
            ).reset_index()
            
        # Merge
        if sum_tc.empty:
            df_final = sum_main.copy()
            df_final['G'] = 0
            df_final['H'] = 0
        else:
            df_final = pd.merge(sum_main, sum_tc, on=['Phòng ban', 'Nhân viên kinh doanh'], how='outer').fillna(0)
            
        # 3. Calculate I and K
        df_final['I'] = df_final['E'] + df_final['H']
        df_final['K'] = df_final['A'] + df_final['B'] + df_final['C'] + df_final['G']
        
        # --- LỌC NHÂN SỰ VÀ THÊM THÔNG TIN TỪ SHEET1 ---
        try:
            df_staff = pd.read_excel('uploaded_sales_data.xlsx', sheet_name='Sheet1')
            df_staff.columns = df_staff.columns.str.strip()
            df_staff = df_staff.dropna(subset=['Nhân sự'])
            df_staff = df_staff[df_staff['BU'].fillna('').astype(str).str.upper() != 'TỔNG']
            
            df_staff['Nhân viên kinh doanh'] = df_staff['Nhân sự'].astype(str).str.strip()
            df_staff['Phòng ban'] = df_staff['BU'].fillna('Khác').astype(str).str.strip()
            df_staff['Thời gian bắt đầu làm'] = pd.to_datetime(df_staff['Thời gian bắt đầu làm'], errors='coerce')
            df_staff['Thời gian bắt đầu nghỉ'] = pd.to_datetime(df_staff['Thời gian bắt đầu nghỉ'], errors='coerce')
            
            period_start, period_end = None, None
            if filter_type == "Theo Tuần / Tháng / Quý":
                y = int(selected_year) if selected_year != "Tất cả" else df_raw['Ngày ký HĐ'].dt.year.max()
                if selected_month != "Tất cả":
                    m = int(selected_month.split(" ")[1])
                    period_start = pd.Timestamp(year=y, month=m, day=1)
                    period_end = period_start + pd.offsets.MonthEnd(0)
                elif selected_quarter != "Tất cả":
                    q = int(selected_quarter.split(" ")[1])
                    period_start = pd.Timestamp(year=y, month=(q-1)*3+1, day=1)
                    period_end = period_start + pd.offsets.QuarterEnd(0)
                else:
                    period_start = pd.Timestamp(year=y, month=1, day=1)
                    period_end = pd.Timestamp(year=y, month=12, day=31)
            else:
                period_start = pd.Timestamp(start_date)
                period_end = pd.Timestamp(end_date)
                
            def is_active(row):
                s_start = row['Thời gian bắt đầu làm']
                s_end = row['Thời gian bắt đầu nghỉ']
                if pd.isna(s_start):
                    return True
                if s_start.date() > period_end.date():
                    return False
                if not pd.isna(s_end) and s_end.date() <= period_start.date():
                    return False
                return True
                
            df_staff['is_active'] = df_staff.apply(is_active, axis=1)
            
            # Trưởng phòng gánh KPI chỉ hiện khi có số
            managers = ['Hoàng Xuân Sơn', 'Phạm Thanh Việt']
            df_staff.loc[df_staff['Nhân viên kinh doanh'].isin(managers), 'is_active'] = False
            
            df_final['has_sales'] = True
            
            df_final = pd.merge(df_staff[['Phòng ban', 'Nhân viên kinh doanh', 'Trạng thái', 'Thời gian bắt đầu làm', 'Thời gian bắt đầu nghỉ', 'is_active']], df_final, on=['Phòng ban', 'Nhân viên kinh doanh'], how='outer')
            
            df_final['has_sales'] = df_final['has_sales'].fillna(False)
            df_final['is_active'] = df_final['is_active'].fillna(False)
            
            # Với trưởng phòng, nếu has_sales có thể vẫn toàn 0 do merge outer nhưng nếu có số thì thường I>0 hoặc K>0.
            # Ta dùng has_sales kết hợp I>0 hoặc K>0 để chắc chắn "có số". Nhưng dùng has_sales là đủ vì nếu có trong df_filtered là có số.
            # Tuy nhiên, an toàn nhất là df_final['has_sales'] và (df_final['I'] > 0 hay df_final['K'] > 0)
            df_final = df_final[df_final['is_active'] | df_final['has_sales']]
            
            df_final['Ngày bắt đầu làm'] = df_final['Thời gian bắt đầu làm'].dt.strftime('%d/%m/%Y').fillna('')
            df_final['Ngày bắt đầu nghỉ'] = df_final['Thời gian bắt đầu nghỉ'].dt.strftime('%d/%m/%Y').fillna('')
            df_final['Trạng thái'] = df_final['Trạng thái'].fillna('')
            
            df_final.fillna({col: 0 for col in ['A','B','C','D','E','F','G','H','I','K']}, inplace=True)
            
        except Exception as e:
            df_final['Trạng thái'] = ''
            df_final['Ngày bắt đầu làm'] = ''
            df_final['Ngày bắt đầu nghỉ'] = ''
            
        # Sort values
        df_final = df_final.sort_values(by=['Phòng ban', 'I'], ascending=[True, False])
        
        # Create HTML Table
        html_rows_old = ""
        stt = 1
        
        bus = df_final['Phòng ban'].unique()
        grand_totals = {col: 0 for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'K']}
        
        for bu in bus:
            df_bu = df_final[df_final['Phòng ban'] == bu]
            bu_totals = {col: df_bu[col].sum() for col in grand_totals.keys()}
            
            for col in grand_totals: grand_totals[col] += bu_totals[col]
            
            roman = {1:'I', 2:'II', 3:'III', 4:'IV', 5:'V', 6:'VI', 7:'VII', 8:'VIII', 9:'IX', 10:'X'}
            bu_roman = roman.get(stt, str(stt))
            
            # BU row
            html_rows_old += f"<tr style='background-color: #fef08a; font-weight: bold;'>"
            html_rows_old += f"<td style='text-align: center; border: 1px solid #cbd5e1; padding: 6px;'>{bu_roman}</td>"
            html_rows_old += f"<td style='border: 1px solid #cbd5e1; padding: 6px;'>{bu}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['A']:,.0f}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['B']:,.0f}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['C']:,.0f}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['D']:,.0f}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['E']:,.0f}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['G']:,.0f}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['H']:,.0f}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['I']:,.0f}</td>"
            html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{bu_totals['K']:,.0f}</td>"
            html_rows_old += "</tr>"
            
            # Staff rows
            staff_idx = 1
            for _, row in df_bu.iterrows():
                html_rows_old += f"<tr>"
                html_rows_old += f"<td style='text-align: center; border: 1px solid #cbd5e1; padding: 6px;'>{staff_idx}</td>"
                html_rows_old += f"<td style='border: 1px solid #cbd5e1; padding: 6px; padding-left: 20px;'>{row['Nhân viên kinh doanh']}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row['A']:,.0f}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row['B']:,.0f}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row['C']:,.0f}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row['D']:,.0f}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row['E']:,.0f}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row['G']:,.0f}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row['H']:,.0f}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px; font-weight: 500;'>{row['I']:,.0f}</td>"
                html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px; font-weight: 500;'>{row['K']:,.0f}</td>"
                html_rows_old += "</tr>"
                staff_idx += 1
                
            stt += 1
            
        # Grand Total
        html_rows_old += f"<tr style='background-color: #facc15; font-weight: bold;'>"
        html_rows_old += f"<td colspan='2' style='text-align: center; border: 1px solid #cbd5e1; padding: 8px;'>TỔNG CỘNG</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['A']:,.0f}</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['B']:,.0f}</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['C']:,.0f}</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['D']:,.0f}</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['E']:,.0f}</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['G']:,.0f}</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['H']:,.0f}</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['I']:,.0f}</td>"
        html_rows_old += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{grand_totals['K']:,.0f}</td>"
        html_rows_old += "</tr>"
        
        html_rows_old = html_rows_old.replace(',', '.')
        html_rows_old = html_rows_old.replace('>0<', '>-<')
        
        full_html_old = f"""
        <div style='overflow-x:auto; border-radius:8px; border: 1px solid #e2e8f0; margin-top:20px; margin-bottom: 50px;'>
        <table style='width:100%; border-collapse:collapse; font-family:inherit; min-width: 1200px; font-size: 0.85rem;'>
            <thead>
                <tr style='background:#f1f5f9; color:#334155; font-weight: 600;'>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; width: 40px;'>STT</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; min-width: 160px;'>Phòng ban/Nhân sự</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; width: 90px;'>SL HĐ<br>Thiết kế (A)</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; width: 90px;'>SL HĐ<br>Thi công (B)</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; width: 90px;'>SL HĐ<br>Khung (C)</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; width: 90px;'>SL HĐ<br>Khác (D)</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; min-width: 120px;'>Doanh số<br>ký mới (E)</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; width: 100px;'>SL đơn CĐ<br>từ Khung (G)</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; min-width: 120px;'>Doanh số CĐ<br>từ Khung (H)</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; min-width: 120px;'>Tổng Doanh số<br>(I) = (E)+(H)</th>
                    <th style='border: 1px solid #cbd5e1; padding: 10px; text-align:center; vertical-align: middle; width: 100px;'>Tổng SL đơn<br>(K)</th>
                </tr>
            </thead>
            <tbody>
                {html_rows_old}
            </tbody>
        </table>
        </div>
        """
        st.markdown(full_html_old, unsafe_allow_html=True)

        st.markdown("<h3 style='margin-top: 30px; font-size: 1.5rem;'>🏆 Bảng Xếp Hạng Nhân Sự</h3>", unsafe_allow_html=True)

        try:
            # --- BẢNG DANH SÁCH NHÂN SỰ PHẲNG ---
            is_month_filter = False
            col_kpi = None
            
            try:
                curr_selected_month = selected_month
            except NameError:
                curr_selected_month = "Tất cả"
                
            try:
                curr_df_staff = df_staff
                has_df_staff = True
            except NameError:
                has_df_staff = False
                
            try:
                curr_filter = filter_type
            except NameError:
                curr_filter = ""
            
            if curr_filter == "Theo Tuần / Tháng / Quý" and curr_selected_month != "Tất cả":
                m_val = int(curr_selected_month.split(" ")[1])
                col_kpi = f"Tháng {m_val}"
                
                if has_df_staff and col_kpi in curr_df_staff.columns:
                    is_month_filter = True
                    
            df_rank = df_final.groupby('Nhân viên kinh doanh', as_index=False)[['I', 'K']].sum()
            
            if is_month_filter:
                df_kpi = curr_df_staff[['Nhân viên kinh doanh', col_kpi]].drop_duplicates(subset=['Nhân viên kinh doanh'])
                df_kpi[col_kpi] = pd.to_numeric(df_kpi[col_kpi], errors='coerce').fillna(0)
                
                # Bổ sung những nhân sự có KPI > 0 nhưng không có trong df_rank (doanh số = 0)
                kpi_staff = df_kpi[df_kpi[col_kpi] > 0]['Nhân viên kinh doanh'].tolist()
                missing_staff = [s for s in kpi_staff if s not in df_rank['Nhân viên kinh doanh'].values]
                if missing_staff:
                    df_missing = pd.DataFrame({'Nhân viên kinh doanh': missing_staff, 'I': 0, 'K': 0})
                    df_rank = pd.concat([df_rank, df_missing], ignore_index=True)
                
                df_rank = pd.merge(df_rank, df_kpi, on='Nhân viên kinh doanh', how='left')
                df_rank[col_kpi] = df_rank[col_kpi].fillna(0)
                df_rank['Tỷ lệ hoàn thành'] = df_rank.apply(lambda r: (r['I'] / r[col_kpi] * 100) if r[col_kpi] > 0 else 0, axis=1)
                
            df_rank = df_rank.sort_values(by=['I', 'K'], ascending=[False, False])

            html_rows = ""
            staff_idx = 1
            
            total_don = df_rank['K'].sum()
            total_doanhso = df_rank['I'].sum()
            if is_month_filter:
                total_kpi = df_rank[col_kpi].sum()
                total_tyle = (total_doanhso / total_kpi * 100) if total_kpi > 0 else 0
            
            for _, row in df_rank.iterrows():
                html_rows += f"<tr>"
                html_rows += f"<td style='text-align: center; border: 1px solid #cbd5e1; padding: 6px;'>{staff_idx}</td>"
                html_rows += f"<td style='border: 1px solid #cbd5e1; padding: 6px; padding-left: 20px;'>{row['Nhân viên kinh doanh']}</td>"
                html_rows += f"<td style='text-align: center; border: 1px solid #cbd5e1; padding: 6px;'>{row['K']:,.0f}</td>"
                html_rows += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px; font-weight: 500;'>{row['I']:,.0f}</td>"
                if is_month_filter:
                    html_rows += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row[col_kpi]:,.0f}</td>"
                    html_rows += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 6px;'>{row['Tỷ lệ hoàn thành']:,.2f}%</td>"
                html_rows += "</tr>"
                staff_idx += 1
                
            html_rows += f"<tr style='background-color: #facc15; font-weight: bold;'>"
            html_rows += f"<td colspan='2' style='text-align: center; border: 1px solid #cbd5e1; padding: 8px;'>TỔNG CỘNG</td>"
            html_rows += f"<td style='text-align: center; border: 1px solid #cbd5e1; padding: 8px;'>{total_don:,.0f}</td>"
            html_rows += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{total_doanhso:,.0f}</td>"
            if is_month_filter:
                html_rows += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{total_kpi:,.0f}</td>"
                html_rows += f"<td style='text-align: right; border: 1px solid #cbd5e1; padding: 8px;'>{total_tyle:,.2f}%</td>"
            html_rows += "</tr>"
            
            html_rows = html_rows.replace(',', '.')
            html_rows = html_rows.replace('>0<', '>-<')
            html_rows = html_rows.replace('>0.00%<', '>-<')
            
            th_kpi = f"<th style='border: 1px solid #cbd5e1; padding: 8px; text-align:center; vertical-align: middle; min-width: 130px;'>KPI Tháng<br>(VNĐ)</th><th style='border: 1px solid #cbd5e1; padding: 8px; text-align:center; vertical-align: middle; width: 100px;'>% Hoàn thành</th>" if is_month_filter else ""
            
            full_html = f"""<div style='overflow-x:auto; border-radius:8px; border: 1px solid #e2e8f0; margin-bottom: 50px;'>
<table style='width:100%; border-collapse:collapse; font-family:inherit; min-width: 500px; font-size: 0.85rem;'>
    <thead>
        <tr style='background:#f1f5f9; color:#334155; font-weight: 600;'>
            <th style='border: 1px solid #cbd5e1; padding: 8px; text-align:center; vertical-align: middle; width: 50px;'>STT</th>
            <th style='border: 1px solid #cbd5e1; padding: 8px; text-align:center; vertical-align: middle; min-width: 150px;'>Nhân sự</th>
            <th style='border: 1px solid #cbd5e1; padding: 8px; text-align:center; vertical-align: middle; width: 100px;'>Số lượng đơn</th>
            <th style='border: 1px solid #cbd5e1; padding: 8px; text-align:center; vertical-align: middle; min-width: 130px;'>Doanh số</th>{th_kpi}
        </tr>
    </thead>
    <tbody>
        {html_rows}
    </tbody>
</table>
</div>"""
            
            col_tbl, col_cht = st.columns([6, 4])
            with col_tbl:
                st.markdown(full_html, unsafe_allow_html=True)
            
            with col_cht:
                import plotly.express as px
                if not df_rank.empty:
                    if is_month_filter:
                        df_chart = df_rank[(df_rank['I'] > 0) | (df_rank[col_kpi] > 0)].copy()
                    else:
                        df_chart = df_rank[df_rank['I'] > 0].copy()
                        
                    df_chart = df_chart.sort_values(by='I', ascending=True)
                    
                    fig = px.bar(
                        df_chart, 
                        x='I', 
                        y='Nhân viên kinh doanh', 
                        orientation='h',
                        title='Doanh số của Nhân sự',
                        labels={'I': 'Doanh số', 'Nhân viên kinh doanh': ''},
                        text_auto='.2s'
                    )
                    fig.update_traces(marker_color='#3b82f6')
                    chart_height = max(350, len(df_chart) * 25)
                        
                    fig.update_layout(
                        margin=dict(l=0, r=0, t=40, b=0),
                        xaxis_title="",
                        yaxis_title="",
                        height=chart_height,
                        showlegend=False,
                        bargap=0.4
                    )
                    fig.update_traces(textposition='outside')
                    st.plotly_chart(fig, use_container_width=True)
                else:
                    st.info("Không có dữ liệu để vẽ biểu đồ.")
            
        except Exception as e:
            import traceback
            st.error(f"Lỗi hiển thị bảng xếp hạng: {e}")
            st.code(traceback.format_exc())


with tab1:
    st.markdown("<div class='main-title' style='font-size: 2rem; text-align: left; margin-bottom: 25px;'>💰 Báo cáo Gross Margin theo BU</div>", unsafe_allow_html=True)

    df_gm = df_filtered.copy()
    df_gm['Giá mua (tạm tính)'] = pd.to_numeric(df_gm['Giá mua (tạm tính)'], errors='coerce').fillna(0)
    df_gm['Doanh số trước VAT'] = pd.to_numeric(df_gm['Doanh số trước VAT'], errors='coerce').fillna(0)
    df_gm['Phòng ban'] = df_gm['Phòng ban'].fillna('Khác')
    
    # Loại bỏ TMĐT vì không có dữ liệu
    df_gm = df_gm[~df_gm['Phòng ban'].str.upper().str.contains('TMĐT|TMDT', na=False)]
    
    # Chỉ tính toán biên lợi nhuận cho các đơn hàng có Giá mua (tạm tính) > 0
    df_gm = df_gm[df_gm['Giá mua (tạm tính)'] > 0]

    if not df_gm.empty:
        gm_summary = df_gm.groupby('Phòng ban').agg(
            Rev=('Doanh số trước VAT', 'sum'),
            Cost=('Giá mua (tạm tính)', 'sum')
        ).reset_index()

        gm_summary['Gross Margin'] = gm_summary.apply(
            lambda x: (x['Rev'] - x['Cost']) / x['Rev'] if x['Rev'] != 0 else 0, axis=1
        )
        
        # Sắp xếp theo Gross Margin từ cao đến thấp
        gm_summary = gm_summary.sort_values(by='Gross Margin', ascending=False)
        
        # Add Total Row
        total_rev = gm_summary['Rev'].sum()
        total_cost = gm_summary['Cost'].sum()
        total_gm = (total_rev - total_cost) / total_rev if total_rev != 0 else 0
        
        total_row = pd.DataFrame([{
            'Phòng ban': 'Tổng cộng',
            'Gross Margin': total_gm
        }])
        
        df_display = gm_summary[['Phòng ban', 'Gross Margin']].copy()
        df_display = pd.concat([df_display, total_row], ignore_index=True)
        
        df_display['Gross Margin'] = df_display['Gross Margin'].apply(lambda x: f"{x * 100:.2f}%")
        
        gm_cols = list(df_display.columns)
        gm_header = "".join([f"<th style='text-align:center !important; padding: 12px; border-bottom: 2px solid #e2e8f0; font-size:0.95rem; color:#475569; font-weight:700; white-space:nowrap;'>{col}</th>" for col in gm_cols])

        gm_rows_html = ""
        for i, row in df_display.iterrows():
            is_total = row['Phòng ban'] == 'Tổng cộng'
            row_style = "font-weight:700; background:#facc15;" if is_total else ("background:#ffffff;" if i % 2 == 0 else "background:#f8fafc;")
            cells = "".join([f"<td style='text-align:center !important; padding: 12px; border-bottom:1px solid #e2e8f0; font-size:0.95rem; white-space:nowrap;'>{row[col]}</td>" for col in gm_cols])
            gm_rows_html += f"<tr style='{row_style}'>{cells}</tr>"

        html_gm_table = f"""
        <div style='overflow-x:auto; border-radius:8px; border:1px solid #e2e8f0; margin-top:10px; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1), 0 2px 4px -1px rgba(0, 0, 0, 0.06); width: 50%;'>
        <table style='width:100%; border-collapse:collapse; font-family:inherit;'>
            <thead><tr style='background:#f1f5f9;'>{gm_header}</tr></thead>
            <tbody>{gm_rows_html}</tbody>
        </table>
        </div>
        """
        st.markdown(html_gm_table, unsafe_allow_html=True)
    else:
        st.info("Không có dữ liệu để tính Gross Margin trong khoảng thời gian đã chọn.")

with tab3:
    st.markdown("<div class='main-title' style='font-size: 2rem; text-align: left; margin-bottom: 25px;'>🔄 Báo cáo Chuyển đổi Thiết kế sang Thi công</div>", unsafe_allow_html=True)

    if df_filtered.empty:
        st.warning("Không có dữ liệu trong khoảng thời gian này.")
    else:
        df_conv = df_filtered.copy()
        
        # --- BỘ LỌC BU CHO BÁO CÁO CHUYỂN ĐỔI ---
        if 'Phòng ban' in df_conv.columns:
            bus = sorted([str(bu) for bu in df_conv['Phòng ban'].unique() if pd.notna(bu) and str(bu).strip() != ''])
            selected_bu_tab3 = st.selectbox("Lọc theo Phòng ban (BU):", ["Tất cả"] + bus, key="tab3_bu_filter")
            
            if selected_bu_tab3 != "Tất cả":
                df_conv = df_conv[df_conv['Phòng ban'].astype(str) == selected_bu_tab3]
                
        if 'Loại hợp đồng' in df_conv.columns:
            df_conv['Loại hợp đồng_clean'] = df_conv['Loại hợp đồng'].astype(str).str.strip().str.title()
            
            df_raw_conv = df_raw.copy()
            df_raw_conv['Loại hợp đồng_clean'] = df_raw_conv['Loại hợp đồng'].astype(str).str.strip().str.title()
            
            df_tk = df_conv[df_conv['Loại hợp đồng_clean'] == 'Thiết Kế']
            df_tc_all = df_raw_conv[df_raw_conv['Loại hợp đồng_clean'] == 'Thi Công']
            
            tk_codes = df_tk['Mã hợp đồng'].dropna().astype(str).str.strip().str.upper()
            tc_codes = df_tc_all['Mã hợp đồng'].dropna().astype(str).str.strip().str.upper()
            
            ma_hd_tk = set(tk_codes[~tk_codes.isin(['NAN', 'NONE', ''])])
            ma_hd_tc_all = set(tc_codes[~tc_codes.isin(['NAN', 'NONE', ''])])
            
            so_luong_tk = len(ma_hd_tk)
            ma_hd_chuyen_doi = ma_hd_tk.intersection(ma_hd_tc_all)
            so_luong_cd = len(ma_hd_chuyen_doi)
            
            ty_le_cd = (so_luong_cd / so_luong_tk * 100) if so_luong_tk > 0 else 0
            
            c1, c2, c3 = st.columns(3)
            with c1:
                st.markdown(f"""
                <div class='glass-card'>
                    <div class='card-title'>SỐ HỢP ĐỒNG THIẾT KẾ</div>
                    <div class='card-value'>{so_luong_tk}</div>
                </div>
                """, unsafe_allow_html=True)

            with c2:
                st.markdown(f"""
                <div class='glass-card'>
                    <div class='card-title'>SỐ HĐ CHUYỂN ĐỔI THI CÔNG</div>
                    <div class='card-value card-value-2'>{so_luong_cd}</div>
                </div>
                """, unsafe_allow_html=True)
                
            with c3:
                st.markdown(f"""
                <div class='glass-card'>
                    <div class='card-title'>TỶ LỆ CHUYỂN ĐỔI</div>
                    <div class='card-value' style='background: linear-gradient(to right, #e11d48, #f97316); -webkit-background-clip: text; -webkit-text-fill-color: transparent;'>{ty_le_cd:.2f}%</div>
                </div>
                """, unsafe_allow_html=True)

            if so_luong_cd > 0:
                st.markdown("<h4 style='color: #0f172a; font-weight: 600; margin-top: 20px; margin-bottom: 15px;'>Danh sách hợp đồng thiết kế đã chuyển đổi sang thi công</h4>", unsafe_allow_html=True)
                df_cd_detail = df_tk.copy()
                df_cd_detail['Mã hợp đồng Upper'] = df_cd_detail['Mã hợp đồng'].astype(str).str.strip().str.upper()
                df_cd_detail = df_cd_detail[df_cd_detail['Mã hợp đồng Upper'].isin(ma_hd_chuyen_doi)]
                df_cd_detail = df_cd_detail.drop_duplicates(subset=['Mã hợp đồng Upper'])
                
                cols_to_show = ['Mã hợp đồng', 'Mã HĐ', 'Ngày ký HĐ', 'Tên khách hàng', 'Phòng ban', 'Nhân viên kinh doanh', 'Doanh số trước VAT']
                cols_exist = [c for c in cols_to_show if c in df_cd_detail.columns]
                
                df_display_cd = df_cd_detail[cols_exist].copy()
                if 'Ngày ký HĐ' in df_display_cd.columns:
                    df_display_cd['Ngày ký HĐ'] = df_display_cd['Ngày ký HĐ'].dt.strftime('%d/%m/%Y')
                if 'Doanh số trước VAT' in df_display_cd.columns:
                    df_display_cd['Doanh số trước VAT'] = df_display_cd['Doanh số trước VAT'].apply(lambda x: f"{x:,.0f}".replace(',', '.'))
                    
                st.dataframe(df_display_cd, use_container_width=True, hide_index=True)
        else:
            st.warning("Dữ liệu không có cột 'Loại hợp đồng' để tính toán chuyển đổi.")
