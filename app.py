import streamlit as st
import pdfplumber
import pandas as pd

st.set_page_config(page_title="App Trích Xuất Hóa Đơn", layout="centered")
st.title("📄 Ứng dụng trích xuất Hóa Đơn sang Excel")

uploaded_file = st.file_uploader("Tải file PDF hóa đơn của bạn lên đây", type="pdf")

if uploaded_file is not None:
    st.info("Đang xử lý file...")
    
    with pdfplumber.open(uploaded_file) as pdf:
        first_page = pdf.pages[0]
        
        # 1. Lấy TẤT CẢ các bảng có trên trang
        tables = first_page.extract_tables()
        
        if tables:
            # Lọc ra các bảng có thực sự chứa dữ liệu (nhiều hơn 1 dòng)
            valid_tables = [t for t in tables if t and len(t) > 1]
            
            if valid_tables:
                # 2. Chọn bảng chính (thường là bảng có nhiều cột nhất)
                main_table = max(valid_tables, key=lambda t: len(t[0]))
                
                # 3. Sửa lỗi trùng tên cột (None) khiến App bị đỏ màn hình
                raw_columns = main_table[0]
                clean_columns =[]
                for i, col in enumerate(raw_columns):
                    # Nếu tên cột trống hoặc None, đặt tên tạm cho nó
                    if not col or str(col).strip() == "" or col is None:
                        col_name = f"Cột_trống_{i+1}"
                    else:
                        col_name = str(col).replace("\n", " ").strip()
                    
                    # Nếu tên cột bị trùng, thêm số vào đuôi
                    if col_name in clean_columns:
                        col_name = f"{col_name}_{i+1}"
                        
                    clean_columns.append(col_name)
                
                # 4. Tạo bảng dữ liệu Pandas
                df = pd.DataFrame(main_table[1:], columns=clean_columns)
                df.dropna(how='all', inplace=True) # Xóa các dòng trống hoàn toàn
                
                st.success("✅ Đã xử lý xong dữ liệu! Nút tải xuống ở bên dưới 👇")
                
                # Hiển thị bảng lên Web
                st.dataframe(df) 
                
                # 5. Xuất ra file Excel và tạo nút Tải về
                excel_path = "hoadon_output.xlsx"
                df.to_excel(excel_path, index=False)
                
                with open(excel_path, "rb") as file:
                    st.download_button(
                        label="⬇️ BẤM VÀO ĐÂY ĐỂ TẢI FILE EXCEL",
                        data=file,
                        file_name="HoaDon_DaXuLy.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
            else:
                st.error("❌ Không tìm thấy bảng hàng hóa hợp lệ!")
        else:
            st.error("❌ Không tìm thấy bất kỳ bảng nào trong file PDF này.")