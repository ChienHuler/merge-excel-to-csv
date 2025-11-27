import pandas as pd
import datetime
import os
import glob

# Tự tìm file .xlsx mới nhất
excel_files = glob.glob("*.xlsx")
if not excel_files:
    raise FileNotFoundError("Không tìm thấy file Excel nào trong thư mục hiện tại!")
file_path = max(excel_files, key=os.path.getctime)
print(f" Đang xử lý file: {file_path}")

# Địa chỉ file Excel
#file_path = "O:\Project\TachCSV\Q&A_Collection_v1.1.xlsx" 

# sheet cần tách
target_sheets = ["BNRHM", "BS NỘI TIẾT", "BN ĐTĐ", "BS RHM"]

# Tạo thư mục lưu kết quả
output_folder = "output_csv"
os.makedirs(output_folder, exist_ok=True)

# ==== Xử lý ====
timestamp = datetime.datetime.now().strftime("%Y%m%d")  

excel_file = pd.ExcelFile(file_path)

for sheet_name in target_sheets:
    if sheet_name in excel_file.sheet_names:
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        df.dropna(how='all', inplace=True)
        df.dropna(axis=1, how='all', inplace=True)

        safe_name = sheet_name.replace(" ", "_").replace(".", "")
        output_file = os.path.join(output_folder, f"{safe_name}_{timestamp}.csv")

        df.to_csv(output_file, index=False, encoding='utf-8-sig')
        print(f"✅ Đã xuất: {output_file}")
    else:
        print(f"⚠️ Không tìm thấy sheet: {sheet_name}")

print("\n Hoàn tất tách dữ liệu từ Excel thành CSV.")
