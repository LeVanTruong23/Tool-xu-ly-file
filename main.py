from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
import pandas as pd
import os
import openpyxl
from copy import copy  # Thêm thư viện copy để xử lý sao chép style an toàn
from werkzeug.utils import secure_filename
from datetime import datetime

app = Flask(__name__)
CORS(app)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


def clean_dataframe(df):
    df.columns = df.columns.astype(str).str.strip()
    for col in df.columns:
        if df[col].dtype == 'float64' or df[col].dtype == 'int64':
            df[col] = df[col].fillna('').astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
        else:
            df[col] = df[col].fillna('').astype(str).str.strip()
        df[col] = df[col].str.replace('\n', '').str.replace('\r', '')
    return df


def find_header_index(file_path, target_keyword):
    df_raw = pd.read_excel(file_path, header=None, dtype=str)
    match_keyword = str(target_keyword).lower().strip().replace(" ", "")

    for i in range(min(len(df_raw), 30)):
        row_values = df_raw.iloc[i].dropna().astype(str).str.lower().str.strip().str.replace(" ", "").tolist()
        for cell_val in row_values:
            if match_keyword in cell_val:
                return i
    return 0


@app.route('/merge', methods=['POST'])
def merge_excel():
    try:
        file1 = request.files.get('file1')
        file2 = request.files.get('file2')

        if not file1 or not file2:
            return jsonify({"error": "Thiếu file dữ liệu đầu vào"}), 400

        file1_key = request.form.get('file1_key', '').strip()
        file2_key = request.form.get('file2_key', '').strip()
        target_column = request.form.get('target_column', '').strip()

        if not file1_key or not file2_key or not target_column:
            return jsonify({"error": "Thiếu cấu hình các cột đối chiếu dữ liệu"}), 400

        file1_path = os.path.join(UPLOAD_FOLDER, secure_filename(file1.filename))
        file2_path = os.path.join(UPLOAD_FOLDER, secure_filename(file2.filename))

        file1.save(file1_path)
        file2.save(file2_path)

        # 1. Tìm vị trí dòng tiêu đề của cả 2 file
        file1_header_idx = find_header_index(file1_path, file1_key)
        file2_header_idx = find_header_index(file2_path, file2_key)

        # 2. Đọc file bằng Pandas để xử lý logic Map dữ liệu nhanh
        df1 = pd.read_excel(file1_path, skiprows=file1_header_idx, dtype=str)
        df2 = pd.read_excel(file2_path, skiprows=file2_header_idx, dtype=str)

        df1 = clean_dataframe(df1)
        df2 = clean_dataframe(df2)

        if file1_key not in df1.columns or file2_key not in df2.columns or target_column not in df2.columns:
            return jsonify({"error": "Không tìm thấy cấu hình tên cột trong file Excel"}), 400

        # Tạo bản đồ dữ liệu từ File 2
        df2_unique = df2[df2[file2_key] != ''].drop_duplicates(subset=[file2_key], keep='last')
        mapping = dict(zip(df2_unique[file2_key], df2_unique[target_column]))

        # 3. DÙNG OPENPYXL ĐỂ GHI ĐÈ GIỮ NGUYÊN ĐỊNH DẠNG FILE 1
        wb1 = openpyxl.load_workbook(file1_path)
        ws1 = wb1.worksheets[0]

        file1_key_col_idx = None
        target_col_idx = None

        excel_header_row = file1_header_idx + 1

        for col_idx in range(1, ws1.max_column + 1):
            cell_value = str(ws1.cell(row=excel_header_row, column=col_idx).value or '').strip()
            if cell_value == file1_key:
                file1_key_col_idx = col_idx
            if cell_value == target_column:
                target_col_idx = col_idx

        # Nếu cột cần điền dữ liệu (target_column) chưa có sẵn ở File 1, tiến hành tạo mới cột ở cuối bảng
        if target_col_idx is None:
            target_col_idx = ws1.max_column + 1
            new_header_cell = ws1.cell(row=excel_header_row, column=target_col_idx, value=target_column)

            # ĐÃ SỬA: Sử dụng hàm copy() độc lập để sao chép style an toàn, tránh lỗi StyleProxy
            if file1_key_col_idx:
                source_cell = ws1.cell(row=excel_header_row, column=file1_key_col_idx)
                if source_cell.font:
                    new_header_cell.font = copy(source_cell.font)
                if source_cell.fill:
                    new_header_cell.fill = copy(source_cell.fill)
                if source_cell.border:
                    new_header_cell.border = copy(source_cell.border)
                if source_cell.alignment:
                    new_header_cell.alignment = copy(source_cell.alignment)

        # Duyệt qua các dòng dữ liệu để đổ thông tin dóng hàng từ mapping vào ô
        updated_count = 0
        start_data_row = excel_header_row + 1

        for row_idx in range(start_data_row, ws1.max_row + 1):
            raw_key_val = ws1.cell(row=row_idx, column=file1_key_col_idx).value
            if raw_key_val is not None:
                key_str = str(raw_key_val).strip()
                if key_str.endswith('.0') and len(key_str) > 2:
                    key_str = key_str[:-2]

                if key_str in mapping:
                    ws1.cell(row=row_idx, column=target_col_idx, value=mapping[key_str])
                    updated_count += 1

        print(f"--> [Thành công] Đã ghi đè dữ liệu cho {updated_count} dòng và bảo lưu định dạng gốc.")

        # 4. Lưu kết quả ra file mới
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"ket_qua_{timestamp}.xlsx"
        output_path = os.path.join(UPLOAD_FOLDER, output_filename)

        wb1.save(output_path)
        wb1.close()

        return send_file(output_path, as_attachment=True, download_name=output_filename)

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)