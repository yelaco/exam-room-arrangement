import os
import shutil
from glob import glob
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime

# --- Cấu hình ---
INPUT_FOLDER_TEMP = str(Path(".") / "tmp")
OUTPUT_BASE_DIR = str(Path(".") / "output")
FILE_PATTERN = "Danh_sach_phong_thi_*.xlsx"

# --- Định nghĩa Styles ---
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)

CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)

# Fonts
HEADER_FONT_LARGE = Font(bold=True, size=14, name="Times New Roman")
HEADER_FONT_MEDIUM = Font(bold=True, size=12, name="Times New Roman")
DATA_FONT_BOLD = Font(bold=True, size=11, name="Times New Roman")
DATA_FONT = Font(size=11, name="Times New Roman")

# Cột rộng chung (sử dụng cho sheet 'Phòng XX' và làm tham chiếu)
# Cột: STT | SBD PFX | SBD No. | Họ tên | Lớp | Ngày sinh | Giới tính | Phòng thi | Địa điểm | Ghi chú/Extra
COMMON_COL_WIDTHS = [5, 5, 8, 35, 10, 10, 10, 10, 15, 10]


def apply_common_formatting(ws, header_row, data_cols_count, merge_sbd=False):
    """Áp dụng định dạng chung cho một sheet (phông chữ, căn chỉnh, border)."""

    max_row = ws.max_row

    # 1. Định dạng chiều rộng cột
    col_widths = COMMON_COL_WIDTHS
    if len(col_widths) < data_cols_count:
        col_widths.extend([10] * (data_cols_count - len(col_widths)))

    for i, width in enumerate(col_widths[:data_cols_count]):
        col_letter = get_column_letter(i + 1)
        ws.column_dimensions[col_letter].width = width

    # 2. Định dạng Border, Font, Alignment
    for row_num in range(header_row, max_row + 1):
        for col_index in range(1, data_cols_count + 1):
            cell = ws.cell(row=row_num, column=col_index)
            cell.border = THIN_BORDER

            if row_num == header_row:
                cell.font = DATA_FONT_BOLD
                cell.alignment = CENTER_ALIGN
            else:
                cell.font = DATA_FONT

                # 🌟 CẬP NHẬT CENTERING cho sheet "Theo Phòng" (Ngày sinh (6) đã được thêm)
                # Căn giữa cho: STT(1), SBD PFX(2), SBD No.(3), Lớp(5), Ngày sinh(6), Giới tính(7), Phòng thi(8), Địa điểm(9)
                if col_index in [1, 2, 3, 5, 6, 7, 8, 9]:
                    cell.alignment = CENTER_ALIGN
                else:
                    cell.alignment = LEFT_ALIGN  # Họ tên (4), Ghi chú (10)

    # 3. Xử lý Merge SBD (áp dụng cho sheet 'Phòng XX')
    if merge_sbd:
        ws.merge_cells(
            start_row=header_row, start_column=2, end_row=header_row, end_column=3
        )
        sbd_header_cell = ws.cell(row=header_row, column=2)
        sbd_header_cell.value = "SBD"
        sbd_header_cell.alignment = CENTER_ALIGN
        sbd_header_cell.font = DATA_FONT_BOLD


def format_phong_thi_roster(ws):
    """Định dạng cho các sheet 'Phòng XX'."""
    HEADER_ROW_COUNT = 5
    data_cols_count = 10

    # Kể từ lần chỉnh sửa này, apply_common_formatting sẽ tự động căn giữa "Lớp", "Ngày sinh", và "Địa điểm".
    apply_common_formatting(ws, HEADER_ROW_COUNT, data_cols_count, merge_sbd=True)

    for row_num in [1, 2, 3, 4]:
        ws.merge_cells(
            start_row=row_num,
            start_column=1,
            end_row=row_num,
            end_column=data_cols_count,
        )
        cell = ws.cell(row=row_num, column=1)
        cell.alignment = CENTER_ALIGN

        if row_num == 3:
            cell.font = HEADER_FONT_LARGE
        elif row_num == 1:
            cell.font = HEADER_FONT_MEDIUM


def format_lop_roster(ws):
    """
    Định dạng cho các sheet Tên Lớp.
    Đã sửa lỗi: Merge SBD và căn giữa Lớp, Phòng thi, Địa điểm.
    """
    HEADER_ROW_COUNT = 5
    data_cols_count = 10
    max_row = ws.max_row

    # 1. Cập nhật chiều rộng cột cho "theo_lop"
    # Cột Excel: A(STT) B(Họ tên) C(Lớp) D(Ngày sinh) E(Giới tính) F(SBD PFX) G(SBD NUM) H(Phòng thi) I(Địa điểm) J(Ghi chú)
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 35  # Họ tên (Lớn)
    ws.column_dimensions["C"].width = 10  # Lớp
    ws.column_dimensions["D"].width = 10  # Ngày sinh (Nhỏ)
    ws.column_dimensions["E"].width = 10  # Giới tính
    ws.column_dimensions["F"].width = 5  # SBD Prefix
    ws.column_dimensions["G"].width = 8  # SBD Number
    ws.column_dimensions["H"].width = 10  # Phòng thi
    ws.column_dimensions["I"].width = 15  # Địa điểm
    ws.column_dimensions["J"].width = 10  # Ghi chú

    # 2. Merge Header SBD (Dòng 5, Cột F và G)
    sbd_header_row = HEADER_ROW_COUNT
    ws.merge_cells(
        start_row=sbd_header_row, start_column=6, end_row=sbd_header_row, end_column=7
    )
    sbd_merged_cell = ws.cell(row=sbd_header_row, column=6)
    sbd_merged_cell.value = "SBD"

    # 3. Định dạng Border, Font, Alignment
    for row_num in range(HEADER_ROW_COUNT, max_row + 1):
        for col_index in range(1, data_cols_count + 1):
            cell = ws.cell(row=row_num, column=col_index)
            cell.border = THIN_BORDER

            if row_num == HEADER_ROW_COUNT:
                cell.font = DATA_FONT_BOLD
                cell.alignment = CENTER_ALIGN
            else:
                cell.font = DATA_FONT

                # Căn giữa cho: STT(1), Lớp(3), Ngày sinh(4), Giới tính(5), SBD PFX(6), SBD NUM(7), Phòng thi(8), Địa điểm(9)
                if col_index in [1, 3, 4, 5, 6, 7, 8, 9]:
                    cell.alignment = CENTER_ALIGN
                # Căn trái cho Họ tên (2) và Ghi chú (10)
                else:
                    cell.alignment = LEFT_ALIGN

    # 4. Định dạng tiêu đề
    for row_num in [1, 2, 3, 4]:
        ws.merge_cells(
            start_row=row_num,
            start_column=1,
            end_row=row_num,
            end_column=data_cols_count,
        )
        cell = ws.cell(row=row_num, column=1)
        cell.alignment = CENTER_ALIGN
        cell.font = DATA_FONT

        if row_num == 3:
            cell.font = HEADER_FONT_LARGE
        elif row_num in [1, 2]:
            cell.font = HEADER_FONT_MEDIUM


def format_summary_sheet(ws):
    """Định dạng cho sheet 'Tổng kết'."""
    HEADER_ROW_COUNT = 3
    DATA_START_ROW = HEADER_ROW_COUNT + 1
    max_row = ws.max_row
    max_col = ws.max_column

    # 1. Tiêu đề lớn (Dòng 1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    cell_a1 = ws["A1"]
    cell_a1.alignment = CENTER_ALIGN
    cell_a1.font = HEADER_FONT_LARGE

    # 2. Chiều rộng cột
    ws.column_dimensions["A"].width = 15
    for col_index in range(2, max_col + 1):
        ws.column_dimensions[get_column_letter(col_index)].width = 10

    # 3. Định dạng Border, Font cho toàn bộ bảng (từ dòng 3)
    for row in ws.iter_rows(min_row=HEADER_ROW_COUNT, max_row=max_row, max_col=max_col):
        for cell in row:
            cell.border = THIN_BORDER
            cell.font = DATA_FONT
            cell.alignment = CENTER_ALIGN

    # 4. Định dạng đặc biệt: BOLD & Highlight
    gray_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

    for col in range(1, max_col + 1):
        ws.cell(row=HEADER_ROW_COUNT, column=col).font = DATA_FONT_BOLD

    for row_num in range(DATA_START_ROW, max_row + 1):
        ws.cell(row=row_num, column=max_col).font = DATA_FONT_BOLD
    for col_index in range(1, max_col + 1):
        ws.cell(row=max_row, column=col_index).font = DATA_FONT_BOLD

    # Highlight
    for row in ws.iter_rows(
        min_row=max_row, max_row=max_row, min_col=1, max_col=max_col
    ):
        for cell in row:
            cell.fill = gray_fill
    for row in ws.iter_rows(
        min_row=HEADER_ROW_COUNT, max_row=max_row, min_col=max_col, max_col=max_col
    ):
        for cell in row:
            cell.fill = gray_fill

    # Căn trái cho cột LỚP (cột A)
    for row in ws.iter_rows(
        min_row=DATA_START_ROW, max_row=max_row, min_col=1, max_col=1
    ):
        for cell in row:
            cell.alignment = LEFT_ALIGN


def format_and_save_excel(input_file_path, output_dir):
    """Định dạng một file Excel và lưu vào thư mục output_dir."""

    # Ensure cross-platform path handling
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    input_file_path = Path(input_file_path)
    output_file_path = output_dir / input_file_path.name

    try:
        wb = load_workbook(input_file_path)

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]

            if sheet_name == "Tổng kết":
                format_summary_sheet(ws)
            elif sheet_name.startswith("Phòng "):
                format_phong_thi_roster(ws)
            else:
                format_lop_roster(ws)

        wb.save(output_file_path)
        print(f"✅ Đã định dạng và lưu: {output_file_path.name}")

    except Exception as e:
        print(f"❌ LỖI XỬ LÝ file {input_file_path}: {e}")


if __name__ == "__main__":
    print("\n--- Chạy Định dạng File Excel và Dọn dẹp ---")

    # 🌟 BƯỚC 1: Tạo thư mục đầu ra với timestamp
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    OUTPUT_FOLDER_FINAL = Path(OUTPUT_BASE_DIR) / timestamp

    print(f"Thư mục đầu ra cuối cùng: {OUTPUT_FOLDER_FINAL}")

    # Use pathlib for cross-platform glob pattern
    temp_folder = Path(INPUT_FOLDER_TEMP)
    output_files = list(temp_folder.glob(FILE_PATTERN))

    if not output_files:
        print(
            f"❌ KHÔNG tìm thấy file Excel nào trong thư mục tạm '{INPUT_FOLDER_TEMP}'."
        )
    else:
        for file_path in output_files:
            format_and_save_excel(str(file_path), str(OUTPUT_FOLDER_FINAL))

        # 🌟 BƯỚC 2: Xóa thư mục tạm thời
        try:
            temp_folder = Path(INPUT_FOLDER_TEMP)
            if temp_folder.exists():
                shutil.rmtree(str(temp_folder))
                print(f"\n🗑️ Đã xóa thư mục tạm thời: {INPUT_FOLDER_TEMP}")
        except OSError as e:
            print(f"❌ Lỗi khi xóa thư mục tạm thời {INPUT_FOLDER_TEMP}: {e}")
