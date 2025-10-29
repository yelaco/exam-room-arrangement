import pandas as pd
import random
import os
import re
from glob import glob
from typing import List
from collections import defaultdict

# --- Cấu hình ---
INPUT_FOLDER = "./classes"
OUTPUT_FOLDER = "./tmp"  # Thư mục tạm thời
EXCEL_ENGINE = "openpyxl"
DATA_START_ROW_INDEX = 6
MAX_CLASS_PER_ROOM = 3  # GIỚI HẠN: Tối đa 3 học sinh cùng lớp trong 1 phòng

# 🌟 NEW CONSTRAINT: Giới hạn tỷ lệ của một khối trong phòng (chỉ ở chế độ mixed)
# Ngăn 1 phòng bị chiếm đa số (ví dụ: 80%) bởi 1 khối lớp
MAX_GRADE_PROPORTION = 0.6  # Tối đa 60%

COL_INDICES = {
    "Họ tên": 2,
    "Ngày sinh": 3,
    "Giới tính": 4,
}

# --- Hàm Hỗ Trợ ---


def detect_grade(file_name):
    """Trích xuất khối lớp từ tên file."""
    base_name = os.path.basename(file_name)
    name_without_ext = os.path.splitext(base_name)[0]
    match = re.match(r"(\d+)", name_without_ext)
    return int(match.group(1)) if match else None


def get_sort_key(full_name):
    """Tạo khóa sắp xếp dựa trên từ cuối cùng của tên (Tên riêng)."""
    if pd.isna(full_name) or not full_name.strip():
        return "~"
    parts = full_name.strip().split()
    if len(parts) > 1:
        return f"{parts[-1]} {' '.join(parts[:-1])}"
    return full_name


# HÀM: Khóa sắp xếp tự nhiên
def natural_sort_key(s):
    """
    Hàm khóa sắp xếp tự nhiên (Natural Sort) để xử lý đúng thứ tự số học
    (ví dụ: 6A1, 6A2, ... 6A10, 6A11).
    """
    if not isinstance(s, str):
        return [s]
    # Tách chuỗi thành các phần số và phi số
    return [
        int(text) if text.isdigit() else text.lower()
        for text in re.split("([0-9]+)", s)
    ]


def load_students(selected_grades: List[int], folder: str):
    """Tải học sinh bằng cách sử dụng vị trí cột cố định."""
    students = []
    files = glob(os.path.join(folder, "*.xlsx"))

    for file_path in files:
        grade = detect_grade(file_path)
        if grade not in selected_grades:
            continue
        class_name = os.path.splitext(os.path.basename(file_path))[0]

        try:
            df_full = pd.read_excel(file_path, sheet_name=0, header=None)
            df_data = df_full.iloc[DATA_START_ROW_INDEX:]

            if df_data.shape[1] < max(COL_INDICES.values()) + 1:
                continue

            df_clean = pd.DataFrame(
                {
                    "Họ tên": df_data.iloc[:, COL_INDICES["Họ tên"]],
                    "Ngày sinh": df_data.iloc[:, COL_INDICES["Ngày sinh"]],
                    "Giới tính": df_data.iloc[:, COL_INDICES["Giới tính"]],
                }
            ).dropna(how="all", subset=["Họ tên"])

            if df_clean["Họ tên"].empty:
                continue

            df_clean["OriginalRoom"] = class_name
            df_clean["Grade"] = grade
            students.append(df_clean)

        except Exception as e:
            print(f"LỖI XỬ LÝ {file_path}: {e}. Bỏ qua file.")
            continue

    if not students:
        raise ValueError(f"Không tìm thấy dữ liệu học sinh hợp lệ.")

    return pd.concat(students, ignore_index=True)


def generate_summary_crosstab(master_roster_input):
    """Tạo DataFrame cho sheet 'Tổng kết' (sắp xếp cột số học đã được sửa)."""

    crosstab = pd.crosstab(
        index=master_roster_input["OriginalRoom"],
        columns=master_roster_input["Phòng thi"],
        dropna=False,
    )

    room_cols_order_int = sorted(crosstab.columns.tolist())
    new_col_names = {num: f"Phòng {int(num)}" for num in room_cols_order_int}
    crosstab.rename(columns=new_col_names, inplace=True)

    final_room_cols_str = [new_col_names[num] for num in room_cols_order_int]
    crosstab = crosstab[final_room_cols_str]

    crosstab["Tổng"] = crosstab.sum(axis=1)
    crosstab.index.name = "Lớp"

    sorted_index = sorted(crosstab.index, key=lambda x: (-int(x[0]), x.lower()))
    crosstab = crosstab.loc[sorted_index]

    crosstab.loc["Tổng"] = crosstab.sum(axis=0)

    df_summary = crosstab.reset_index()
    return df_summary


# --- LOGIC PHÂN BỔ CÓ RÀNG BUỘC (Đã cập nhật) ---


def allocate_students_with_constraint(
    students_list,
    all_seats,
    max_per_class,
    # 🌟 Tham số mới
    room_capacities,
    max_grade_proportion,
    is_mixed_mode,
):
    """
    Phân bổ học sinh vào ghế.
    Ưu tiên 1: Ràng buộc theo Lớp (max_per_class)
    Ưu tiên 2: Ràng buộc theo Khối (max_grade_proportion) (chỉ ở chế độ mixed)
    """

    final_assignments = []
    students_list_copy = students_list.copy()
    random.shuffle(students_list_copy)

    room_class_counts = defaultdict(int)
    room_grade_counts = defaultdict(int)  # 🌟 Bộ đếm mới
    student_indices = list(range(len(students_list_copy)))

    for room_name in all_seats:
        assigned_student_index = -1

        # 🌟 Xác định giới hạn Khối cho phòng này (nếu mixed)
        max_grade_in_this_room = 999
        if is_mixed_mode:
            room_cap = room_capacities.get(room_name, 30)  # Lấy sức chứa
            max_grade_in_this_room = int(room_cap * max_grade_proportion) + 1

        # --- BƯỚC 1: Lọc các học sinh OK về LỚP (Ưu tiên 1) ---
        class_compliant_candidates = []
        for student_index in student_indices:
            class_name = students_list_copy[student_index]["OriginalRoom"]
            if room_class_counts[(room_name, class_name)] < max_per_class:
                class_compliant_candidates.append(student_index)

        # --- BƯỚC 2: Xử lý nếu không có ai OK về LỚP (logic cũ) ---
        if not class_compliant_candidates:
            min_violation_count = float("inf")
            violation_candidates = []

            for student_index in student_indices:
                class_name = students_list_copy[student_index]["OriginalRoom"]
                current_count = room_class_counts[(room_name, class_name)]

                if current_count < min_violation_count:
                    min_violation_count = current_count
                    violation_candidates = [student_index]
                elif current_count == min_violation_count:
                    violation_candidates.append(student_index)

            if violation_candidates:
                assigned_student_index = random.choice(violation_candidates)
            else:
                break  # Không còn học sinh

        # --- BƯỚC 3: Lọc các học sinh OK về KHỐI (Ưu tiên 2) ---
        else:
            grade_compliant_candidates = []

            # Nếu không phải mixed, bỏ qua bước lọc khối
            if not is_mixed_mode:
                grade_compliant_candidates = class_compliant_candidates.copy()

            # Nếu là mixed, lọc theo khối
            else:
                for student_index in class_compliant_candidates:
                    grade = students_list_copy[student_index]["Grade"]
                    if room_grade_counts[(room_name, grade)] < max_grade_in_this_room:
                        grade_compliant_candidates.append(student_index)

            # --- BƯỚC 4: Chọn học sinh ---
            if grade_compliant_candidates:
                # Ưu tiên chọn người OK cả 2
                assigned_student_index = random.choice(grade_compliant_candidates)
            else:
                # Nếu không ai OK về Khối, vi phạm ràng buộc Khối
                # (Nhưng vẫn tôn trọng ràng buộc Lớp)
                assigned_student_index = random.choice(class_compliant_candidates)

        # --- BƯỚC 5: Gán học sinh ---
        if assigned_student_index != -1:
            index_to_pop = student_indices.index(assigned_student_index)
            student_indices.pop(index_to_pop)

            student = students_list_copy[assigned_student_index]
            class_name = student["OriginalRoom"]
            grade = student["Grade"]  # 🌟 Lấy Khối

            student["ExamRoom"] = room_name
            final_assignments.append(student)

            # Cập nhật cả hai bộ đếm
            room_class_counts[(room_name, class_name)] += 1
            room_grade_counts[(room_name, grade)] += 1  # 🌟 Cập nhật

    return final_assignments


def arrange_seating(
    selected_grades: List[int], mixed: bool, folder: str = INPUT_FOLDER
):
    # THÊM: Tạo thư mục OUTPUT_FOLDER nếu chưa tồn tại
    if not os.path.exists(OUTPUT_FOLDER):
        os.makedirs(OUTPUT_FOLDER)
        print(f"Đã tạo thư mục tạm: {OUTPUT_FOLDER}")

    all_students = load_students(selected_grades, folder)

    files = glob(os.path.join(folder, "*.xlsx"))
    room_files = []
    for f in files:
        grade = detect_grade(f)
        if grade in selected_grades:
            room_files.append((grade, f))

    room_files.sort(key=lambda x: (-x[0], os.path.basename(x[1]).lower()))

    # 🌟 Cần room_capacities cho logic phân bổ mới
    room_capacities = {}
    for file in room_files:
        try:
            df_full = pd.read_excel(file[1], sheet_name=0, header=None)
            capacity = len(
                df_full.iloc[DATA_START_ROW_INDEX:].dropna(
                    how="all", subset=[COL_INDICES["Họ tên"]]
                )
            )
            room_capacities[os.path.splitext(os.path.basename(file[1]))[0]] = capacity
        except Exception:
            continue
    room_names = [r for r in room_capacities.keys() if room_capacities[r] > 0]

    if not room_names:
        raise ValueError("Không tìm thấy phòng thi nào hợp lệ.")

    # 2. XỬ LÝ PHÂN BỔ (Đã cập nhật)
    if not mixed:
        final_assignments = []
        for grade in selected_grades:
            grade_students = all_students[all_students["Grade"] == grade].to_dict(
                "records"
            )
            random.shuffle(grade_students)

            grade_room_names = sorted(
                [r for r in room_names if detect_grade(r) == grade]
            )
            grade_seats = []
            for room_name in grade_room_names:
                for _ in range(room_capacities.get(room_name, 0)):
                    grade_seats.append(room_name)

            if not grade_seats:
                continue

            # 🌟 Gọi hàm phân bổ (is_mixed_mode=False)
            assignments = allocate_students_with_constraint(
                grade_students,
                grade_seats,
                MAX_CLASS_PER_ROOM,
                room_capacities,
                MAX_GRADE_PROPORTION,
                is_mixed_mode=False,
            )
            final_assignments.extend(assignments)

    else:
        all_students_list = all_students.to_dict("records")
        random.shuffle(all_students_list)

        all_seats = []
        for room_name in room_names:
            for _ in range(room_capacities.get(room_name, 0)):
                all_seats.append(room_name)

        # 🌟 Xáo trộn danh sách TẤT CẢ các ghế (giữ nguyên)
        random.shuffle(all_seats)

        # 🌟 Gọi hàm phân bổ (is_mixed_mode=True)
        final_assignments = allocate_students_with_constraint(
            all_students_list,
            all_seats,
            MAX_CLASS_PER_ROOM,
            room_capacities,
            MAX_GRADE_PROPORTION,
            is_mixed_mode=True,
        )

    # 3. Hoàn thiện Danh sách Tổng
    if not final_assignments:
        raise ValueError(f"Không có học sinh nào được phân phòng.")

    master_roster = pd.DataFrame(final_assignments)

    # BƯỚC 3A: Sắp xếp sơ bộ bằng tên (cho mục đích giữ trật tự tên trong phòng)
    master_roster["SortKey"] = master_roster["Họ tên"].apply(get_sort_key)
    master_roster.reset_index(drop=True, inplace=True)

    # BƯỚC 3B: Gán số phòng thi (Phòng 1, Phòng 2, ...)
    unique_room_names_raw = list(master_roster["ExamRoom"].unique())

    # Sắp xếp lại danh sách này bằng Natural Sort (6A1, 6A2, ..., 6A10)
    unique_room_names_sorted = sorted(unique_room_names_raw, key=natural_sort_key)

    # Tạo room_map: Phòng 1, Phòng 2, ...
    room_map = {
        room_name: i + 1 for i, room_name in enumerate(unique_room_names_sorted)
    }

    master_roster["Phòng thi"] = master_roster["ExamRoom"].map(room_map)

    master_roster["Địa điểm"] = master_roster["ExamRoom"]
    master_roster["Ghi chú"] = ""

    # BƯỚC 3C: Sắp xếp theo số Phòng thi và theo Tên (SortKey)
    # Đây là TRẬT TỰ CUỐI CÙNG cho SBD (Không đổi)
    master_roster.sort_values(by=["Phòng thi", "SortKey"], inplace=True)
    master_roster.reset_index(drop=True, inplace=True)

    # 🌟 BƯỚC 3D: Gán SBD (SBD phải được gán SAU khi sắp xếp theo Phòng thi)
    master_roster["SBD_Number"] = master_roster.index + 1
    master_roster["SBD_Number_Str"] = master_roster["SBD_Number"].apply(
        lambda x: f"{x:04d}"
    )
    master_roster["SBD_Prefix"] = "PD"

    # BƯỚC 3E: Hoàn thiện STT trong mỗi phòng (STT 1, 2, 3...)
    def add_room_stt(df):
        df["STT"] = range(1, len(df) + 1)
        return df

    master_roster = (
        master_roster.groupby("Phòng thi", group_keys=False)
        .apply(add_room_stt)
        .reset_index(drop=True)
    )

    # Sort lần cuối (Phòng thi -> STT)
    master_roster.sort_values(by=["Phòng thi", "STT"], inplace=True)
    master_roster.reset_index(drop=True, inplace=True)

    grade_str = "-".join(map(str, selected_grades))
    mode_str = "mixed" if mixed else "separated"

    # SỬ DỤNG OUTPUT_FOLDER
    output_theo_phong(
        master_roster.copy(),
        os.path.join(
            OUTPUT_FOLDER,
            f"Danh_sach_phong_thi_theo_phong_Grade_{grade_str}_{mode_str}_max{MAX_CLASS_PER_ROOM}.xlsx",
        ),
        unique_room_names_sorted,  # Dùng danh sách đã sắp xếp tự nhiên
        room_map,
    )
    # SỬ DỤNG OUTPUT_FOLDER
    output_theo_lop_split(master_roster.copy(), selected_grades, mode_str)

    print(
        f"\n✅ Đã hoàn thành sắp xếp phòng thi cho khối {grade_str} (Chế độ: {mode_str}, Max/Lớp/Phòng: {MAX_CLASS_PER_ROOM})."
    )


# --- Các Hàm Xuất File (Không đổi) ---


def output_summary_sheet(writer, df_summary):
    """Ghi DataFrame Tổng kết vào Excel với tiêu đề."""

    header_lines = [
        ["BẢNG SỐ LƯỢNG HỌC SINH MỖI PHÒNG THI"],
        [""],
        df_summary.columns.tolist(),
    ]

    header_df = pd.DataFrame(header_lines)
    header_df = header_df.fillna("")

    header_df.to_excel(
        writer, sheet_name="Tổng kết", index=False, header=False, startrow=0
    )

    df_summary.to_excel(
        writer,
        sheet_name="Tổng kết",
        index=False,
        header=False,
        startrow=len(header_lines),
    )


def output_theo_phong(master_roster, output_file, room_names, room_map):
    """Tạo file đầu ra 'Danh sách phòng thi theo phòng' với sheet Tổng kết."""

    # Định nghĩa thứ tự cột output (Bao gồm SBD Prefix và Number)
    final_output_cols = [
        "STT",
        "SBD_Prefix",
        "SBD_Number_Str",
        "Họ tên",
        "Lớp",
        "Ngày sinh",
        "Giới tính",
        "Phòng thi",
        "Địa điểm",
        "Ghi chú",
    ]

    df_temp = master_roster.copy()

    df_temp.rename(columns={"OriginalRoom": "Lớp_Gốc"}, inplace=True)

    with pd.ExcelWriter(output_file, engine=EXCEL_ENGINE) as writer:
        # BƯỚC 1: Ghi Sheet TỔNG KẾT CHUNG
        df_summary = generate_summary_crosstab(
            df_temp.rename(columns={"Lớp_Gốc": "OriginalRoom"})
        )
        output_summary_sheet(writer, df_summary)

        # BƯỚC 2: Ghi các Sheet Phòng thi
        # Lặp qua danh sách tên phòng đã được sắp xếp tự nhiên
        for room_name_raw in room_names:
            room_df = df_temp[df_temp["ExamRoom"] == room_name_raw].copy()

            room_df.rename(columns={"Lớp_Gốc": "Lớp"}, inplace=True)

            room_number = room_map.get(room_name_raw)

            # Điều chỉnh header line để 'SBD' bao trọn 2 cột
            header_lines = [
                ["Trường THCS Phúc Diễn"],
                [""],
                # SỬ DỤNG room_name_raw CHO ĐỊA ĐIỂM
                [
                    f"DANH SÁCH PHÒNG THI {room_number:02d} - ĐỊA ĐIỂM: LỚP {room_name_raw}"
                ],
                [""],
                # Tiêu đề cột: SBD nằm trên 2 cột (Prefix và Number)
                [
                    "STT",
                    "SBD",
                    "",
                    "Họ tên",
                    "Lớp",
                    "Ngày sinh",
                    "Giới tính",
                    "Phòng thi",
                    "Địa điểm",
                    "Ghi chú",
                ],
            ]

            sheet_name = f"Phòng {room_number}"

            write_sheet_with_header(
                writer, sheet_name, room_df, header_lines, final_output_cols
            )

    print(f"   - Đã tạo đầu ra 'Theo Phòng' (Bao gồm Tổng kết) tạm: {output_file}")


def output_theo_lop_split(master_roster, selected_grades, mode_str):
    """Tạo nhiều file Excel, mỗi file chứa các lớp của một khối duy nhất, CÓ sheet Tổng kết."""

    # Định nghĩa thứ tự cột output để chèn SBD sau Giới tính
    final_output_cols = [
        "STT",
        "Họ tên",
        "Lớp",
        "Ngày sinh",
        "Giới tính",
        "SBD_Prefix",  # NEW
        "SBD_Number_Str",  # NEW
        "Phòng thi",
        "Địa điểm",
        "Ghi chú",
    ]

    df_temp = master_roster.copy()

    df_temp.rename(columns={"OriginalRoom": "Lớp"}, inplace=True)

    df_temp["Phòng thi"] = df_temp["Phòng thi"].astype(str)

    students_by_grade = {
        grade: df_temp[df_temp["Grade"] == grade].copy() for grade in selected_grades
    }

    for grade, grade_df in students_by_grade.items():
        # SỬ DỤNG OUTPUT_FOLDER
        output_file = os.path.join(
            OUTPUT_FOLDER, f"Danh_sach_phong_thi_theo_lop_Khoi_{grade}_{mode_str}.xlsx"
        )
        unique_class_names = sorted(list(grade_df["Lớp"].unique()))

        with pd.ExcelWriter(output_file, engine=EXCEL_ENGINE) as writer:
            # BƯỚC 1: Ghi Sheet TỔNG KẾT cho KHỐI LỚP này
            df_summary_input = grade_df.rename(columns={"Lớp": "OriginalRoom"}).copy()
            df_summary = generate_summary_crosstab(df_summary_input)
            output_summary_sheet(writer, df_summary)

            # BƯỚC 2: Ghi các Sheet Lớp
            for class_name in unique_class_names:
                class_df = grade_df[grade_df["Lớp"] == class_name].copy()

                class_df.sort_values(by="SortKey", inplace=True)

                class_df["STT"] = range(1, len(class_df) + 1)

                # Tiêu đề cột để bao gồm SBD (2 cột)
                header_lines = [
                    ["UBND PHƯỜNG PHÚ DIỄN"],
                    ["TRƯỜNG THCS PHÚC DIỄN"],
                    [f"DANH SÁCH HỌC SINH LỚP {class_name}"],
                    ["Năm học: 2025-2026"],
                    [
                        "STT",
                        "Họ tên",
                        "Lớp",
                        "Ngày sinh",
                        "Giới tính",
                        "SBD",  # Tiêu đề chung cho 2 cột SBD
                        "",  # cột trống để SBD merge
                        "Phòng thi",
                        "Địa điểm",
                        "Ghi chú",
                    ],
                ]

                # Dữ liệu xuất ra có 10 cột
                write_sheet_with_header(
                    writer, class_name, class_df, header_lines, final_output_cols
                )

        print(
            f"   - Đã tạo đầu ra 'Theo Lớp' cho Khối {grade} (Bao gồm Tổng kết) tạm: {output_file}"
        )


def write_sheet_with_header(writer, sheet_name, df, header_lines, data_cols):
    """Ghi DataFrame vào Excel sau khi chèn các dòng tiêu đề tùy chỉnh."""

    num_cols = len(data_cols)

    header_data = [
        header_lines[i] + [""] * (num_cols - len(header_lines[i]))
        for i in range(len(header_lines) - 1)
    ]
    header_data.append(header_lines[-1])

    header_df = pd.DataFrame(header_data)
    header_df.to_excel(
        writer, sheet_name=sheet_name, index=False, header=False, startrow=0
    )

    df[data_cols].to_excel(
        writer,
        sheet_name=sheet_name,
        index=False,
        header=False,
        startrow=len(header_lines),
    )


# --- Hàm Input mới ---
def get_user_input_options():
    selected_grades = []
    ALLOWED_GRADES = {6, 7, 8, 9}

    print("\n--- Nhập Khối Lớp Cần Sắp Xếp (6, 7, 8, 9) ---")
    print("Nhập từng khối lớp. Nhấn Enter (trống) để kết thúc.")

    while True:
        try:
            grade_input = input(
                f"Nhập khối lớp (Đã chọn: {sorted(selected_grades)}): "
            ).strip()

            if not grade_input:
                if not selected_grades:
                    print("LỖI: Vui lòng nhập ít nhất một khối lớp (6, 7, 8, hoặc 9).")
                    continue
                break

            grade = int(grade_input)

            # Giới hạn khối lớp
            if grade in ALLOWED_GRADES:
                if grade not in selected_grades:
                    selected_grades.append(grade)
                else:
                    print(f"Khối {grade} đã được chọn.")
            else:
                print(
                    f"LỖI: Khối lớp không hợp lệ. Vui lòng chọn trong: {sorted(list(ALLOWED_GRADES))}."
                )

        except ValueError:
            print("LỖI: Đầu vào không phải là số.")

    selected_grades.sort()

    print("\n--- Chọn Chế Độ Sắp Xếp ---")
    while True:
        mixed_input = (
            input(
                "Trộn học sinh khác khối trong cùng phòng thi? (mixed/separated) [Y/n]: "
            )
            .strip()
            .upper()
        )
        if mixed_input == "Y" or mixed_input == "":
            mixed_mode = True
            break
        elif mixed_input == "N":
            mixed_mode = False
            break
        else:
            print("LỖI: Vui lòng nhập Y (hoặc Enter) cho Trộn, hoặc N cho Tách biệt.")

    print(
        f"\n> Cấu hình đã chọn: Khối lớp {selected_grades}, Chế độ: {'Trộn' if mixed_mode else 'Tách biệt'}"
    )
    return selected_grades, mixed_mode


# --- Ví dụ Sử dụng ---
if __name__ == "__main__":
    print("\n--- Khởi động Chương trình Sắp xếp Phòng thi ---")

    selected_grades, mixed_mode = get_user_input_options()

    arrange_seating(selected_grades=selected_grades, mixed=mixed_mode)
