import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def json_to_excel(
    json_path: str = "a.json",
    excel_path: str = "output.xlsx",
    sheet_name: str = "DuLieu",
) -> None:
    src_file = Path(json_path)
    data = json.loads(src_file.read_text(encoding="utf-8"))

    if not data:
        raise ValueError(f"File {json_path} không có dữ liệu.")

    headers = list(data[0].keys())
    header_labels = {
        "stt": "STT",
        "giatri": "Giá trị",
        "vitrixuong": "Vị trí Xưởng",
        "vitria": "Vị trí A",
    }

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    # Style định dạng bảng
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    na_fill = PatternFill(start_color="FDE8E8", end_color="FDE8E8", fill_type="solid")
    body_font = Font(name="Calibri", size=11)
    thin_side = Side(border_style="thin", color="D9D9D9")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center_align = Alignment(horizontal="center", vertical="center")

    # Ghi dòng tiêu đề
    ws.append([header_labels.get(h, h.upper()) for h in headers])
    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = cell_border

    # Ghi dữ liệu từng dòng
    for row_idx, item in enumerate(data, start=2):
        row_vals = ["NA" if item.get(h) is None else item.get(h) for h in headers]
        ws.append(row_vals)
        ws.row_dimensions[row_idx].height = 20

        has_na = "NA" in row_vals
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.alignment = center_align
            cell.border = cell_border

            # Giữ định dạng chuỗi cho cột giatri để không mất số 0 đầu (nếu có)
            if headers[col_idx - 1] == "giatri":
                cell.number_format = "@"

            if has_na:
                cell.fill = na_fill
            elif row_idx % 2 == 1:
                cell.fill = zebra_fill

    # Tự động căn độ rộng cột + bật AutoFilter + cố định dòng tiêu đề
    for col_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=col_idx).value or ""))
            for r in range(1, len(data) + 2)
        )
        ws.column_dimensions[col_letter].width = max(max_len + 6, 14)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(data) + 1}"

    wb.save(excel_path)
    print(f"Đã xuất {len(data)} dòng từ {json_path} sang {excel_path}")


if __name__ == "__main__":
    json_to_excel("a.json", "a.xlsx", sheet_name="DanhSach_A")
    json_to_excel("b.json", "b.xlsx", sheet_name="DanhSach_B")