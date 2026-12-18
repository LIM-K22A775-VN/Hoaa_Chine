import json
import re
from pathlib import Path
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def clean_cell(val, na_value: str = "NA") -> str:
    if val is None:
        return na_value
    s = str(val).strip()
    if s == "" or s.lower() in {"nan", "none", "#value!", "#value", "na", "n/a"}:
        return na_value
    return s


def load_or_build_b(base_dir: Path) -> list[dict]:
    b_path = base_dir / "b.json"
    if b_path.exists():
        return json.loads(b_path.read_text(encoding="utf-8"))

    a_data = json.loads((base_dir / "a.json").read_text(encoding="utf-8"))
    xuong_data = json.loads((base_dir / "xuong.json").read_text(encoding="utf-8"))

    a_map: dict[str, int] = {}
    for item in a_data:
        val = str(item.get("giatri", "")).strip()
        stt = item.get("stt")
        if val and val != "NA" and val not in a_map:
            a_map[val] = stt

    b_data = []
    for item in xuong_data:
        val = str(item.get("giatri", "")).strip()
        pos = a_map.get(val, None) if val and val != "NA" else None
        b_data.append(
            {
                "stt": item.get("stt"),
                "giatri": item.get("giatri"),
                "vitria": pos,
            }
        )
    return b_data


def load_or_build_stations(base_dir: Path) -> list[dict]:
    st_path = base_dir / "stations_3cols.json"
    if st_path.exists():
        return json.loads(st_path.read_text(encoding="utf-8"))

    excel_candidates = [
        base_dir / "Copy of kiemke_13_12_2.xlsx",
        base_dir / "Copy of kiemke_13_12.xlsx",
    ]
    excel_file = next((p for p in excel_candidates if p.exists()), None)
    if excel_file is None:
        xlsx_files = sorted(p for p in base_dir.glob("*.xlsx") if not p.name.startswith("~$"))
        if not xlsx_files:
            raise FileNotFoundError("Không tìm thấy stations_3cols.json hoặc file Excel nguồn.")
        excel_file = xlsx_files[0]

    wb = openpyxl.load_workbook(excel_file, data_only=True)
    stations = []
    stt = 1
    for sheet_name in ["OUT_SIDE_CLEAN_ROOM", "CR1", "CR2"]:
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        col_indices = {}
        for col_idx in range(1, ws.max_column + 1):
            header = str(ws.cell(row=1, column=col_idx).value or "").strip()
            if header in {"NAME STATION", "HOSTNAME", "TEM TAI SAN"}:
                col_indices[header] = col_idx

        for row_idx in range(2, ws.max_row + 1):
            ns = clean_cell(ws.cell(row=row_idx, column=col_indices["NAME STATION"]).value)
            hn = clean_cell(ws.cell(row=row_idx, column=col_indices["HOSTNAME"]).value)
            ts = clean_cell(ws.cell(row=row_idx, column=col_indices["TEM TAI SAN"]).value)
            if ns == "NA" and hn == "NA" and ts == "NA":
                continue
            stations.append(
                {
                    "stt": stt,
                    "sheet": sheet_name,
                    "name_station": ns,
                    "hostname": hn,
                    "tem_tai_san": ts,
                }
            )
            stt += 1
    return stations


def build_station_lookup(stations: list[dict]) -> tuple[dict[str, dict], dict[str, dict]]:
    exact_map: dict[str, dict] = {}
    stripped_map: dict[str, dict] = {}

    for st in stations:
        ts = clean_cell(st.get("tem_tai_san"))
        if ts == "NA":
            continue
        if ts not in exact_map:
            exact_map[ts] = st
        stripped = re.sub(r"^[A-Za-z]+", "", ts).strip()
        if stripped and stripped not in stripped_map:
            stripped_map[stripped] = st

    return exact_map, stripped_map


def export_excel(rows: list[dict], out_xlsx: Path, sheet_name: str = "B_Stations") -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    headers = [
        ("stt", "STT"),
        ("giatri", "GIATRI"),
        ("vitria", "VITRIA"),
        ("name_station", "NAME STATION"),
        ("hostname", "HOSTNAME"),
        ("tem_tai_san", "TEM TAI SAN"),
        ("station_sheet", "SHEET"),
        ("match_type", "KHOP_MA"),
    ]

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    unmatched_fill = PatternFill(start_color="FDE8E8", end_color="FDE8E8", fill_type="solid")
    body_font = Font(name="Calibri", size=11)
    thin_side = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")

    ws.append([label for _, label in headers])
    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center_align
        c.border = border

    for r_idx, item in enumerate(rows, start=2):
        vals = []
        for key, _ in headers:
            v = item.get(key)
            vals.append("NA" if v is None or str(v).strip() == "" else v)
        ws.append(vals)
        ws.row_dimensions[r_idx].height = 20

        is_unmatched = item.get("match_type") in (None, "NONE", "NA")
        for c_idx, (key, _) in enumerate(headers, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = body_font
            cell.border = border
            cell.alignment = left_align if key == "name_station" else center_align
            if key in {"giatri", "hostname", "tem_tai_san"}:
                cell.number_format = "@"
            if is_unmatched:
                cell.fill = unmatched_fill
            elif r_idx % 2 == 1:
                cell.fill = zebra_fill

    for c_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(c_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=c_idx).value or ""))
            for r in range(1, len(rows) + 2)
        )
        ws.column_dimensions[col_letter].width = max(max_len + 5, 13)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"
    wb.save(out_xlsx)


def merge_b_with_stations(
    b_output_json: str = "b.json",
    excel_output_path: str = "b_stations.xlsx",
    allow_prefix_match: bool = True,
) -> list[dict]:
    base_dir = Path(__file__).resolve().parent
    b_data = load_or_build_b(base_dir)
    stations = load_or_build_stations(base_dir)
    exact_map, stripped_map = build_station_lookup(stations)

    merged_rows: list[dict] = []
    matched_count = 0

    for item in b_data:
        giatri = clean_cell(item.get("giatri"))
        matched_st = None
        match_type = "NONE"

        if giatri != "NA":
            if giatri in exact_map:
                matched_st = exact_map[giatri]
                match_type = "EXACT"
            elif allow_prefix_match and giatri in stripped_map:
                matched_st = stripped_map[giatri]
                match_type = "PREFIX_STRIPPED"

        if matched_st is not None:
            matched_count += 1
            ns = clean_cell(matched_st.get("name_station"))
            hn = clean_cell(matched_st.get("hostname"))
            ts = clean_cell(matched_st.get("tem_tai_san"))
            st_sheet = clean_cell(matched_st.get("sheet"))
        else:
            ns = "NA"
            hn = "NA"
            ts = "NA"
            st_sheet = "NA"

        row_obj = {
            "stt": item.get("stt"),
            "giatri": giatri,
            "vitria": item.get("vitria"),
            "name_station": ns,
            "hostname": hn,
            "tem_tai_san": ts,
            "station_sheet": st_sheet,
            "match_type": match_type,
        }
        merged_rows.append(row_obj)

    json_out = base_dir / b_output_json
    json_out.write_text(
        json.dumps(merged_rows, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    xlsx_out = base_dir / excel_output_path
    export_excel(merged_rows, xlsx_out)

    print(f"Tổng số dòng b: {len(merged_rows)} | Khớp stations_3cols: {matched_count}")
    print(f"Đã lưu JSON: {json_out}")
    print(f"Đã xuất Excel: {xlsx_out}")
    return merged_rows


if __name__ == "__main__":
    merge_b_with_stations(
        b_output_json="b.json",
        excel_output_path="b_stations.xlsx",
        allow_prefix_match=True,
    )