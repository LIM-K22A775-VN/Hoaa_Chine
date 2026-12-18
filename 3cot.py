import json
from pathlib import Path
import openpyxl


def clean_cell(val, na_value: str = "NA") -> str:
    if val is None:
        return na_value
    s = str(val).strip()
    if s == "" or s.lower() in {"nan", "none", "#value!", "#value"}:
        return na_value
    return s


def extract_3cols_from_sheet(
    ws,
    na_value: str = "NA",
    include_sheet: bool = False,
    start_stt: int = 1,
) -> list[dict]:
    col_indices = {}
    for col_idx in range(1, ws.max_column + 1):
        header = str(ws.cell(row=1, column=col_idx).value or "").strip()
        if header in {"NAME STATION", "HOSTNAME", "TEM TAI SAN"}:
            col_indices[header] = col_idx

    missing_cols = {"NAME STATION", "HOSTNAME", "TEM TAI SAN"} - set(col_indices.keys())
    if missing_cols:
        raise ValueError(f"Sheet '{ws.title}' thiếu cột: {sorted(missing_cols)}")

    items = []
    stt = start_stt
    for row_idx in range(2, ws.max_row + 1):
        ns = clean_cell(ws.cell(row=row_idx, column=col_indices["NAME STATION"]).value, na_value)
        hn = clean_cell(ws.cell(row=row_idx, column=col_indices["HOSTNAME"]).value, na_value)
        ts = clean_cell(ws.cell(row=row_idx, column=col_indices["TEM TAI SAN"]).value, na_value)

        if ns == na_value and hn == na_value and ts == na_value:
            continue

        entry = {
            "stt": stt,
            "name_station": ns,
            "hostname": hn,
            "tem_tai_san": ts,
        }
        if include_sheet:
            entry["sheet"] = ws.title
        items.append(entry)
        stt += 1

    return items


def resolve_excel_path(excel_path: str | None = None) -> Path:
    base_dir = Path(__file__).resolve().parent
    candidates = []
    if excel_path:
        p = Path(excel_path)
        candidates.append(p if p.is_absolute() else base_dir / p)
        candidates.append(Path.cwd() / p)

    # Tự tìm file .xlsx phù hợp trong thư mục script hoặc thư mục hiện tại
    for folder in (base_dir, Path.cwd()):
        candidates.append(folder / "Copy of kiemke_13_12_2.xlsx")
        candidates.append(folder / "Copy of kiemke_13_12.xlsx")
        if folder.exists():
            candidates.extend(sorted(folder.glob("*.xlsx")))

    for cand in candidates:
        if cand.exists() and cand.is_file():
            return cand

    searched = ", ".join(str(c) for c in candidates[:6])
    raise FileNotFoundError(f"Không tìm thấy file Excel. Đã tìm tại: {searched}")


def export_all_3cols_json(
    excel_path: str | None = None,
    sheets: list[str] | None = None,
    output_path: str = "stations_3cols.json",
    na_value: str = "NA",
) -> list[dict]:
    resolved_path = resolve_excel_path(excel_path)
    wb = openpyxl.load_workbook(resolved_path, data_only=True)
    target_sheets = sheets if sheets is not None else ["OUT_SIDE_CLEAN_ROOM", "CR1", "CR2"]

    all_records = []
    next_stt = 1
    for sheet_name in target_sheets:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong {resolved_path}")
        sheet_items = extract_3cols_from_sheet(
            wb[sheet_name],
            na_value=na_value,
            include_sheet=len(target_sheets) > 1,
            start_stt=next_stt,
        )
        all_records.extend(sheet_items)
        next_stt += len(sheet_items)

    out_file = Path(output_path)
    if not out_file.is_absolute():
        out_file = Path(__file__).resolve().parent / out_file

    out_file.write_text(
        json.dumps(all_records, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"Đọc file: {resolved_path}")
    print(f"Đã xuất {len(all_records)} dòng từ {target_sheets} -> {out_file}")
    return all_records


if __name__ == "__main__":
    export_all_3cols_json(
        excel_path="Copy of kiemke_13_12_2.xlsx",
        sheets=["OUT_SIDE_CLEAN_ROOM", "CR1", "CR2"],
        output_path="stations_3cols.json",
    )