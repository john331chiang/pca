from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.datetime import from_excel


OUT_HEADERS = [
    "年份", "月份", "來源頁簽", "原始列號", "日期", "年紀", "性別代碼", "性別", "病歷號", "科別",
    "手術部位代碼", "手術部位", "主治醫師代碼", "主治醫師", "住院醫師代碼", "方法代碼", "方法",
    "Morphine_mg", "Fentanyl_ml", "Ropivacaine_1pct_ml", "Marcaine_0_5pct_ml", "NS_or_Lidocaine_ml",
    "Ketamine_mg", "Epinephrine_mg", "Droperidol_mg",
    "Day0_VAPS_咳嗽時_min", "Day0_VAPS_咳嗽時_max", "Day0_VAPS_休息時_min", "Day0_VAPS_休息時_max",
    "Day0_SideEffect", "Day0_TotalDose_ml",
    "Day1_VAPS_咳嗽時_min", "Day1_VAPS_咳嗽時_max", "Day1_VAPS_休息時_min", "Day1_VAPS_休息時_max",
    "Day1_SideEffect", "Day1_TotalDose_ml",
    "Day2_VAPS_咳嗽時_min", "Day2_VAPS_咳嗽時_max", "Day2_VAPS_休息時_min", "Day2_VAPS_休息時_max",
    "Day2_SideEffect", "Day2_TotalDose_ml",
    "Day3_VAPS_咳嗽時_min", "Day3_VAPS_咳嗽時_max", "Day3_VAPS_休息時_min", "Day3_VAPS_休息時_max",
    "Day3_SideEffect", "Day3_TotalDose_ml",
    "Day4_VAPS_咳嗽時_min", "Day4_VAPS_咳嗽時_max", "Day4_VAPS_休息時_min", "Day4_VAPS_休息時_max",
    "Day4_SideEffect", "Day4_TotalDose_ml",
    "Day5_VAPS_咳嗽時_min", "Day5_VAPS_咳嗽時_max", "Day5_VAPS_休息時_min", "Day5_VAPS_休息時_max",
    "Day5_SideEffect", "Day5_TotalDose_ml",
    "Day6_VAPS_咳嗽時_min", "Day6_VAPS_咳嗽時_max", "Day6_VAPS_休息時_min", "Day6_VAPS_休息時_max",
    "Day6_SideEffect", "Day6_TotalDose_ml",
    "滿意度_0_10", "住院期間副作用_V_vomiting_nausea", "住院期間副作用_P_pruritus",
    "住院期間副作用_N_nightmare", "住院期間副作用_M_limbs_numbness",
    "住院期間副作用_U_urine_retention", "住院期間副作用_D_dizziness",
    "住院期間副作用_S_skin_rash", "拔除PCEA日期時間", "移除者", "備註",
]

SITE = {1: "胸部", 2: "腹部", 3: "下肢", 4: "胸腹部", 5: "其它", 6: "背部"}
METHOD = {1: "PCIA", 2: "PCEA", 3: "Intrathecal Morphine", 4: "Nerve block", 5: "Blood patch"}
SEX = {1: "男", 2: "女"}
SIDE_EFFECT_FLAGS = {
    "V": "住院期間副作用_V_vomiting_nausea",
    "P": "住院期間副作用_P_pruritus",
    "N": "住院期間副作用_N_nightmare",
    "M": "住院期間副作用_M_limbs_numbness",
    "U": "住院期間副作用_U_urine_retention",
    "D": "住院期間副作用_D_dizziness",
    "S": "住院期間副作用_S_skin_rash",
}


def blank(v: Any) -> bool:
    return v is None or str(v).strip() == ""


def number(v: Any) -> float | int | None:
    if blank(v):
        return None
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else float(v)
    m = re.search(r"-?\d+(?:\.\d+)?", str(v))
    if not m:
        return None
    x = float(m.group())
    return int(x) if x.is_integer() else x


def code(v: Any) -> float | int | None:
    return number(v)


def text(v: Any) -> str | None:
    if blank(v):
        return None
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def as_date(v: Any) -> datetime | None:
    if isinstance(v, datetime):
        return v
    if isinstance(v, (int, float)) and 1 <= v <= 60000:
        try:
            return from_excel(v)
        except Exception:
            return None
    if isinstance(v, str):
        s = v.strip().replace("年", "/").replace("月", "/").replace("日", "")
        for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y.%m.%d", "%m/%d", "%m-%d"):
            try:
                d = datetime.strptime(s, fmt)
                return d
            except ValueError:
                pass
    return None


def vaps_pair(v: Any) -> tuple[float | int | None, float | int | None]:
    if blank(v):
        return None, None
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", str(v))]
    if not nums:
        return None, None
    mn, mx = min(nums), max(nums)
    mn = int(mn) if mn.is_integer() else mn
    mx = int(mx) if mx.is_integer() else mx
    return mn, mx


def option_map(ws, col: int) -> dict[float | int, str]:
    m: dict[float | int, str] = {}
    for r in range(2, min(ws.max_row, 25) + 1):
        if as_date(ws.cell(r, 1).value) is not None:
            break
        v = ws.cell(r, col).value
        if blank(v):
            continue
        s = str(v).strip()
        mt = re.match(r"^(\d+(?:\.\d+)?)\s*[.、]?\s*(.+)$", s)
        if mt:
            k = number(mt.group(1))
            label = mt.group(2).strip()
            if k is not None and not re.fullmatch(r"\d+(?:\.\d+)?", label):
                m[k] = label
    return m


def row_to_record(ws, year: int, month: int, row_num: int) -> dict[str, Any] | None:
    d = as_date(ws.cell(row_num, 1).value)
    mrn = text(ws.cell(row_num, 4).value)
    if d is None or blank(mrn):
        return None
    if d.year != year:
        d = d.replace(year=year)

    site_map = {**SITE, **option_map(ws, 6)}
    doctor_map = option_map(ws, 7)
    method_map = {**METHOD, **option_map(ws, 9)}

    sex_code = code(ws.cell(row_num, 3).value)
    site_code = code(ws.cell(row_num, 6).value)
    doctor_code = code(ws.cell(row_num, 7).value)
    resident_code = code(ws.cell(row_num, 8).value)
    method_code = code(ws.cell(row_num, 9).value)

    rec = {h: None for h in OUT_HEADERS}
    rec.update({
        "年份": year,
        "月份": month,
        "來源頁簽": ws.title,
        "原始列號": row_num,
        "日期": d.date(),
        "年紀": number(ws.cell(row_num, 2).value),
        "性別代碼": sex_code,
        "性別": SEX.get(int(sex_code)) if isinstance(sex_code, int) else None,
        "病歷號": mrn,
        "科別": text(ws.cell(row_num, 5).value),
        "手術部位代碼": site_code,
        "手術部位": site_map.get(site_code),
        "主治醫師代碼": doctor_code,
        "主治醫師": doctor_map.get(doctor_code),
        "住院醫師代碼": resident_code,
        "方法代碼": method_code,
        "方法": method_map.get(method_code),
        "Morphine_mg": number(ws.cell(row_num, 10).value),
        "Fentanyl_ml": number(ws.cell(row_num, 11).value),
        "Ropivacaine_1pct_ml": number(ws.cell(row_num, 12).value),
        "Marcaine_0_5pct_ml": number(ws.cell(row_num, 13).value),
        "NS_or_Lidocaine_ml": number(ws.cell(row_num, 14).value),
        "Ketamine_mg": number(ws.cell(row_num, 15).value),
        "Epinephrine_mg": number(ws.cell(row_num, 16).value),
        "Droperidol_mg": number(ws.cell(row_num, 17).value),
        "滿意度_0_10": number(ws.cell(row_num, 46).value),
        "拔除PCEA日期時間": as_date(ws.cell(row_num, 48).value),
        "移除者": text(ws.cell(row_num, 49).value),
        "備註": text(ws.cell(row_num, 50).value),
    })

    for day in range(7):
        base_col = 18 + day * 4
        cough_min, cough_max = vaps_pair(ws.cell(row_num, base_col).value)
        rest_min, rest_max = vaps_pair(ws.cell(row_num, base_col + 1).value)
        rec[f"Day{day}_VAPS_咳嗽時_min"] = cough_min
        rec[f"Day{day}_VAPS_咳嗽時_max"] = cough_max
        rec[f"Day{day}_VAPS_休息時_min"] = rest_min
        rec[f"Day{day}_VAPS_休息時_max"] = rest_max
        rec[f"Day{day}_SideEffect"] = text(ws.cell(row_num, base_col + 2).value)
        rec[f"Day{day}_TotalDose_ml"] = number(ws.cell(row_num, base_col + 3).value)

    side_effect_text = text(ws.cell(row_num, 47).value) or ""
    for letter, header in SIDE_EFFECT_FLAGS.items():
        rec[header] = 1 if re.search(rf"(^|[^A-Z]){letter}([^A-Z]|$)", side_effect_text.upper()) else 0

    return rec


def convert_file(src: Path, year: int, dst: Path) -> int:
    wb = load_workbook(src, data_only=True, read_only=False)
    out = Workbook()
    ws_out = out.active
    ws_out.title = "PowerBI資料"
    ws_out.append(OUT_HEADERS)
    count = 0

    for month in range(1, 13):
        name = f"{month}月"
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        for r in range(2, ws.max_row + 1):
            rec = row_to_record(ws, year, month, r)
            if rec is None:
                continue
            ws_out.append([rec[h] for h in OUT_HEADERS])
            count += 1

    style_output(ws_out)
    out.save(dst)
    return count


def style_output(ws):
    header_fill = PatternFill("solid", fgColor="D9EAD3")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths = {"A": 8, "B": 8, "C": 10, "D": 10, "E": 12, "I": 12, "J": 12, "L": 12, "N": 12, "Q": 18}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def combine(files: list[Path], dst: Path) -> int:
    out = Workbook()
    ws_out = out.active
    ws_out.title = "PowerBI資料"
    ws_out.append(OUT_HEADERS)
    total = 0
    for src in files:
        wb = load_workbook(src, data_only=True, read_only=True)
        ws = wb["PowerBI資料"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            values = list(row)
            values[4] = normalize_date_year(values[4], values[0])
            ws_out.append(values)
            total += 1
    style_output(ws_out)
    out.save(dst)
    return total


def normalize_date_year(v: Any, year: Any) -> Any:
    d = as_date(v)
    if d is None or not isinstance(year, int):
        return v
    if d.year != year:
        d = d.replace(year=year)
    return d.date()


def main():
    root = Path("/Users/jianghongrui/Documents/PCA")
    downloads = Path("/Users/jianghongrui/Downloads")
    jobs = [
        (downloads / "屏榮2025年術後止痛統計資料.xlsx", 2025, root / "屏榮2025術後止痛_PowerBI數值版.xlsx"),
        (downloads / "屏榮2026年術後止痛統計資料.xlsx", 2026, root / "屏榮2026術後止痛_PowerBI數值版.xlsx"),
    ]
    outputs = []
    for src, year, dst in jobs:
        rows = convert_file(src, year, dst)
        outputs.append(dst)
        print(f"{dst.name}: {rows} rows")

    y2024 = downloads / "屏榮2024術後止痛_PowerBI數值版.xlsx"
    if y2024.exists():
        outputs = [y2024] + outputs
        total = combine(outputs, root / "屏榮2024-2026術後止痛_PowerBI數值版_合併.xlsx")
        print(f"屏榮2024-2026術後止痛_PowerBI數值版_合併.xlsx: {total} rows")


if __name__ == "__main__":
    main()
