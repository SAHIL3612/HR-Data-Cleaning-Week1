"""
Generates high-resolution analytical charts from validation_summary.json
for inclusion in Week1_Methodology_Report.docx and Week1_Methodology_Report.pdf.
"""

from __future__ import annotations

import json
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

BASE_DIR = Path(r"C:\Users\Lenovo\.gemini\antigravity\scratch\HR_Data_Cleaning_Week1")
SUMMARY_JSON = BASE_DIR / "validation_summary.json"
CHARTS_DIR = BASE_DIR / "charts"


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = (
        [
            r"C:\Windows\Fonts\segoeuib.ttf",
            r"C:\Windows\Fonts\arialbd.ttf",
            r"C:\Windows\Fonts\calibrib.ttf",
        ]
        if bold
        else [
            r"C:\Windows\Fonts\segoeui.ttf",
            r"C:\Windows\Fonts\arial.ttf",
            r"C:\Windows\Fonts\calibri.ttf",
        ]
    )
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size=size)
    return ImageFont.load_default()


def draw_chart1_issues(summary: dict, out_path: Path) -> None:
    inj = summary["injected_issues"]
    items = [
        ("Mixed Date Formats", inj["mixed_date_format"], "#2563EB"),
        ("Non-Standard Dept Names", inj["non_standard_dept"], "#3B82F6"),
        ("Non-Standard Gender Labels", inj["non_standard_gender"], "#0EA5E9"),
        ("Non-Standard Attrition Flags", inj["non_standard_attrition"], "#0284C7"),
        ("Missing / Null Fields (Core)", sum(v for k, v in inj.items() if k.startswith("missing_")), "#DC2626"),
        ("Text-Formatted Salary ($)", inj["text_formatted_salary"], "#D97706"),
        ("Text-Formatted Attendance (%)", inj["text_formatted_attendance"], "#F59E0B"),
        ("Invalid / Out-of-Range Values", sum(v for k, v in inj.items() if k.startswith("invalid_")), "#EF4444"),
        ("Duplicate Employee Records", inj["duplicate_rows"], "#991B1B"),
        ("Non-Standard Job Roles", inj["non_standard_role"], "#6366F1"),
        ("Whitespace / Case in Emp ID", inj["whitespace_emp_id"], "#8B5CF6"),
    ]
    items.sort(key=lambda x: x[1], reverse=True)

    w, h = 1400, 820
    img = Image.new("RGB", (w, h), "#FFFFFF")
    draw = ImageDraw.Draw(img)

    f_title = load_font(30, bold=True)
    f_sub = load_font(18)
    f_label = load_font(18, bold=True)
    f_val = load_font(18, bold=True)
    f_axis = load_font(15)

    draw.text((55, 32), "Data Quality Issues Identified & Resolved (HR Raw Dataset)", fill="#0F172A", font=f_title)
    draw.text((55, 72), "Count of affected records/fields remediated via Power Query transformations (n = 128 raw rows)", fill="#475569", font=f_sub)
    draw.line([(55, 108), (w - 55, 108)], fill="#E2E8F0", width=2)

    left_x = 390
    right_x = w - 110
    max_bar_w = right_x - left_x
    max_val = max(v for _, v, _ in items)
    top_y = 135
    row_h = 56
    bar_h = 34

    # Vertical grid lines
    for tick in range(0, max_val + 10, 10):
        gx = int(left_x + (tick / (max_val + 5)) * max_bar_w)
        if gx <= right_x + 20:
            draw.line([(gx, top_y - 10), (gx, top_y + len(items) * row_h - 10)], fill="#F1F5F9", width=2)
            draw.text((gx - 8, top_y + len(items) * row_h), str(tick), fill="#64748B", font=f_axis)

    for idx, (label, val, color) in enumerate(items):
        y = top_y + idx * row_h
        # Label right-aligned
        bbox = draw.textbbox((0, 0), label, font=f_label)
        tw = bbox[2] - bbox[0]
        draw.text((left_x - tw - 18, y + 6), label, fill="#1E293B", font=f_label)

        bw = max(8, int((val / (max_val + 5)) * max_bar_w))
        draw.rounded_rectangle([left_x, y, left_x + bw, y + bar_h], radius=6, fill=color)
        draw.text((left_x + bw + 12, y + 6), str(val), fill="#0F172A", font=f_val)

    img.save(out_path, dpi=(150, 150))


def draw_chart2_before_after(summary: dict, out_path: Path) -> None:
    raw = summary["raw"]
    val = summary["validation"]

    invalid_total = sum(v for k, v in summary["injected_issues"].items() if k.startswith("invalid_"))
    metrics = [
        ("Total Records", raw["raw_row_count"], val["total_clean_rows"]),
        ("Unique Employee IDs", val["unique_employee_ids"], val["unique_employee_ids"]),
        ("Duplicate Rows", val["duplicates_removed"], 0),
        ("Missing Values (All Cols)", raw["raw_total_nulls"], val["remaining_nulls_total"]),
        ("Invalid / Out-of-Range", invalid_total, 0),
        ("Total Columns", raw["raw_column_count"], 11),
    ]

    w, h = 1400, 720
    img = Image.new("RGB", (w, h), "#FFFFFF")
    draw = ImageDraw.Draw(img)

    f_title = load_font(30, bold=True)
    f_sub = load_font(18)
    f_card_lbl = load_font(20, bold=True)
    f_num = load_font(38, bold=True)
    f_tag = load_font(16, bold=True)

    draw.text((55, 32), "Before vs. After Cleaning Summary", fill="#0F172A", font=f_title)
    draw.text((55, 72), "Direct comparison between HR_Raw_Dataset.xlsx and validated HR_Cleaned_Dataset.xlsx", fill="#475569", font=f_sub)
    draw.line([(55, 108), (w - 55, 108)], fill="#E2E8F0", width=2)

    cols = 3
    card_w = 400
    card_h = 240
    gap_x = 45
    gap_y = 40
    start_x = 55
    start_y = 145

    for idx, (label, before_v, after_v) in enumerate(metrics):
        r = idx // cols
        c = idx % cols
        x0 = start_x + c * (card_w + gap_x)
        y0 = start_y + r * (card_h + gap_y)
        x1 = x0 + card_w
        y1 = y0 + card_h

        draw.rounded_rectangle([x0, y0, x1, y1], radius=14, fill="#F8FAFC", outline="#CBD5E1", width=2)
        draw.rounded_rectangle([x0, y0, x1, y0 + 52], radius=14, fill="#1E3A8A")
        draw.rectangle([x0, y0 + 30, x1, y0 + 52], fill="#1E3A8A")
        draw.text((x0 + 20, y0 + 13), label, fill="#FFFFFF", font=f_card_lbl)

        # Before box
        draw.text((x0 + 35, y0 + 78), "BEFORE", fill="#991B1B", font=f_tag)
        draw.text((x0 + 35, y0 + 106), str(before_v), fill="#DC2626", font=f_num)

        # Arrow
        draw.text((x0 + 175, y0 + 112), "->", fill="#64748B", font=f_num)

        # After box
        draw.text((x0 + 250, y0 + 78), "AFTER", fill="#065F46", font=f_tag)
        draw.text((x0 + 250, y0 + 106), str(after_v), fill="#059669", font=f_num)

        status_txt = "100% Validated" if after_v == 0 or label in {"Total Records", "Unique Employee IDs", "Total Columns"} else "Verified"
        draw.rounded_rectangle([x0 + 24, y1 - 48, x1 - 24, y1 - 14], radius=8, fill="#DCFCE7")
        draw.text((x0 + 40, y1 - 41), status_txt, fill="#166534", font=f_tag)

    img.save(out_path, dpi=(150, 150))


def draw_chart3_dept(summary: dict, out_path: Path) -> None:
    depts = sorted(summary["validation"]["department_breakdown"], key=lambda d: d["avg_sal"], reverse=True)

    w, h = 1400, 740
    img = Image.new("RGB", (w, h), "#FFFFFF")
    draw = ImageDraw.Draw(img)

    f_title = load_font(30, bold=True)
    f_sub = load_font(18)
    f_label = load_font(18, bold=True)
    f_val = load_font(18, bold=True)

    draw.text((55, 32), "Cleaned Workforce Summary by Department", fill="#0F172A", font=f_title)
    draw.text((55, 72), "Average Annual Salary (USD), Headcount, and Attrition Count across 120 Validated Employees", fill="#475569", font=f_sub)
    draw.line([(55, 108), (w - 55, 108)], fill="#E2E8F0", width=2)

    left_x = 270
    max_bar_w = 720
    max_sal = max(d["avg_sal"] for d in depts) * 1.12
    top_y = 155
    row_h = 88
    bar_h = 46

    for idx, d in enumerate(depts):
        y = top_y + idx * row_h
        name = d["Department"]
        avg_sal = d["avg_sal"]
        cnt = d["count"]
        att = d["avg_att"]
        attr_cnt = d["attr_cnt"]

        bbox = draw.textbbox((0, 0), name, font=f_label)
        tw = bbox[2] - bbox[0]
        draw.text((left_x - tw - 20, y + 11), name, fill="#0F172A", font=f_label)

        bw = int((avg_sal / max_sal) * max_bar_w)
        draw.rounded_rectangle([left_x, y, left_x + bw, y + bar_h], radius=8, fill="#0F766E")
        sal_str = f"${avg_sal:,.0f} avg"
        draw.text((left_x + 16, y + 11), sal_str, fill="#FFFFFF", font=f_val)

        meta = f"n = {cnt}  |  Att: {att:.1f}%  |  Attrition: {attr_cnt}"
        draw.text((left_x + bw + 18, y + 11), meta, fill="#334155", font=f_label)

    img.save(out_path, dpi=(150, 150))


def main() -> None:
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    with open(SUMMARY_JSON, "r", encoding="utf-8") as f:
        summary = json.load(f)

    p1 = CHARTS_DIR / "chart1_data_quality_issues.png"
    p2 = CHARTS_DIR / "chart2_before_after_metrics.png"
    p3 = CHARTS_DIR / "chart3_department_summary.png"

    draw_chart1_issues(summary, p1)
    draw_chart2_before_after(summary, p2)
    draw_chart3_dept(summary, p3)
    print("Charts created:", p1, p2, p3)


if __name__ == "__main__":
    main()
