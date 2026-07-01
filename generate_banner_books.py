#!/usr/bin/env python3
import csv
import re
from collections import Counter, OrderedDict, defaultdict
from copy import copy
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


INPUT_CSV = Path("/home/ubuntu/.cursor/projects/workspace/uploads/Ruchi__73e5.csv")
OUT_PCT = Path("/workspace/Ruchi_bannerbook_percentages.xlsx")
OUT_CNT = Path("/workspace/Ruchi_bannerbook_counts.xlsx")


META_EXCLUDE = {
    "ID",
    "Date Collected",
    "Survey End Time",
    "Duration (Seconds)",
    "Upload Time",
    "User",
    "IsTerminated",
    "PartialReason",
    "Name of the Respondent",
    "Record Telephone Number�",
    "Record the Address of the respondent",
    "Name & Phone number of respondent",
    "We respect your privacy and collect your personal data only for the specific purposes you select. You may withdraw consent or ex",
}


BANNER_VAR_MAP = OrderedDict(
    [
        ("Centre/Location", "Record Centre�"),
        ("Gender", "Record the GENDER of the respondent�"),
        ("Age band", "Please tell me your age in completed years.� - Code"),
        ("SEC/NSEC", "NSEC Grade"),
        ("Marital status", "Could you please tell me if you live in a joint or a nuclear family?"),
        ("Working status", "Which of the following best describes you?"),
        ("Consumption frequency", "How often do you consume pickles?"),
        ("Pack type", "Which pickle format do you purchase most frequently/regularly?"),
        ("Current brand", "Which pickle brands do you currently consume?"),
        ("Variety/SKU", "What pickle varieties do you consume?"),
        ("Test panel/cell", "Please select the panel"),
        ("Served sample", "Serve Sample��"),
    ]
)


DEMOGRAPHIC_TABLES = [
    "Record Centre�",
    "Record the GENDER of the respondent�",
    "Please tell me your age in completed years.� - Code",
    "Education of Chief Earner",
    "NSEC Grade",
    "Could you please tell me if you live in a joint or a nuclear family?",
    "Do you have Kids ?�",
    "Which of the following best describes you?",
    "Can you please tell us what has been your role in purchasing household items?�",
]

BEHAVIOURAL_TABLES = [
    "How often do you consume pickles?",
    "Which pickle format do you purchase most frequently/regularly?",
    "Which pickle brands do you currently consume?",
    "What pickle varieties do you consume?",
    "Please select the panel",
    "Serve Sample��",
]

PRODUCT_TABLES = [
    "I like the appearance of this product._Please tell us how much you agree or disagree with the following statements about this pack design?",
    "I like the aroma of this product._Please tell us how much you agree or disagree with the following statements about this pack design?",
    "I like the colour of this product._Please tell us how much you agree or disagree with the following statements about this pack design?",
    "I like the texture of this product._Please tell us how much you agree or disagree with the following statements about this pack design?",
    "I like Overall taste of this product_Please tell us how much you agree or disagree with the following statements about this pack design?",
    "The pickle tastes fresh_Please tell us how much you agree or disagree with the following statements about this pack design?",
    "The vegetable/fruit cut size in the pickle is appropriate._Please tell us how much you agree or disagree with the following statements about this pack design?",
    "I would consider purchasing this product._Please tell us how much you agree or disagree with the following statements about this pack design?",
    "Spiciness_How would you rate sample based on�",
    "Salt level_How would you rate sample based on�",
    "Sourness_How would you rate sample based on�",
    "Oiliness_How would you rate sample based on�",
    "If both pickles are placed side by side next time when you go to the market, which product will you pick?",
]


LIKERT_5_ORDER = [
    "Strongly disagree",
    "Disagree",
    "Neither agree nor disagree",
    "Agree",
    "Strongly agree",
]

JUST_RIGHT_3_ORDER = ["Too Low", "Just Right", "Too High"]


def norm_text(value: str) -> str:
    return re.sub(r"\s+", " ", (value or "").strip())


def parse_phone_from_compound_name(text: str) -> str:
    m = re.search(r"(\d{10})", text or "")
    return m.group(1) if m else ""


def parse_multi_values(value: str):
    tokens = []
    for raw in (value or "").split(","):
        token = norm_text(raw)
        if not token:
            continue
        token = token.split("=")[0].strip()
        token = re.sub(r"\s+", " ", token)
        token = token.replace("Others (Please Specify)", "Others")
        token = token.replace("Others (please specify)", "Others")
        tokens.append(token)
    return tokens


def load_merged_records():
    with INPUT_CSV.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))

    v1 = [r for r in rows if "Visit 1" in (r.get("Which visit is being conducted today?�", ""))]
    v2 = [r for r in rows if "Visit 2" in (r.get("Which visit is being conducted today?�", ""))]

    day1_by_phone = {}
    for r in v1:
        phone = re.sub(r"\D+", "", r.get("Record Telephone Number�", ""))
        if phone:
            day1_by_phone[phone] = r

    merged = []
    for r2 in v2:
        phone = parse_phone_from_compound_name(r2.get("Name & Phone number of respondent", ""))
        base = dict(day1_by_phone.get(phone, {}))
        for k, v in r2.items():
            if norm_text(v):
                base[k] = v
        if phone:
            base["__phone"] = phone
        merged.append(base)
    return merged


def ordered_unique(values):
    seen = set()
    out = []
    for v in values:
        if v not in seen:
            out.append(v)
            seen.add(v)
    return out


def get_single_value_categories(records, var):
    vals = [norm_text(r.get(var, "")) for r in records if norm_text(r.get(var, ""))]
    return ordered_unique(vals)


def get_table_spec(records, var):
    title = var
    vals = [norm_text(r.get(var, "")) for r in records if norm_text(r.get(var, ""))]
    if not vals:
        return None

    lower_vals = {v.lower() for v in vals}
    if "how would you rate sample" in var.lower() or lower_vals.issubset({x.lower() for x in JUST_RIGHT_3_ORDER}):
        categories = [x for x in JUST_RIGHT_3_ORDER if x.lower() in lower_vals]
        return {
            "var": var,
            "title": title,
            "type": "just_right_3",
            "categories": categories,
        }

    if "agree or disagree" in var.lower() or "would consider purchasing" in var.lower():
        observed = {v.lower() for v in vals}
        categories = [x for x in LIKERT_5_ORDER if x.lower() in observed]
        for v in ordered_unique(vals):
            if v not in categories:
                categories.append(v)
        return {
            "var": var,
            "title": title,
            "type": "likert_5",
            "categories": categories,
        }

    if "which pickle brands" in var.lower() or "what pickle varieties" in var.lower():
        # keep as coded-single string table so Sigma remains 100
        categories = get_single_value_categories(records, var)
        return {
            "var": var,
            "title": title,
            "type": "single",
            "categories": categories,
        }

    categories = get_single_value_categories(records, var)
    return {
        "var": var,
        "title": title,
        "type": "single",
        "categories": categories,
    }


def build_banner_columns(records):
    banners = [
        {
            "group": "Total",
            "label": "Total",
            "matcher": lambda r: True,
        }
    ]

    for group, var in BANNER_VAR_MAP.items():
        if var not in records[0]:
            continue
        non_blank = [r for r in records if norm_text(r.get(var, ""))]
        if not non_blank:
            continue

        if var in ("Which pickle brands do you currently consume?", "What pickle varieties do you consume?"):
            option_counter = Counter()
            for r in non_blank:
                for token in parse_multi_values(r.get(var, "")):
                    option_counter[token] += 1
            options = [o for o, _ in option_counter.most_common()]
            for opt in options:
                banners.append(
                    {
                        "group": group,
                        "label": opt,
                        "matcher": lambda r, v=var, o=opt: o in parse_multi_values(r.get(v, "")),
                    }
                )
            continue

        cats = ordered_unique([norm_text(r.get(var, "")) for r in non_blank])
        for cat in cats:
            banners.append(
                {
                    "group": group,
                    "label": cat,
                    "matcher": lambda r, v=var, c=cat: norm_text(r.get(v, "")) == c,
                }
            )
    return banners


def style_constants():
    thin = Side(style="thin", color="000000")
    return {
        "font_default": Font(name="Arial", size=10),
        "font_bold": Font(name="Arial", size=10, bold=True, color="FFFFFF"),
        "font_bold_dark": Font(name="Arial", size=10, bold=True),
        "fill_banner_group": PatternFill("solid", fgColor="4F81BD"),
        "fill_col_header": PatternFill("solid", fgColor="1F4E78"),
        "fill_base": PatternFill("solid", fgColor="D9EAF7"),
        "fill_sigma": PatternFill("solid", fgColor="E6E6E6"),
        "fill_t2b": PatternFill("solid", fgColor="E2F0D9"),
        "fill_b2b": PatternFill("solid", fgColor="FCE4EC"),
        "border": Border(left=thin, right=thin, top=thin, bottom=thin),
    }


def sanitize_project_line(records):
    n = len(records)
    return f"Project: Ruchi banner-book crosstabs | Base respondents: {n}"


def write_table_block(ws, start_row, table_no, spec, records, banners, percent_mode, styles):
    col_count = 1 + len(banners)
    ws.cell(start_row, 1, "Back To Index")
    ws.cell(start_row, 1).hyperlink = "#Index!A1"
    ws.cell(start_row, 1).font = Font(name="Arial", size=10, underline="single", color="0000EE")

    ws.cell(start_row + 1, 1, sanitize_project_line(records)).font = styles["font_default"]
    ws.cell(start_row + 2, 1, f"Table : {table_no}").font = styles["font_bold_dark"]
    ws.cell(start_row + 3, 1, spec["title"]).font = styles["font_bold_dark"]

    banner_group_row = start_row + 5
    col_header_row = banner_group_row + 1
    base_row = col_header_row + 1
    data_start = base_row + 2

    # Banner group row with merged cells
    group_start = 2
    current_group = None
    group_spans = []
    for i, b in enumerate(banners, start=2):
        g = b["group"]
        if current_group is None:
            current_group = g
            group_start = i
        elif g != current_group:
            group_spans.append((current_group, group_start, i - 1))
            current_group = g
            group_start = i
    if current_group is not None:
        group_spans.append((current_group, group_start, 1 + len(banners)))

    ws.cell(banner_group_row, 1, "")
    for g, c1, c2 in group_spans:
        ws.cell(banner_group_row, c1, g)
        if c2 > c1:
            ws.merge_cells(
                start_row=banner_group_row,
                start_column=c1,
                end_row=banner_group_row,
                end_column=c2,
            )

    ws.cell(col_header_row, 1, "")
    for i, b in enumerate(banners, start=2):
        ws.cell(col_header_row, i, b["label"])

    ws.cell(base_row, 1, "Base: All Respondents")
    bases = []
    filtered_by_var = [r for r in records if norm_text(r.get(spec["var"], ""))]
    for b in banners:
        base_n = sum(1 for r in filtered_by_var if b["matcher"](r))
        bases.append(base_n)
    for i, base_n in enumerate(bases, start=2):
        ws.cell(base_row, i, base_n)

    # Data rows
    row_ptr = data_start
    lower_cats = [c.lower() for c in spec["categories"]]
    for cat in spec["categories"]:
        ws.cell(row_ptr, 1, cat)
        for col_i, b in enumerate(banners, start=2):
            subset = [r for r in filtered_by_var if b["matcher"](r)]
            den = len(subset)
            num = sum(1 for r in subset if norm_text(r.get(spec["var"], "")) == cat)
            if percent_mode:
                val = round((num * 100 / den), 0) if den else ""
            else:
                val = num
            ws.cell(row_ptr, col_i, val)
        row_ptr += 1

    sigma_row = row_ptr
    ws.cell(sigma_row, 1, "Sigma")
    for col_i, base_n in enumerate(bases, start=2):
        if percent_mode:
            ws.cell(sigma_row, col_i, 100 if base_n else "")
        else:
            ws.cell(sigma_row, col_i, base_n)
    row_ptr += 1

    if spec["type"] == "likert_5":
        t2b_row = row_ptr
        b2b_row = row_ptr + 1
        ws.cell(t2b_row, 1, "Top-2 Box (4+5)")
        ws.cell(b2b_row, 1, "Bottom-2 Box (1+2)")

        top_set = {"agree", "strongly agree", "very good", "good", "definitely buy", "probably buy"}
        bot_set = {"disagree", "strongly disagree", "very bad", "bad", "definitely not buy", "probably not buy"}
        # fallback position-based if textual markers are absent
        pos_by_index = {c for idx, c in enumerate(spec["categories"], start=1) if idx >= 4}
        neg_by_index = {c for idx, c in enumerate(spec["categories"], start=1) if idx <= 2}

        for col_i, b in enumerate(banners, start=2):
            subset = [r for r in filtered_by_var if b["matcher"](r)]
            den = len(subset)
            top_num = 0
            bot_num = 0
            for r in subset:
                ans = norm_text(r.get(spec["var"], ""))
                ans_l = ans.lower()
                if any(k in ans_l for k in top_set) or ans in pos_by_index:
                    top_num += 1
                if any(k in ans_l for k in bot_set) or ans in neg_by_index:
                    bot_num += 1
            if percent_mode:
                ws.cell(t2b_row, col_i, round(top_num * 100 / den, 0) if den else "")
                ws.cell(b2b_row, col_i, round(bot_num * 100 / den, 0) if den else "")
            else:
                ws.cell(t2b_row, col_i, top_num)
                ws.cell(b2b_row, col_i, bot_num)
        row_ptr += 2

    # Style the block
    end_row = row_ptr - 1
    for r in range(banner_group_row, end_row + 1):
        for c in range(1, col_count + 1):
            cell = ws.cell(r, c)
            cell.font = styles["font_default"]
            cell.border = styles["border"]
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.cell(r, 1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # specific fills/fonts
    for c in range(2, col_count + 1):
        ws.cell(banner_group_row, c).fill = styles["fill_banner_group"]
        ws.cell(banner_group_row, c).font = styles["font_bold"]
        ws.cell(col_header_row, c).fill = styles["fill_col_header"]
        ws.cell(col_header_row, c).font = styles["font_bold"]
        ws.cell(base_row, c).fill = styles["fill_base"]
        ws.cell(sigma_row, c).fill = styles["fill_sigma"]
    ws.cell(base_row, 1).fill = styles["fill_base"]
    ws.cell(base_row, 1).font = styles["font_bold_dark"]
    ws.cell(sigma_row, 1).fill = styles["fill_sigma"]
    ws.cell(sigma_row, 1).font = styles["font_bold_dark"]

    if spec["type"] == "likert_5":
        t2b_row = end_row - 1
        b2b_row = end_row
        for c in range(1, col_count + 1):
            ws.cell(t2b_row, c).fill = styles["fill_t2b"]
            ws.cell(b2b_row, c).fill = styles["fill_b2b"]
        ws.cell(t2b_row, 1).font = styles["font_bold_dark"]
        ws.cell(b2b_row, 1).font = styles["font_bold_dark"]

    return end_row + 3  # spacer before next table


def create_banner_book(output_path: Path, percent_mode: bool):
    records = load_merged_records()
    banners = build_banner_columns(records)

    # Build table specs in sequence
    all_vars = DEMOGRAPHIC_TABLES + BEHAVIOURAL_TABLES + PRODUCT_TABLES
    specs = []
    for var in all_vars:
        spec = get_table_spec(records, var)
        if spec and len(spec["categories"]) > 0:
            specs.append(spec)

    wb = Workbook()
    ws_idx = wb.active
    ws_idx.title = "Index"
    ws_out = wb.create_sheet("Output")
    styles = style_constants()

    ws_out.freeze_panes = "B1"
    ws_out.column_dimensions["A"].width = 38
    for i in range(2, 2 + len(banners)):
        ws_out.column_dimensions[get_column_letter(i)].width = 11

    ws_idx["A1"] = "Table Index"
    ws_idx["A1"].font = Font(name="Arial", size=10, bold=True)
    ws_idx.column_dimensions["A"].width = 14
    ws_idx.column_dimensions["B"].width = 90

    row_ptr = 1
    index_row = 3
    for i, spec in enumerate(specs, start=1):
        table_anchor_row = row_ptr
        row_ptr = write_table_block(
            ws_out,
            row_ptr,
            i,
            spec,
            records,
            banners,
            percent_mode=percent_mode,
            styles=styles,
        )

        ws_idx.cell(index_row, 1, f"Table {i}")
        ws_idx.cell(index_row, 2, spec["title"])
        ws_idx.cell(index_row, 1).font = Font(name="Arial", size=10, color="0000EE", underline="single")
        ws_idx.cell(index_row, 1).hyperlink = f"#Output!A{table_anchor_row}"
        index_row += 1

    wb.save(output_path)
    return len(specs)


def main():
    total_pct_tables = create_banner_book(OUT_PCT, percent_mode=True)
    total_cnt_tables = create_banner_book(OUT_CNT, percent_mode=False)
    print(f"Created: {OUT_PCT}")
    print(f"Created: {OUT_CNT}")
    print(f"Tables (percentages): {total_pct_tables}")
    print(f"Tables (counts): {total_cnt_tables}")


if __name__ == "__main__":
    main()
