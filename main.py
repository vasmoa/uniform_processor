from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from constants import (
    COLUMN_RENAME,
    GENDER_RENAME,
    REQUIRED_COLUMNS,
    PRINT_SHEET_NAMES,
    OUTPUT_SHEET_NAMES,
)
from transforms import compute_size, compute_t_shirt, compute_belt, concat_size, fix_name
from excel_writer import write_print_workbook, write_output_workbook

INPUT_DIR    = Path("input/")
OUTPUT_DIR   = Path("output/")
PRINT_DIR    = Path("print/")
TEMPLATE     = Path("template.xlsx")


def clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = (
        df.columns
        .str.strip()
        .str.replace("\u200b", "", regex=False)
        .str.replace("\ufeff", "", regex=False)
    )
    return df.rename(columns=COLUMN_RENAME)


def normalize_gender(df: pd.DataFrame) -> pd.DataFrame:
    df["เพศ"] = df["เพศ"].replace(GENDER_RENAME)
    return df


def normalize_phone(df: pd.DataFrame) -> pd.DataFrame:
    df["โทรศัพท์"] = df["โทรศัพท์"].apply(
        lambda x: str(int(x)) if pd.notna(x) and str(x).isdigit() else str(x)
    )
    return df


def compute_derived_columns(df: pd.DataFrame) -> pd.DataFrame:
    df["ยาว"]         = df.apply(compute_size, axis=1)
    df["uniform_size"] = df.apply(concat_size, axis=1)
    df["เสื้อยืด"]    = df.apply(compute_t_shirt, axis=1)
    return df


def build_sorted_views(df_has_size: pd.DataFrame, df_no_size: pd.DataFrame):
    df_has_size["uniform_size"] = df_has_size["uniform_size"].apply(lambda n: fix_name(n, 25))

    by_length = pd.concat([df_has_size.sort_values("ยาว"),        df_no_size], ignore_index=True)
    by_waist  = pd.concat([df_has_size.sort_values("uniform_size"), df_no_size], ignore_index=True)
    by_order  = pd.concat([df_has_size.sort_values("ลำดับ"),       df_no_size], ignore_index=True)

    by_waist["เข็มขัด"] = by_waist.apply(compute_belt, axis=1)
    by_waist = by_waist.sort_values(
        by=["เพศ", "เอว"],
        key=lambda col: col.map({"หญิง": 0, "ชาย": 1}),
    ).reset_index(drop=True)

    return by_length, by_waist, by_order


def build_summaries(df_has_size: pd.DataFrame, df_raw: pd.DataFrame):
    first_seen = df_has_size.sort_values("uniform_size")["uniform_size"].drop_duplicates()
    size_counts = df_has_size["uniform_size"].value_counts()
    summary_uniform = size_counts.loc[first_seen].reset_index()
    summary_uniform.columns = ["uniform_size", "จำนวน"]

    summary_uniform_by_length = (
        df_raw.groupby(["เอว", "ยาว"])
        .size()
        .reset_index(name="count")
        .sort_values(by=["ยาว", "เอว"])[["เอว", "ยาว", "count"]]
    )

    summary_tshirt = df_has_size["เสื้อยืด"].value_counts().reset_index()
    summary_tshirt.columns = ["เสื้อยืด", "จำนวน"]

    summary_boots = df_has_size["รองเท้า"].value_counts().reset_index()
    summary_boots.columns = ["รองเท้า", "จำนวน"]

    return summary_uniform, summary_uniform_by_length, summary_tshirt, summary_boots


def build_print_sheets(by_waist: pd.DataFrame, summary_uniform, summary_uniform_by_length, summary_tshirt):
    col = by_waist  # shorthand

    df_check      = col[["ประทับเวลา", "ชื่อ", "นามสกุล", "โทรศัพท์", "ลำดับ", "บ่า", "อก", "เอว", "สะโพก", "ยาว", "สูง", "เพศ"]]
    df_sticker    = col[["ประทับเวลา", "ชื่อ", "นามสกุล", "เอว", "ยาว", "ประทับเวลา", "ชื่อ", "นามสกุล", "เอว", "ยาว", "เพศ"]]
    df_collect    = col[["ประทับเวลา", "ชื่อ", "นามสกุล", "โทรศัพท์", "ลำดับ", "เอว", "ยาว", "รองเท้า", "หมวก", "เสื้อยืด", "เพศ", "หมายเหต"]]
    df_teacher    = col[["ประทับเวลา", "ชื่อ", "นามสกุล", "โทรศัพท์", "ลำดับ", "เอว", "ยาว", "รองเท้า", "หมวก", "เสื้อยืด", "เพศ"]]
    df_box        = col[["ประทับเวลา", "ชื่อ", "นามสกุล", "เอว", "ยาว", "รองเท้า", "หมวก", "เสื้อยืด", "ประทับเวลา", "รองเท้า", "หมวก", "เสื้อยืด", "เข็มขัด", "เพศ"]]
    df_embroidery = col[["ประทับเวลา", "ชื่อ", "นามสกุล", "โทรศัพท์", "ลำดับ", "บ่า", "อก", "เอว", "สะโพก", "ยาว", "สูง", "เข็มขัด", "เพศ"]]

    count_boots = df_collect[df_collect["รองเท้า"] != "ไม่เอา"]["รองเท้า"].value_counts().reset_index()
    count_boots.columns = ["รองเท้า", "จำนวน"]

    return [df_check, df_sticker, df_collect, df_teacher, df_box, df_embroidery,
            summary_uniform, summary_uniform_by_length, summary_tshirt, count_boots]


def process_file(path: Path) -> None:
    print(f"Processing: {path.name}")

    df_raw   = pd.read_excel(path)
    ws_tmpl  = load_workbook(path).active

    df_raw = clean_columns(df_raw)
    df_raw = normalize_gender(df_raw)
    df_raw = normalize_phone(df_raw)

    missing = [c for c in REQUIRED_COLUMNS if c not in df_raw.columns]
    if missing:
        print(f"❌ Skipping {path.name}: missing columns → {missing}")
        return

    df_raw = compute_derived_columns(df_raw)

    df_has_size = df_raw[df_raw["ยาว"].notna()].reset_index(drop=True)
    df_no_size  = df_raw[df_raw["ยาว"].isna()].reset_index(drop=True)

    by_length, by_waist, by_order = build_sorted_views(df_has_size, df_no_size)

    summary_uniform, summary_uniform_by_length, summary_tshirt, summary_boots = build_summaries(
        df_has_size, df_raw
    )

    df_all         = pd.concat([df_has_size, df_no_size], ignore_index=True)
    df_measurements = df_all[["ประทับเวลา", "ชื่อ", "นามสกุล", "โทรศัพท์", "ลำดับ", "บ่า", "อก", "เอว", "ยาว", "สะโพก", "สูง"]]

    dup_mask_name  = df_raw.duplicated(subset=["ชื่อ", "นามสกุล"], keep=False)
    dup_mask_order = df_raw.duplicated(subset=["ลำดับ"],            keep=False)

    # print/
    print_sheets = build_print_sheets(by_waist, summary_uniform, summary_uniform_by_length, summary_tshirt)
    write_print_workbook(
        sheet_dfs=print_sheets,
        output_path=PRINT_DIR / path.name,
        template_path=TEMPLATE,
        file_stem=path.stem,
    )

    # output/
    output_sheets = [
        df_raw, df_all, df_measurements,
        by_length, by_waist, by_order,
        summary_tshirt, summary_uniform, summary_uniform_by_length,
        summary_boots, df_no_size,
    ]
    write_output_workbook(
        sheet_dfs=output_sheets,
        output_path=OUTPUT_DIR / path.name,
        ws_tmpl=ws_tmpl,
        dup_mask_name=dup_mask_name,
        dup_mask_order=dup_mask_order,
    )

    print(f"✅ บันทึกไฟล์เรียบร้อย: {path.name}")


def main():
    filepaths = list(INPUT_DIR.glob("*.xlsx"))
    print(f"Found {len(filepaths)} file(s)")
    for path in filepaths:
        process_file(path)


if __name__ == "__main__":
    main()
