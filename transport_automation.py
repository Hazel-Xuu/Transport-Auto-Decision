from pathlib import Path
import argparse
import pandas as pd
import xlrd


# =========================
# Config
# =========================
HEADER_ROW_IDX = 6  # Excel row 7 -> 0-based index 6

TARGET_COLUMNS = [
    "Code", "Description", "Spec", "Pack",
    "-6", "-5", "-4", "-3", "-2", "-1",
    "Curr", "Avge",
    "Stock", "PO", "Cover", "Supp",
    "Stock1", "Cover1", "Stock4", "Cover4"
]


# =========================
# Basic helpers
# =========================
def normalize_header(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    return str(x).strip().replace(".0", "").replace("−", "-")


def normalize_cell(x):
    if x == "":
        return None
    if pd.isna(x):
        return None
    return str(x).strip()


def first_non_null(series):
    for v in series:
        if pd.notna(v) and v is not None and str(v).strip() not in ("", "None", "nan"):
            return str(v).strip()
    return None


# =========================
# Read and expand merged cells
# =========================
def read_xls_and_expand_merged(file_path, sheet_index=0):
    """
    Read .xls and expand merged cells across the full merged region.
    """
    book = xlrd.open_workbook(file_path, formatting_info=True)
    sheet = book.sheet_by_index(sheet_index)

    data = []
    for r in range(sheet.nrows):
        row = []
        for c in range(sheet.ncols):
            row.append(normalize_cell(sheet.cell_value(r, c)))
        data.append(row)

    df = pd.DataFrame(data, dtype=object)

    for rlo, rhi, clo, chi in sheet.merged_cells:
        top_left_value = df.iat[rlo, clo]
        for r in range(rlo, rhi):
            for c in range(clo, chi):
                df.iat[r, c] = top_left_value

    return df


# =========================
# ERP cleaning
# =========================
def clean_erp_report_xls(
    file_path,
    header_row_idx=HEADER_ROW_IDX,
    target_columns=TARGET_COLUMNS,
    sheet_index=0
):
    """
    Clean a single ERP .xls report:
    - expand merged cells
    - use Excel row 7 as header
    - keep rightmost duplicate header columns
    - remove blank rows
    - keep target columns
    - merge multi-line product records by Code
    """
    file_path = Path(file_path)

    # 1. Read and expand merged cells
    expanded_df = read_xls_and_expand_merged(file_path, sheet_index=sheet_index)

    # 2. Header
    raw_headers = expanded_df.iloc[header_row_idx].tolist()
    headers = [normalize_header(x) for x in raw_headers]

    # 3. Data area
    data_df = expanded_df.iloc[header_row_idx + 1:].copy().reset_index(drop=True)
    data_df.columns = headers

    # 4. Keep only the rightmost duplicate columns
    data_df = data_df.loc[:, ~pd.Index(data_df.columns).duplicated(keep="last")]

    # 5. Remove fully blank rows
    data_df = data_df.dropna(how="all").reset_index(drop=True)

    # 6. Validate required columns
    missing_cols = [col for col in target_columns if col not in data_df.columns]
    if missing_cols:
        raise KeyError(f"Missing target columns: {missing_cols}")

    # 7. Keep target columns only
    data_df = data_df[target_columns].copy()

    # 8. Remove rows blank across all target columns
    data_df = data_df.dropna(how="all", subset=target_columns).reset_index(drop=True)

    # 9. Remove repeated header rows that may appear in data pages
    data_df = data_df[data_df["Code"] != "Code"].copy().reset_index(drop=True)

    # 10. Group multi-line records by Code
    data_df["record_id"] = data_df["Code"].notna().cumsum()

    cleaned_df = (
        data_df.groupby("record_id", as_index=False)[target_columns]
        .agg(first_non_null)
    )

    # 11. Preserve Code as string
    cleaned_df["Code"] = cleaned_df["Code"].astype(str).str.strip()

    # Preserve record_id as string too
    cleaned_df["record_id"] = cleaned_df["record_id"].astype(str).str.strip()

    return cleaned_df


def save_cleaned_report(cleaned_df, output_path):
    output_path = Path(output_path).expanduser().resolve()
    cleaned_df.to_excel(output_path, index=False)
    return output_path


# =========================
# Suggestion calculation
# =========================
def parse_ab_value(ab_str, pack_value):
    """
    Convert 'A/B' into A*Pack + B
    Rules:
    - A, B treated as integers
    - if A < 0 then A = 0
    """
    if pd.isna(ab_str) or str(ab_str).strip() in ("", "None", "nan"):
        return None

    s = str(ab_str).strip()
    if "/" not in s:
        return None

    try:
        a_str, b_str = s.split("/", 1)
        a = int(float(a_str))
        b = int(float(b_str))
        pack = int(float(pack_value))
    except Exception:
        return None

    if a < 0:
        a = 0

    return a * pack + b


def build_transport_suggestion_df(cleaned_df):
    """
    Build final transport suggestion dataframe with renamed stock/cover fields
    and newly calculated C_Pack / N_Pack / B_Pack.
    """
    df = cleaned_df.copy()

    # record_id as string
    if "record_id" in df.columns:
        df["record_id"] = df["record_id"].astype(str).str.strip()
    else:
        df.insert(0, "record_id", [str(i) for i in range(1, len(df) + 1)])

    # New calculated columns only
    df["C_Pack"] = df.apply(lambda row: parse_ab_value(row["Stock"], row["Pack"]), axis=1)
    df["N_Pack"] = df.apply(lambda row: parse_ab_value(row["Stock1"], row["Pack"]), axis=1)
    df["B_Pack"] = df.apply(lambda row: parse_ab_value(row["Stock4"], row["Pack"]), axis=1)

    # Rename existing columns only; keep original values unchanged
    df = df.rename(columns={
        "Stock": "C_Stock",
        "Cover": "C_Cover",
        "Stock1": "N_Stock",
        "Cover1": "N_Cover",
        "Stock4": "B_Stock",
        "Cover4": "B_Cover",
    })

    final_columns = [
        "record_id",
        "Code",
        "Description",
        "Spec",
        "Pack",
        "C_Stock",
        "C_Pack",
        "C_Cover",
        "Supp",
        "N_Stock",
        "N_Pack",
        "N_Cover",
        "B_Stock",
        "B_Pack",
        "B_Cover",
    ]

    return df[final_columns].copy()


def build_note(row, winner):
    """
    Add tie note when the winner warehouse is tied with another warehouse.
    """
    c = row["C_Pack"]
    n = row["N_Pack"]
    b = row["B_Pack"]

    if pd.isna(c) or pd.isna(n) or pd.isna(b):
        return ""

    ties = []

    if winner == "Cardiff":
        if c == n:
            ties.append("NewPort")
        if c == b:
            ties.append("Bristol")

    elif winner == "NewPort":
        if n == c:
            ties.append("Cardiff")
        if n == b:
            ties.append("Bristol")

    elif winner == "Bristol":
        if b == c:
            ties.append("Cardiff")
        if b == n:
            ties.append("NewPort")

    if not ties:
        return ""

    if len(ties) == 1:
        return f"Tie with {ties[0]}"
    return f"Tie with {' & '.join(ties)}"


def split_by_winning_warehouse(final_df):
    """
    Split rows into warehouse sheets by highest stock count:
    - Cardiff if C_Pack >= N_Pack and C_Pack >= B_Pack
    - NewPort if N_Pack >= C_Pack and N_Pack >= B_Pack
    - Bristol if B_Pack >= C_Pack and B_Pack >= N_Pack

    If tied, the row appears in multiple sheets and gets a Note.
    """
    df = final_df.copy()

    valid_df = df[
        df["C_Pack"].notna() &
        df["N_Pack"].notna() &
        df["B_Pack"].notna()
    ].copy()

    cardiff_df = valid_df[
        (valid_df["C_Pack"] >= valid_df["N_Pack"]) &
        (valid_df["C_Pack"] >= valid_df["B_Pack"])
    ].copy()

    newport_df = valid_df[
        (valid_df["N_Pack"] >= valid_df["C_Pack"]) &
        (valid_df["N_Pack"] >= valid_df["B_Pack"])
    ].copy()

    bristol_df = valid_df[
        (valid_df["B_Pack"] >= valid_df["C_Pack"]) &
        (valid_df["B_Pack"] >= valid_df["N_Pack"])
    ].copy()

    cardiff_df["Note"] = cardiff_df.apply(lambda row: build_note(row, "Cardiff"), axis=1)
    newport_df["Note"] = newport_df.apply(lambda row: build_note(row, "NewPort"), axis=1)
    bristol_df["Note"] = bristol_df.apply(lambda row: build_note(row, "Bristol"), axis=1)

    cardiff_df = cardiff_df.sort_values(by="C_Pack", ascending=False).reset_index(drop=True)
    newport_df = newport_df.sort_values(by="N_Pack", ascending=False).reset_index(drop=True)
    bristol_df = bristol_df.sort_values(by="B_Pack", ascending=False).reset_index(drop=True)

    return cardiff_df, newport_df, bristol_df


def create_transport_suggestion_excel(cleaned_df, output_path):
    """
    Write transport suggestion workbook with sheets:
    - All
    - Cardiff
    - NewPort
    - Bristol
    """
    final_df = build_transport_suggestion_df(cleaned_df)
    cardiff_df, newport_df, bristol_df = split_by_winning_warehouse(final_df)

    output_path = Path(output_path).expanduser().resolve()

    with pd.ExcelWriter(output_path, engine="openpyxl", mode="w") as writer:
        final_df.to_excel(writer, sheet_name="All", index=False)
        cardiff_df.to_excel(writer, sheet_name="Cardiff", index=False)
        newport_df.to_excel(writer, sheet_name="NewPort", index=False)
        bristol_df.to_excel(writer, sheet_name="Bristol", index=False)

    return final_df, cardiff_df, newport_df, bristol_df, output_path


# =========================
# High-level automation
# =========================
def process_single_file(file_path, output_dir=None, sheet_index=0):
    """
    Process a single ERP .xls file:
    1. Clean report
    2. Save cleaned workbook
    3. Save transport suggestion workbook
    """
    file_path = Path(file_path).expanduser().resolve()

    if not file_path.exists():
        raise FileNotFoundError(f"Input file not found: {file_path}")

    if output_dir is None:
        output_dir = file_path.parent / "output"
    else:
        output_dir = Path(output_dir).expanduser().resolve()

    output_dir.mkdir(parents=True, exist_ok=True)

    cleaned_output = output_dir / f"{file_path.stem}_cleaned.xlsx"
    suggestion_output = output_dir / f"{file_path.stem}_Transport suggestion.xlsx"

    cleaned_df = clean_erp_report_xls(file_path, sheet_index=sheet_index)
    save_cleaned_report(cleaned_df, cleaned_output)

    final_df, cardiff_df, newport_df, bristol_df, saved_suggestion_path = create_transport_suggestion_excel(
        cleaned_df,
        suggestion_output
    )

    return {
        "input_file": str(file_path),
        "cleaned_file": str(cleaned_output),
        "suggestion_file": str(saved_suggestion_path),
        "cleaned_rows": len(cleaned_df),
        "all_rows": len(final_df),
        "cardiff_rows": len(cardiff_df),
        "newport_rows": len(newport_df),
        "bristol_rows": len(bristol_df),
    }


def process_folder(input_dir, output_dir=None, pattern="*.xls", sheet_index=0):
    """
    Batch-process all matching ERP files in a folder.
    """
    input_dir = Path(input_dir).expanduser().resolve()

    if not input_dir.exists():
        raise FileNotFoundError(f"Input folder not found: {input_dir}")

    if output_dir is None:
        output_dir = input_dir / "output"
    else:
        output_dir = Path(output_dir).expanduser().resolve()

    output_dir.mkdir(parents=True, exist_ok=True)

    files = sorted(input_dir.glob(pattern))
    results = []

    for file_path in files:
        try:
            result = process_single_file(file_path, output_dir=output_dir, sheet_index=sheet_index)
            result["status"] = "success"
            results.append(result)
            print(f"Processed: {file_path.name}")
        except Exception as e:
            results.append({
                "input_file": str(file_path),
                "status": "failed",
                "error": str(e),
            })
            print(f"Failed: {file_path.name} -> {e}")

    return pd.DataFrame(results)


# =========================
# CLI
# =========================
def main():
    parser = argparse.ArgumentParser(
        description="One-click ERP transport automation for .xls reports."
    )
    parser.add_argument(
        "input_path",
        help="Path to a single .xls file or a folder containing .xls files."
    )
    parser.add_argument(
        "-o", "--output-dir",
        default=None,
        help="Output directory. Default: input folder/output"
    )
    parser.add_argument(
        "-p", "--pattern",
        default="*.xls",
        help="Glob pattern for batch mode. Default: *.xls"
    )
    parser.add_argument(
        "-s", "--sheet-index",
        type=int,
        default=0,
        help="Worksheet index to use. Default: 0"
    )

    args = parser.parse_args()

    input_path = Path(args.input_path).expanduser().resolve()

    if input_path.is_file():
        result = process_single_file(
            input_path,
            output_dir=args.output_dir,
            sheet_index=args.sheet_index
        )

        print("\nDone.")
        print("Input file:", result["input_file"])
        print("Cleaned file:", result["cleaned_file"])
        print("Suggestion file:", result["suggestion_file"])
        print("Cleaned rows:", result["cleaned_rows"])
        print("All rows:", result["all_rows"])
        print("Cardiff rows:", result["cardiff_rows"])
        print("NewPort rows:", result["newport_rows"])
        print("Bristol rows:", result["bristol_rows"])

    elif input_path.is_dir():
        results_df = process_folder(
            input_path,
            output_dir=args.output_dir,
            pattern=args.pattern,
            sheet_index=args.sheet_index
        )

        print("\nBatch done.")
        print(results_df)

        summary_path = (Path(args.output_dir).expanduser().resolve() if args.output_dir
                        else input_path / "output") / "batch_summary.xlsx"
        results_df.to_excel(summary_path, index=False)
        print("Batch summary saved to:", summary_path)

    else:
        raise FileNotFoundError(f"Path does not exist: {input_path}")


if __name__ == "__main__":
    main()