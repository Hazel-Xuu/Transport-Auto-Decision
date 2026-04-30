#cd "/Users/xuyali/Documents/个人资料/Work/自媒体/Total Asia"
#python3 Transport/transport_automation_v2.py "Transport/OneWeekOver   2026-04-16.xlsx" --day monday

'''如果以后换台电脑或者需要隔离环境，只需：

bash:

python3 -m venv venv
source venv/bin/activate
pip install pandas openpyxl'''

from pathlib import Path
import argparse
import math
from collections import defaultdict

import pandas as pd
from openpyxl import load_workbook

# ── Input file config ──────────────────────────────────────────────────
HEADER_ROW_IDX = 6   # Row 7 in Excel (0-based index 6) contains column headers

# Sheet name → (warehouse prefix, full label)
SHEET_MAP = {
    "1": ("N", "NewPort"),
    "4": ("B", "Bristol"),
    "6": ("C", "Cardiff"),
}

WH_LABELS = {"N": "NewPort", "B": "Bristol", "C": "Cardiff"}

# Columns extracted from each warehouse sheet
WAREHOUSE_COLUMNS = ["Code", "Description", "Spec", "Pack", "Avge", "Stock", "Supp"]

# ── Transfer engine config ─────────────────────────────────────────────
# Allowed (source, target) routes per day
ROUTES = {
    "monday":    [("N","B"),("N","C"),("B","C"),("C","B"),("B","N"),("C","N")],
    "wednesday": [("N","C"),("C","N"),("N","B"),("B","N")],
    "saturday":  [("B","N"),("N","C"),("C","N"),("N","B")],
}

# Risk weight per cover layer (used in Score formula)
RISK_WEIGHTS = {1: 100, 2: 40, 3: 10}

# After transfer, source must keep cover above this threshold
SAFETY_COVER = {"red": 1.0, "yellow": 2.0, "normal": 2.0}

# Newport gets a small priority boost when tied on layer and cover
NEWPORT_PRIORITY = 1.1

# ── Basic cell normalisation (same as v1) ─────────────────────────────

def normalize_header(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    return str(x).strip().replace(".0", "").replace("−", "-")


def normalize_cell(x):
    if x == "" or x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except TypeError:
        pass
    return str(x).strip()


def first_non_null(series):
    for v in series:
        if v is not None and str(v).strip() not in ("", "None", "nan"):
            try:
                if pd.isna(v):
                    continue
            except TypeError:
                pass
            return str(v).strip()
    return None


def _safe_int(x):
    if x is None:
        return None
    try:
        return int(float(str(x).strip()))
    except (ValueError, TypeError):
        return None


# ── Core math ────────────────────────────────────────────────────────

def parse_ab(ab_str, pack_size):
    """
    Convert "A/B" stock/avge string to total packs.
    A = boxes, B = loose packs, pack_size = packs per box.
    Negative A treated as 0 (same convention as v1).
    Returns None if input is missing or unparseable.
    """
    if ab_str is None:
        return None
    s = str(ab_str).strip()
    if s in ("", "None", "nan") or "/" not in s:
        return None
    try:
        a_str, b_str = s.split("/", 1)
        a = int(float(a_str))
        b = int(float(b_str))
        p = int(float(str(pack_size)))
    except (ValueError, TypeError):
        return None
    if a < 0:
        a = 0
    return a * p + b


def compute_cover(stock_packs, avge_packs):
    """
    Cover = stock_packs / avge_packs.
    Returns None when avge_packs is 0 (undefined).
    """
    if not avge_packs:
        return None
    return stock_packs / avge_packs


def packs_to_display(packs, pack_size):
    """
    Convert a pack count to (units, loose_packs, display_string).
    E.g. packs=65, pack_size=60 → (1, 5, "1u+5p")
    """
    if pack_size <= 0 or packs <= 0:
        return (0, 0, "0p")
    units = packs // pack_size
    loose = packs % pack_size
    if loose == 0:
        display = f"{units}u"
    elif units == 0:
        display = f"{loose}p"
    else:
        display = f"{units}u+{loose}p"
    return (units, loose, display)


def get_layer(cover):
    """
    Assign risk layer based on cover weeks.
    Layer 1 (<0.5) is most urgent; Layer 4 (>=2) needs no action.
    """
    if cover is None:
        return 4
    if cover < 0.5:
        return 1
    if cover < 1.0:
        return 2
    if cover < 2.0:
        return 3
    return 4


# ── File reading ─────────────────────────────────────────────────────

def read_xlsx_and_expand_merged(file_path, sheet_name):
    """
    Read one sheet from a .xlsx file and fill every cell in each merged
    region with the top-left cell's value — same logic as v1's xlrd approach.
    Returns a raw DataFrame (no header set yet).
    """
    wb = load_workbook(file_path, read_only=False, data_only=True)
    ws = wb[sheet_name]

    # Build raw 2D grid from cell values
    data = []
    for row in ws.iter_rows(values_only=True):
        data.append([normalize_cell(v) for v in row])

    df = pd.DataFrame(data, dtype=object)

    # openpyxl uses 1-based row/col; pandas uses 0-based
    for merged_range in ws.merged_cells.ranges:
        r0 = merged_range.min_row - 1
        r1 = merged_range.max_row       # exclusive end for range()
        c0 = merged_range.min_col - 1
        c1 = merged_range.max_col
        top_left = df.iat[r0, c0]
        for r in range(r0, r1):
            for c in range(c0, c1):
                df.iat[r, c] = top_left

    wb.close()
    return df


def clean_warehouse_sheet(file_path, sheet_name):
    """
    Read one warehouse sheet and return a clean DataFrame with columns:
    Code, Description, Spec, Pack, Avge, Stock, Supp.
    Applies the same 11-step cleaning logic as v1.
    """
    expanded = read_xlsx_and_expand_merged(file_path, sheet_name)

    # Step 1: extract header row
    raw_headers = expanded.iloc[HEADER_ROW_IDX].tolist()
    headers = [normalize_header(x) for x in raw_headers]

    # Step 2: data area starts one row below header
    data_df = expanded.iloc[HEADER_ROW_IDX + 1:].copy().reset_index(drop=True)
    data_df.columns = headers

    # Step 3: keep rightmost when column name is duplicated
    data_df = data_df.loc[:, ~pd.Index(data_df.columns).duplicated(keep="last")]

    # Step 4: drop fully blank rows
    data_df = data_df.dropna(how="all").reset_index(drop=True)

    # Step 5: validate required columns exist
    missing = [c for c in WAREHOUSE_COLUMNS if c not in data_df.columns]
    if missing:
        raise KeyError(f"Sheet '{sheet_name}' missing columns: {missing}")

    # Step 6: keep needed columns; include PO if present in the sheet
    extra = ["PO"] if "PO" in data_df.columns else []
    data_df = data_df[WAREHOUSE_COLUMNS + extra].copy()
    if "PO" not in data_df.columns:
        data_df["PO"] = None

    # Step 7: drop rows blank across all target columns
    data_df = data_df.dropna(how="all", subset=WAREHOUSE_COLUMNS).reset_index(drop=True)

    # Step 8: remove repeated header rows (ERP reprints headers on each page)
    data_df = data_df[data_df["Code"] != "Code"].copy().reset_index(drop=True)

    # Step 9: group multi-line records — each Code marks a new product
    data_df["_gid"] = data_df["Code"].notna().cumsum()

    all_cols = WAREHOUSE_COLUMNS + ["PO"]
    cleaned = (
        data_df.groupby("_gid", as_index=False)[all_cols]
        .agg(first_non_null)
    )

    cleaned["Code"] = cleaned["Code"].astype(str).str.strip()
    return cleaned.reset_index(drop=True)


# ── Warehouse merging ──────────────────────────────────────────────────

def merge_warehouses(file_path):
    """
    Read all three warehouse sheets, rename Stock/Avge with warehouse prefix,
    and outer-join on Code.  Info columns (Description, Spec, Pack, Supp) are
    taken from whichever sheet has a non-null value.
    Returns merged_df with record_id assigned in Code sort order.
    """
    INFO_COLS = ["Description", "Spec", "Pack", "Supp"]

    raw = {}
    for sheet_name, (prefix, _label) in SHEET_MAP.items():
        df = clean_warehouse_sheet(file_path, sheet_name)
        df = df.rename(columns={
            "Stock": f"{prefix}_Stock",
            "Avge":  f"{prefix}_Avge",
            "PO":    f"{prefix}_PO",
        })
        raw[prefix] = df

    # Outer-join all three on Code, carrying info columns from every sheet
    merged = raw["N"].copy()  # start with NewPort as base

    for prefix in ["B", "C"]:
        df_wh = raw[prefix]
        # Rename info cols temporarily to avoid collision
        renamed = {c: f"_{prefix}_{c}" for c in INFO_COLS}
        df_slim = df_wh.rename(columns=renamed)
        po_col = f"{prefix}_PO"
        extra_po = [po_col] if po_col in df_slim.columns else []
        merge_cols = ["Code", f"{prefix}_Stock", f"{prefix}_Avge"] + list(renamed.values()) + extra_po
        merged = merged.merge(df_slim[merge_cols], on="Code", how="outer")

        # Fill missing info from this warehouse
        for col in INFO_COLS:
            fill_col = f"_{prefix}_{col}"
            if fill_col in merged.columns:
                merged[col] = merged[col].fillna(merged[fill_col])
                merged.drop(columns=[fill_col], inplace=True)

    merged = merged.sort_values("Code").reset_index(drop=True)
    merged.insert(0, "record_id", [str(i + 1) for i in range(len(merged))])
    return merged


# ── SKU state ────────────────────────────────────────────────────────

def compute_sku_states(merged_df):
    """
    For every row in merged_df, compute per-warehouse packs, avge_packs, cover
    and the overall SKU mode (red/yellow/normal).
    Returns a list of sku_state dicts.
    Rows where Pack is missing/zero are skipped.
    """
    states = []
    for _, row in merged_df.iterrows():
        pack_size = _safe_int(row.get("Pack"))
        if not pack_size or pack_size <= 0:
            continue

        wh = {}
        for prefix in ("N", "B", "C"):
            sp = parse_ab(row.get(f"{prefix}_Stock"), pack_size) or 0
            ap = parse_ab(row.get(f"{prefix}_Avge"),  pack_size) or 0
            wh[prefix] = {
                "stock_packs": sp,
                "avge_packs":  ap,
                "cover":       compute_cover(sp, ap),
                "raw_stock":   str(row.get(f"{prefix}_Stock") or ""),
                "raw_po":      str(row.get(f"{prefix}_PO") or ""),
            }

        total_pack = sum(wh[p]["stock_packs"] for p in ("N", "B", "C"))

        def _need(target_cover):
            return sum(
                max(0.0, (target_cover - (wh[p]["cover"] or 0.0)) * wh[p]["avge_packs"])
                for p in ("N", "B", "C")
            )

        if total_pack < _need(1.0):
            mode = "red"
        elif total_pack < _need(2.0):
            mode = "yellow"
        else:
            mode = "normal"

        states.append({
            "record_id":   str(row["record_id"]),
            "Code":        str(row["Code"]),
            "Description": str(row.get("Description") or ""),
            "Spec":        str(row.get("Spec") or ""),
            "Pack":        pack_size,
            "Supp":        str(row.get("Supp") or ""),
            "N": wh["N"], "B": wh["B"], "C": wh["C"],
            "mode": mode,
        })

    return states


# ── Task generation ──────────────────────────────────────────────────

def select_source(target_prefix, sku_state, routes):
    """
    Among warehouses with a route to target today, pick the one with most
    transferable packs (stock above safety threshold).
    Returns (source_prefix, transferable_packs) or (None, 0).
    """
    safety = SAFETY_COVER.get(sku_state["mode"], 2.0)
    best_src, best_amount = None, 0

    for (src, tgt) in routes:
        if tgt != target_prefix or src == target_prefix:
            continue
        wh = sku_state[src]
        transferable = max(0.0, wh["stock_packs"] - safety * wh["avge_packs"])
        if transferable > best_amount:
            best_amount = transferable
            best_src = src

    return best_src, best_amount


# Phase config: (phase_label, priority_group, target_cover, cover_lo, cover_hi)
_PHASE_CONFIG = [
    ("L1_to_1", "Must",     1, 0.0,  0.5),
    ("L2_to_1", "Must",     1, 0.5,  1.0),
    ("L3_to_2", "Optional", 2, 1.0,  2.0),
]


def generate_tasks(sku_states, routes):
    """
    For every (SKU, warehouse) pair that falls in Layer 1/2/3,
    generate one transfer task.  Tasks are not yet allocated.
    """
    tasks = []

    for sku in sku_states:
        pack_size = sku["Pack"]

        for phase, priority_group, target_cover, cover_lo, cover_hi in _PHASE_CONFIG:
            for prefix in ("N", "B", "C"):
                wh = sku[prefix]
                cover = wh["cover"]
                avge  = wh["avge_packs"]

                # Skip if cover not in this layer's range, or no sales data
                if cover is None or not (cover_lo <= cover < cover_hi) or avge == 0:
                    continue

                required_packs = int(max(0, (target_cover - cover) * avge))
                if required_packs == 0:
                    continue

                src, transferable = select_source(prefix, sku, routes)

                # Score (higher = more urgent / better value)
                score = 0.0
                if src and required_packs > 0:
                    layer  = get_layer(cover)
                    risk   = RISK_WEIGHTS.get(layer, 0)
                    factor = NEWPORT_PRIORITY if prefix == "N" else 1.0
                    score  = (risk * avge * factor) / required_packs

                src_label = WH_LABELS.get(src, "") if src else ""
                tgt_label = WH_LABELS[prefix]

                tasks.append({
                    "Priority_Group":   priority_group,
                    "Phase":            phase,
                    "Source":           src,
                    "Target":           prefix,
                    "Source_Label":     src_label,
                    "Target_Label":     tgt_label,
                    "Transfer_Arrow":   f"{src_label} → {tgt_label}" if src else f"? → {tgt_label}",
                    "record_id":        sku["record_id"],
                    "Code":             sku["Code"],
                    "Description":      sku["Description"],
                    "Spec":             sku["Spec"],
                    "Supp":             sku["Supp"],
                    "N_Stock":          sku["N"]["raw_stock"],
                    "N_PO":             sku["N"]["raw_po"],
                    "B_Stock":          sku["B"]["raw_stock"],
                    "B_PO":             sku["B"]["raw_po"],
                    "C_Stock":          sku["C"]["raw_stock"],
                    "C_PO":             sku["C"]["raw_po"],
                    "Cover_Gap":        f"{round(cover, 2)} → {target_cover}",
                    "Avg_Sales_Packs":  avge,
                    "Required_Packs":   required_packs,
                    "Allocated_Packs":  0,
                    "Transfer_Units":   0,
                    "Transfer_Loose":   0,
                    "Transfer_Display": "",
                    "Score":            round(score, 3),
                    "Status":           "No_Source" if src is None else "Pending",
                    "Remark":           "" if src else "No route available to this warehouse today",
                    "_mode":            sku["mode"],
                    "_pack_size":       pack_size,
                    "_transferable":    transferable,
                })

    return tasks


# ── Allocation ───────────────────────────────────────────────────────

def allocate_tasks(tasks):
    """
    Group Pending tasks by (Source, Code).  When total demand exceeds the
    source's transferable packs for that SKU, sort by Score and allocate
    greedily.  Updates each task dict in-place; also returns the list.
    """
    groups = defaultdict(list)
    for task in tasks:
        if task["Status"] != "Pending":
            continue
        groups[(task["Source"], task["Code"])].append(task)

    for (_src, _code), group in groups.items():
        transferable = int(group[0]["_transferable"])
        total_demand = sum(t["Required_Packs"] for t in group)

        if total_demand <= transferable:
            for t in group:
                t["Allocated_Packs"] = t["Required_Packs"]
                t["Status"] = "Full"
        else:
            remaining = transferable
            for t in sorted(group, key=lambda x: x["Score"], reverse=True):
                if remaining <= 0:
                    t["Status"] = "Skipped"
                    t["Remark"] = f"Source stock exhausted"
                elif remaining >= t["Required_Packs"]:
                    t["Allocated_Packs"] = t["Required_Packs"]
                    t["Status"] = "Full"
                    remaining -= t["Required_Packs"]
                else:
                    t["Allocated_Packs"] = remaining
                    t["Status"] = "Partial"
                    t["Remark"] = f"Partially fulfilled ({remaining}/{t['Required_Packs']} packs)"
                    remaining = 0

    # Convert allocated packs → transfer display for every task
    for t in tasks:
        ap = t.get("Allocated_Packs", 0)
        ps = t.get("_pack_size", 1)
        if ap > 0 and ps > 0:
            u, l, d = packs_to_display(ap, ps)
            t["Transfer_Units"], t["Transfer_Loose"], t["Transfer_Display"] = u, l, d

    return tasks


# ── Cover-after calculation ──────────────────────────────────────────

def compute_cover_after(merged_df, must_tasks):
    """
    Simulate applying all Full/Partial Must transfers to current stock,
    then recompute cover per warehouse per SKU.
    Returns dict: {code: {"N_Cover_After": float|None, "B_Cover_After": ..., "C_Cover_After": ...}}
    """
    # Initialise from current stock
    state = {}   # code → {prefix: {"packs": int, "avge": int}}
    for _, row in merged_df.iterrows():
        code = str(row["Code"])
        ps = _safe_int(row.get("Pack"))
        if not ps or ps <= 0:
            continue
        wh = {}
        for prefix in ("N", "B", "C"):
            sp = parse_ab(row.get(f"{prefix}_Stock"), ps) or 0
            ap = parse_ab(row.get(f"{prefix}_Avge"),  ps) or 0
            wh[prefix] = {"packs": sp, "avge": ap}
        state[code] = wh

    # Apply Must transfers
    for t in must_tasks:
        if t["Status"] not in ("Full", "Partial"):
            continue
        code = t["Code"]
        if code not in state:
            continue
        ap  = t["Allocated_Packs"]
        src = t["Source"]
        tgt = t["Target"]
        state[code][tgt]["packs"] = state[code][tgt]["packs"] + ap
        state[code][src]["packs"] = max(0, state[code][src]["packs"] - ap)

    # Build result
    result = {}
    for code, wh in state.items():
        result[code] = {
            f"{p}_Cover_After": compute_cover(wh[p]["packs"], wh[p]["avge"])
            for p in ("N", "B", "C")
        }
    return result


# ── Transfer engine orchestration ───────────────────────────────────

_OUTPUT_COLS = [
    "record_id", "Code", "Description", "Spec", "Supp",
    "N_Stock", "N_PO", "B_Stock", "B_PO", "C_Stock", "C_PO",
    "Transfer_Arrow", "Transfer_Display", "Status", "Remark",
    "Cover_Gap", "Avg_Sales_Packs",
    "Required_Packs", "Allocated_Packs",
    "Transfer_Units", "Transfer_Loose",
]

# Display names for columns whose meaning needs clarification
_COL_RENAME = {
    "Cover_Gap":      "Cover Gap (Target WH)",
    "Avg_Sales_Packs": "Avg Sales (Target WH)",
}


def _tasks_to_df(task_list, sort_by_route=False):
    if not task_list:
        display_cols = [_COL_RENAME.get(c, c) for c in _OUTPUT_COLS]
        return pd.DataFrame(columns=display_cols)
    df = pd.DataFrame(task_list)
    present = [c for c in _OUTPUT_COLS if c in df.columns]
    df = df[present]
    if sort_by_route and "Transfer_Arrow" in df.columns and "Allocated_Packs" in df.columns:
        df = df.sort_values(["Transfer_Arrow", "Allocated_Packs"], ascending=[True, False])
    else:
        # Shortage sheet: sort by Score descending (Score kept in task dict but not output)
        if "Score" in df.columns:
            df = df.sort_values("Score", ascending=False)
    return df.rename(columns=_COL_RENAME).reset_index(drop=True)


def build_transfer_engine(merged_df, day):
    """
    Full pipeline: SKU states → task generation → allocation → cover-after.
    Returns (must_df, optional_df, shortage_df, cover_after_map).

    Note: Optional tasks are scored against original stock (conservative).
    In practice Optional is advisory, so over-estimation is acceptable.
    """
    routes = ROUTES[day]

    sku_states = compute_sku_states(merged_df)
    all_tasks  = generate_tasks(sku_states, routes)

    must_pending     = [t for t in all_tasks if t["Priority_Group"] == "Must"     and t["Status"] == "Pending"]
    optional_pending = [t for t in all_tasks if t["Priority_Group"] == "Optional" and t["Status"] == "Pending"]
    no_source_tasks  = [t for t in all_tasks if t["Status"] == "No_Source"]

    must_allocated     = allocate_tasks(must_pending)
    optional_allocated = allocate_tasks(optional_pending)

    cover_after_map = compute_cover_after(merged_df, must_allocated)

    # Shortage = No_Source + Partial + Skipped from Must (primary concern)
    shortage_tasks = (
        no_source_tasks
        + [t for t in must_allocated     if t["Status"] in ("Partial", "Skipped")]
        + [t for t in optional_allocated if t["Status"] in ("Partial", "Skipped")]
    )

    must_df     = _tasks_to_df([t for t in must_allocated     if t["Status"] in ("Full", "Partial")], sort_by_route=True)
    optional_df = _tasks_to_df([t for t in optional_allocated if t["Status"] in ("Full", "Partial")], sort_by_route=True)
    shortage_df = _tasks_to_df(shortage_tasks)

    return must_df, optional_df, shortage_df, cover_after_map


# ── Output building ──────────────────────────────────────────────────

def build_stock_overview(merged_df, cover_after_map):
    """
    Assemble the Stock_Overview sheet: one row per SKU, all three warehouses,
    current covers, and post-Must covers.
    """
    rows = []
    for _, row in merged_df.iterrows():
        code = str(row["Code"])
        ps = _safe_int(row.get("Pack"))
        if not ps or ps <= 0:
            ps = None

        def _cover(prefix):
            if not ps:
                return None
            sp = parse_ab(row.get(f"{prefix}_Stock"), ps)
            ap = parse_ab(row.get(f"{prefix}_Avge"),  ps)
            return round(compute_cover(sp or 0, ap or 0) or 0, 3) if ap else None

        ca = cover_after_map.get(code, {})

        rows.append({
            "record_id":     row["record_id"],
            "Code":          code,
            "Description":   row.get("Description", ""),
            "Spec":          row.get("Spec", ""),
            "Pack":          ps,
            "Supp":          row.get("Supp", ""),
            "N_Stock":       row.get("N_Stock", ""),
            "N_Avge":        row.get("N_Avge", ""),
            "N_Cover":       _cover("N"),
            "N_Cover_After": round(ca.get("N_Cover_After") or 0, 3) if ca else None,
            "B_Stock":       row.get("B_Stock", ""),
            "B_Avge":        row.get("B_Avge", ""),
            "B_Cover":       _cover("B"),
            "B_Cover_After": round(ca.get("B_Cover_After") or 0, 3) if ca else None,
            "C_Stock":       row.get("C_Stock", ""),
            "C_Avge":        row.get("C_Avge", ""),
            "C_Cover":       _cover("C"),
            "C_Cover_After": round(ca.get("C_Cover_After") or 0, 3) if ca else None,
        })

    return pd.DataFrame(rows)


def write_output(overview_df, must_df, optional_df, shortage_df, output_path):
    """Write the four-sheet Excel output."""
    output_path = Path(output_path).expanduser().resolve()
    with pd.ExcelWriter(output_path, engine="openpyxl", mode="w") as writer:
        overview_df.to_excel(writer,  sheet_name="Stock_Overview",   index=False)
        must_df.to_excel(writer,      sheet_name="Must_Transfer",     index=False)
        optional_df.to_excel(writer,  sheet_name="Optional_Transfer", index=False)
        shortage_df.to_excel(writer,  sheet_name="Shortage_Report",   index=False)
    return output_path


# ── CLI ──────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Transport Automation V2 — reads OneWeekOver xlsx, outputs transfer recommendations."
    )
    parser.add_argument("input_path", help="Path to OneWeekOver *.xlsx file")
    parser.add_argument(
        "--day",
        choices=["monday", "wednesday", "saturday"],
        required=True,
        help="Today's delivery day — determines which transfer routes are active",
    )
    parser.add_argument(
        "-o", "--output-dir",
        default=None,
        help="Output directory (default: same folder as input file)",
    )
    args = parser.parse_args()

    input_path = Path(args.input_path).expanduser().resolve()
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    out_dir = Path(args.output_dir).expanduser().resolve() if args.output_dir else input_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    output_path = out_dir / f"{input_path.stem}_transfer_v2.xlsx"

    print(f"Reading: {input_path}")
    merged_df = merge_warehouses(str(input_path))
    print(f"  Merged {len(merged_df)} SKUs across 3 warehouses")

    print(f"Running transfer engine for {args.day}...")
    must_df, optional_df, shortage_df, cover_after_map = build_transfer_engine(merged_df, args.day)

    overview_df = build_stock_overview(merged_df, cover_after_map)

    saved = write_output(overview_df, must_df, optional_df, shortage_df, output_path)

    print(f"\nDone. Output: {saved}")
    print(f"  Stock_Overview rows:   {len(overview_df)}")
    print(f"  Must_Transfer rows:    {len(must_df)}")
    print(f"  Optional_Transfer rows:{len(optional_df)}")
    print(f"  Shortage_Report rows:  {len(shortage_df)}")


if __name__ == "__main__":
    main()
