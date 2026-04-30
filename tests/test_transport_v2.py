import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from transport_automation_v2 import parse_ab, compute_cover, packs_to_display, get_layer, _safe_int

# ── parse_ab ──────────────────────────────────────────────────────────
def test_parse_ab_normal():
    assert parse_ab("3/2", 60) == 182        # 3*60+2

def test_parse_ab_zero_boxes():
    assert parse_ab("0/6", 60) == 6          # 0*60+6

def test_parse_ab_zero_loose():
    assert parse_ab("16/0", 1) == 16         # 16*1+0

def test_parse_ab_negative_a_treated_as_zero():
    assert parse_ab("-1/5", 60) == 5         # negative A → 0; 0*60+5

def test_parse_ab_empty():
    assert parse_ab("", 60) is None

def test_parse_ab_no_slash():
    assert parse_ab("12", 60) is None

def test_parse_ab_none():
    assert parse_ab(None, 60) is None

# ── compute_cover ────────────────────────────────────────────────────
def test_compute_cover_normal():
    assert compute_cover(6, 6) == 1.0

def test_compute_cover_zero_stock():
    assert compute_cover(0, 6) == 0.0

def test_compute_cover_zero_avge():
    assert compute_cover(6, 0) is None

def test_compute_cover_zero_both():
    assert compute_cover(0, 0) is None

# ── packs_to_display ─────────────────────────────────────────────────
def test_packs_to_display_full_boxes_and_loose():
    assert packs_to_display(65, 60) == (1, 5, "1u+5p")

def test_packs_to_display_exact_boxes():
    assert packs_to_display(60, 60) == (1, 0, "1u")

def test_packs_to_display_only_loose():
    assert packs_to_display(5, 60) == (0, 5, "5p")

def test_packs_to_display_zero():
    assert packs_to_display(0, 60) == (0, 0, "0p")

# ── get_layer ────────────────────────────────────────────────────────
def test_get_layer_1():   assert get_layer(0.3) == 1
def test_get_layer_2():   assert get_layer(0.7) == 2
def test_get_layer_3():   assert get_layer(1.5) == 3
def test_get_layer_4():   assert get_layer(2.0) == 4
def test_get_layer_none():assert get_layer(None) == 4

# ── clean_warehouse_sheet (integration smoke test) ────────────────────
def test_clean_warehouse_sheet_returns_expected_columns():
    from transport_automation_v2 import clean_warehouse_sheet
    FILE = "/Users/xuyali/Documents/个人资料/Work/自媒体/Total Asia/Transport/OneWeekOver   2026-04-16.xlsx"
    df = clean_warehouse_sheet(FILE, "1")
    assert "Code" in df.columns
    assert "Avge" in df.columns
    assert "Stock" in df.columns
    assert "Pack" in df.columns
    assert len(df) > 100          # real file has hundreds of SKUs
    # No repeated header rows
    assert not (df["Code"] == "Code").any()
    # Code is a string
    assert df["Code"].dtype == object

def test_merge_warehouses_has_all_prefixes():
    from transport_automation_v2 import merge_warehouses
    FILE = "/Users/xuyali/Documents/个人资料/Work/自媒体/Total Asia/Transport/OneWeekOver   2026-04-16.xlsx"
    df = merge_warehouses(FILE)
    for col in ["N_Stock", "N_Avge", "B_Stock", "B_Avge", "C_Stock", "C_Avge"]:
        assert col in df.columns, f"Missing column: {col}"
    assert "record_id" in df.columns
    assert "Code" in df.columns
    assert len(df) > 100

# ── compute_sku_states / classify mode ───────────────────────────────
def _make_merged_row(n_stock, n_avge, b_stock, b_avge, c_stock, c_avge, pack=60):
    """Helper: build a one-row merged_df."""
    import pandas as pd
    return pd.DataFrame([{
        "record_id": "1", "Code": "TEST", "Description": "Test",
        "Spec": "", "Pack": str(pack), "Supp": "",
        "N_Stock": n_stock, "N_Avge": n_avge,
        "B_Stock": b_stock, "B_Avge": b_avge,
        "C_Stock": c_stock, "C_Avge": c_avge,
    }])

def test_sku_state_normal_mode():
    from transport_automation_v2 import compute_sku_states
    # Each warehouse: 120 packs stock, 60 packs/week avge → cover=2 each → NORMAL
    df = _make_merged_row("2/0","1/0","2/0","1/0","2/0","1/0", pack=60)
    states = compute_sku_states(df)
    assert states[0]["mode"] == "normal"

def test_sku_state_yellow_mode():
    from transport_automation_v2 import compute_sku_states
    # N=30p stock (cover=0.5), B=30p, C=60p → need1=(0.5*60)+(0.5*60)=60, need2=(1.5+1.5+1)*60=240
    # total=120, 120>=60 (not red), 120<240 (yellow)
    df = _make_merged_row("0/30","1/0","0/30","1/0","1/0","1/0", pack=60)
    states = compute_sku_states(df)
    assert states[0]["mode"] == "yellow"

def test_sku_state_red_mode():
    from transport_automation_v2 import compute_sku_states
    # N: 0p, B: 0p, C: 10p; avge=60p each → total=10, need_cover1=60+60+50=170 → RED
    df = _make_merged_row("0/0","1/0","0/0","1/0","0/10","1/0", pack=60)
    states = compute_sku_states(df)
    assert states[0]["mode"] == "red"

# ── generate_tasks ───────────────────────────────────────────────────
def _make_state(n_cover, b_cover, c_cover, avge_packs=60, pack=60, mode="normal"):
    """Helper: build a minimal sku_state dict."""
    def wh(cover):
        sp = int((cover or 0) * avge_packs)
        return {"stock_packs": sp, "avge_packs": avge_packs, "cover": cover}
    return {
        "record_id": "1", "Code": "X", "Description": "X",
        "Spec": "", "Pack": pack, "Supp": "",
        "N": wh(n_cover), "B": wh(b_cover), "C": wh(c_cover),
        "mode": mode,
    }

def test_generate_tasks_layer1_creates_must_task():
    from transport_automation_v2 import generate_tasks, ROUTES
    # N cover=0.3 (Layer 1), B and C cover=3 (safe sources)
    sku = _make_state(n_cover=0.3, b_cover=3.0, c_cover=3.0)
    tasks = generate_tasks([sku], ROUTES["monday"])
    must = [t for t in tasks if t["Priority_Group"] == "Must" and t["Target"] == "N"]
    assert len(must) >= 1
    assert must[0]["Phase"] == "L1_to_1"
    assert must[0]["Target_Cover"] == 1

def test_generate_tasks_layer4_no_task():
    from transport_automation_v2 import generate_tasks, ROUTES
    # All warehouses cover >= 2 → no tasks
    sku = _make_state(n_cover=3.0, b_cover=3.0, c_cover=3.0)
    tasks = generate_tasks([sku], ROUTES["monday"])
    assert len(tasks) == 0

def test_generate_tasks_no_source_marked():
    from transport_automation_v2 import generate_tasks, ROUTES
    # Wednesday: N→C, C→N, N→B, B→N.  C needs stock but only N can reach C.
    # N has cover=0 → no transferable stock
    sku = _make_state(n_cover=0.0, b_cover=3.0, c_cover=0.3, mode="red")
    tasks = generate_tasks([sku], ROUTES["wednesday"])
    c_tasks = [t for t in tasks if t["Target"] == "C"]
    assert all(t["Status"] == "No_Source" for t in c_tasks)

# ── allocate_tasks ───────────────────────────────────────────────────
def _pending_task(src, tgt, code, required, score, transferable, pack_size=60):
    return {
        "Priority_Group": "Must", "Phase": "L1_to_1",
        "Source": src, "Target": tgt, "Source_Label": src, "Target_Label": tgt,
        "Transfer_Arrow": f"{src} → {tgt}",
        "record_id": "1", "Code": code, "Description": code,
        "Spec": "", "Supp": "",
        "Current_Cover": 0.3, "Target_Cover": 1,
        "Avg_Sales_Packs": 60,
        "Required_Packs": required, "Allocated_Packs": 0,
        "Transfer_Units": 0, "Transfer_Loose": 0, "Transfer_Display": "",
        "Score": score, "Status": "Pending", "Remark": "",
        "_mode": "normal", "_pack_size": pack_size, "_transferable": transferable,
    }

def test_allocate_no_competition_all_full():
    from transport_automation_v2 import allocate_tasks
    # Source B has 100 transferable for SKU X; only one task needs 30
    t = _pending_task("B", "N", "X", required=30, score=10.0, transferable=100)
    result = allocate_tasks([t])
    assert result[0]["Status"] == "Full"
    assert result[0]["Allocated_Packs"] == 30

def test_allocate_competition_high_score_wins():
    from transport_automation_v2 import allocate_tasks
    # Source B has 40 transferable for SKU X; two tasks need 30 each → only first (high score) fits fully
    t1 = _pending_task("B", "N", "X", required=30, score=20.0, transferable=40)
    t2 = _pending_task("B", "C", "X", required=30, score=5.0,  transferable=40)
    result = allocate_tasks([t1, t2])
    full   = [t for t in result if t["Status"] == "Full"]
    skipped_or_partial = [t for t in result if t["Status"] in ("Partial", "Skipped")]
    assert len(full) == 1
    assert full[0]["Score"] == 20.0
    assert len(skipped_or_partial) == 1

def test_allocate_partial_when_some_left():
    from transport_automation_v2 import allocate_tasks
    # transferable=50; t1 needs 30 (score 20) → 20 left; t2 needs 30 (score 5) → partial 20
    t1 = _pending_task("B", "N", "X", required=30, score=20.0, transferable=50)
    t2 = _pending_task("B", "C", "X", required=30, score=5.0,  transferable=50)
    result = allocate_tasks([t1, t2])
    partial = [t for t in result if t["Status"] == "Partial"]
    assert len(partial) == 1
    assert partial[0]["Allocated_Packs"] == 20

def test_allocate_sets_transfer_display():
    from transport_automation_v2 import allocate_tasks
    # 65 packs allocated, pack_size=60 → "1u+5p"
    t = _pending_task("B", "N", "X", required=65, score=10.0, transferable=200, pack_size=60)
    result = allocate_tasks([t])
    assert result[0]["Transfer_Display"] == "1u+5p"
    assert result[0]["Transfer_Units"] == 1
    assert result[0]["Transfer_Loose"] == 5
