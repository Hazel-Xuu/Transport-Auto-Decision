# Warehouse Transfer Automation

A Python tool that reads weekly ERP stock data across three warehouses and automatically generates prioritised transfer recommendations to balance inventory.

Built for a UK food distributor with three sites: **NewPort**, **Bristol**, and **Cardiff**.

---

## Problem

Each week, stock levels across the three warehouses diverge. Some sites run critically low while others hold excess. Manually deciding what to transfer, to where, and in what quantity takes significant time and is prone to error.

---

## Solution

This tool reads the ERP export, calculates cover (weeks of stock remaining) for every SKU at every warehouse, then runs a scored transfer engine to produce three outputs:

- **Must Transfer** — shipments needed to bring cover ≥ 1 week (urgent)
- **Optional Transfer** — shipments to bring cover ≥ 2 weeks (recommended)
- **Shortage Report** — SKUs where no source warehouse can supply the shortfall

---

## How It Works

### Stock format
ERP data uses an `A/B` format where `A` = boxes and `B` = loose packs:
```
total_packs = A × pack_size + B
cover       = stock_packs / avg_weekly_sales_packs
```

### Risk layers
| Cover | Layer | Priority |
|-------|-------|----------|
| < 0.5 week | Layer 1 | Critical |
| 0.5 – 1 week | Layer 2 | Urgent |
| 1 – 2 weeks | Layer 3 | Optional |
| ≥ 2 weeks | Layer 4 | No action |

### Transfer scoring
Tasks compete for limited source stock. Higher score = allocated first:
```
score = (risk_weight × avg_sales × newport_factor) / required_packs
```
NewPort receives a 1.1× priority multiplier as the primary distribution hub.

### Routes by delivery day
| Day | Available routes |
|-----|-----------------|
| Monday | N↔B, N↔C, B↔C |
| Wednesday | N↔C, N↔B |
| Saturday | B→N, N↔C |

---

## Usage

```bash
pip install -r requirements.txt

python transport_automation_v2.py "path/to/OneWeekOver.xlsx" --day monday
# --day choices: monday, wednesday, saturday
```

**Input:** `.xlsx` file with three sheets — `1` (NewPort), `4` (Bristol), `6` (Cardiff)  
**Output:** `*_transfer_v2.xlsx` with four sheets: `Stock_Overview`, `Must_Transfer`, `Optional_Transfer`, `Shortage_Report`

Try it with the included sample data:
```bash
python transport_automation_v2.py sample_data.xlsx --day monday
```

---

## Output columns (transfer sheets)

`record_id` · `Code` · `Description` · `Spec` · `Supp` · `N_Stock` · `N_PO` · `B_Stock` · `B_PO` · `C_Stock` · `C_PO` · `Transfer_Arrow` · `Transfer_Display` · `Status` · `Remark` · `Cover Gap (Target WH)` · `Avg Sales (Target WH)` · `Required_Packs` · `Allocated_Packs` · `Transfer_Units` · `Transfer_Loose`

---

## Files

| File | Description |
|------|-------------|
| `transport_automation_v2.py` | Main V2 script |
| `transport_automation.py` | V1 script (single-sheet `.xls` format) |
| `tests/test_transport_v2.py` | Unit tests for core calculation functions |
| `sample_data.xlsx` | Anonymous sample input (15 SKUs, 3 warehouses) |
| `Transfer.md` | Transfer engine design notes |
| `TransportFlowChart.md` | Business logic flow (Chinese) |

---

## Requirements

- Python 3.10+
- pandas ≥ 2.0
- openpyxl ≥ 3.1
