# Transfer Engine Design (V1.5 Updated)

## Key Updates

### 1. Competition Logic
- Tasks only compete when they share:
  - Same transport segment, OR
  - Same source warehouse AND insufficient transferable inventory

### 2. Transport Segments (Corrected)
- B → N: (B→N + B→C) ≤ 50
- N → C: (B→C + N→C) ≤ 50
- C → N: (C→N + C→B) ≤ 50
- N → B: (C→B + N→B) ≤ 50

### 3. Source Warehouse Constraint
Only applies when:
Total outgoing demand > transferable inventory

Transferable inventory:
- Yellow mode: maintain Cover > 2
- Red mode: maintain Cover > 1

### 4. Multi-SKU Coupling
All tasks in same layer form a task pool, but competition is conditional (not global)

### 5. Integer Handling
- Fractional pallets for scoring
- Ceil per SKU-route for execution
- Re-check constraints after rounding

---

## Summary

The system is:
- Layer-based (Cover thresholds)
- Task-based (SKU + route)
- Segment-constrained
- Conditionally source-constrained

Goal:
Maximize minimum Cover while respecting logistics constraints.
