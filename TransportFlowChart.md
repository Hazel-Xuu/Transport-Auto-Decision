开始
  ↓
【输入数据】
- 三仓库存（Unit）
- Cover（C / N / B）
- Avg（销量）
- Pack（用于计算Cover）
- 当前调货日（周一 / 周三 / 周六）
  ↓
【Step 0：系统性短缺判断】
  ├─ 若三仓总库存无法满足全部 Cover ≥1
  │     → 标记红色短缺
  │     → 进入“抢救模式”（仍继续调货）
  │
  ├─ 若无法满足全部 Cover ≥2
  │     → 标记黄色模式
  │
  └─ 否则
        → 正常模式
  ↓
【Step 1：确定当天可执行调货路径】
（根据调货日）
  ↓
【Step 2：计算每仓每SKU Cover】
  ↓
【Step 3：分层（风险分级）】
  ├─ Layer 1：Cover < 0.5
  ├─ Layer 2：0.5 ≤ Cover < 1
  ├─ Layer 3：1 ≤ Cover < 2
  └─ Layer 4：≥2（不处理）
  ↓
========================================
【Phase A：生成“保底调货方案”（Cover → 1）】
========================================
  ↓
for Layer in [Layer1, Layer2]:
    ↓
    【Step A1：生成目标需求】
    - Layer1：补到 Cover = 1
    - Layer2：补到 Cover = 1
    ↓
    【Step A2：生成调拨任务】
    每个任务：
    (SKU, source → target, 需求Unit)
    ↓
    【Step A3：筛选可执行任务】
    条件：
    - 路径允许
    - 源仓调后：
        黄色模式 → Cover > 2
        红色模式 → Cover > 1
    ↓
    【Step A4：同源仓内资源分配（关键）】
    若 source 仓库存不足：
        ↓
        对该 source 的所有任务：
            计算 Score：
            Score = Risk × Avg / 需求量
        ↓
        按 Score 排序
        ↓
        逐个分配库存（直到 source 用完）
    ↓
    【Step A5：执行调拨】
    更新库存 & Cover
  ↓
【得到：保底调货清单（Must Do）】
  ↓
========================================
【Phase B：生成“增强调货方案”（Cover → 2）】
========================================
  ↓
【Step B1：筛选 1 ≤ Cover < 2 的仓】
  ↓
【Step B2：生成调拨任务（补到 Cover = 2）】
  ↓
【Step B3：评分排序】
Score = Risk × Avg / 需求量
（Risk 此时较低）
  ↓
【Step B4：按 Score 排序输出】
（不自动执行）
  ↓
【得到：增强调货清单（Optional）】
  ↓
========================================
【输出结果】
========================================
  ↓
输出两张表：

1️⃣ Must_Transfer_List（保底方案）
- 优先执行
- 目标：Cover ≥1

2️⃣ Optional_Transfer_List（增强方案）
- 按优先级排序
- 人工根据装车情况选择执行

  ↓
结束