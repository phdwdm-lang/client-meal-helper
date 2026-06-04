---
name: client-meal-helper
description: 客户每日配餐助手（2.0）。每天帮客户维护主簿（用户档案 + 每日标准餐 + 订单流水），按客户预算自动反推缺失的营养目标，生成配餐方用的汇总表和番茄标签网站用的打印标签表。本地优先，无外部依赖。Use when the user needs to record daily meal orders, record standard meals, scale standard meal weights by user target calories, edit the main workbook through AI-driven create-user / update-user / create-order / delete-order / ai-estimate-meal commands, generate per-day 汇总表 and per-slot 标签表 workbooks, dry-run diffs, or list day-level output files. Backed by a local 配餐工作表.xlsx (long-lived) and 汇总表/年-月/ + 标签表/年-月/ (per-day exports). 支持 slot-scoped 评估 (2.1: 单餐用户也能 create-order 该餐次, 不再被另一餐的 3 必填 = "未定" 卡住).
---

# Client Meal Helper（客户配餐助手）— 2.0

帮客户每天维护本地主簿（用户档案 + 订单流水 + 每日标准餐），按客户给的每日可摄入热量自动反推缺失的营养目标，再生成配餐方用的汇总表和番茄标签网站用的打印标签表。本地优先，无外部依赖。

**2.0 关键设计**（跟 1.0 时代不同）：
- **3 sheet 长期维护**（用户档案 / 订单流水 / 每日标准餐），不再合并
- **一餐一行**（订单流水中 1 用户 1 天 2 餐 = 2 行），不再用 `|` 分隔餐次
- **8 客户告知的必填字段**（用户姓名 + 午/晚目标热量 + 午/晚配送地址 + 午/晚配送时间 + 联系电话；用户编号 AI 自动分配）；客户可以填"未定"占位但 create-order 前必须补成真值
- **AI 不自动反推必填值**：必填字段缺失时 AI 主动反问客户拿真值（1.0 的 infer_missing_target_kcal 公式不再调用）

**2.1 slot-scoped check (相对 2.0 的扩展)**: `create-order` 的阻断范围从 "global 8 必填全 ok" 改成 "该餐次的 3 必填 (目标热量+地址+时间) + 联系电话 (4 字段) 全 ok". `get-user` 新增 `可录入订单(午餐)` / `可录入订单(晚餐)` per-slot flag, 老的 `可录入订单` (global) 保留作为 "标准档案齐" 标志. 目的: 解决单餐用户 (e.g. 小寒只订午餐, 晚餐 3 必填 = "未定") 被错误阻断的本餐下单. 详见下文 "必填状态评估" 章节 + Red Lines #14.

## 第一次使用（客户是 AI 新手）

Mavis 第一次跑任何命令前先问客户："你希望把配餐文件存在哪里？" 客户回答后调：

```bash
python scripts/init_meal_workbook.py --workspace <客户给的路径>
```

这条路会自动：
- 创建主簿 `配餐工作表.xlsx`（含 **3 sheet**：用户档案 / 订单流水 / 每日标准餐）
- 把工作区路径记到 `~/.client-meal-helper/state.json`
- 后续所有命令不传 `--workspace` 也行，自动从 state.json 读

工作区目录结构：
```text
<客户路径>/                              ← 客户选的工作区（"你希望把配餐文件存在哪里？"）
  配餐工作表.xlsx                       ← 主簿（3 sheet），客户长期维护
  汇总表/
    2026-05/
      2026-05-26_汇总表.xlsx            ← 按天生成
  标签表/
    2026-05/
      2026-05-26_午餐_标签表.xlsx       ← 按天+餐次生成
```

后续流程在客户工作区里跑（init 时已经自动创建主簿 + 记路径）。

## Core Idea

This skill is local-first. No external spreadsheet / document / API is used. Business data lives only in `配餐工作表.xlsx` (long-lived) plus per-day export workbooks under `汇总表/yyyy-MM/` and `标签表/yyyy-MM/`. JSON files are skill configuration / schema hints only — never business data.

```text
配餐工作区/
  配餐工作表.xlsx                       ← Long-lived main workbook (3 sheets)
    ├─ 用户档案                          (edited by customer or by Mavis via commands)
    ├─ 订单流水                          (edited by Mavis via create-order / delete-order)
    └─ 每日标准餐                          (edited by customer or Mavis; AI can estimate nutrients)
  汇总表/
    2026-05/
      2026-05-26_汇总表.xlsx            ← One per day, sheets 2026-05-26 午餐 / 晚餐
  标签表/
    2026-05/
      2026-05-26_午餐_标签表.xlsx       ← One per (day, 餐次)
      2026-05-26_晚餐_标签表.xlsx
```

The main workbook is **deliberately empty of the `配餐计划汇总表` sheet**. The two-section template lives only as the in-code constant `MAIN_SUMMARY_TEMPLATE_ROWS` in `scripts/meal_workbook_excel.py` and is used by `generate_summary.py` when writing per-day files. This keeps the long-lived main workbook focused on the data the customer actually edits.

## 3 Sheet 字段定义

### 用户档案（18 列：9 必填列 + 9 非必填列；其中 8 必填字段需客户告知, 用户编号 AI 自动分配, 不算 8 个之一）

| # | 字段 | 必填？ | 备注 |
|---|------|--------|------|
| 1 | 用户编号 | ✅ | AI 自动分配 U001/U002...，客户不传时自动递增 |
| 2 | 用户姓名 | ✅ | 没有姓名不算建档；不能是"未定" |
| 3 | 性别 | ❌ | 可空 |
| 4 | 年龄 | ❌ | 可空 |
| 5 | 身高cm | ❌ | 可空 |
| 6 | 体重kg | ❌ | 可空 |
| 7 | BMI | ❌ | 可空（不让 AI 用身高体重推算） |
| 8 | 体脂率% | ❌ | 可空 |
| 9 | 忌口 | ❌ | 可空 |
| 10 | 每日可摄入热量kcal | ❌ | 可空（参考值，不参与订单前置检查） |
| 11 | **午餐目标热量kcal** | ✅ | 必填，AI **不自动反推**，缺时主动反问客户拿真值 |
| 12 | **晚餐目标热量kcal** | ✅ | 同上 |
| 13 | **午餐配送地址** | ✅ | 同上 |
| 14 | **晚餐配送地址** | ✅ | 同上 |
| 15 | **午餐配送时间** | ✅ | 同上 |
| 16 | **晚餐配送时间** | ✅ | 同上 |
| 17 | **联系电话** | ✅ | 同上 |
| 18 | 备注 | ❌ | 可空（健身房归属等） |

**关键规则**：8 必填字段 (用户编号 AI 自动分配, 不算 8 个之一) 如果客户**没明说**，AI **必须主动反问**拿到值（可以是"未定"占位），**不能**用任何公式/规则自动填入。

### 订单流水（10 列，一餐一行）

| # | 字段 | 性质 |
|---|------|------|
| 1 | 订单编号 | 唯一主键 `ORD-YYYYMMDD-U001-L/D`（L=午餐, D=晚餐）|
| 2 | 订餐日期 | YYYY-MM-DD |
| 3 | 用户编号 | 引用用户档案 |
| 4 | 用户姓名 | 引用用户档案 |
| 5 | 订餐餐次 | **单值**（午餐 OR 晚餐，不再用 `|` 分隔）|
| 6 | 本餐目标热量kcal | 默认从档案带（午/晚目标热量），可单次覆盖 |
| 7 | 配送地址 | 默认从档案带（午/晚配送地址），可单次覆盖 |
| 8 | 配送时间 | 默认从档案带（午/晚配送时间），可单次覆盖 |
| 9 | 联系电话 | 从档案带，可单次覆盖 |
| 10 | 用户备注 | 临时备注（区别于档案的"备注"持久备注）|

### 每日标准餐（12 列，沿用 1.0 不变）

| # | 字段 |
|---|------|
| 1 | 日期 |
| 2 | 餐次 |
| 3 | 标准餐名称 |
| 4 | 标准餐热量kcal |
| 5 | 食物名称 |
| 6 | 食物类别 |
| 7 | 标准重量g |
| 8 | 每100g热量kcal |
| 9 | 每100g蛋白质g |
| 10 | 每100g脂肪g |
| 11 | 每100g碳水化合物g |
| 12 | 备注 |

每 (日期, 餐次) 一份套餐，每份套餐 1-N 个食物行。

## 必填状态评估（核心 2.0 概念 + 2.1 slot-scoped 扩展）

每个用户的 8 客户告知的必填字段，AI 用三态评估：

| 状态 | 含义 | create-order 阻断？ |
|------|------|---------------------|
| **ok** | 客户告知了真值 | ❌ 不阻断 |
| **placeholder** | 客户填了"未定"占位符 | ✅ 阻断 |
| **missing** | 字段为空，客户没给 | ✅ 阻断 |

### 全局评估 vs 按餐次评估 (2.1 起)

`get-user` 输出两类 flag, 含义不同:

| Flag | 含义 | 用途 |
|------|------|------|
| `可录入订单` (global) | 8 必填 (用户姓名 + 午晚 6 字段 + 电话) **都** ok | "标准档案齐" 标志, 客户 wrapper 用 |
| `可录入订单(午餐)` | 午餐 3 必填 (目标热量/配送地址/配送时间) **+ 联系电话** 都 ok | create-order 下单判断 |
| `可录入订单(晚餐)` | 晚餐 3 必填 (目标热量/配送地址/配送时间) **+ 联系电话** 都 ok | create-order 下单判断 |

`create-order` 用 **slot-scoped** 评估 (该餐次的 3 必填 + 联系电话 = 4 字段), 不用 global 8 必填 (用户编号 AI 自动分配, 不算 8 个之一). **目的**: 解决单餐用户场景 — 用户只订一餐时, 另一餐的 3 必填 = "未定" 不再卡本餐下单 (跟"一餐一行" 数据模型对齐).

`可录入订单 = (所有 8 必填都 ok)`. Mavis 拿到 `可录入订单=false` 后必须：
1. **告知客户**："您的档案还差 N 个必填项, 不能录入订单, 请先补全."
2. **逐项反问**客户拿真值
3. 拿到值后调 `update-user --user-id <U00X> --<字段> <值>` 补齐
4. 全部补齐后 AI 才能 `create-order` 录入订单

`可录入订单(午餐) = false` 时 (但 global = true 不会发生, 通常是单餐用户): Mavis 反问"午餐目标热量 / 午餐配送地址 / 午餐配送时间" 这 3 项; `create-order` 阻断时 JSON 返回 `缺哪些字段` 列表也是 per-slot, 供 Mavis 精准反问.

## 订单编号格式

`ORD-{YYYYMMDD}-{用户编号}-{L|D}`

例子：
- `ORD-20260526-U001-L` = 2026-05-26 张三的午餐
- `ORD-20260526-U001-D` = 2026-05-26 张三的晚餐

**稳定性**：订单编号是主键，改单不重新生成。删除订单后重新 create 可重用同一编号。

## Command Index

All commands are stable CLI entry points Mavis calls. Use them; do not write ad-hoc scripts.

**Workspace path convention**: 任何命令不传 `--workspace` 时，会自动从 `~/.client-meal-helper/state.json` 读 init 时记的路径（见上文第一次使用章节）。命令第一次跑时是 init；之后所有命令都不需要重复传路径。

### Lifecycle / inspection

| Command | Purpose |
| --- | --- |
| `python scripts/init_meal_workbook.py --workspace <ws> [--overwrite]` | Create an empty `配餐工作表.xlsx` with the three required sheets. **第一次使用必跑，把 <ws> 持久化到 state.json。** |
| `python scripts/inspect_meal_workbook.py [--workspace <ws>]` | Print sheet names, row counts, and required headers. |
| `python scripts/manage_meal_data.py ... validate [--date YYYY-MM-DD] [--meal-slot 午餐\|晚餐]` | Validate workbook structure for a target date. |

### 用户档案

| Command | Purpose |
| --- | --- |
| `manage_user_archive.py ... list-users [--user-id] [--user-name]` | List user archive rows with `✅/⚠️` status flags. |
| `manage_user_archive.py ... get-user --user-id <U001> \| --user-name <张三>` | Get one user with 必填状态评估 (ok/placeholder/missing) + `可录入订单` (global 8 必填齐? 2.1 保留为"标准档案齐" 标志) + `可录入订单(午餐)` / `可录入订单(晚餐)` (2.1 新增, per-slot 4 必填齐?) + `占位字段`/`空缺字段` 列表 (含 `占位字段(午餐)` / `占位字段(晚餐)` per-slot 详情). |
| `manage_user_archive.py ... create-user --用户姓名 ... [其他字段...]` | **建档**。必填字段可空/可"未定"，不会拒绝（让 AI 反问循环在外面跑）。用户编号不传时 AI 自动分配 U001/U002... |
| `manage_user_archive.py ... update-user --user-id <U001> \| --user-name <张三> [--<字段> <值>...]` | **改字段**。至少传 1 个要改的字段。必填字段不允许从有值改成空，不允许改成"未定"。 |

### 订单流水

| Command | Purpose |
| --- | --- |
| `manage_orders.py ... list-orders [--订餐日期] [--用户编号] [--餐次 午餐\|晚餐]` | List order rows with filtering. |
| `manage_orders.py ... create-order --订餐日期 <YYYY-MM-DD> --用户编号 <U001> --餐次 <午餐\|晚餐> [--本餐目标热量kcal] [--配送地址] [--配送时间] [--联系电话] [--用户备注]` | **下单**。自动从用户档案带 5 个字段（午/晚目标热量+地址+时间+电话），客户可单次覆盖。**前置检查 (2.1 slot-scoped)**: 该餐次的 3 必填 (目标热量+地址+时间) + 联系电话 (4 字段) 全 ok 才能下单, 否则返回 `状态: "档案不齐"` + `缺哪些字段` (per-slot) + `可录入订单(该餐次)=false`。订单编号自动生成 `ORD-YYYYMMDD-U001-L/D`。单餐用户场景 (e.g. 小寒只订午餐, 晚餐 3 必填 = "未定") 不再被卡。 |
| `manage_orders.py ... delete-order --订单编号 <ORD-20260526-U001-L>` | **取消订单**。按订单编号删除。 |

### 每日标准餐

| Command | Purpose |
| --- | --- |
| `manage_meal_data.py ... list-standard-meal --日期 ... --餐次 ...` | List standard-meal food rows for a slot. |
| `manage_meal_data.py ... replace-standard-meal --日期 ... --餐次 ... --标准餐名称 ... --标准餐热量kcal ... --foods-json <path>` | Replace the whole standard meal for a date+slot. |
| `manage_meal_data.py ... delete-standard-meal --日期 ... --餐次 ...` | Delete the standard meal for a date+slot. |
| `manage_meal_data.py ... ai-estimate-meal --日期 ... --餐次 ... --标准餐名称 ... --foods-json <path> [--allow-unknown]` | Estimate per-100g nutrients for a list of `{食物名称, 食物类别, 标准重量g}` using a local lookup table of 31 common foods, write rows tagged `备注="AI估算，待核验"`. |

### Generation (in-place aware)

| Command | Purpose |
| --- | --- |
| `python scripts/generate_summary.py [--workspace <ws>] --target-date YYYY-MM-DD [--meal-slots 午餐,晚餐] [--dry-run]` | Generate or **in-place update** `汇总表/年-月/YYYY-MM-DD_汇总表.xlsx`. Data source: 订单流水 + 每日标准餐. 按 (订餐日期, 餐次) 聚合订单. Each slot is a separate sheet. 输出排序按用户编号升序. With `--dry-run`, prints the structured diff to stdout and writes nothing. |
| `python scripts/generate_labels.py [--workspace <ws>] --target-date YYYY-MM-DD [--meal-slots 午餐,晚餐] [--dry-run]` | Same shape, but writes one `标签表/年-月/YYYY-MM-DD_<餐次>_标签表.xlsx` per slot. 7 列 (含订餐日期). |
| `manage_meal_data.py ... list-day-output --日期 YYYY-MM-DD` | Show which 汇总表 / 标签表 files exist for a given date. |

## Mavis 编排（典型场景）

```mermaid
flowchart TD
    A[客户在 minimax 里说话] --> B{Mavis 解析意图}
    B -->|录入订餐| C[get-user 查档案]
    C --> C1{该餐次 3 必填 + 联系电话 ok?<br/>可录入订单 餐次 = true?}
    C1 -->|false| C2[反问客户补该餐次必填]
    C2 --> C3[update-user 补齐]
    C3 --> C1
    C1 -->|true| C4[create-order --餐次]
    C4 --> L[等下次]

    B -->|录入用户| M[create-user]
    M --> M1{必填都有?}
    M1 -->|否| M2[反问客户补 → update-user 循环]
    M1 -->|是| M3[回执档案齐]
    M2 --> L
    M3 --> L

    B -->|录入标准餐| E[replace-standard-meal 或 ai-estimate-meal]
    E --> E1{客户给了营养要素?}
    E1 -->|是| E2[replace-standard-meal]
    E1 -->|否| E3[ai-estimate-meal]
    E2 --> E4[问客户确认食材清单/估算]
    E3 --> E5{有 unknown 食物?}
    E5 -->|是| E6[回 unknown_foods 给 Mavis 翻译]
    E5 -->|否| E7[写入主簿 + 备注 AI估算]
    E4 --> L
    E6 --> L
    E7 --> L

    B -->|生成/更新汇总| F[validate → generate-summary --dry-run → 翻译 diff → 客户确认 → generate-summary]
    F --> F1[validate --date ...]
    F1 --> F2{必填缺失?}
    F2 -->|是| F3[问客户补;循环]
    F2 -->|否| F4[generate-summary --dry-run]
    F4 --> F5[翻译 diff 给客户]
    F5 --> F6{客户确认?}
    F6 -->|否| F7[不执行,等下次]
    F6 -->|是| F8[generate-summary 真改]
    F8 --> F9[同样流程给 generate-labels]
    F9 --> L
```

#### ASCII 版本流程图 (2.2 起, WPS/纯文本渲染器友好)

> GitHub/Obsidian 用户看上面 mermaid; WPS/不支持 mermaid 的渲染器看下面 ASCII.

```text
客户在 minimax 里说话
        │
        ▼
  Mavis 解析意图
        │
   ┌────┼────┬──────────┬─────────────────┐
   ▼    ▼    ▼          ▼                 ▼
 录入   录入  录入       录入              生成
 订餐   用户  标准餐     用户 +            /更新
        │    │          标准餐            汇总
        │    │          (一次多)          │
        ▼    ▼                            ▼
get-user                                  validate
  │                                       --date 今天
  ▼ (slot-scoped 评估)                     │
  ┌─ 可录入订单(餐次)=true? ─┐              ▼
  │  true      │  false      │          必填缺失?
  │            │             │              │
  │            │             │         ┌────┴────┐
  ▼            ▼             ▼         │         │
create-order  反问客户     update-user 是        否
--餐次        补该餐次      补齐→回到             │
              必填          get-user               ▼
              │                            generate-summary
              │                            --dry-run
              │                                 │
              │                                 ▼
              │                            翻译 diff 给客户
              │                                 │
              │                                 ▼
              │                            客户确认?
              │                                 │
              │                            ┌────┴────┐
              │                            │         │
              │                            否        是
              │                            │         │
              │                            ▼         ▼
              │                            不执行   generate-summary
              │                            等下次   真改
              │                                 │
              │                                 ▼
              │                            同样流程
              │                            给 generate-labels
              │                                 │
              ▼                                 ▼
           等下次                            等下次
```

### 场景 1：客户让 AI 录入订餐

1. 客户说"今天张三订午餐"
2. Mavis → `get-user --user-name 张三` 拉档案
3. Mavis 看 `可录入订单(午餐)` (2.1 起按餐次 slot-scoped 评估, 不是 global 的 `可录入订单`):
   - **true** → 调 `create-order --订餐日期 2026-05-26 --用户编号 U001 --餐次 午餐`
   - **false** → 翻译 `占位字段(午餐)` / `空缺字段(午餐)` 给客户 (只反问该餐次的 3 必填 + 联系电话, 不会再被反问不订那餐的必填), 调 `update-user` 补齐, 重复到 `可录入订单(午餐)=true` 后再 create-order
   - 注: 单餐用户 (e.g. 小寒只订午餐, 晚餐 3 必填 = "未定") 场景下, 旧 2.0 的 global `可录入订单=false` 不会再阻断她订午餐; 2.1 按 `可录入订单(午餐)=true` 即可下单
4. `create-order` 成功后回执 `已为 张三 录入 午餐 订单 ORD-...`

### 场景 2：客户用 Excel 改完主簿，让 AI 生成汇总

1. 客户在 Excel 里改 U001 的用户备注，保存
2. 客户对 minimax 说"重新生成今天的汇总"
3. Mavis → `validate --date 今天` 检查必填字段
4. 必填缺失 → 一次性问客户补；齐全 → 继续
5. Mavis → `generate-summary --target-date 今天 --dry-run`
6. Mavis 拿到 diff，翻译给客户："U001 备注变化、U004 新增、U002 删除"...
7. 客户说"确认" → Mavis → `generate-summary --target-date 今天`
8. 同样流程给 `generate-labels`

### 场景 3：客户让 AI 录入新用户

1. 客户说"新用户张三, 联系电话 138..., 午餐地址 ..., 午餐目标热量 500, 晚餐地址 ... 600"
2. Mavis → `create-user --用户姓名 张三 --联系电话 138... --午餐目标热量kcal 500 --晚餐目标热量kcal 600 --午餐配送地址 ... --晚餐配送地址 ...` (其他必填让 AI 主动反问)
3. 客户答 "午餐配送时间 11:30-12:00, 晚餐配送时间 17:30-18:00"
4. Mavis → `update-user --user-id U001 --午餐配送时间 ... --晚餐配送时间 ...`
5. 回执 "张三的档案已齐, 可录入订单: true"

### 场景 4：客户让 AI 估算套餐营养

1. 客户说"新增套餐：鸡胸 150g、西兰花 200g、糙米饭 100g，营养要素帮我算"
2. Mavis → `ai-estimate-meal --foods-json <临时文件>` （Mavis 把自然语言翻译成 JSON）
3. 返回 `estimated_and_written` 或 `unknown_foods`
4. 有 unknown → 问客户"神秘蘑菇的营养要素我不知道，请告诉我每 100g 的热量/蛋白/脂肪/碳水"
5. 写完后回执"已写入 5/27 午餐 AI 估算套餐 3 个食物，备注 AI估算，待核验"

### 场景 5：跨日补改

1. 客户说"5/26 的 U001 取消午餐"
2. Mavis → `delete-order --订单编号 ORD-20260526-U001-L`
3. 返回 `操作: "已删除"` + 提示
4. Mavis → `generate-summary --target-date 2026-05-26 --dry-run`
5. 翻译 diff "U001 整行删除" → 客户确认 → 真改
6. 同样流程给 `generate-labels`

## In-Place 编辑算法（generate_summary.py）

```text
1. 读主簿 → 算各餐次的 user_meals (来自订单流水)
2. 目标文件路径 = 汇总表/年-月/{date}_汇总表.xlsx
3. 文件不存在？
   ├─ 是 → 走"新建"分支: 写完整模板, 每个有订单的餐次一个 sheet
   └─ 否 → 走"in-place"分支:
       a. 读现有文件每个 sheet 的内容
       b. 对每个餐次 sheet:
          - 按 用户编号 主键计算 diff = {add, remove, modify}
          - modify 是逐字段对比 (old → new)
          - 跳过 new="" AND old="0"（公式 cached vs placeholder，假 modify）
       c. 应用 diff: 删 remove, 改 modify, 追加 add
       d. 重排整 sheet 按 用户编号 升序
4. 写回原文件
```

`generate_labels.py` 同样逻辑，但每个 (date, 餐次) 一个文件，按"用户姓名"主键。

`compute_diff` 跳过 `new="" AND old="0"` 是为了避免"公式列 cached 0"被误判为 modify：派生列（每食物热量/三大营养 + 5 个聚合）写入时是空字符串 placeholder，由 `apply_user_table_formulas` 替换为 Excel 公式；旧 xlsx 里这些 cell 的 cached display value 是 `"0"`。如果不过滤，主簿完全没改时也会报几十条假 modify。

## 客户交互优化（工作区持久化 + 自动编号 + 主动反问）

针对客户是 AI 新手的场景，skill 提供三层容错。

### 1. 工作区路径持久化（init 时一次询问，之后不用记）

第一次跑时，路径会被记到：

- macOS/Linux: `~/.client-meal-helper/state.json`
- Windows: `%USERPROFILE%\.client-meal-helper\state.json`

后续所有命令不传 `--workspace` 也能找到主簿。state.json 写入前用 `Path.resolve()` 规范化，所以 macOS 上 `~/.mavis` 符号链接会被解析为 `~/.minimax/`（功能等价）。

**Backward compat**: 如果客户从旧版本（`.workbuddy-meal-scaler/`）升级，新代码先找新路径，找不到就回退到旧路径并自动迁移。

### 2. 自动用户编号（AI 不让客户手敲 U001）

`create-user` 不传 `--用户编号` 时，AI 自动从 `max(U001, U002, ...)+1` 分配下一个空闲编号。回执里 `提示` 字段会说明用户编号是自动分配的。客户从不需要知道 U001/U002 这种内部编号。

### 3. 主动反问必填字段（2.0 关键设计 + 2.1 slot-scoped 反问）

**客户说"今天张三订午餐" 时，AI 不直接 create-order，而是先 `get-user` 查档案：**

- 2.1 起: `get-user` 输出 `可录入订单(午餐)` (per-slot), 跟 `可录入订单` (global) 含义不同:
  - `可录入订单(午餐)=true` → 调 `create-order --餐次 午餐`
  - `可录入订单(午餐)=false` → 把 `占位字段(午餐)` / `空缺字段(午餐)` 翻译成 Mavis 友好的话术 (只反问**该餐次**的 3 必填 + 联系电话, 不会再被反问不订那餐的必填):
    - 例: "张三 的午餐档案不齐, 缺 2 项: 午餐目标热量, 午餐配送地址. 补全后才能录午餐订单, 您方便告诉我吗?"
    - AI 逐项反问客户拿值
    - 客户每给一项, AI 调 `update-user --user-id U001 --<字段> <值>` 补齐
    - 重复到 `可录入订单(午餐)=true` 后再 `create-order`
  - 注: 单餐用户 (e.g. 小寒只订午餐, 晚餐 3 必填 = "未定") 场景下, 2.0 旧行为 `可录入订单=false` 不会再阻断她订午餐; 2.1 按 `可录入订单(午餐)=true` 即可下单

- Backward compat: `可录入订单` (global) 仍保留, 含义 = "8 必填都 ok 是'标准档案齐'状态". 客户 wrapper / 老脚本读这个 flag 行为不变 (只是下单判断改成读 per-slot flag).

**绝对不允许** AI 用任何公式/规则自动填必填值（1.0 时代的 `infer_missing_target_kcal` 反推公式已彻底停用）。如果客户说"按你的判断填"或"我也不知道"，AI **持续反问**，不自行填入。

### 4. "未定" 占位符的合法使用场景

- 客户**先建档**、暂时不知道某些必填值时，可以填"未定"占位符（不算空字段）
- 例：`create-user --用户姓名 新用户 --午餐目标热量kcal 未定 --联系电话 138...`
- 系统**允许**建档（不报错），但**阻断** create-order（"未定" 跟空一样都算 not ready）
- 客户后面补全必填值（`update-user`）后，AI 才能 create-order

## 汇总表视觉设计（公式链 + 底色 + 折叠）

### 1. Excel 公式链（让客户改"份量g"即自动重算所有派生值）

**配餐总量表**（9 列，行 = 食物）— 数据源：

| 列 | 内容 | 性质 |
|----|------|------|
| 1-4 | 食物名称, 食物类别, 标准重量g, 总重量g | 静态 |
| 5-8 | **每100g热量kcal / 每100g蛋白质g / 每100g脂肪g / 每100g碳水化合物g** | 静态（基础值） |
| 9 | 备注 | 静态 |

**用户饮食计划表**（行 = 用户，每食物 6 列）— 派生通过 VLOOKUP：

| 列 | 公式 |
|----|------|
| 食物X | 静态（名称） |
| 食物X份量g | 静态（**客户唯一可改的列**） |
| 食物X热量kcal | `=VLOOKUP(食物X, $A:$I, 5, FALSE) * 份量g / 100` |
| 食物X蛋白质g | `=VLOOKUP(..., 6, FALSE) * 份量g / 100` |
| 食物X脂肪g | `=VLOOKUP(..., 7, FALSE) * 份量g / 100` |
| 食物X碳水g | `=VLOOKUP(..., 8, FALSE) * 份量g / 100` |

**行级聚合**（5 列，SUM 派生列）：

| 列 | 公式 |
|----|------|
| 本餐套餐热量kcal | `=L+V+AF+AP+AZ+BJ` (sum 6 食物热量列) |
| 本餐总重量g | `=J+P+V+AB+AH+AN` (sum 6 食物份量列) |
| 蛋白质g | `=N+X+AH+AR+BB+BL` |
| 脂肪g | `=P+Z+AJ+AT+BD+BN` |
| 碳水化合物g | `=R+AB+AL+AV+BF+BP` |

3 食物时，列字母自动调整（`H=L+V+AF`，5 食物时再增加，等等）。

### 2. 6 种食物底色（柔和、低饱和、可区分）

| 食物 | RGB | 视觉 |
|------|-----|------|
| 食物一 | FFF8E8DC | 淡米色 |
| 食物二 | FFE8F0E0 | 淡绿 |
| 食物三 | FFE0EBF5 | 淡蓝 |
| 食物四 | FFEEE5F0 | 淡紫 |
| 食物五 | FFFAF0D8 | 淡黄 |
| 食物六 | FFE5F0EB | 淡青 |

每食物的 6 列（名称/份量/热量/蛋白质/脂肪/碳水）共享同色，跨食物用不同色。客户一眼能区分每行对应哪个食物。

### 3. 列折叠

| 折叠列 | 内容 | 原因 |
|--------|------|------|
| 用户饮食计划表每食物的"蛋白质g/脂肪g/碳水g"3 列 | 详细营养 | 客户主要看"份量+热量"，营养明细折叠；聚合列（套餐总）保留 |

折叠通过 xlsx `<col hidden="1"/>` 实现。**不影响 VLOOKUP 公式引用**。配餐总量表 9 列全部保留显示（让客户能看每100g基础值）。

### 4. 标签表格式（7 列）

| # | 列 | 来源 |
|---|----|----|
| 1 | 用户姓名 | 订单行 |
| 2 | 本餐卡路里量kcal | 聚合（=VLOOKUP × 份量g/100 SUM） |
| 3 | 蛋白质g | 聚合 |
| 4 | 脂肪g | 聚合 |
| 5 | 碳水化合物g | 聚合 |
| 6 | 套餐食物 | `"鸡胸肉150g；糙米饭100g；西兰花200g；..."`（分号分隔） |
| 7 | **订餐日期** | 订单行 (2.0 新增) |

### 5. dry-run 输出 schema

```json
{
  "mode": "dry_run",
  "summary_path": "汇总表/2026-05/2026-05-26_汇总表.xlsx",
  "existing_mode": "in_place | create",
  "slots": [{
    "sheet": "2026-05-26 午餐",
    "标准餐名称": "...",
    "标准餐热量kcal": 536,
    "订餐人数": 3,
    "add_count": 0, "remove_count": 1, "modify_count": 1,
    "diff": {
      "add": [...],
      "remove": ["U099"],
      "modify": [{"用户编号": "U001", "用户姓名": "用户A", "changes": {"用户备注": {"old": "", "new": "少油少盐"}}}]
    }
  }],
  "warnings": [...]
}
```

Mavis 翻译给客户时，add/remove/modify 各自列人类可读的内容。`compute_diff` 过滤了公式列的假 modify，所以 modify_count 反映真实的客户改动。

## Red Lines

These rules MUST NOT be violated:

1. **Local-first only**: No external spreadsheet / document / API.
2. **Excel source of truth**: `配餐工作表.xlsx` is the only real business data source.
3. **Chinese schemas**: Table / sheet / file / field names in Chinese.
4. **First-version standard structure**: Detect structural changes and warn/error instead of silently writing.
5. **Body data mandatory in sheet**: `性别`, `年龄`, `身高cm`, `体重kg`, `BMI`, `体脂率%` stay in the user archive sheet even though they are not required for generation.
6. **配送时间 immediately after 配送地址**: In all sheets where they appear (user archive + 订单流水 + 汇总表 per-day sheet).
7. **Summary two-section layout**: `汇总表` files use the `一、配餐总量表` / `二、用户饮食计划表` layout from `MAIN_SUMMARY_TEMPLATE_ROWS`.
8. **No process fields in user-facing rows**: Don't surface `缩放比例`, `热量差值kcal`, `达标率%`, `标准餐明细热量kcal`.
9. **Labels stay xlsx**: Output to `标签表/年-月/YYYY-MM-DD_<餐次>_标签表.xlsx`.
10. **No hardcoded OS paths**: Use `--workspace` (relative paths resolved inside it) or absolute paths.
11. **Numeric zero is meaningful**: 0.0 values (e.g. 鸡胸肉 每100g碳水化合物g) must not be clobbered to empty by `or ""` shortcuts. Use explicit `is None` checks when normalizing.
12. **No duplicate per-100g data**: 用户饮食计划表不重复配餐总量表的"每100g"基础值。统一用 VLOOKUP 引用，禁止把基础值写两遍。
13. **Customer edits 份量g only**: 客户只能改每食物的"份量g"和"用户备注"这类业务字段。聚合列、热量列、营养要素列全是公式（VLOOKUP 引用 + SUM）。"每100g"基础值是脚本/AI 写入的脚本侧数据，不该让客户手动改。
14. **必填字段不允许自动反推 (该餐次相关必填 + 联系电话, create-order 按餐次评估)**: AI 必须主动反问客户拿值，不准用任何公式/规则自动填入。客户可以填"未定"占位符，但 create-order 前必须把"该餐次的 3 必填 + 联系电话"补成真值 (2.1 起: 阻断范围从 global 8 必填改成 per-slot 4 必填, 跟"一餐一行" 数据模型对齐, 单餐用户场景下不订那餐的 3 必填不再卡本餐下单).

    **例子 — 单午餐用户 (e.g. 小寒) 订午餐**:
    - 档案: 午餐 3 必填真值 (目标热量 390 / 配送地址 汇景新城 / 配送时间 11:30-12:00) + 联系电话 18900000404 + 晚餐 3 必填 = "未定" 占位
    - 评估: create-order 阻断范围 = 该餐次的 3 必填 + 联系电话 = 4 字段. 午餐这 4 项都 ok, 通过.
    - 结论: 客户只订午餐, 晚餐 3 必填 = "未定" 不阻断 create-order 午餐. 跟 2.0 旧行为 (global 8 必填全 ok 才下单) 不一样.
    - 反例: 同一用户 create-order 晚餐时, 晚餐 3 必填 = "未定", 触发 per-slot 阻断. `get-user` 会输出 `可录入订单(晚餐)=false` + `占位字段(晚餐)=[晚餐目标热量, 晚餐配送地址, 晚餐配送时间]`. AI 拿到后反问客户拿真值, 调 update-user 补齐, 然后再 create-order.
15. **一餐一行**: 订单流水中 1 用户 1 天 N 餐 = N 行（一行 = 一餐），不再用 `|` 分隔餐次。

## Cross-Platform Storage

- Default workspace: `./配餐工作区` (override with `--workspace`).
- All generated paths use `pathlib.Path`. Generated file names avoid `\ / : * ? " < > |`.
- Windows is supported; Chinese file names and sheet names are fine.

## Quick Start

```bash
# First-time setup
python scripts/init_meal_workbook.py --workspace ./配餐工作区

# Build a user archive (姓名 + auto 编号 U001)
python scripts/manage_user_archive.py --workspace ./配餐工作区 \
  create-user --用户姓名 张三 --联系电话 13800000001 \
  --午餐目标热量kcal 600 --晚餐目标热量kcal 600 \
  --午餐配送地址 "上海市浦东新区xx路xx号" --晚餐配送地址 "上海市浦东新区xx路xx号" \
  --午餐配送时间 11:30-12:00 --晚餐配送时间 17:30-18:00

# Record a meal order (auto 订单编号 ORD-20260526-U001-L, auto 从档案带值)
python scripts/manage_orders.py --workspace ./配餐工作区 \
  create-order --订餐日期 2026-05-26 --用户编号 U001 --餐次 午餐

# Generate the per-day summary (create on first run, in-place after)
python scripts/generate_summary.py --workspace ./配餐工作区 --target-date 2026-05-26
python scripts/generate_labels.py  --workspace ./配餐工作区 --target-date 2026-05-26

# Dry-run a planned edit before committing
python scripts/generate_summary.py --workspace ./配餐工作区 --target-date 2026-05-26 --dry-run
```

## References

- `references/business-rules.md`: Workbook behavior, AI nutrient estimation policy.
- `references/calculation-rules.md`: Scaling, 5g rounding, auto gram adjustment, validation rules.
- `references/table-templates.md`: Sheet structures and per-day output naming rules.
- `config/meal-workbook.schema.json`: Column alias / first-version policies.
- `templates/*.template.json`: Schema hints (no business data).
