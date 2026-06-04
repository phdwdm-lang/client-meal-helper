# client-meal-helper (2.0) — AI 测试脚本

> 目的：让 AI agent 跑完本脚本并报告每步 PASS / FAIL + 实际输出。
> 全部命令在 skill 目录 `/Users/mac/.codex/skills/client-meal-helper/` 下执行，使用 `cd` 切到该目录。
> 测试工作区：`/tmp/2.0-test-workspace/` （每次跑前 trash 重置）
> 命令输出全部是 JSON（除 `validate` / `init` / `inspect` / `list-*` 外），方便 Mavis 解析。

---

## T0 — 前置

```bash
cd /Users/mac/.codex/skills/client-meal-helper
# 1. 确认 2.0 模块可 import
python3 -c "
import sys
sys.path.insert(0, 'scripts')
import manage_user_archive, manage_orders, generate_summary, generate_labels, manage_meal_data
print('OK')
"
```
**预期**：`OK`

```bash
# 2. 重置测试工作区
trash /tmp/2.0-test-workspace 2>/dev/null
mkdir -p /tmp/2.0-test-workspace
```
**预期**：无报错

---

## T1 — 初始化（3 sheet）

```bash
# T1.1 初始化空白主簿 (2.0 应该有 3 sheet)
python3 scripts/init_meal_workbook.py --workspace /tmp/2.0-test-workspace --overwrite
```
**预期**：stdout 含 "Initialized workbook: /tmp/2.0-test-workspace/配餐工作表.xlsx"

```bash
# T1.2 验证主簿有 3 sheet (用户档案 / 订单流水 / 每日标准餐)
python3 scripts/inspect_meal_workbook.py --workspace /tmp/2.0-test-workspace
```
**预期**：JSON 含 `"用户档案"`, `"订单流水"`, `"每日标准餐"` 三个 sheet
- `用户档案` 的 requiredHeaders 18 个 (用户编号, 用户姓名, 性别, 年龄, 身高cm, 体重kg, BMI, 体脂率%, 忌口, 每日可摄入热量kcal, 午餐目标热量kcal, 晚餐目标热量kcal, 午餐配送地址, 晚餐配送地址, 午餐配送时间, 晚餐配送时间, 联系电话, 备注)
- `订单流水` 的 requiredHeaders 10 个
- `每日标准餐` 的 requiredHeaders 12 个

```bash
# T1.3 验证列宽满足 Red Line #6 (配送时间紧跟配送地址)
python3 -c "
import openpyxl
wb = openpyxl.load_workbook('/tmp/2.0-test-workspace/配餐工作表.xlsx')
ws = wb['用户档案']
hdr = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
for i, h in enumerate(hdr, 1):
    print(f'  col {i}: {h} (width={ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width})')
"
```
**预期**：
- col 13 = 午餐配送地址 (width 32)
- col 14 = 晚餐配送地址 (width 32)
- col 15 = 午餐配送时间 (width 16)  ← 紧跟地址 ✓
- col 16 = 晚餐配送时间 (width 16)  ← 紧跟地址 ✓

---

## T2 — 标准餐录入（沿用 1.0 命令）

```bash
# T2.1 录入 5/27 午餐套餐 (5 个食物)
python3 scripts/manage_meal_data.py --workspace /tmp/2.0-test-workspace \
  replace-standard-meal --日期 2026-05-27 --餐次 午餐 --标准餐名称 晴定制午餐 --标准餐热量kcal 536 \
  --foods-json <(cat <<EOF
[
  {"食物名称":"鸡胸肉","食物类别":"蛋白质","标准重量g":150,"每100g热量kcal":165,"每100g蛋白质g":31.0,"每100g脂肪g":3.6,"每100g碳水化合物g":0.0},
  {"食物名称":"糙米饭","食物类别":"主食","标准重量g":100,"每100g热量kcal":112,"每100g蛋白质g":2.7,"每100g脂肪g":0.9,"每100g碳水化合物g":23.5},
  {"食物名称":"西兰花","食物类别":"蔬菜","标准重量g":200,"每100g热量kcal":34,"每100g蛋白质g":2.8,"每100g脂肪g":0.4,"每100g碳水化合物g":6.6},
  {"食物名称":"玉米","食物类别":"主食","标准重量g":100,"每100g热量kcal":112,"每100g蛋白质g":4.0,"每100g脂肪g":1.2,"每100g碳水化合物g":22.8},
  {"食物名称":"紫薯","食物类别":"主食","标准重量g":80,"每100g热量kcal":82,"每100g蛋白质g":1.6,"每100g脂肪g":0.2,"每100g碳水化合物g":19.0}
]
EOF
)
```
**预期**：`status: "ok"`, `rows: 5`

```bash
# T2.2 录入 5/27 晚餐套餐 (3 个食物, 让 T6.2 + T8 5/27 晚餐能跑)
python3 scripts/manage_meal_data.py --workspace /tmp/2.0-test-workspace \
  replace-standard-meal --日期 2026-05-27 --餐次 晚餐 --标准餐名称 晴定制晚餐 --标准餐热量kcal 480 \
  --foods-json <(cat <<EOF
[
  {"食物名称":"鱼","食物类别":"蛋白质","标准重量g":120,"每100g热量kcal":130,"每100g蛋白质g":22.0,"每100g脂肪g":4.0,"每100g碳水化合物g":0.0},
  {"食物名称":"红薯","食物类别":"主食","标准重量g":150,"每100g热量kcal":86,"每100g蛋白质g":1.6,"每100g脂肪g":0.2,"每100g碳水化合物g":20.1},
  {"食物名称":"菠菜","食物类别":"蔬菜","标准重量g":150,"每100g热量kcal":24,"每100g蛋白质g":2.6,"每100g脂肪g":0.3,"每100g碳水化合物g":3.6}
]
EOF
)
```
**预期**：`status: "ok"`, `rows: 3`

---

## T3 — 用户档案：create-user

```bash
# T3.1 建档 3 个用户 (全必填)
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace create-user \
  --用户姓名 张三 --午餐目标热量kcal 600 --晚餐目标热量kcal 600 \
  --午餐配送地址 "上海市浦东新区张江路 123 号 3 楼" --晚餐配送地址 "上海市浦东新区张江路 123 号 3 楼" \
  --午餐配送时间 "11:30-12:00" --晚餐配送时间 "17:30-18:00" --联系电话 13800000001

python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace create-user \
  --用户姓名 李四 --午餐目标热量kcal 450 --晚餐目标热量kcal 450 \
  --午餐配送地址 "上海市浦东新区世纪大道 88 号" --晚餐配送地址 "上海市浦东新区世纪大道 88 号" \
  --午餐配送时间 "12:00-12:30" --晚餐配送时间 "18:00-18:30" --联系电话 13800000002

# T3.2 建档 1 个用 "未定" 占位的用户
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace create-user \
  --用户姓名 王五 --午餐目标热量kcal 未定 --晚餐目标热量kcal 未定 \
  --午餐配送地址 未定 --晚餐配送地址 未定 \
  --午餐配送时间 "11:30-12:00" --晚餐配送时间 "17:30-18:00" --联系电话 13800000003
```
**预期**：
- 三个 create-user 都 `操作: "已建档"`
- 用户编号自动分配: U001, U002, U003
- T3.1 / T3.2 的 U001 / U002: `可录入订单: true`
- T3.2 的 U003: `可录入订单: false`, `占位字段: [午餐目标热量, 晚餐目标热量, 午餐配送地址, 晚餐配送地址]`

---

## T4 — 用户档案：list-users / get-user

```bash
# T4.1 列表
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace list-users
```
**预期**：`用户档案: 3 行`
- U001 / U002 标记 ✅
- U003 标记 ⚠️ "未定 4 项"

```bash
# T4.2 get-user U001
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace get-user --user-id U001
```
**预期**：
- `可录入订单: true`
- 9 个必填字段的 `状态: "ok"`, `值` 带单位 (e.g. `"600 千卡"`)
- `必填完成度` 键名正确
- `提示` 字段在 `可录入订单=true` 时不出现 (没有要补的)

```bash
# T4.3 get-user U003 (有 "未定")
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace get-user --user-id U003
```
**预期**：
- `可录入订单: false`
- `占位字段: [午餐目标热量, 晚餐目标热量, 午餐配送地址, 晚餐配送地址]`
- `提示: "王五 的档案还差 4 个必填项: ... 补全后才能录订单, 您方便告诉我吗?"`

```bash
# T4.4 get-user 不存在
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace get-user --user-name 不存在
```
**预期**：`状态: "未找到"`, exit 1

---

## T5 — 用户档案：update-user

```bash
# T5.1 补 U003 的 4 个 "未定" 字段
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace update-user \
  --user-id U003 \
  --午餐目标热量kcal 500 --晚餐目标热量kcal 500 \
  --午餐配送地址 "上海市黄浦区" --晚餐配送地址 "上海市黄浦区"
```
**预期**：
- `操作: "已更新"`
- `变更字段` 含 4 个 display_name, `原值: "未定"`, `新值: "500 千卡"` / `"上海市黄浦区"`
- 变更后 `可录入订单: true`

```bash
# T5.2 改必填字段从有到空 (应拒绝)
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace update-user \
  --user-id U001 --联系电话 "" 2>&1
```
**预期**：stderr 含 `ERROR: 必填字段 联系电话 不能从有值改成空`, exit 1

```bash
# T5.3 改用户姓名为 "未定" (应拒绝)
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace update-user \
  --user-id U001 --用户姓名 未定 2>&1
```
**预期**：stderr 含 `ERROR: --用户姓名 改后不能空, 不能是 '未定'`, exit 1

```bash
# T5.4 故意建重名
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace create-user \
  --用户姓名 张三 --午餐目标热量kcal 400 --晚餐目标热量kcal 400 \
  --午餐配送地址 "新地址" --晚餐配送地址 "新地址" \
  --午餐配送时间 "12:00" --晚餐配送时间 "18:00" --联系电话 13700000000

python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace get-user --user-name 张三
```
**预期**：第二次 get-user `状态: "重名"`, `匹配的用户编号: ["U001", "U004"]`

---

## T6 — 订单：create-order

```bash
# T6.1 U001 5/27 午餐 (档案齐)
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U001 --餐次 午餐
```
**预期**：
- `操作: "已下单"`, `订单编号: "ORD-20260527-U001-L"`
- `本餐目标热量: "600 千卡"` (从档案带 + 单位后缀)
- `配送地址: "上海市浦东新区张江路 123 号 3 楼"` (从档案带)
- `状态: "ok"`

```bash
# T6.2 U001 5/27 晚餐
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U001 --餐次 晚餐
```
**预期**：`订单编号: "ORD-20260527-U001-D"`

```bash
# T6.3 U002 5/27 午餐 + 覆盖配送时间
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U002 --餐次 午餐 --配送时间 "12:30-13:00"
```
**预期**：
- 订单号 `ORD-20260527-U002-L`
- `配送时间: "12:30-13:00"` (覆盖值)
- `配送地址: "上海市浦东新区世纪大道 88 号"` (从档案带)

```bash
# T6.4 重复 create (U001 5/27 午餐已存在)
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U001 --餐次 午餐
```
**预期**：`状态: "已存在"`, 提示 "请先调 delete-order 删除再重新 create-order", exit 1

```bash
# T6.5 不存在用户
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U999 --餐次 午餐 2>&1
```
**预期**：stderr `ERROR: 用户编号 U999 不在用户档案中`, exit 1

```bash
# T6.6 覆盖 "未定"
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-28 --用户编号 U001 --餐次 午餐 --配送地址 未定 2>&1
```
**预期**：stderr `ERROR: 订单字段 配送地址 不能是 '未定'`, exit 1

---

## T7 — 订单：delete-order / list-orders

```bash
# T7.1 delete-order
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace delete-order \
  --订单编号 ORD-20260527-U001-L

# T7.2 重新 create (编号可重用)
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U001 --餐次 午餐

# T7.3 list-orders 各种过滤
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace list-orders
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace list-orders --订餐日期 2026-05-27
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace list-orders --用户编号 U001
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace list-orders --餐次 午餐
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace list-orders --订餐日期 2026-05-27 --用户编号 U001
```
**预期**：
- T7.1 `操作: "已删除"`, `订单编号: "ORD-20260527-U001-L"`
- T7.2 重新 create 成功, 同一订单号
- T7.3 各过滤组合正确返回 (3/3/2/2/2 行) — delete + recreate 后 5/27 全部仍有 3 单; 5/27+U001 是 2 单 (L+D)

---

## T8 — 汇总表：generate-summary

```bash
# T8.1 dry-run
python3 scripts/generate_summary.py --workspace /tmp/2.0-test-workspace --target-date 2026-05-27 --dry-run
```
**预期**：
- `mode: "dry_run"`, `existing_mode: "create"`
- `sheet: "2026-05-27 午餐"`, `标准餐名称: "晴定制午餐"`, `标准餐热量kcal: 536`, `订餐人数: 2`
- 警告: 空

```bash
# T8.2 真写
python3 scripts/generate_summary.py --workspace /tmp/2.0-test-workspace --target-date 2026-05-27
```
**预期**：`mode: "write"`, 文件 `汇总表/2026-05/2026-05-27_汇总表.xlsx` 创建

```bash
# T8.3 验证 R2 header 修对 (不是 1.0 时代的 0 / "")
python3 -c "
import openpyxl
wb = openpyxl.load_workbook('/tmp/2.0-test-workspace/汇总表/2026-05/2026-05-27_汇总表.xlsx')
ws = wb.active
r2 = [ws.cell(2, c).value for c in range(1, 11)]
print('R2:', r2)
"
```
**预期**：
- R2 = `[日期, 2026-05-27, 餐次, 午餐, 标准餐名称, 晴定制午餐, 标准餐热量kcal, 536, 订餐人数, 2]`
- 没有 "每日可摄入热量kcal" 列

---

## T9 — 汇总表：in-place 增删改

```bash
# T9.1 加 U003 5/27 午餐 (王五已补齐 4 个 "未定")
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U003 --餐次 午餐

# T9.2 delete U002 5/27 午餐
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace delete-order \
  --订单编号 ORD-20260527-U002-L

# T9.3 in-place generate-summary (无 --dry-run, 真改)
python3 scripts/generate_summary.py --workspace /tmp/2.0-test-workspace --target-date 2026-05-27
```
**预期**：
- `existing_mode: "in_place"`, `add_count: 1, remove_count: 1, modify_count: 0`

```bash
# T9.4 验证 in-place 后内容 (按用户编号升序: U001, U003)
python3 -c "
import openpyxl
wb = openpyxl.load_workbook('/tmp/2.0-test-workspace/汇总表/2026-05/2026-05-27_汇总表.xlsx')
ws = wb.active
for r in [13, 14, 15, 16]:
    print(f'R{r}:', [ws.cell(r, c).value for c in range(1, 8)])
"
```
**预期**：
- R14: U001 张三
- R15: U003 王五
- R16: (空) — U002 已删

---

## T10 — 汇总表：公式链 + 列折叠

```bash
# T10.1 验证 R14/R15 (用户行) 的派生列是 VLOOKUP 公式 (不是硬编码值)
python3 -c "
import openpyxl
wb = openpyxl.load_workbook('/tmp/2.0-test-workspace/汇总表/2026-05/2026-05-27_汇总表.xlsx')
ws = wb.active
# 食物一热量kcal 在 R14 是哪一列? 看 header
hdr = [ws.cell(13, c).value for c in range(1, ws.max_column + 1)]
print('Header:', hdr)
print('R14 公式样本:')
for c in [7, 9, 10, 11, 12, 13, 14, 15, 30, 31, 32, 33]:
    v = ws.cell(14, c).value
    print(f'  col {c} ({hdr[c-1] if c-1 < len(hdr) else None}): {v}')
"
```
**预期**：
- 食物一热量kcal 是 `=VLOOKUP(...)` 公式 (不是数值)
- 食物一蛋白质g/脂肪g/碳水g 同样 VLOOKUP 公式
- 本餐套餐热量kcal 是 `=J+P+V+AB+AH` 之类的 SUM 公式

```bash
# T10.2 验证列折叠 (蛋白质/脂肪/碳水 隐藏)
python3 -c "
import openpyxl
wb = openpyxl.load_workbook('/tmp/2.0-test-workspace/汇总表/2026-05/2026-05-27_汇总表.xlsx')
ws = wb.active
hidden = [(openpyxl.utils.get_column_letter(c), ws.column_dimensions[openpyxl.utils.get_column_letter(c)].hidden)
          for c in range(1, ws.max_column + 1)]
print('Hidden cols:', [c for c, h in hidden if h])
"
```
**预期**：每个食物的蛋白质/脂肪/碳水 3 列被隐藏 (共 5 食物 × 3 列 = 15 列)

---

## T11 — 标签表：generate-labels (7 列)

```bash
# T11.1 真写
python3 scripts/generate_labels.py --workspace /tmp/2.0-test-workspace --target-date 2026-05-27

# T11.2 验证 7 列 (含订餐日期)
python3 -c "
import openpyxl
wb = openpyxl.load_workbook('/tmp/2.0-test-workspace/标签表/2026-05/2026-05-27_午餐_标签表.xlsx')
ws = wb.active
print('Header:', [ws.cell(1, c).value for c in range(1, 8)])
for r in range(2, ws.max_row + 1):
    print(f'R{r}:', [ws.cell(r, c).value for c in range(1, 8)])
"
```
**预期**：
- Header: `[用户姓名, 本餐卡路里量kcal, 蛋白质g, 脂肪g, 碳水化合物g, 套餐食物, 订餐日期]`
- 数据行: 2 行 (U001 + U003)
- 套餐食物格式: `鸡胸肉150g；糙米饭100g；西兰花200g；玉米100g；紫薯80g`
- 订餐日期: `2026-05-27`

---

## T12 — list-day-output + validate

```bash
# T12.1 list-day-output
python3 scripts/manage_meal_data.py --workspace /tmp/2.0-test-workspace list-day-output --日期 2026-05-27
```
**预期**：
- 汇总表 `汇总表/2026-05/2026-05-27_汇总表.xlsx` exists: true
- 标签表 `标签表/2026-05/2026-05-27_午餐_标签表.xlsx` exists: true

```bash
# T12.2 validate (空跑, 应该 0 错)
python3 scripts/manage_meal_data.py --workspace /tmp/2.0-test-workspace validate --date 2026-05-27
```
**预期**：无 errors (可能有 warnings)

---

## T13 — 旧 1.0 命令应该不存在

```bash
# T13.1 1.0 的 upsert-order 已弃用
python3 scripts/manage_meal_data.py --workspace /tmp/2.0-test-workspace upsert-order \
  --日期 2026-05-27 --用户编号 U001 --用户姓名 张三 --是否订餐 是 --订餐餐次 午餐 2>&1 | head -3

# T13.2 1.0 的 append-meal-slot 已弃用
python3 scripts/manage_meal_data.py --workspace /tmp/2.0-test-workspace append-meal-slot \
  --日期 2026-05-27 --用户编号 U001 --餐次 晚餐 2>&1 | head -3
```

**预期**：两个命令都 argparse 报 "invalid choice" (子命令列表里没有)

---

## T14 — 2.1 单餐用户场景: create-order 按餐次 slot-scoped 评估

> 目的: 验证 2.1 起 `create-order` 的阻断范围改成 per-slot (该餐次的 3 必填 + 联系电话 = 4 字段),
> 单餐用户 (午餐 3 必填 ok, 晚餐 3 必填 = "未定") 不再被卡订午餐.
>
> 跟 T3 用同一份 workspace, 不重置 (会污染 U001-U003 的订单).
> 用户编号预期: T14.1 = U005 (T5.4 占用 U004 给重名张三), T14.6 = U006.

```bash
# T14.1 建档 1 个单午餐用户: 午餐 3 必填真值, 晚餐 3 必填 = "未定"
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace create-user \
  --用户姓名 单午餐用户 --午餐目标热量kcal 390 --晚餐目标热量kcal 未定 \
  --午餐配送地址 "汇景新城11栋102" --晚餐配送地址 未定 \
  --午餐配送时间 "11:30-12:00" --晚餐配送时间 未定 --联系电话 18900000404
```

**预期**：
- `操作: "已建档"`, 用户编号 U005 (T5.4 占用 U004)
- `可录入订单: false` (global 8 必填不全, 跟 2.0 老行为一致 — 保留作为"标准档案齐"标志)
- `占位字段: [晚餐目标热量, 晚餐配送地址, 晚餐配送时间]` (global 老 flag, 跟 2.0 行为一致)

```bash
# T14.2 验证 get-user 输出 per-slot flag
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace get-user --user-id U005
```

**预期**：
- `可录入订单: false` (preserved 2.0 backward compat)
- `可录入订单(午餐): true` (2.1 new)
- `可录入订单(晚餐): false` (2.1 new)
- `空缺字段(午餐): []`, `占位字段(午餐): []`
- `空缺字段(晚餐): []`, `占位字段(晚餐): [晚餐目标热量, 晚餐配送地址, 晚餐配送时间]`
- `空缺字段: []` (global 老 flag, 跟 2.0 行为一致)
- `占位字段: [晚餐目标热量, 晚餐配送地址, 晚餐配送时间]` (global 老 flag, 跟 2.0 行为一致)

```bash
# T14.3 单午餐用户 create-order 午餐 — 应该成功 (2.1 slot-scoped, 不会被晚餐 3 必填卡)
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U005 --餐次 午餐
```

**预期**：
- `操作: "已下单"`, `订单编号: "ORD-20260527-U005-L"` (2.1 起: 该餐次的 3 必填 + 联系电话 = 4 字段全 ok 通过)
- `本餐目标热量: "390 千卡"`, `配送地址: "汇景新城11栋102"`, `配送时间: "11:30-12:00"`, `联系电话: "18900000404"`
- `状态: "ok"`
- (注: 2.0 行为下这单会被 `可录入订单=false` 阻断, 2.1 起通过 per-slot flag 放行)

```bash
# T14.4 单午餐用户 create-order 晚餐 — 应该被阻断 (晚餐 3 必填全 = "未定")
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U005 --餐次 晚餐 2>&1
```

**预期** (exit 1):
- `状态: "档案不齐"`, `餐次: "晚餐"`
- `可录入订单: false` (global, 保留 2.0 行为)
- `可录入订单(晚餐): false` (2.1 new, 阻断原因)
- `缺哪些字段: [晚餐目标热量, 晚餐配送地址, 晚餐配送时间]` (2.1 new, per-slot 详情)
- `占位字段(晚餐): [晚餐目标热量, 晚餐配送地址, 晚餐配送时间]`
- `提示: "单午餐用户 的晚餐档案不齐, 不能下单该餐次 (3 个该餐次必填未补: 晚餐目标热量, 晚餐配送地址, 晚餐配送时间). 该餐次需必填: 晚餐目标热量, 晚餐配送地址, 晚餐配送时间, 联系电话. 注: global 8 必填仍有 3 项未补, 补全后才能录其他餐次的订单."`

```bash
# T14.5 验证: U003 (全齐, T5.1 补过占位) 的 create-order 跟 2.0 一样继续通过 (regression)
# 注: U001 晚餐 5/27 已被 T6.2 创建, 这里用 U003 避免重复. 选 5/28 避免跟已有订单冲突.
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-28 --用户编号 U003 --餐次 午餐
```

**预期**：`操作: "已下单"`, `订单编号: "ORD-20260528-U003-L"` (跟 2.0 行为一致, 无 regression)

```bash
# T14.6 反向: 单晚餐用户 create-order 晚餐 ok + create-order 午餐阻断
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace create-user \
  --用户姓名 单晚餐用户 --午餐目标热量kcal 未定 --晚餐目标热量kcal 390 \
  --午餐配送地址 未定 --晚餐配送地址 "飞乐斯健身房" \
  --午餐配送时间 未定 --晚餐配送时间 "17:30-18:00" --联系电话 18900000505

python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U006 --餐次 晚餐

python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace create-order \
  --订餐日期 2026-05-27 --用户编号 U006 --餐次 午餐 2>&1
```

**预期**：
- 第二次 create-order (晚餐) 成功, `订单编号: "ORD-20260527-U006-D"`
- 第三次 create-order (午餐) 阻断, `状态: "档案不齐"`, `餐次: "午餐"`, `可录入订单(午餐): false`, `缺哪些字段: [午餐目标热量, 午餐配送地址, 午餐配送时间]`

```bash
# T14.7 backward compat: 老 flag `可录入订单` (global) 行为不变
# (T14.1 的 U005 `可录入订单=false`, 跟 2.0 行为一致)
python3 scripts/manage_user_archive.py --workspace /tmp/2.0-test-workspace get-user --user-id U005 \
  | python3 -c '
import json, sys
d = json.load(sys.stdin)
assert d["可录入订单"] is False, "expected global ready=False, got " + str(d["可录入订单"])
assert d["可录入订单(午餐)"] is True, "expected per-slot lunch=True, got " + str(d["可录入订单(午餐)"])
assert d["可录入订单(晚餐)"] is False, "expected per-slot dinner=False, got " + str(d["可录入订单(晚餐)"])
print("OK: backward compat preserved (global=false), 2.1 new flags also correct")
'
```

**预期**：`OK: backward compat preserved (global=false), 2.1 new flags also correct`

```bash
# T14.8 清理: 删 T14.3 / T14.5 / T14.6 创建的订单 (不污染后续测试)
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace delete-order \
  --订单编号 ORD-20260527-U005-L
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace delete-order \
  --订单编号 ORD-20260528-U003-L
python3 scripts/manage_orders.py --workspace /tmp/2.0-test-workspace delete-order \
  --订单编号 ORD-20260527-U006-D
```

**预期**：3 个 `操作: "已删除"`

---

## 跑完报告

跑完全部 T0-T14 后, AI 报告:
- T0-T14 每步 PASS / FAIL
- 总数: 预期 14 组测试全部 PASS
- 失败的话: 给出实际输出 + 期望输出的 diff
- 额外发现的问题: 列出 (boundary / 拼写 / 文档不一致等)
