# client-meal-helper Changelog

## 2.2 — 2026-06-05

12 项 skill 优改: 文档统一 + 单元测试 + 打包校验 + WPS 锁友好提示 + 批量下单 alias + 流程图 ASCII 版. **全部 additive + backward compat**, 不破坏 2.1 现有 API 签名或客户数据.

### 12 项改动清单 (按优先级+依赖排序)

| # | 类型 | 改动 | 文件 |
|---|------|------|------|
| 1 | 🟥 必修 | 文档统一 "8 必填" (用户编号 AI 自动分配, 不算 8 个之一): SKILL.md (Core Idea/必填状态评估/3 Sheet 字段定义) + DEPLOYMENT.md (3.2 章节标题). 4 处 "9 必填" 全部改成 "8 必填 (用户编号 AI 自动分配, 不算 8 个之一)" | `SKILL.md`, `DEPLOYMENT.md` |
| 2 | 🟥 必修 | SKILL.md frontmatter description 加一句 "支持 slot-scoped 评估 (2.1: 单餐用户也能 create-order 该餐次, 不再被另一餐的 3 必填 = '未定' 卡住)" — 让 Mavis 在自动加载时能识别这个能力 | `SKILL.md` (frontmatter) |
| 3 | 🟥 必修 | 新增 `scripts/tests/` 单元测试 (29 个 case) + `pytest.ini`. 跑 `python -m pytest scripts/tests/` 1-2 秒出结果, 验证 4 个核心模块不回归 | `scripts/tests/*.py`, `pytest.ini` |
| 4 | 🟥 必修 | `SLOT_REQUIRED_FIELDS` / `SLOT_ORDER_FIELDS` / `SLOT_USER_TO_ORDER_FIELDS` / `VALID_SLOTS` 集中定义在 `manage_user_archive.py` 顶部. `manage_orders.slot_field_map` 改成读这个常量, 避免散落手写. 5 个常量一行看清 | `scripts/manage_user_archive.py`, `scripts/manage_orders.py` |
| 5 | 🟥 必修 | WPS 锁文件友好提示: `meal_workbook_excel.write_xlsx` 写文件前检测 `~${filename}` 锁文件存在 → raise `FriendlyError("WPS 还在打开 {filename}, 请先关 WPS 再试")`. 不再裸 PermissionError | `scripts/meal_workbook_excel.py` |
| 6 | 🟥 必修 | 新增 `scripts/build.py`: 校验 zip 干净 (只含 client-meal-helper/ 目录 + 子文件, 拒绝 .git/__pycache__/*.pyc/绝对路径/客户工作区). 客户 vendor 升级前跑 `python scripts/build.py check --zip <新 zip>` 确认干净 | `scripts/build.py` |
| 7 | 🟧 应该 | Red Lines #14 措辞加例子: 单午餐用户订午餐 4 字段 ok 即可, 晚餐 = "未定" 不阻断. 写得更具体, Mavis 拿到少踩坑 | `SKILL.md` (Red Lines #14) |
| 8 | 🟧 应该 | `command_ai_estimate_meal` 已经在 2.1 实现了 delete-then-add 模式 (跟 `replace-standard-meal` 一致), 2.2 加 unit test 覆盖. 不改实现, 加 `test_ai_estimate_meal.py` 3 case 验证 | `scripts/tests/test_ai_estimate_meal.py` |
| 9 | 🟧 应该 | `--workbook` flag 已经在 2.0 实现 (manage_user_archive / manage_meal_data / manage_orders 都用 `args.workbook` 而不是 hardcode "配餐工作表.xlsx"). `init_meal_workbook.py` 也透传. 2.2 加 unit test 验证 init + 后续命令用同一 workbook name 能找到 | (已就绪, 验证测试在 `test_create_order_block.py` 等) |
| 10 | 🟧 应该 | `batch-create-orders` 新子命令: 跟 `create-orders` 行为完全一致, 只是名字更直白. 委托给 `command_create_orders`. 加 unit test 覆盖 3 case (注册/全成功/部分失败聚合) | `scripts/manage_orders.py`, `scripts/tests/test_batch_create_orders.py` |
| 11 | 🟧 应该 | SKILL.md 流程图加 ASCII 版本 (WPS/纯文本渲染器友好). Mermaid 流程图保留 (GitHub/Obsidian 用), 下面是 ASCII 树状流程图 | `SKILL.md` |
| 12 | 🟧 应该 | INSTALL.txt 扩充: 52 行 → 185 行. 新增 3 章节 — 前置检查 (WPS 锁文件 / Python 3.8+ / 跨平台路径) / 升级 vendor 时保留改动 (git init / zip 备份 / build.py 校验) / PowerShell 调 vendor 注意事项 (中文参数编码 / ~$ 锁文件陷阱 / 路径分隔符 / 后台任务) | `INSTALL.txt` |

### 改动文件总览

```
新增:
+ pytest.ini                                          # 2.2 新增 (pytest 配置)
+ scripts/build.py                                    # 2.2 新增 (zip 打包校验)
+ scripts/tests/__init__.py                           # 2.2 新增 (共享 fixtures)
+ scripts/tests/test_assess_required_status.py        # 2.2 新增 (5 case)
+ scripts/tests/test_ai_estimate_meal.py              # 2.2 新增 (3 case)
+ scripts/tests/test_batch_create_orders.py           # 2.2 新增 (3 case)
+ scripts/tests/test_create_order_block.py            # 2.2 新增 (5 case)
+ scripts/tests/test_ready_for_status.py               # 2.2 新增 (9 case)
+ scripts/tests/test_wps_lock.py                      # 2.2 新增 (4 case)
+ .gitignore                                          # 2.2 新增 (vendor git init 用)

修改:
~ CHANGELOG.md                                        # 2.2 版本说明 (本文)
~ INSTALL.txt                                         # 52 → 185 行
~ SKILL.md                                            # frontmatter + "8 必填" 统一 + Red Lines #14 例子 + ASCII 流程图
~ DEPLOYMENT.md                                       # "9 必填" → "8 必填" (1 处)
~ scripts/manage_user_archive.py                      # 集中 SLOT_REQUIRED_FIELDS 等常量
~ scripts/manage_orders.py                            # 集中常量 import + batch-create-orders alias
~ scripts/meal_workbook_excel.py                      # FriendlyError class + WPS 锁检测
```

### 验证

- **pytest**: 29/29 PASS in 1.86s
  - `test_assess_required_status.py` (5 case)
  - `test_ai_estimate_meal.py` (3 case)
  - `test_batch_create_orders.py` (3 case)
  - `test_create_order_block.py` (5 case)
  - `test_ready_for_status.py` (9 case)
  - `test_wps_lock.py` (4 case)

- **关键 T 步骤验证** (用手工跑的命令覆盖 T0/T1/T3/T4/T6/T14):
  - T0: `python -c "import manage_user_archive, manage_orders, ..."` → OK
  - T1.1: `init_meal_workbook.py` → "Initialized workbook: ..."
  - T1.2: `inspect_meal_workbook.py` → 3 sheet (用户档案 18 列 / 订单流水 10 列 / 每日标准餐 12 列)
  - T3.1: `create-user --用户姓名 张三 ...` → 用户编号 "U001" + 自动分配提示
  - T4.2: `get-user --user-id U001` → `可录入订单=true` + `可录入订单(午餐)=true` + `可录入订单(晚餐)=true`
  - T6: `create-order --订餐日期 2026-05-27 --用户编号 U001 --餐次 午餐` → `订单编号 ORD-20260527-U001-L`
  - **T14.1**: 建档单午餐用户 → `用户编号 "U002"`
  - **T14.3**: 单午餐用户 `create-order --餐次 午餐` → **通过** (2.1 关键修复)
  - **T14.4**: 单午餐用户 `create-order --餐次 晚餐` → 阻断 `状态: "档案不齐"`, `餐次: "晚餐"`

### Backward compat 策略

- **API 签名**: 全部保持不变. `batch-create-orders` 是 `create-orders` 的 alias, 两个名字都能用.
- **`get-user` / `create-order` 行为**: 跟 2.1 完全一致 (slot-scoped check).
- **新常量** (`SLOT_USER_TO_ORDER_FIELDS` / `VALID_SLOTS`): 加在 `manage_user_archive` 顶部, 跟已有的 `SLOT_REQUIRED_FIELDS` / `SLOT_ORDER_FIELDS` 并存. 旧脚本 import 老的常量继续能用.
- **新错误类型** `FriendlyError`: 继承 `RuntimeError`, 客户 wrapper 旧代码 `except Exception` 仍能 catch.
- **新工具** `build.py` / `tests/`: 纯新增, 不影响现有 CLI 命令.
- **客户工作区**: 不破坏 6/1-6/3 客户数据 (8 用户 + 29 订单 + 11 套餐 + 9 汇总/标签).

### 不在本版本范围

- 不改 vendor 的"先建档后补" 主动反问机制 (跟 2.1 一致)
- 不改 vendor 的"一餐一行" 数据模型 (Red Lines #15, 跟 2.1 一致)
- 不改 vendor 的"`未定` 占位符" 语义 (跟 2.1 一致)
- 不改 `generate_summary.py` / `generate_labels.py` 公式链逻辑
- 不改 `init_meal_workbook.py` 行为 (仅文档描述 + zip 校验工具)

### 实施日期

2026-06-05 by coder agent (via `mavis team plan` plan_01ce22f8).

---

## 2.1 — 2026-06-05

### Breaking change: `create-order` 阻断范围改为 per-slot (slot-scoped check)

**问题**: 2.0 的 `create-order` 用 global 8 必填 (用户姓名 + 午晚 6 字段 + 联系电话) 评估, 单餐用户场景 (e.g. 小寒只订午餐, 晚餐 3 必填 = "未定") 会被错误地卡住连午餐也录不进. 跟"一餐一行" 数据模型 (Red Lines #15) 不对齐.

**修复**: 改成按餐次独立评估 — `create-order` 只看该餐次的 3 必填 (目标热量 + 配送地址 + 配送时间) + 联系电话 = 4 字段全 ok 才下单.

### 改动文件

| 文件 | 改动 |
|------|------|
| `scripts/manage_user_archive.py` | 新增 `ready_for_status(status, slot=None)` 函数; `ready_for_order(status)` 改成薄包装 (backward compat). `command_get_user` 输出新增 `可录入订单(午餐)` / `可录入订单(晚餐)` per-slot flag, 老的 `可录入订单` global flag 保留作为"标准档案齐" 标志. |
| `scripts/manage_orders.py` | `_create_order_inner` 改用 `ready_for_status(status, args.餐次)` 替换 `ready_for_order(status)`. 阻断时 JSON 回执新增 `餐次` / `缺哪些字段` (per-slot) / `可录入订单(该餐次)` 字段. `command_create_order` 错误处理同步更新. |
| `SKILL.md` | "必填状态评估" 章节加 slot-scoped 说明 (含表格对比 global vs per-slot). Red Lines #14 措辞微调 (从"9 必填" 改为"该餐次相关必填 + 联系电话, create-order 按餐次评估"). 流程图更新 (`可录入订单` 节点 → `可录入订单(餐次)` 节点). 场景 1 + 主动反问章节同步更新. |
| `DEPLOYMENT.md` | 3.2 章节 get-user 三种回执示例补 slot-scoped flag. 3.4 章节 create-order 说明补 slot-scoped 约束. 7 故障排除章节新增"单餐用户被 create-order 阻断"条目. |
| `scripts/test-script.md` | 新增 T14 测试组 (8 子步骤): 单午餐用户场景 + 反向单晚餐用户场景 + backward compat 验证 + 清理. 跑完报告更新到 T0-T14. |

### Backward compat 策略

- **API 签名**: 全部保持不变. `ready_for_order(status)` 仍存在, 内部调 `ready_for_status(status, slot=None)` 走 global 路径, 跟 2.0 行为完全一致.
- **`get-user` 输出**: 老的 `可录入订单` (global) flag 保留, 含义不变 ("8 必填都 ok 是'标准档案齐'状态"). 新增 5 个 per-slot 字段 (2 个 flag + 4 个 missing/placeholder 列表) 作为 additive 字段.
- **`create-order` 命令签名**: 不变. 内部行为变更: 阻断判定从 global 改成 per-slot.
- **客户 wrapper**: 老的 wrapper 如果读 `可录入订单` 当 global 阻断判断, 跟 2.0 行为一致 (即单餐用户仍被卡). 客户想用 2.1 的 slot-scoped 通过, 应改成读 `可录入订单(餐次)`.

### 影响评估

| 场景 | 2.0 行为 | 2.1 行为 |
|------|----------|----------|
| 全齐用户 (8 必填 ok) | create-order 通过 | create-order 通过 (regression OK) |
| 单餐用户 (只订午餐, 晚餐 3 必填 = 未定) | create-order 午餐 阻断 | create-order 午餐 通过 ✅ (修复) |
| 单餐用户 create-order 不订那餐 | create-order 阻断 | create-order 阻断 (per-slot 4 必填不全) |
| get-user 输出 schema | `可录入订单` (global) | `可录入订单` (global, 保留) + `可录入订单(午餐)` + `可录入订单(晚餐)` |
| 老测试 T0-T13 | 全部 PASS | 全部 PASS (regression OK) |
| 新增 T14 | 无 | 8 子步骤 PASS, 验证单餐用户 + 反向 + backward compat |

### 不在本版本范围

- 不改 vendor 的"先建档后补" 主动反问机制 — 只是把阻断范围精确化
- 不改 vendor 的"一餐一行" 数据模型 (Red Lines #15) — 跟 2.0 一致
- 不改 vendor 的"`未定` 占位符" 语义 — 跟 2.0 一致
- 不改 `assess_required_status` 内部逻辑 — 跟 2.0 一致 (per-slot 评估是上层组合)
- 不改 `generate_summary.py` / `generate_labels.py` — 跟 2.0 一致 (订单是按 slot 走的)

### 实施日期

2026-06-05 by coder agent (via `mavis team plan` plan_071ea626).
