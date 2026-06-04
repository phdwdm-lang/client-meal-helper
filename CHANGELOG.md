# client-meal-helper Changelog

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
