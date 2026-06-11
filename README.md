# client-meal-helper

> 客户每日配餐助手 skill for Mavis / Codex CLI — 本地优先,Excel 主簿,无外部依赖。

## 是什么

`client-meal-helper` 2.2 是一个**本地工具集**,帮客户每天维护一份 Excel 配餐数据(主簿 3 sheet:
用户档案 / 订单流水 / 每日标准餐),按客户给的每日可摄入热量反推营养目标,生成配餐方用的
汇总表和番茄标签网站用的打印标签表。

**2.2 关键特性**(跟 1.0 / 2.0 不同):
- ✅ **3 sheet 长期维护**(用户档案 / 订单流水 / 每日标准餐),不再合并
- ✅ **一餐一行**(订单流水中 1 用户 1 天 2 餐 = 2 行),不再用 `|` 分隔餐次
- ✅ **9 必填字段** 8 个由客户提供 + 用户编号 AI 自动分配,客户可填"未定"占位但 create-order 前必须补成真值
- ✅ **AI 不自动反推必填值**:必填字段缺失时主动反问客户拿真值
- ✅ **slot-scoped 评估**(2.1+):create-order 按餐次独立评估 4 必填(3 + 联系电话),单餐用户不再被误卡
- ✅ **29 个 pytest 单元测试**(2.2+),1.5 秒跑完
- ✅ **WPS 锁文件友好提示**(2.2+),告别"WinError 5 拒绝访问"
- ✅ **`batch-create-orders` 子命令**(2.2+),一行命令批量录单
- ✅ **`build.py` zip 校验**(2.2+),防止 vendor 包带脏文件

## 适用对象

- **客户**:用 Mavis(原 minimax)或 Codex CLI 跑这个 skill 的**实际使用者**
- **部署方**:把 vendor 解压到客户电脑、帮客户首次 init 的**IT/支持人员**
- **开发者**:扩展 skill 加新 slot(早餐/宵夜)、加新命令的**开发者**

## 安装

### 前置要求

- **Python 3.8+**(验证:`python --version`)
- **平台**:Windows / macOS / Linux 都行
- **Mavis 或 Codex CLI** 二选一(决定 skill 目录路径)

### 部署位置

| 平台 | vendor skill 目录 |
|------|------------------|
| Mavis | `~/.mavis/skills/client-meal-helper/` |
| Codex CLI | `~/.codex/skills/client-meal-helper/` |

### 步骤

```bash
# 1. 解压 vendor 到正确目录
unzip client-meal-helper-v2.2.zip -d ~/.mavis/skills/   # Mavis 用户
# 或
unzip client-meal-helper-v2.2.zip -d ~/.codex/skills/   # Codex CLI 用户

# 2. 验证解压(应该有 SKILL.md)
ls ~/.mavis/skills/client-meal-helper/SKILL.md

# 3. 跑单元测试(健康检查)
cd ~/.mavis/skills/client-meal-helper/scripts
python -m pytest -q
# 期望: 29 passed in ~1.5s
```

### 第一次使用

打开 Mavis(或 Codex CLI),它会自动加载 skill,然后**主动问客户**:
> "你希望把配餐文件存在哪里?"

客户给路径后,vendor 跑:
```bash
python scripts/init_meal_workbook.py --workspace <客户给的路径>
```

这条命令会:
1. 创建主簿 `配餐工作表.xlsx`(3 sheet)
2. 把工作区路径记到 `~/.client-meal-helper/state.json`
3. 后续所有命令不传 `--workspace` 也行

## 文档

- [`SKILL.md`](./SKILL.md) — 完整 skill 说明书(Mavis 加载时读这个)
- [`DEPLOYMENT.md`](./DEPLOYMENT.md) — 部署 + 上手 + 故障排除
- [`INSTALL.txt`](./INSTALL.txt) — 简洁安装指引
- [`CHANGELOG.md`](./CHANGELOG.md) — 版本变更记录
- [`references/`](./references/) — 业务规则 / 计算规则 / 表格模板

## 命令一览(12 个)

### Lifecycle
- `init_meal_workbook.py` — 第一次跑,创建主簿
- `inspect_meal_workbook.py` — 检查主簿结构

### 用户档案
- `manage_user_archive.py list-users` / `get-user` / `create-user` / `update-user`

### 订单流水
- `manage_orders.py list-orders` / `create-order` / `delete-order` / **`batch-create-orders`**(2.2+)

### 每日标准餐
- `manage_meal_data.py list-standard-meal` / `replace-standard-meal` / `delete-standard-meal` / `ai-estimate-meal` / `list-day-output`

### 生成导出
- `generate_summary.py` — 配餐方汇总表(每餐一个 sheet,带 VLOOKUP 公式)
- `generate_labels.py` — 番茄标签网站打印表

### 工具
- **`build.py`**(2.2+) — 校验 / 打包 vendor zip

## 开发

### 单元测试
```bash
cd scripts
python -m pytest -q                # 29 cases in ~1.5s
```

### 跑手测(T0-T14)
参考 `scripts/test-script.md`。

### 改 vendor 后打包
```bash
cd scripts
python build.py build --output ../client-meal-helper-v2.3.zip
python build.py check --zip ../client-meal-helper-v2.3.zip
```

## 版本

| 版本 | 说明 |
|------|------|
| 2.0 | 初始发布:3 sheet 长期维护 + 9 必填 + 主动反问 |
| 2.1 | slot-scoped create-order(单餐用户不再被误卡) |
| 2.2 | 12 项优改:单元测试 / WPS 锁 / batch-create / build.py / 文档统一等 |

完整变更见 [CHANGELOG.md](./CHANGELOG.md)。

## 许可

Internal use only — vendor 是客户专用工具,未授权对外。
