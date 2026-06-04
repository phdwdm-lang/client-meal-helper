# Business Rules

## Confirmed Scope

- First version supports `午餐` and `晚餐`.
- Do not add `早餐目标热量kcal`.
- Same date + same meal slot allows exactly one standard meal.
- Do not handle multiple package types, restrictions, allergies, replacements, or medical nutrition advice.
- Keep standard meal food order as Excel row order. Do not add `食物序号`.
- Meal labels do not include `食用提示`.
- The production workflow is one local styled `配餐工作表.xlsx` plus xlsx exports.
- `配餐工作表.xlsx` is the only real business data source.
- JSON is only lightweight skill config/schema. Do not store orders, standard meals, generated summaries, phone numbers, addresses, or notes in JSON.
- Do not use remote spreadsheets, document connectors, remote file IDs, document search, or remote memory lookup.

## Local Workspace

Default workspace:

```text
./配餐工作区
```

Default layout:

```text
配餐工作区/
  配餐工作表.xlsx
  输出/
    配餐计划汇总表.xlsx
    YYYY-MM-DD_餐次_配餐便签打印模板.xlsx
```

Path rules:

- All generated paths must be cross-platform.
- Use `pathlib.Path` in scripts.
- Never hardcode `/Users/...`, `/home/...`, or `C:\Users\...`.
- If a path argument is relative, resolve it inside `--workspace`.
- If a path argument is absolute, use it as provided.
- Chinese file names are allowed on Windows, macOS, and Linux.
- Generated file names must not contain Windows-invalid characters: `\ / : * ? " < > |`.

## Excel Workbook

Business workbook:

- `配餐工作表.xlsx`

It must contain these three base Chinese sheets:

- `用户每日订餐数据`
- `每日标准餐`
- `配餐计划汇总表`

The `配餐计划汇总表` sheet in the base workbook is a visual template, not a flat field list. It must contain:

1. `配餐计划汇总表`
2. `日期 / 餐次 / 标准餐名称 / 标准餐热量kcal / 订餐人数`
3. blank row
4. `一、配餐总量表`
5. total food prep table
6. blank row
7. `二、用户饮食计划表`
8. per-user meal plan table

First-version structure limits:

- Users should not rename sheets.
- Users should not add, delete, or move columns.
- Users should not insert title or instruction rows above headers.
- Users should not add unknown business columns.
- Scripts must still identify fields by header text, not by hardcoded column indexes.
- If structure changes are detected, scripts should warn or fail clearly instead of silently writing uncertain data.

## Output Files

Generated meal summary workbook:

- `输出/配餐计划汇总表.xlsx`

Rules:

- Create one independent sheet per processed date + meal slot.
- Sheet name pattern: `YYYY-MM-DD 餐次`, for example `2026-05-26 午餐`.
- If lunch and dinner are both processed on the same date, create two sheets: `YYYY-MM-DD 午餐` and `YYYY-MM-DD 晚餐`.
- Do not put multiple meal slots into the same summary sheet.
- Each meal summary sheet must keep the original two-section layout:
  - `一、配餐总量表`
  - `二、用户饮食计划表`

The main `配餐工作表.xlsx` must also be refreshed with one generated summary sheet per processed date + meal slot using the same `YYYY-MM-DD 餐次` sheet naming rule.

Generated label files:

- One `.xlsx` file per processed meal slot.
- Filename pattern: `YYYY-MM-DD_餐次_配餐便签打印模板.xlsx`.
- Example: `2026-05-26_午餐_配餐便签打印模板.xlsx`.

## Meal Slot Handling

If the user specifies a meal slot, process only that slot.

If not specified, detect ordered slots from target-date rows where `是否订餐=是`.

Normalize common separators in `订餐餐次`: `|`, `、`, `，`, `,`, `/`.

## Completing Order Data

When target-date order data is missing, ask which users ordered and which meal slots.

For an existing user, reuse historical data with this priority:

- Match by `用户编号` first.
- If no `用户编号` is provided, match by `用户姓名`.
- If multiple possible users match, ask the user to confirm which one to use.
- Copy the user's most recent complete historical row.
- Update `日期`, `是否订餐`, and `订餐餐次` for the new order.
- If the user explicitly provides new body data, calorie targets, phone, delivery address, delivery time, or notes, use the new values instead of copied historical values.

For a new user, collect required fields before writing:

- `用户姓名`
- `每日可摄入热量kcal`
- `午餐目标热量kcal`
- `晚餐目标热量kcal`
- `联系电话`
- `配送地址`
- `配送时间`

Generate `用户编号` automatically using `U` + an incrementing number, for example `U024`.

Do not estimate missing `午餐目标热量kcal` or `晚餐目标热量kcal` unless the user explicitly asks AI to calculate calorie targets from body data. If doing so, explain the basis and ask for human confirmation.

If the same user already has a row for the same date, ask whether to overwrite that user's date row or keep it.

## Completing Standard Meal Data

When standard meal data is missing, ask for:

- standard meal name
- standard meal calories
- each food's name
- food category
- standard weight

If the user provides food name, category, and standard weight but does not provide per-100g nutrition fields, apply AI Nutrient Estimation.

Every food row must repeat `日期`, `餐次`, `标准餐名称`, and `标准餐热量kcal`. Do not leave these fields empty for subsequent food rows of the same standard meal. This ensures filtering and reading work correctly.

Optional field:

- `备注`

If the same date + meal slot already has a standard meal, ask whether to overwrite it or cancel.

## AI Nutrient Estimation

If the user provides food name, category, and standard weight but omits per-100g nutrition fields, AI may estimate `每100g热量kcal`, `每100g蛋白质g`, `每100g脂肪g`, and `每100g碳水化合物g` based on common food nutrient databases. Estimation defaults to healthy cooking methods such as steamed, boiled, or baked with minimal oil.

Inform the user that these are estimated values and recommend verification.

If `备注` is empty, write `AI估算，待核验` into `备注`; if `备注` already has content, append `；AI估算，待核验`.

## Local Scripts

Initialize an empty workbook for first-time use:

```bash
python scripts/init_meal_workbook.py --workspace ./配餐工作区
```

Inspect workbook structure:

```bash
python scripts/inspect_meal_workbook.py --workspace ./配餐工作区
```

Manage orders and standard meals:

```bash
python scripts/manage_meal_workbook.py --workspace ./配餐工作区 list-orders --date 2026-05-26
python scripts/manage_meal_workbook.py --workspace ./配餐工作区 upsert-order --日期 2026-05-26 --用户编号 U001 --用户姓名 用户A --配送时间 12:00-12:30
python scripts/manage_meal_workbook.py --workspace ./配餐工作区 list-standard-meal --日期 2026-05-26 --餐次 午餐
```

Generate outputs:

```bash
python scripts/generate_meal_outputs.py --workspace ./配餐工作区 --date 2026-05-26
```

Important:

- Default initialization creates `配餐工作表.xlsx` and `输出/`.
- Default initialization does not include sample users.
- If input data is changed after generation, run generation again to refresh generated meal-slot sheets.
- First version rewrites the workbook with the standard supported layout. It does not preserve complex Excel features such as charts, pivot tables, macros, custom formulas, or unsupported user-added columns.
