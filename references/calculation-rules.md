# Calculation Rules

## Internal Scale Base

Do not use the manually entered `标准餐热量kcal` as the scaling base when food-detail nutrition rows are available. `标准餐热量kcal` is a nominal/reference value for human review and warning checks only. Use food-detail-derived calories as the calculation source of truth:

`标准餐明细热量kcal = sum(标准重量g * 每100g热量kcal / 100)`

`每日标准餐` nutrition fields are explicitly per-100g fields: `每100g热量kcal`, `每100g蛋白质g`, `每100g脂肪g`, `每100g碳水化合物g`.

Keep this calculation internal. Do not display `标准餐明细热量kcal`, scale factor, calorie gap, or achievement rate in the user-facing table.

## Scale Factor

For lunch:

`scale = 午餐目标热量kcal / 标准餐明细热量kcal`

For dinner:

`scale = 晚餐目标热量kcal / 标准餐明细热量kcal`

## Food Weight

`计算分量g = 标准重量g * scale`

`初始分量g = 计算分量g rounded to nearest 5g`

Use fixed 5g rounding.

## AI Automatic Gram Adjustment

After 5g rounding, automatically adjust food grams to make final meal calories close to the user's target calories.

Rules:

- Adjust only in 5g increments.
- Target absolute calorie gap: <= 10 kcal where practical.
- Acceptable absolute calorie gap: <= 20 kcal if exact matching would require disproportionate changes.
- Prefer small adjustments that preserve the original standard meal ratio.
- Default adjustment priority when `食物类别` is available: staple/main carbohydrate foods first, protein foods second, vegetable/low-calorie foods last. **`食物类别` is strongly recommended in `每日标准餐` because the algorithm falls back to row-order only when it is absent, which may produce less optimal adjustments.**
- Keep all adjustment process details internal; do not show scale factor, calorie gap, or achievement rate in the user-facing output.

Deterministic adjustment algorithm:

1. Calculate initial weights from `标准重量g * scale`, then round each food to the nearest 5g.
2. Generate candidate weight combinations around the initial rounded weights. Default search range is the greater of +/-40g or +/-20% of each initial weight, always in 5g increments, and never below 5g for any included food.
3. Exclude candidates that would require disproportionate changes unless no acceptable candidate exists. A disproportionate change means any single food changes by more than 40g and more than 25% from the initial rounded weight.
4. Score each candidate in this exact order:
   - smallest absolute calorie gap from the target meal calories;
   - smallest total absolute gram adjustment from the initial rounded weights;
   - smallest ratio distortion compared with the standard meal food ratio;
   - category priority: changes in staple/main carbohydrate foods before protein foods before vegetable/low-calorie foods;
   - original food row order as the final tie breaker.
5. Choose the first candidate after sorting by the score above.
6. If no candidate reaches <= 10 kcal gap, choose the best candidate within <= 20 kcal. If no candidate reaches <= 20 kcal, still output the best candidate but report a non-blocking warning.
7. The same input data MUST produce the same final grams every time.

## Actual Food Calories

`食物实际热量kcal = 每100g热量kcal * 最终分量g / 100`

## Actual Nutrients

`食物实际蛋白质g = 每100g蛋白质g * 最终分量g / 100`

`食物实际脂肪g = 每100g脂肪g * 最终分量g / 100`

`食物实际碳水化合物g = 每100g碳水化合物g * 最终分量g / 100`

## User Meal Totals

`本餐套餐热量kcal = sum(食物实际热量kcal)`

`本餐总重量g = sum(最终分量g)`

`蛋白质g = sum(食物实际蛋白质g)`

`脂肪g = sum(食物实际脂肪g)`

`碳水化合物g = sum(食物实际碳水化合物g)`

## Display Rounding

- food weights: integer grams
- total weight: integer grams
- meal calories: integer kcal
- protein/fat/carbohydrates: one decimal place

## Blocking Validation

Stop the affected meal slot if:

- required sheets are missing
- target date + meal slot has no standard meal rows
- target date + meal slot has multiple standard meal names
- target date + meal slot has multiple standard meal calorie values
- standard meal calories are missing or not positive
- user target meal calories are missing or not positive
- food name is missing
- standard weight is missing or not positive
- per-100g calories are missing or not numeric
- per-100g protein/fat/carbohydrates are missing or not numeric
- `每日可摄入热量kcal` is missing or not positive

Positive numeric fields (must be > 0):

- `标准餐热量kcal`, `标准重量g`, `每100g热量kcal`, `每日可摄入热量kcal`, meal target calories for the processed slot

Numeric fields that allow zero:

- `每100g蛋白质g`, `每100g脂肪g`, `每100g碳水化合物g`

## Local Workbook Output

Generated meal-slot sheets are written back into `配餐工作表.xlsx` and exported to `输出/配餐计划汇总表.xlsx`. Values should be generated final values, not spreadsheet formulas.

Do not expose process-only fields in the human-facing `配餐计划汇总表` sheet:

- `缩放比例`
- `热量差值kcal`
- `达标率%`
- `标准餐明细热量kcal`

These values may be included in script warnings when useful for auditing.

## Non-Blocking Warnings

Warn but continue if:

- delivery address is empty
- delivery time is empty
- phone is empty
- user note is non-empty
- food note is non-empty
- food-detail-derived standard meal calories differ from nominal `标准餐热量kcal` by more than 5% or 30 kcal
- macro-derived calories differ from nominal `标准餐热量kcal` by more than 5% or 30 kcal
- internal scale factor is greater than 2 or less than 0.5
- after automatic gram adjustment, final meal calories still differ from target calories by more than 20 kcal

Do not surface internal scale factor, calorie gap, or achievement rate as user-facing table columns. These are generation warnings only.
