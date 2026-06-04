# Table Templates

## Overview

The user-facing and business-data workbook is:

- `配餐工作表.xlsx`

Skill JSON files are only configuration/schema hints. They must not contain real order rows, standard meal rows, generated summaries, phone numbers, addresses, or notes.

Default workspace:

```text
配餐工作区/
  配餐工作表.xlsx
  输出/
    配餐计划汇总表.xlsx
    YYYY-MM-DD_餐次_配餐便签打印模板.xlsx
```

All field names, sheet names, and file names should remain Chinese.

## 配餐工作表.xlsx

First-use initialization must generate `配餐工作表.xlsx` as an actual Excel workbook with three base sheets:

- `用户每日订餐数据`
- `每日标准餐`
- `配餐计划汇总表`

Default initialization must not include real-name sample rows.

Visual standards:

- `用户每日订餐数据` and `每日标准餐` use a styled first-row header.
- Required headers use `FFFFE599`.
- Optional/body/classification headers use `FFD9D9D9`.
- Phone/address/delivery-time/note headers use `FFF4CCCC`.
- `配餐计划汇总表` uses the confirmed original layout:
  - row 1: `配餐计划汇总表`, style `FFB7DEE8`, bold, font size 14
  - row 2: `日期 / 餐次 / 标准餐名称 / 标准餐热量kcal / 订餐人数`
  - row 4: `一、配餐总量表`, style `FFFCE4D6`
  - row 5: total food prep table headers
  - row 10: `二、用户饮食计划表`, style `FFD9EAD3`
  - row 11: user meal plan table headers, including `配送时间` immediately after `配送地址`

Do not replace the `配餐计划汇总表` base sheet with a flat one-row field list.

## Sheet: 用户每日订餐数据

Fields and order:

- `日期`
- `用户编号`
- `用户姓名`
- `是否订餐`
- `订餐餐次`
- `每日可摄入热量kcal`
- `午餐目标热量kcal`
- `晚餐目标热量kcal`
- `性别`
- `年龄`
- `身高cm`
- `体重kg`
- `BMI`
- `体脂率%`
- `联系电话`
- `配送地址`
- `配送时间`
- `用户备注`

Do not remove body data fields, even when calculations do not use them.

`配送时间` must stay immediately after `配送地址`.

First version assumes this structure is not modified by users. Scripts must still find fields by header text instead of hardcoded column indexes.

## Sheet: 每日标准餐

Fields and order:

- `日期`
- `餐次`
- `标准餐名称`
- `标准餐热量kcal`
- `食物名称`
- `食物类别`
- `标准重量g`
- `每100g热量kcal`
- `每100g蛋白质g`
- `每100g脂肪g`
- `每100g碳水化合物g`
- `备注`

Every food row must repeat `日期`, `餐次`, `标准餐名称`, and `标准餐热量kcal`.

First version assumes this structure is not modified by users. Scripts must still find fields by header text instead of hardcoded column indexes.

## Base Sheet: 配餐计划汇总表

The base `配餐计划汇总表` sheet is a visual template using the confirmed original layout:

1. top title: `配餐计划汇总表`
2. top info row
3. blank row
4. `一、配餐总量表`
5. total food prep table
6. blank row
7. `二、用户饮食计划表`
8. per-user meal plan table

## Generated Meal-Slot Sheets

When generating meal plans, create one generated sheet per processed date + meal slot in both:

- the main `配餐工作表.xlsx`
- `输出/配餐计划汇总表.xlsx`

Sheet names:

- `YYYY-MM-DD 午餐`
- `YYYY-MM-DD 晚餐`

Never put lunch and dinner into the same generated summary sheet.

Each generated meal sheet must contain, in order:

1. top summary row
2. blank row
3. `一、配餐总量表`
4. total food prep table
5. blank row
6. `二、用户饮食计划表`
7. per-user meal plan table

User meal table begins with:

- `用户编号`
- `用户姓名`
- `联系电话`
- `配送地址`
- `配送时间`
- `每日可摄入热量kcal`
- `本餐目标热量kcal`
- `本餐套餐热量kcal`

Then one dynamic group per food:

- `食物一`
- `食物一份量g`
- `食物一热量kcal`
- `食物二`
- `食物二份量g`
- `食物二热量kcal`

Trailing columns:

- `本餐总重量g`
- `蛋白质g`
- `脂肪g`
- `碳水化合物g`
- `用户备注`

Do not include process-only fields such as `缩放比例`, `热量差值kcal`, `达标率%`, or `标准餐明细热量kcal`.

## 配餐便签打印模板.xlsx

Final printable/exportable label workbook.

Sheet name:

- `配餐便签打印`

Columns:

- `用户姓名`
- `本餐卡路里量kcal`
- `蛋白质g`
- `脂肪g`
- `碳水化合物g`
- `套餐食物`

Rules:

- Create one `.xlsx` per processed meal slot.
- Filename pattern: `YYYY-MM-DD_餐次_配餐便签打印模板.xlsx`.
- Do not include `用户编号`, phone, address, delivery time, body data, scale factor, meal slot, or `食用提示`.
- `套餐食物` format is `食物名称 + 最终分量g`, separated by Chinese semicolon `；`.
