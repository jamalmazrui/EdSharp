---
title: "Workbook Title"
author: "Your Name"
lang: en-US
description: "An Excel workbook: each table its own sheet, numbers as numbers, and formulas."
export: xlsx
formulas: yes
---

<!-- How to use this template: replace the tables with your own, save, then press Control+Shift+X (Export Format) and choose xlsx. Each table becomes a worksheet named by the heading just above it, and its first row is the header. A cell holding a plain number, such as 1200 or 4.50, becomes a number Excel can add up; one with a leading zero, such as a zip code, stays as you typed it. A cell starting with an equals sign is a formula, because the line formulas: yes is above; Excel works it out when the workbook opens. Text outside the tables, like this note, does not appear in the workbook. -->

# Workbook Title

## Budget

| Item | Planned | Spent |
| --- | ---: | ---: |
| Rent | 1200 | 1200 |
| Food | 450 | 482.75 |
| Transit | 90 | 64.50 |
| Total | =SUM(B2:B4) | =SUM(C2:C4) |

## Contacts

| Name | Phone | Zip |
| --- | --- | --- |
| Main office | 555-0100 | 02134 |
| Help desk | 555-0199 | 98101 |
