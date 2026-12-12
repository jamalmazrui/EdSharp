---
title: "Document Title"
subtitle: "A subtitle, or delete this line"
author: "Your Name"
date: "12 December 2026"
lang: en-US
description: "A Word document: headings, lists, tables, a quotation and a footnote."
export: docx
---

<!-- How to use this template: replace the words with your own, save, then press Control+Shift+X (Export Format) and choose docx. The title, subtitle, author and date above become the document's title block, and the language helps a screen reader read it. This note does not appear in the Word document. -->

# Introduction

Write your opening here. Each line that starts with one number sign becomes a Heading 1 in Word, so a reader can move through the document by headings. Leave a blank line between paragraphs.

You can make words **bold** or *italic*, and link to a page with words that say where the link goes, such as [the Homer Tools page](https://jamalmazrui.github.io/HomerTools/).

## A Section Under the Introduction

Two number signs make a Heading 2, and three make a Heading 3. Keep the levels in order, without skipping one.

- A bulleted list starts each item with a hyphen.
- Each item is on its own line.
  - Indent two spaces for an item inside another.

1. A numbered list starts each item with a number and a period.
2. Word numbers the items itself.

# Tables

A Markdown table becomes a Word table whose first row repeats as the header.

| Task | Owner | Due |
| --- | --- | --- |
| Draft the report | Pat | 5 January 2027 |
| Review the draft | Lee | 12 January 2027 |

Table: Tasks for the report.

A table can also be written as records, one section a row, which is easier to edit when the cells hold a lot of text:

```inix
[]
Name=Main office
Phone=555-0100
Hours=Weekdays, 9 to 5
[]
Name=Help desk
Phone=555-0199
Hours=Every day, 8 to 8
```

# Quotations and Notes

> A quotation starts each line with a greater-than sign.

A footnote goes where a number should appear,[^1] and its text goes at the end of the document.

[^1]: This is the text of the footnote. Word puts it at the bottom of the page.
