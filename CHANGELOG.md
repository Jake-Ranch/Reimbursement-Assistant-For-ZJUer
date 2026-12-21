# Changelog

## 1.17.0

- Aligned the main-window four-category totals with Word/PDF: mixed-category invoices are kept whole and counted under the category with the largest subtotal.
- The detail table still shows original item-level categories; a note shows how many mixed invoices were grouped whole.
- Eliminates the former 64.00 difference between the main window and stock sheets while retaining the no-split rule.

## 1.16.0

- Both merged-PDF buttons now open a sort dialog; default is **金额 从小到大**, matching Word.
- Sort choices: amount ascending/descending, invoice date ascending/descending.
- Applies to four-category merged PDFs and the 500+ merged PDF.

## 1.15.0

- Word stock-sheet export now defaults to **金额 从小到大** (amount ascending), not invoice-date order.
- Date ascending/descending and amount descending remain selectable; merged PDFs still use invoice-date order.

## 1.14.0

- Fasteners (螺丝/螺钉/螺栓/螺柱/螺母/铜柱/垫片/垫圈/弹簧/卡簧等) now always go **横向专用材料费**, regardless of price; the 20.80 screw no longer falls into vertical.
- Horizontal part matching now also checks the **spec** field: `电子模块` with spec `CH340C串口线` is recognized as a cable and goes horizontal.
- Added `串口线` as a wire family keyword.
- Core devices (development boards, motors, bearings, belts, sensors, switch-mode power supplies, etc.) remain vertical.

## 1.13.0

- Added low-price preference: vertical material items with subtotal below 20 yuan default to horizontal material, with core vertical exceptions (motors/steppers, bearings, belts, gears, development boards, ICs, sensors, adapter boards, switch-mode power supplies).
- In the current batch, 59 low-price vertical items moved to horizontal; 14 core low-price items stayed vertical (sum 139.08).
- Classification is applied consistently to the main window, Word sheets, and PDF grouping.

## 1.12.0

- Added broad **电子配套件** classification: wires/cables (including 软排线), connectors/terminals/headers, plugs/sockets, XT30/XT60/JST, FPC/FFC, switches/buttons/relays → **横向专用材料费**.
- Added **核心板卡优先**: 开发板/开关电源/转接板/电路板/PCB/传感器 etc. stay **纵向专用材料费** even when their names mention 排针/排线/开关.
- Classification is no longer limited to literal “电线”; these are family keywords with core-board exceptions.
- Added regression tests.

## 1.11.0

- Word stock-sheet row amount now comes directly from the invoice's bottom-right 价税合计, never from summing item lines.
- The 金额 column carries that total; 税额 is left blank; 金额小计 equals the same total.
- This applies together with the no-split rule: one invoice = one row in one category.
- Updated regression tests and docs.

## 1.10.0

- **One invoice is never split across stock sheets or merged PDFs.** An invoice spanning categories is kept whole and assigned to the category with the largest subtotal (tie: first item's category).
- Word row amount = whole invoice total (non-non-reimbursable items), quantity 1.
- The main window remains item-level; total of the four sheets still matches the main reimbursable total, though mixed invoices can make per-category sums differ.
- Added a regression test for the 214.00 development board + 64.00 camera invoice.

## 1.9.0

- Word export dialog now offers four sort choices: 开票日期从早到晚 / 从晚到早 / 金额从小到大 / 金额从大到小.
- Applies to all four stock sheets; default remains invoice date ascending.
- Amount sorting uses the sheet row subtotal (same amount falls back to invoice date, then invoice number).
- Merged PDFs still use invoice-date order.

## 1.8.0

- Added an `导出500以上 PDF` button and menu item.
- It merges checked invoices whose **价税合计 ≥ 500 元（含500）** into one PDF, sorted by invoice date.
- Existing four-category PDF export remains unchanged.

## 1.7.1

- Word generation deduplicates invoices internally, so the same invoice read from the original PDF and the merged PDF produces exactly one row per category.
- Merged-PDF generation also deduplicates before splitting into four categories.

## 1.7.0

- Word stock sheets now use **one row per invoice per category**, not one row per item. Same-category items on one invoice are merged; quantity is fixed at 1; amount is the category subtotal.
- Invoice/category rows are sorted by invoice date ascending, matching the merged PDF order.
- Restored the original official document title `浙江大学科研材料入库单（财务记账联）` for all four sheets; only the file names use the four category names.
- No more per-screw/per-item rows.

## 1.6.2

- Word output files and document titles now use the exact four category names:
  `横向专用材料入库单`, `纵向专用材料入库单`, `横向测试加工入库单`, `纵向测试加工入库单`.
- No extra “科研材料/科研测试加工” naming.

## 1.6.1

- 3D-printing consumables such as 抛光液/光敏树脂/打印树脂/3D打印耗材/打印耗材 now classify as **横向专用材料费**, not 横向测试加工费.
- This exception runs before the generic `3d打印` test-processing rule.

## 1.6.0

- `.STEP` / `.STP` / `.IGS` / `.IGES` 3D custom files now classify as **横向测试加工费**, not material.
- Merged invoice PDFs now follow the same four buckets as the four stock sheets: 横向专用材料 / 纵向专用材料 / 横向测试加工 / 纵向测试加工.
- An invoice spanning multiple categories appears in each corresponding PDF; each PDF matches the amount/category of its stock sheet.
- Empty categories skip PDF generation but still get a 0.00 stock sheet.

## 1.5.0

- Word now generates **four separate stock sheets**: 横向专用材料 / 纵向专用材料 / 横向测试加工 / 纵向测试加工, one for each main-window bucket.
- No more merging across categories and no invoice-level merging: every item is its own row.
- CNC/3D-printing/acrylic/custom/cloud/testing services stay **横向测试加工费** and go into the separate 横向测试加工 sheet, not the material sheet.
- Reverted the 1.4.0 behaviour that moved physical processing into material.
- Material sheets and test-processing sheets use different titles/headers.

## 1.4.0

- CNC/3D printing/acrylic/custom processing with a physical deliverable now classifies as **横向专用材料费** and is written into the material stock sheet.
- Cloud/technical/testing services without a physical deliverable remain **横向测试加工费** and are excluded from the stock sheet.
- Model/spec fallback for CNC/3D printing/custom/acrylic now points to horizontal material.
- Word defaults to one item per row, so physical processing items get independent material rows.
- Rule order: 无法报销 → 横向专用材料费 → 横向测试加工费 → 纵向专用材料费.

## 1.3.1

- Word 入库单 now defaults to a **single combined file** whose total equals the main window's `材料合计（进材料入库单）`.
- When split into 纵向/横向, rows are forced to item level so each group total matches the main window categories (a mixed invoice can no longer shift money between groups).
- Added an explicit material total to the main statistics bar.
- Added a Word-vs-main reconciliation check and warning.

## 1.3.0

- Removed the unclassified bucket: all items that do not match a rule now default to **横向专用材料费**.
- Blank physical items still use the `实体材料` remark and are counted as horizontal material.
- Same-invoice `价外费用` follows the invoice's material classification; if the invoice has no material, it defaults to horizontal material.
- Updated UI, Word output, rule guide, docs and tests accordingly.

## 1.2.0

- Same-invoice `价外费用` now follows the invoice's material classification and is written into the material stock sheet when the invoice contains material items.
- Fees on invoices without material remain counted but unclassified.
- Added tests for invoice-level fee following.

## 1.1.0

- Test-processing items (server/cloud, 3D printing, CNC/metal processing, acrylic/custom, testing) are classified as **横向测试加工费** instead of 纵向.
- Material stock sheet now contains **only** 专用材料费 / 实体材料; test-processing, services, and non-physical blank items are counted but not written to Word.
- Spec/model fallback: `cnc加工件`, `3D打印`, `定制`, `亚克力` in the specification are treated as horizontal test processing when the product name does not match.
- Added explicit physical vs. virtual heuristics and the `实体材料` fallback.
- Four-category UI: 横向/纵向 × 专用材料费/测试加工费, with test-processing shown but marked as not included in the material stock sheet.
- Right-click add/remove of non-reimbursable keywords with automatic rule/xlsx updates.
- Clean sample template/rules; no invoice records in the repository.

## 1.0.0

Initial open-source release.

- PDF invoice parsing for common Chinese e-invoice layouts.
- Invoice summary and item detail tables.
- Deduplication, invoice-date filtering, and checked-invoice export.
- Longitudinal/lateral × material/test-processing fee totals.
- Physical-item fallback recorded as `实体材料`.
- Right-click add/remove of non-reimbursable keywords, with automatic rule and xlsx updates.
- Word 入库单 generation split by 纵向/横向.
- Separate 纵向/横向 merged PDFs sorted by invoice date, with timestamps.
- Local-only processing; no network calls, telemetry, or API keys.
- Clean sample template and sample classification rules with no personal invoice records.
