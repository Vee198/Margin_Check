# CLAUDE.md — SLC Margin Studio (BOM / COGS / Contribution Margin)

Project owner: Veerachai (Head of Corporate Finance, SLC Group). Read this before changing anything.

## What this project does
Turns SLC's manual BOM-lookup + COGS costing into an automated pipeline and a web app that shows
**Contribution Margin (CM) by service and by Type**, plus a **promo simulator** (change qty/price →
live CM, the same logic Finance's old "Set A" model used).

## Data model (the key insight)
Three sources join on two keys:

| Source file | Grain | Key | Gives |
|---|---|---|---|
| `*FinalBom*.xlsx` sheets `SLC รวมรหัสเก่า-ใหม่ (อัพเดต)` + `S'Rene` + `HCN` | service × material | `new code` = ServiceID; `Material code` (IN…) / `Material (New code)` (FM…) | which materials a service uses + qty |
| `Q2 … Peak*.xlsx` sheet `Unit Cost` | material | `IN…` | standard unit price |
| `3_JO_Inventory_Detail_JO*.xlsx` sheet `JO_Inventory_Detail` | JO × material | `Job Order No`, `รหัสสินค้า` (FM…) | ACTUAL cost drawn per JO (Odoo stock moves) |
| `../Rental/data/Jo_Master_data.parquet` (Revones export) | JO × service line | `Joborderno`, `ServiceID` | revenue + service mix + sessions |

- BOM `new code` == Revones `ServiceID` (888 overlap; ~70% of Revones service-lines have a BOM).
- JO join Inv↔Revones ≈ 99.6% of 2026 JOs.
- Revenue = `rc_amount_plan_a` where `AccountCode` starts with 4, `ContractID` not starting `CP`, `Status`≠Void
  (same rule as the Rental P&L). Price/unit = revenue ÷ `ServedSessionConvert`.

## The BOM pick-one rule (was the manual pain point) — FIXED 2026-09-03
**The `cond` column (col E) decides, NOT the `*` inside Qty.** Values: `Fix` (additive, qty × unit cost),
`*` / `**` / `***` / `****` (rows sharing the same star string are ALTERNATIVES — one pick-one group per
star string across the whole service, cost = **usage-weighted average** of members, weight = real 2026 JO
usage qty), blank (joins the star group of its own blank-row segment if there is exactly one, otherwise the
legacy Qty-`*`/Remark-เลือก heuristic). `ไม่มี Consume` rows cost 0. Fix rows are de-duplicated by material
code and star-group members are unioned across the duplicate service blocks the BOM often contains.
See `_cond_class` / `_collect_units` in `cost_engine.py`.

**Why (the bug the owner caught):** Qty shows `1*` on Fix rows too (Filler Skinvive: Skinvive `Fix 1*` +
Dressing Set `Fix 1*` in one segment). The old Qty-`*` rule made them a pick-one group, so the ฿3,162 syringe
was averaged with a ฿17 dressing set weighted by 9,246 dressing draws → ฿211 → service cost ฿278 instead of
฿3,246. This hit **422 services / ฿777M revenue** (mostly injectables: Profhilo 766→6,693, Sculptra 451→8,096,
HArmonyCa 369→8,553, 12 Colla 751→4,580) and was the real reason the Q2 back-test showed injectables −88%.
After the fix Q2 reconciles: Sculptra −4.8%, Collaju +1.4%, Profhilo +3.3%, HArmonyCa +5.6%, CS Elite +8.6%.

## The BOM workbook has THREE BOM sheets — read them all (2026-09-15, owner: "บาง package ไม่มีต้นทุน เช่น Vascular & Hormone Therapy")
`cost_engine.load_bom` read ONLY `SLC รวมรหัสเก่า-ใหม่ (อัพเดต)`. The same workbook also holds **`S'Rene`**
(1,024 rows — every S'Rene wellness / IV-drip / GLP-1 service) and **`HCN`** (1,103 rows — hair transplant and
surgery). Everything defined only there had NO BOM at all and was booked at **zero cost**: 77 services with
revenue / **฿238M**, including Hair Transplant (which is why CLAUDE.md used to say "Hair Transplant ฿79.7M has NO
BOM" — it always had one, on the wrong sheet). `BOM_SHEETS` now maps each sheet POSITIONALLY to the canonical 12
columns (their headers differ: `เขื่อนไข` vs `เงื่อนไข`, `Material (New Code)` vs `New code`, HCN has no
Category/MN) and `_read_bom_sheet` keeps blank rows so the segment/pick-one heuristic still works. A service
defined on two sheets keeps the SLC rows (1 dup in S'Rene, 13 in HCN). Result: no_bom ฿1,196M → **฿942M**,
fully margined 798 → 893, revenue-weighted CM 45.3% → **46.1%**.

### Buffet services — one service code, many complete recipes, customer picks ONE
`WLW0328001 "SRN - IV Drip Buffet 1 ครั้ง"` lists **14** full IV-drip recipes. Costing them additively would
charge all 14 drips per visit. `buffet_menus()` detects >1 menu and `compute_buffet_cost()` costs each menu
separately, then averages them by real JO usage — the same usage-weighted rule as a star pick-one group. The
weight counts only the materials that make a menu DISTINCTIVE (`shared = set.intersection` of all menus): weighting
by all of a menu's materials made every menu identical, because NSS / infusion set / IV catheter are drawn tens of
thousands of times and swamp the drug that identifies the drip. One `pick_one` detail entry carries
`menus:[{menu,cost,w}]`; the app renders it as a table (`menuTableHTML`) under the build-up table.

**The menu boundary is the Remark column (L), NOT Type (C).** Type is stale: the "Metabolism Activator" block
(13 rows) still carries Type `Vascular and Hormone Therapy` because whoever inserted it never updated column C.
That handed Vascular a second recipe and **doubled its cost (฿1,278 vs ฿679 actually drawn per JO)**, and hid
Metabolism Activator as a menu entirely. `_menus_from_remark()` therefore starts a new menu at a block-start row
whose Remark is either a known Type value or a short Latin-script title (`_MENU_TITLE`) — so Thai notes
("เลือกใช้ 1 item", "รหัสเก่า") and qty rules ("1-3 CC ได้เข็ม 1 PC") are never mistaken for menu names.

### `bom_menu_map.csv` — a standalone service that IS one buffet menu
Revones also sells single menus under their own codes: `WHH0501001 "SRN - Vascular & Hormone Therapy"` is the
buffet's "Vascular and Hormone Therapy" menu and appears in NO BOM sheet. `build_menu_map.py` matches them by
normalised name (`_menu_key`: drop the "SRN -" prefix, spell `&` as `and`, keep letters+digits), writing
`service_id, service_name, src_service, src_service_name, menu, match, apply, revenue, n_jo, note`. `apply=Y`
only for an EXACT match; "contains" matches are `apply=N` for review, exactly like unit_map.csv. Existing apply
decisions are preserved on re-run, and a service that has a BOM **only because of this map** stays in the file
(`own_bom = has_bom and not bom_menu_src` — otherwise the second run drops the row and the cost vanishes again).
`cost_engine.load_menu_map()` + `apply_menu_map()` copy that menu's rows under the standalone code, so the rest of
the pipeline treats it as a normal BOM. 10 services / ฿14.4M applied.

### Provenance in the app
Records now carry `bom_sheet`, `bom_menu`, `bom_menu_src {src, menu, n_lines}`, `bom_is_buffet`. `bomSrcHTML(s)`
prints a 🗂 line at the top of every "ที่มา" panel: which sheet the BOM came from, and for a mapped service
"ใช้สูตรเมนู X จากบุฟเฟต์ Y ตาม bom_menu_map.csv".

### Validation (`dist_review.py` → `dist/BOM_New_Sheets_Review.csv`)
Per newly-costed service: BOM cost vs what its **single-service JOs actually drew** (JO_Inventory value ÷ sessions).
**Revones repeats a service line per accounting entry, so lines MUST be de-duplicated per JO×ServiceID before
counting sessions** — without that, sessions/JO reads a suspiciously uniform 2.00 for every service and every ratio
doubles (this cost an hour of chasing a phantom "2× overstatement"). 31 of 86 services have enough single-service
JOs to compare; **median difference −1%**: Vascular & Hormone −3%, Metabolism Activator +1%, IV Drip Buffet −1%,
Exomind −0%, the four Mounjaro programs −2% to −10%. The outliers are the hair-transplant BOMs (−58% to −78%,
`cost_tier=partial` — the HCN BOM genuinely lists fewer materials than the JOs draw) and two 5-JO samples.

### unit_map rows added
- `WLW0332001` Exomind **apply=Y, divide 24.36** — BOM says "24.36 Shot" with Remark "1 Applicator มี 9000 Shot",
  but the Odoo product is a **360-shot** applicator and 278 JOs drew 281 of them ≈ 1 per treatment at ฿1,805.56.
  Cost ฿43,983 → ฿1,805.56 (JO actual ฿1,809, −0%).
- `WHH1001001` Feminine Ultimate Care **apply=N** — BOM books "50 mg" of Indiba Proionic Cream against a
  ฿2,437.21 unit price from the Unit-Cost sheet (never drawn through a JO) → ฿121,860 on a ฿8,143 price. Needs the
  owner to say how many mg are in one purchased unit.

### Do NOT "fix" per-graft services by scaling every BOM line
Tried 2026-09-15: `units_per_line >= 100 → scale EVERY line` (to make hair-transplant-per-graft BOMs per graft).
It destroyed **฿672M** of revenue — Ulthera / Oligio / MPT sell per SHOT and their tip card IS drawn per shot in
the JO (600 SH per tip), so the existing `<3 pcs per JO line` test is exactly what correctly leaves that line
alone. Oligio X went ฿3.50 → ฿0.0047/shot. Reverted; the constant is kept in build_margin_data.py as a comment.
Per-graft services stay `review_unit` (flagged, excluded from every aggregate) until the owner files a unit_map row.

## Per-session consumables on per-unit services (`apply_per_session` in build_margin_data.py)
Services sold per unit/shot (Botox (U) ≈158 units per Revones JO line) list per-SESSION consumables
(dressing set, cannula, needle — drawn ~1 pc per JO). Costing them once per unit overstates (Dysport
17.34 → 34.46/unit). Rule, fully data-driven: if `units_per_line` (Revones sessions ÷ JO lines) ≥ 10 and the
service has no `divide` unit_map, every BOM line whose material averages < 3 pcs per JO line (from JO_Inventory)
is divided by units_per_line. 33 services; Dysport (U) → 17.45/unit (Q2 20.00). Recorded as
`unit_adj.mode = per_session` with `units_per_line`, and each scaled `bom_detail` line keeps `cost_per_session`
+ `per_session: true` so the app can show "ต่อครั้ง ฿17.12 ÷ 158".

## Material code repair (`normalize_code` in cost_engine.py)
BOM material codes are hand-typed and some are malformed, which breaks the join to JO cost. The engine
repairs: leading/trailing spaces, stray `[ ]` brackets, a missing leading F (`M2-…` → `FM2-…`), and a
transposed `MF…` → `FM…`. This recovered e.g. Oligio X (`M2-79-W03005-04` → `FM2-79-W03005-04`, ฿3.50/shot),
which had falsely shown 0 cost / 78% CM. NaN blank-separator rows must stay None (do not stringify).

## Cost provenance (trackback)
`material_provenance()` in build_margin_data.py stores, per material FM code: weighted-avg unit cost,
#JOs, total qty/value, and up to 10 sample JO lines (jo, qty, value, unit). Saved to `margin_data.json`
under `materials`. Each `bom_detail` entry carries the material `codes` it used. `jo_line_map()` then stores,
under `jo_lines`, the FULL product list of every sample JO (only those ~1.2k clickable JOs, to stay compact)
— each line: code/name/lot/qty/uom/unit/value. The "ที่มา" panel starts with a **cost build-up table** (each `bom_detail` block: Fix / เลือก 1 จาก N with its cond tag, per-session scaling, and the total) and the `unit_adj` note, then drills **service → material → JO → all products in
that JO** (2-level expand, in both the inline detail rows and the "ที่มา" modal; the traced material is
highlighted). This mirrors the JO Report exactly — for audit defence.

## Margin formula (from the old "Set A")
`CM = price − inventory − DF − Others`, where
`inventory = act_material_cost × (1+wastage)`, `DF = df% × allocated_revenue` (or flat), `Others = others% × price`.
Package revenue is split across component services by **list-price weight**. **Wastage was removed (2026-09-02, owner decision: it is already inside Others%)** — `WASTAGE_UPLIFT=0`, no Wastage input in the app. DF/extra fees come from fee_master.csv per machine; Others default 10%.

## Cost bases (owner decision 2026-09-03: headline = LATEST JO price, average shown for reference)
- `act_material_cost` — BOM × **price on each material's latest JO date** (weighted over that day's lines;
  `load_jo_material_cost` → `latest`) → **headline** everywhere (margin, ranking, simulator default "JO ล่าสุด")
- `avg_material_cost` — BOM × whole-file weighted average Σvalue/Σqty → reference ("JO เฉลี่ยปี"), so he can see
  where the price has been moving. Skinvive: latest 3,735.16 (2026-07-31) vs avg 3,161.87 = 1,916,091/606 —
  lot prices range 2,708–3,735, so the two differ by design.
- `std_material_cost` — BOM × Unit-Cost master (IN) → planning/standard
- `jo_actual_cost` — real inventory drawn per JO, allocated to services → reality/variance check
`bom_detail` entries carry `cost` (latest) + `cost_avg`. `materials` provenance carries `latest_cost/latest_date/
latest_qty/latest_value/latest_lines`, `unit_cost` (avg), `unit_min/max`, `monthly[]` (unit price per month) and
`latest_jos` (5 most recent lines) besides `sample_jos` (10 largest). The "ที่มา" panel prints the arithmetic
("JO ล่าสุด ฿X = ฿value ÷ qty (date, n lines) · เฉลี่ยปี ฿Y = ฿total ÷ qty") and a monthly price bar strip.

## Data-quality flag (important)
`data_flag = review_unit` when inventory ≥ 70% of price. These are **unit-basis mismatches** (BOM costs a whole
vial/course but Revones prices per unit/session — e.g. Botox "1 Unit" booking a 100-unit vial). They are excluded
from the Type ranking and listed in the app's review panel. Was ~29 services / ฿91M revenue; **`unit_map.csv`
now repairs 12 of them → 16 remain** (see Unit Map below). Fixing the rest means reconciling BOM qty basis with
the Revones pricing unit — a data-mapping task (add a row to unit_map.csv), not a code change.

## Unit Map (vial ↔ service unit) — `unit_map.csv` + `build_unit_map.py`
`build_unit_map.py` scans review_unit services and proposes a fix per service; the owner edits/approves via
`apply=Y`. Two modes, applied by `cost_engine.build_service_costs(unit_map=…)`:
- `divide` — BOM costs a whole pack (vial/tip/card) but Revones sells per unit: cost ÷ `divisor`. The divisor
  is parsed from the service name (`PACK` regex: "100 units", "900 shot", "1600 shots" …). Examples applied:
  Nabota ÷100 → ฿27.16/unit, Thermage FLX ÷900 → ฿17.87/shot, Dysport ÷200 → ฿17.43/unit (≈ JO WAC 17.34 ✓),
  Ematrix ÷100/400/500/1000/1600.
- `pick_one` — a BOM group that lists alternatives without a `*` (e.g. CS Elite card sizes) is forced to
  usage-weighted pick-one instead of additive.
15 rows are `apply=N` for review (EMFACE, EndoliftX, Cool Sculpting 10 หนีบ, Nac-C…). The chosen adjustment is
written per service as `unit_adj` in margin_data.json and shown in the app ("หน่วยปรับแล้ว ÷N").

## Files
- `build_fee_service.py` → `fee_service.csv` / `fee_product.csv` — per-service DF / referral / Tx master from the HR workbook (see section).
- `build_fee_revones.py` → `fee_revones.csv` — Revones DF set-up (Service Task) + JO actual DF (Service Commission Report) per service; `fee_df_choice.csv` = owner's pick (see the DF-from-every-source section).
- `product_names.py` → `product_alias.csv` — brand names for JO product codes whose JO name is only the Odoo variant suffix (see Product name search).
- `traffic.py` — customer volume / visit density cubes from the Revones parquet (see Customer volume section).
- `jo_io.py` — single cached loader for the JO_Inventory workbook(s): path / list of paths / DataFrame, `year` column, `jo_years()` (see Year filter).
- `cost_engine.py` — BOM → per-service standard/actual material cost (cond-column pick-one logic); accepts `unit_map`. `bom_detail` entries carry `cond` (fix / * / ** / none / force).
- `build_margin_data.py` — joins price + JO-actual, computes margin, writes `public/margin_data.json`.
  Reads parquet via pyarrow → **`.csvparts` gzip sidecar** (laptop-safe, no pyarrow) → `parquet_io`.
- `build_standalone.py` — bundles `dist/SLC_Margin_Studio.html` (double-click) + `dist/artifact_page.html`.
- `build_unit_map.py` → `unit_map.csv` — proposes/applies vial↔service-unit fixes (see Unit Map).
- `public/index.html` — the web app (loads `margin_data.json`). SLC teal, Thai UI, **7 tabs**:
  ภาพรวมราย Type (margin ranking + review panel) · กลุ่ม Product (group cards, expandable) ·
  รายบริการ (searchable table + detail) · จำลองโปรโมชั่น (promo simulator) · ~~สาขา × บริการ~~ (heatmap — tab hidden 2026-09-25, code kept) ·
  **📚 ประวัติโปร** (filter 🏢 บริษัท) · **💼 ค่าธรรมเนียม (DF)** · **👥 ลูกค้า & Density** — 8 tabs as of 2026-09-08.
  Simulator: no manual list-price (revenue is allocated automatically by baseline price × qty);
  **cost/unit is read-only from JO**. Fee inputs are **DF %** (`feePct`, doctor only) / **ค่าแนะนำ+Comm %** (`comPct`) /
  **Doctor Fee ฿/หน่วย** (`feeBaht`) / **Nurse ฿** / **Therapist ฿** — see the DF-vs-commission split section. **There is exactly ONE "Others %"** — the package-level field (`#othPct`, the slice in the
  donut). The per-service "Other %" mark-up (field `premium`, effective cost = JO cost × (1+premium%)) was
  **removed 2026-09-04** (owner: "มี Other อยู่ 2 ตัว เดี๋ยวงง เอาแค่ตัวที่ใช้ใน Pie chart พอ") from the card, the
  detail table, the PDF sheet and the history detail; `effCost(it) === baseCost(it)` now, and `premium` is kept
  at 0 in `simItems`/snapshots only so older saved promos still load. Do not re-introduce a second Other field.
  **Per-unit vs per-visit BOM lines + "ครั้ง" (visits) field (2026-09-04, owner: "1 แถม 1 ฉีด 2 เข็มวันเดียว —
  Dressing/Cannula/Needle ใช้ครั้งเดียว ที่ต้อง ×2 มีแค่ตัวยา").** Each card has `จำนวน` (sold units) and `ครั้ง`
  (visits, `it.visits`; null = same as qty, the old behaviour). `lineBasisInfo(s)` classifies every `bom_detail`
  line as `unit` or `session`, DATA-DRIVEN from `s.observed` (single-service JOs): main line = highest-cost
  non-override line; if it is drawn ≥ `SESS_QPJ`=1.3 pcs per JO and another line stays ≤1.3 per JO (n_jo-weighted
  over its codes) that line is per-visit; no observed data, main ≈1/JO, or a line absent from observed → per unit
  (conservative). Override lines and `per_session`-scaled lines are always per unit. Owner can flip any line in the
  build-up table ("คิดต่อ" column, `data-lb` buttons, tooltip = the reason) — flips live in
  `localStorage['slc_line_basis']` (`lineBasisLocal`, key = codes joined by `|`, so the click handler splits
  first/last only). The highest-cost ("ตัวหลัก") line can never be flipped to per-visit (`toggleLineBasis` refuses with a toast and `lineBasisInfo` ignores such a stored flip) — the owner once flipped the Sculptra vial itself and the card read "ของใช้ต่อครั้ง ฿8,109.93". `costSplit(it)` → `{unitC, sess, total, uc}` with `sess = autoCost × sessFrac(s)` (share taken
  from latest-JO line costs, applied to whatever basis is active) and `total = unitC×qty + sess×visits`;
  `effCost(it) = total/qty` (blended per unit) so every downstream formula (allocation, DF, break-even, tornado,
  PDF) is unchanged. Card shows "🧮 ตัวหลัก ฿a × qty + ของใช้ต่อครั้ง ฿b × visits = ฿total"; A/B/C sub-lines, the
  detail table and the PDF print "qty×unitC + ของใช้ sess×visits ครั้ง" when visits ≠ qty; snapshots store
  `visits`. Skinvive: 3,740.40 + 75.12/visit (Dressing 1.00/JO, Cannula 1.20/JO vs Skinvive 1.67/JO over 12 JOs) →
  1+1 same day = ฿7,555.92 instead of ฿7,631.04. 30 services / ฿288M revenue get a per-visit line by default.
  **🎁 แถม (free units) + BOM-unit warning (2026-09-08, owner: "โปรแปลก ๆ ของทีมขาย เช่น 2 แถม 1 ทำไงดี").** Per
  card the **จำนวน (ซื้อ)** input is the PAID units (`data-f="paid"`) and **🎁 แถม** the extra free units; internally `it.qty` = paid + free (ซื้อ 2 แถม 1 → input 2 / 1 → qty 3, free 1; owner's expectation 2026-09-08 — the first version had จำนวน = total, which he read as "คิดต้นทุนแค่ 2"). `autoPrice()` and the revenue-allocation
  weight use PAID units (qty − free) × realized price; cost/DF ฿ still cover all qty units, so the CM of a 2+1 deal is
  the true one (Sculptra 1 ขวด: 3 × ฿8,191 cost vs ฿37,372 paid → CM 12%). A live `.freenote` under the card prints
  the arithmetic and the implied discount (33%). Qty accepts decimals (`step="any"`). `unitWarn(s)` compares the
  service NAME ("N ขวด/cc/ml/กล่อง/หลอด/dose…", N>1) with the BOM's highest-cost Fix line qty: when the BOM costs 1
  piece the card shows a red tag "⚠ หน่วย BOM = 1 ขวด" + explanation — the owner read "Sculptra 2 ขวด ฿8,191" as the
  cost of two bottles; it is one (BOM Sculptra qty 1 = ฿8,109.93 + dressing/water/cannula), so qty must be entered
  in BOM units (bottles). Rule of thumb for odd sales promos: qty = everything the customer receives (in BOM units),
  แถม = the free part, price = what they pay (auto) — the app then shows real CM and the implied discount.
  Services with no JO cost data (autoCost 0) expose an editable base
  field as a fallback. Package price auto-fills from Revones realized price × qty until the user edits it (priceManual flag;
"ตั้งราคาตามราคาขายจริงรวม" re-syncs). Cost breakdown splits **material (qty×cost) and wastage (%) into
separate lines**, and is shown as a **donut + legend + table** (drawDonut; the old waterfall is gone) —
CM% in the donut center, red on loss (donut then shows cost components only).
The price-structure table splits by service when the package has >1 service — sub-rows tagged A · B · C
under revenue (allocation %), material ("ต้นทุน − A (qty×unit)") and Doctor Fee ("DF − A (12% × ฿alloc + ฿flat×qty)");
the donut stays aggregated (owner's ask). The PDF sheet mirrors the split.
Per-service base→net→CM breakdown table whose rows are **click-to-expand inline** (via
`provInner()`) — each shows the service's materials + the JO numbers/qty/value the cost came from; the
"ที่มา" button opens the same content in a modal.
- **Product add-ons (สินค้าพ่วง)** in the simulator (2026-09-04): `DATA.products` = compact catalogue of ALL 885 JO
  product codes (name, uom, latest/avg cost, min/max, monthly unit price, 3 latest JOs) built in build_margin_data
  `main()` from `material_provenance`. State `simProds[] = {code, qty, pack, mkPct, mkBaht, feePct}`. Both pickers (`#simSearch`, `#prodSearch`) use
  `attachSuggest(inputId, listId, pool, onPick)` — a custom live dropdown (no `<datalist>`, which only prefix-matches):
  every space-separated term must appear somewhere in name or code, hits highlighted, name-prefix matches first then
  by revenue/usage, ↑↓ Enter Esc keyboard, mousedown-to-pick. `addProd()` (the + button) still resolves exact code →
  code prefix → name substring for typed text.
  Per product: cost/ชิ้น = JO cost (latest or avg per basis; Standard falls back to latest) × **pack** (JO uom per
  sale piece — JO counts Tranexamic gel in g, so a 450 g tube = pack 450); sell price = cost × (1+Markup%) + Markup฿;
  fee = "ค่าแนะนำ+Comm %" default `PROD_FEE_DEFAULT=15` (Q2 Product Sale: DF 5% + commission 10%). Products enter
  the same revenue allocation (weight = sell × qty), the auto package price, the A/B/C breakdown rows, donut,
  break-even/tornado (`simParams`) and the PDF sheet (`rows[].kind==='prod'`). Separate detail table
  `#simProdDetail` with click-to-expand `prodProvInner(code)` (formula, monthly bars, latest JOs; JO drill only
  when the JO is in `jo_lines`). Revones export has NO product retail sales, so selling price must come from markup.
- **Break-even finder** (simulator, `renderBreakEven`): from the current package it shows break-even price
  (CM=0), the minimum price that still hits a target CM% (`#beTarget`, default 40) and the % price change needed;
  a discount slider (`#beDisc`) previews CM at any discount and "ใช้ราคานี้" pushes it into the package price.
  Formula: `P_min = VarCost / (1 − ratePct − targetCM)` where ratePct = Σ(price-linked fee % + others %) and
  VarCost = Σ(qty × eff cost + flat fees). Built once, updated in place (no re-render stutter).
- **Sensitivity tornado** (simulator, `renderTornado`, `simParams()`, `cmAt(P,q,matMult,feeAdd,othAdd)`):
  CM impact of material ±10%, price ±5%, DF/fee ±2pt, others ±2pt, sorted by swing; values drawn inside bars.
- **Campaign planner + recommendations** (simulator, `#campBox`, `renderCampaign`, state `CP`; 2026-09-08, owner:
  "โปรระยะสั้น 1–2 เดือน margin หายเท่าไร รับได้กี่เคส ยอมเข้าเนื้อเท่าไร ควรเสริมตัวไหน"). Inputs: months, baseline
  cases/month (auto = avg JOs of the main service — largest revenue allocation — over the last 3 full months from
  `traffic.svc_extra[sid].monthly`, editable), expected uplift slider, optional margin budget. Maths per case:
  `CM_normal = cmAt(normalPrice(), q)` where `normalPrice()` prices EVERY unit incl. free ones at realized price;
  `CM_promo = cmAt(P, q)`; giveaway = CM_normal − CM_promo; break-even uplift `u* = CM_normal/CM_promo − 1`;
  campaign net = C0·M·(1+u)·CM_promo − C0·M·CM_normal; worst case (u=0) loss = C0·M·giveaway; with a budget B: max
  existing-customer cases = B/giveaway and the uplift needed to stay within B. Scenario table at +0/25/50/100%/u*.
  Rule-based recommendations, each quoting its numbers: depth (🔴 u*>100% / 🟡 >30% / 🟢, with `minPriceFor(target)`
  or "ราคาปกติเองก็ได้ CM แค่ X% → ลดราคาไม่ได้ ใช้ของแถม/พ่วง/คอร์ส"), 🎁 free-units vs straight-discount CM
  comparison, 🧩 bundle candidates from `svc_extra.co` (services on the same JO, share ≥3%, top 3 with CM% and an
  ➕ button), 💎 highest-CM services in the same group (revenue ≥ ฿1M, hasCogs), 📆 weakest/strongest weekdays of the
  main service (`svc_extra.dow`) → weekday-only promo, 📈 busiest/quietest month (`svc_extra.monthly`), 👥 repeat
  rate n_visits/n_cust (≥3 → sell courses/prepaid, restrict promo to new customers to limit cannibalisation; else →
  acquisition promo + return path), 🏬 branches with the fewest JOs of the service (`traffic.svc_top.by_branch`).
  `traffic.py` adds `svc_extra {sid: {dow[7], monthly[[m,jo]], co[[sid,share,n]]}}` for services with ≥10 JOs
  (1,408 services, +0.6 MB).
- **Branch × Service tab** (`branch_matrix()` in build_margin_data.py → `DATA.branch = {branches, services
  (top-80 by revenue), cells{sid:{branch:[rev,sessions]}}}`; app `renderBranch`/`cmAtPrice`): heatmap of each
  branch's realized price vs company average (index 100 = average, ±25% = full saturation) or CM% at that
  branch's price (fee profile per service, `data_flag!=='ok'` shown as ⚠ and excluded from CM); header click
  filters to one branch; a summary table ranks branches by revenue-weighted price index / CM%. Duplicate short
  codes (034-LS0 / 037-LS0) keep the full code in the header.
- **Export PDF** (simulator): `exportPDF()` builds a hidden `#printSheet` (logo, promo name, 4 KPIs, services table with per-service fee source, price-structure table + donut SVG clone, assumptions/sources footer) and calls `window.print()`; `@media print` hides everything else and sets A4. No external library — works offline in the standalone. User types a promo name in `#promoName`, clicks 📄 Export PDF, then "Save as PDF" in the browser dialog.
- `docs/คู่มือ_SLC_Margin_Studio.md` + `.docx` (pandoc) — the boss-facing manual: data sources, joins, calculation, limitations, update cadence, Q&A. Regenerate: `pandoc docs/คู่มือ_SLC_Margin_Studio.md -o docs/คู่มือ_SLC_Margin_Studio.docx --toc --toc-depth=2`.
- `docs/คู่มือ_อัปเดตข้อมูล.md` + `.docx` — the operator's runbook (what to do when new Revones days / JO_Inventory / BOM / fee_master arrive; cheat-sheet of commands; troubleshooting). Keep it in sync when RUN.bat or input discovery changes.
- `backtest.py` / `backtest_recon.py` / `backtest_full.py` — prove a service's cost end-to-end to real JO numbers.
- `backtest_detail.py` → `dist/Backtest_Detail.xlsx` — **block-by-block reconciliation vs the Q2 model**, read directly from the workbook with a per-block self-check (rev−Σcost=stated CM). Sheets: 1_UnitCost (Q2 unit vs engine unit per entity, with unit-basis notes), 2_Fees (Q2 rate vs fee_master), 3_BlockCM (delta bps + driver), 5_Blocks_raw. Finding (after the cond fix): Sculptra −4.8%, Collaju +1.4%, Profhilo +3.3%, HArmonyCa +5.6%, Radiesse −7.9%, CS Elite +8.6%, Ulthera −9.7%, Dysport −12.7%, MPT −17% (JO actual < Q2's round constants). Still open: Oligio 11.41 vs 3.64 (Oligio vs Oligio X?), Hair Formula Shot 790/ml vs 1,980 (BOM books the 2 ml EXO-HAIR vial per 1 ml — proposed `divide 2` in unit_map, apply=N), "Filler" 1,800 vs 4,445 (Q2 block is one cheap brand; engine = usage-weighted avg of 11 brands), Glow Code (Q2 per cc vs BOM per session of 3 cc). 53 Q2 entities (FUE, GLP-1 drugs, Belotero…) have no engine data.
- `RUN.bat` — regenerate everything (`.\RUN.bat`); `.\RUN.bat odoo` pulls the Odoo master first; `.\RUN.bat discover` explores Odoo models.
- `odoo_master.py` — Odoo product/service master puller (see section above).
- `category_map.py` → `category_map.csv` — 2-level taxonomy (see section).
- `build_menu_map.py` → `bom_menu_map.csv` — standalone services that are one menu of an IV-drip buffet (see the three-BOM-sheets section).
- `build_market.py` → `public/market_prices.json` — competitor price reference from `market_prices.csv` (see Finance proposed price section).
- `build_lumie.py` → `public/lumie.json` — Lumie catalogue + packages from `lumie_catalog.csv` / `lumie_packages.csv` (seeded once by `lumie_seed.py` from `data/lumie/*.xlsx`; see the Lumie section).
- `dist_review.py` → `dist/BOM_New_Sheets_Review.csv` — BOM cost vs actual JO draws for every service costed from the S'Rene / HCN sheets.
- `bom_gap.py` — observed BOM from single-service JOs + `dist/BOM_Gap.xlsx`; `bom_overrides.csv` — owner-approved extra/removed BOM lines (see section above).

## Observed BOM + BOM overrides (2026-09-04, owner: "จำได้ว่าบริการนี้ต้องพ่วงอุปกรณ์")
`bom_gap.py` — from JOs whose Revones record has exactly ONE ServiceID (~85k JOs), every drawn product belongs to
that service, so per service × product we get `share` (% of those JOs containing it), `qty_per_jo` and
`qty_per_unit` (Σqty ÷ Σ ServedSessionConvert — already per SOLD unit, the engine's basis). Stored per service
as `observed {n_jo, items[{code,name,uom,n_jo,share,qty_per_jo,qty_per_unit,status}]}` (MIN_JO 5, ≤15 items,
share ≥5%). `status`: in_bom / override / missing (share ≥ `GAP_SHARE`=0.5 and not in BOM — owner's threshold) /
rare. `dist/BOM_Gap.xlsx` lists 1_Missing_in_BOM, 2_InBOM_not_drawn (Fix line with share <10%, n_jo ≥20),
3_Observed_all. 160 services / ฿1.65B revenue have an observed BOM; 195 missing rows after the S'Rene/HCN sheets were added (Hair Transplant DOES have a BOM — on the HCN sheet; Pora Cool's BOM lists 5 ml/2 ml serum codes never drawn — the bulk 1000 ml
bottles are).

`bom_overrides.csv` (service_id, service_name, material_code, material_name, qty, mode, apply, note, source,
added_at) — `cost_engine.load_bom_overrides()` → `build_service_costs(..., overrides=)`: mode `fix` appends a
detail line `{cond:'override', override:true, qty}` priced from JO latest/avg directly (`price_of`), qty is PER
SOLD UNIT so `apply_per_session` skips override lines; mode `remove` drops the BOM line with that code. Services
that exist only in overrides (no BOM) get a record with `bom_source:'overrides'`, so a BOM can be built for
no_bom services from observed data. `DATA.overrides` carries the applied file rows.

App: `observedHTML(s)` (top of every "ที่มา" panel, also for no-BOM services) shows the observed table with
status badges and per-row buttons "💾 บันทึก" (missing, or rare ≥20%) / "➕" (add as product line) plus
"💾 บันทึกช่องว่างทั้งหมด"; the build-up table offers "✕ ตัดออก" on Fix lines the JOs never draw. Saved rows live
in `localStorage['slc_bom_overrides']` (`localOvr`), are costed IMMEDIATELY client-side (`localOvrCost` — add
qty×prodCost, or subtract the BOM line for remove; `baseCost` includes it; card shows "📝 +฿x BOM เสริม"), and
the `#ovrPanel` lists them with "⬇ ดาวน์โหลด bom_overrides.csv" (`ovrCSV()` = file rows + local rows, UTF-8 BOM).
Owner drops that file into BOM_COGS and runs RUN.bat → rows become permanent (`loadLocalOvr` drops local rows
already present in `DATA.overrides`). Static app cannot write files — the download is the bridge.

## Odoo product / service master (`odoo_master.py` → `data/odoo/*.csv`, optional input)
Same access pattern as GL_Analytics_Odoo / Auto_Approve_Odoo: XML-RPC is disabled, so the script opens the
installed Chrome via Playwright with a persistent profile (reuses `..\GL_Analytics_Odoo\profile` if present, else
`profile\`), lets the owner log in once, then calls JSON-RPC `/web/dataset/call_kw` from the logged-in tab
(`allowed_company_ids=[1,2,3,4,9]`, `active_test=False`). No password is stored. Run with `.\RUN.bat odoo`
(pull, then normal rebuild) or `py odoo_master.py`; `.\RUN.bat discover` writes `data/odoo/_discovery.txt`
(models whose name contains package/service/bom/job/treatment + stored fields of product.product) — use it to
decide what else to pull (custom package/service models were unknown when this was written).
Outputs: `product_master.csv` (every product.product variant: default_code, name, type, categ, uom, list_price,
standard_price, sale_ok, purchase_ok, active, company, packaging "Name:qty | …"), `service_master.csv` (type=service
subset), `product_category.csv`, `product_packaging.csv`, `mrp_bom*.csv` if the mrp module exists, `_meta.json`.
`fields_get` is checked first so missing fields (e.g. `detailed_type`) don't break the pull.

`build_margin_data.load_odoo_master()` reads product_master.csv when present (missing file → pipeline unchanged):
JO codes get `list_price / std_cost / categ / type / pack_hint` (smallest packaging qty) / `odoo_name`; active +
sale_ok non-service codes never drawn through a JO are added to `DATA.products` with `src:'odoo'` and cost falling
back to Odoo `standard_price`; services whose ServiceID equals an Odoo service `default_code` get `odoo_list_price`
(the simulator's `svcPrice()` uses it when Revones has no realized price). In the app `newProd()` presets pack from
`pack_hint` and Markup ฿ so the sell price equals the Odoo list price (owner can override); `prodCostSrc()` labels
the cost basis (JO ล่าสุด / JO เฉลี่ยปี / Odoo std cost).

## Category taxonomy (`category_map.py` → `group` / `subgroup` on every service, `category_map.csv` editable)
Owner asked (2026-09-04) whether the Q2 sheet-tab colours are a good grouping. They are inconsistent (Ulthera
green but Ulthera Prime yellow; Juvgen green though it is an injectable), so the app uses an industry-standard
taxonomy (ISAPS/ASDS: surgical vs non-surgical → injectables vs energy-based devices) driven mainly by the
**Revones ServiceID prefix**, which is very reliable: NIJ ยาฉีด · NST/NRJ/NBR/NHR เครื่องมือพลังงาน · NTM ทรีตเมนต์ ·
HHT/HIJ/HRJ/HTM เส้นผม · WLW/WHH/WLB/WPO/WWM Wellness · SFN/SBS/SFR/SBL/SFT/SOS/SU* ศัลยกรรม · MEF/OPF ค่าดมยา-OR.
Subgroups by keyword rules (Neurotoxin / HA Filler / Biostimulator / Skin booster / Fat dissolving; HIFU / RF /
Laser / Body / Hair removal; ปลูกผม / ฉีดผม; IV / ฮอร์โมน / Lab / Physio / GLP-1; หน้าอก / ใบหน้า / ดูดไขมัน /
ฉีดไขมัน / OR). `DATA.groups` carries each group's description + the closest Q2 colour for the legend. Overview
tab has "หมวดใหญ่ / หมวดย่อย / ตามเครื่อง / หมวด BOM". `category_map.csv` (machine → group/subgroup, or a
service_id row) is written on first run and overrides the rules afterwards — re-file anything there.
Revenue by group (2026 YTD): เครื่องมือพลังงาน ฿997M, ศัลยกรรม ฿747M, ยาฉีด ฿700M, Wellness ฿277M, เส้นผม ฿188M,
ทรีตเมนต์ ฿72M, อื่นๆ ฿83M.

## Product name search + typo tolerance (2026-09-11, owner: "หา Mounjaro ที่เป็นปากกา ไม่เจอ มันบังคับให้พิมพ์แต่รหัส")
**The data problem, not a UI one.** JO_Inventory's `ชื่อสินค้า (Product)` column carries only Odoo's VARIANT suffix
for variant products: `FGP-81-M45001-02` arrives as `(Volume: 0.6 ml, Strength: 5 mg)` — the word "Mounjaro" is
nowhere in the export, so no search could ever have found it. **158 of 885 JO codes** are nameless this way
(`product_names.is_nameless` = empty or starting with `(`/`[`). Revones has no such service either, and the Q2
GLP-1 sheet names them without codes, so the brand must come from a master.

`product_names.py` (`enrich` / `write_alias_todo`, called from build_margin_data `main()` right after the Odoo merge):
- **`product_alias.csv`** (BOM_COGS, owner-editable — `code,name,source,jo_name,n_jo`) wins over everything. The
  pipeline REWRITES it every run = every row the owner filled + a blank row per still-nameless code, sorted by JO
  usage, so the file is always the to-do list. `PermissionError` (open in Excel) is caught, never fails the run.
- **`item_SLC` sheet inside the BOM workbook** = SLC's own item master (2,054 rows: IN code · new FM/FG code ·
  "Old name" · "Item" · UOM). Covers **614 of 885** JO codes → gives 15 nameless codes a brand name AND adds
  **599 products** extra searchable strings (Thai names "ถุงซิปใส 10x15", the short "Item" name, and the **IN code**,
  so `IN000001531` finds `CSA-12-G00047-00`). It is dated with the BOM file, so brand-new SKUs (the Mounjaro pens,
  added after 17 Jul 2026) are NOT in it — that is exactly what product_alias.csv / the in-app editor is for.
- Odoo `product_master.csv` (only after `.\RUN.bat odoo`) still feeds `odoo_name`, now also used as an alias source.
Per product: `alias` (display brand name), `name_src` (where it came from), `alt[]` (extra search strings).

App: `prodAlias` (`localStorage['slc_prod_alias']`) + `prodName/prodSubName/prodNameSrc/prodHay/prodNameless`.
Display = owner's name > pipeline `alias` > JO name > code, with the JO variant kept beside it in grey
("Mounjaro 5 mg · (Volume: 0.6 ml, Strength: 5 mg)") so the figure stays auditable. `loadProdAlias()` drops local
rows the pipeline has since baked in. **📇 ชื่อสินค้า** button beside "+ สินค้า" (and on any nameless product card,
and inside the "ไม่พบ" dropdown) opens `openNameBox()`: a paste area (`parseNamePaste` — `NM_CODE` finds a code
anywhere in a line, takes the rest as the name, or the NEXT line when the code stands alone, which is what copying
a two-line SKU row gives; `resolveProdCode` maps an `IN…` code through `alt` to the FM code), a searchable table of
the still-nameless codes ranked by JO count with an input each, and **⬇ product_alias.csv** (`prodAliasCSV`) →
drop in BOM_COGS → `.\RUN.bat` = permanent for everyone. Names work IMMEDIATELY without RUN.bat (same bridge as
bom_overrides).

**Typo tolerance in EVERY search box** (`attachSuggest`, so the simulator's service + product pickers and the
overview `#ovQ` all get it). Strict pass unchanged: every space-separated term must be a substring of
`name + alt + code + code-without-dashes`. Only when that returns **nothing** does the fuzzy pass run —
`nearDist(hay, term)` = edit distance between the term and the CLOSEST substring of the haystack (DP with a free
start: `cur[0]=0`), tolerance `fuzzTol` = 1 for 3–6 chars, 2 above (the owner wrote "Maujaro"; "mau"→"Mou" is 1).
Ranked by (distance) → (matched in the visible name, at a word start) → (shortest name) → (usage): ranking fuzzy
hits by usage alone buried Mounjaro (242 JO) under masks and gauze (4,000 JO) for "mau". The dropdown labels the
fuzzy list "ไม่มีคำว่า X ตรง ๆ — ใกล้เคียงที่สุด". `pool` may now be a FUNCTION (the product pool is, so names added
in the editor are searchable on the next keystroke). `addProd` uses the same resolution chain and, when it still
fails, opens the name editor instead of alerting.

## Overview text search (2026-09-08, owner: "พิมพ์ Dysport แล้วขึ้นมาเลย")
`#ovQ` in the overview header uses the same `attachSuggest` dropdown as the simulator (pool = every service with
revenue + every machine / group / subgroup as "เครื่อง/หมวด" entries; `#ovSug` is a wider two-line variant). Typing
sets `ovFilter` (200 ms debounce) and `aggByRev` keeps only services matching every term (`matchSvc` over name, id,
machine, group, subgroup), so the chart/table show only matching services grouped by the current grouping, with a
teal note (`renderOvNote`: N services, revenue, weighted CM, "🔎 เปิดรายการ" / "✕ ล้าง"). Picking a service opens
`openSearchDrill(q, sid)` = `drillGroupHTML(..., {members, excluded})` (new optional `opts` argument) listing ALL
matching services in `#grpDrill` with the picked one expanded; picking a machine/group opens the normal group drill.
Esc clears. Respects the COGS / year / outlier modes because it reads the mutated records.

## Drill-down everywhere (2026-09-04, owner: "ทุกอย่างต้องมีที่มาที่ไป")
`top_jos_by_service()` in build_margin_data stores per service (and `price_stats_by_service()` adds the price distribution, see Price outliers) `top_jos {n_jo, n80 (JOs that make 80% of
revenue), top_share, jos[[jo, date, branch, rev, sessions, share]]}` (top 12 by revenue; the top-3 JOs of the 250
biggest services are also added to `jo_lines` so their product lines open). App (`drillGroupHTML`, `svcDrillHTML`,
`wireDrill`, `openGroupDrill`): clicking a bar or table row in the overview (any grouping) or "🔎 drill down
ทั้งกลุ่ม" / a member row in Product groups opens a panel (`#grpDrill` / `#pgDrill`) listing the group's services by
revenue with share, cumulative bar, "80% ของรายได้มาจาก N บริการ", CM% and each service's contribution (CM% × share)
to the group CM%; clicking a service expands `svcDrillHTML` — revenue/sessions/price arithmetic, the top revenue JOs
with cumulative share and "80% from N JOs", ▸ opens the JO's product lines (`joLinesHTML`, rows use class `jotr`
because `.jorow` is a CSS grid for the div list), plus buttons "🧾 ที่มาต้นทุน" (`openProv`) and "➕ ใส่ตัวจำลอง".
The services tab detail card ends with the same `svcDrillHTML`. Drill tables show 30 rows + "แสดงทั้งหมด". Drill rows carry **DF+Fee** and **Others** per unit next to price/cost/CM (added 2026-09-08 after the owner read Oligio X "price 48.32, cost 3.5, CM 70%" as a contradiction — CM = price − material − DF 12% − Others 10%, not price − material).
Revones data starts 2025-01, so JO lists include 2025 JOs; costs are 2026 JO_Inventory.

## Promo history, e-mail, fee tab (2026-09-04)
- **History tab** (`promoLog` in `localStorage['slc_promo_log']`): "💾 บันทึกโปร" or any e-mail action snapshots the
  package (`snapshotPromo`: items, prods, price, cost, DF, others, CM, target, pass/fail, basis) under an id
  `PRM-YYMM-NNN` (`nextPromoId`, per-month sequence). Re-saving the same loaded promo bumps `ver` only when the
  signature changes (`sig`); an empty package starts a new id (`newPromoSession`). Rows: status select
  (ร่าง / ส่งหัวหน้าแล้ว / อนุมัติ / ไม่อนุมัติ / ใช้งานจริง / ยกเลิก), "เปิด" (`loadPromo` restores the simulator),
  detail panel with note; export JSON/CSV, import JSON (merge by id). Browser-local — the JSON export is the backup.
  **New-promo flow (2026-09-08, owner: "กด save แล้วบางทีมันไป replace โปรเดิม"):** the simulator toolbar has
  **➕ โปรใหม่** (`startNewPromo`: clears items/products/name/price/Others, `newPromoSession()`), **💾 บันทึกโปร**
  (overwrites the loaded id as v+1, else new id) and **💾 เป็นโปรใหม่** (`savePromoAsNew`, visible only while a promo
  is loaded). The id chip reads "✎ กำลังแก้ PRM-… ✕" — ✕ detaches (keeps the package, next save gets a new id).
  Toolbar layout: `.tb-right` is a full-width flex row that wraps into two rows (3 ghost buttons at 30% each, then
  ✉ ส่งเมล + 📄 Export PDF at 45% each) — the owner reported buttons overflowing the card at 5 buttons.
  Guard in `savePromo`: if a promo is loaded but NONE of its service/product ids remain in the package, the save
  goes to a NEW id with a toast instead of overwriting (the owner had replaced Skinvive with Thermage and saved over
  PRM-2609-004).
  **Editing (2026-09-08, owner: "ประวัติโปร ให้แก้ไขได้ด้วย"):** the name cell is an inline input (`data-rename`, saves
  on change, clears `sig` so the next save is a new version, syncs `#promoName` when it is the open promo); row buttons
  "✎ แก้ไข" (= `loadPromo` → edit numbers in the simulator → 💾 บันทึกโปร overwrites the same id as v+1), "⧉" duplicate
  (deep copy under a new `PRM-` id, name + " (สำเนา)", ร่าง, v1), "✕" two-step delete (first click arms "ยืนยันลบ?" for
  3 s — no `confirm()` dialog). Detail panel has the same "✎ แก้ไขตัวเลขในตัวจำลอง" button plus status / note /
  from–to date fields.
- **E-mail** (`sendMail(kind)`): `mailto:` with URL-encoded subject/body (no server). Text is ENGLISH, signed "Veerachai S. / Head of Corporate Finance · SLC Group" (owner's wording, 2026-09-04). `boss` → to louis.ns@slc-group.com
  cc oak.ss@slc-group.com, full breakdown (price, material, DF, others, CM, pass vs `#beTarget`, min price to hit the
  target via `minPriceFor`); `sec` → cream.pk@slc-group.com, price + pass/fail only, NO cost figures. Sending to the
  boss flips status ร่าง → ส่งหัวหน้าแล้ว. `mailHTML(kind)` builds an e-mail-safe RICH version (inline styles, tables only: teal header, 4 KPI tiles, a
  stacked "where each baht goes" bar made of coloured table cells, composition table, A/B/C price-structure table,
  pass badge; the secretary version has price + PASS/BELOW badge only, no CM%/cost). `sendMail` copies it to the
  clipboard as text/html (`copyRich`, ClipboardItem → execCommand fallback) while opening the mailto, and the modal
  previews it with 📋 buttons — the owner pastes it over the plain body in Outlook (Ctrl+A, Ctrl+V). mailto cannot
  carry HTML or attachments.
- **Auto PDF on send** (owner 2026-09-04: "generate the PDF automatically into
  C:\Users\vee.vs\Desktop\Project\BOM_COGS\output" — he first said Auto_Approve_Odoo\output, then corrected to BOM_COGS): `sendMail` calls `autoPDF()` → `makePDF()` renders the
  `#printSheet` (same sheet as Export PDF, `.capture` class = 1060px offscreen) with **html2canvas** and pages it into
  **jsPDF** A4 (image-based, so Thai text needs no font embedding); libs are vendored in `public/vendor/`
  (`<script src>` when served, inlined into the standalone by build_standalone.py, cdnjs fallback via `ensurePdfLibs`).
  File name `PRM-YYMM-NNN_<promo name>_<date>.pdf`. A browser cannot be told a path, so `getPdfDir()` uses the File
  System Access API: the owner picks the output folder ONCE (menu "📁 เลือก/เปลี่ยนโฟลเดอร์เก็บ PDF" or the first
  send), the directory handle is persisted in IndexedDB (`slc-margin-studio/kv/pdfDir`) and every later PDF is
  written straight into it (`savePDF`); permission is re-requested inside the click gesture; if the API is missing /
  declined the PDF falls back to a normal download. Menu also has "📎 สร้าง PDF อย่างเดียว". The modal names the
  saved path so the owner drags the file into Outlook.
- **Fee tab** (`DATA.fee_master` = fee_master.csv rows): editable grid (df_pct, df_flat, others_pct, tf, nurse,
  commission, pt, agency, ดูแล, rev_share, verified). Edits live in `localStorage['slc_fee_local']` (`feeLocal`),
  `feeDefaults()` prefers them (src "แก้เอง"), "↻ ใช้กับแพ็กเกจปัจจุบัน" re-applies to open cards, "⬇ ดาวน์โหลด
  fee_master.csv" merges file + local for RUN.bat. Default-DF machines (12%) are highlighted; 76 of 189 machines
  (55% of all revenue, 91% of margined revenue) have a Q2 source.

## Service-level fee master — `fee_service.csv` (2026-09-10, owner: "master ค่า DF กับค่าแนะนำแต่ละบริการ latest update")
Source workbook `1SLC_ค่ามือTx DF ส่งให้โอ๊ค.xlsx` (35 sheets; kept in `data/fee_master_src/`). `build_fee_service.py
"<xlsx>"` → `fee_service.csv` (1,215 service IDs) + `fee_product.csv` (88 supplement codes, DF 5% of selling price).
Sheets used: **DF RATE SKIN** (709 IDs, effective 01/05/2025: `%จ่าย(ใหม่)` = DF % of price at the Standard doctor
tier — "Group Rate DF SKIN." has Senior 25% / Standard 20% / Junior 18% and Case-MK halves; `DF fix` ฿/unit with
`ราคาตั้งของ DF FIX` → prorated when price < reference ("ถ้าขายไม่เต็มให้ลดตามสัดส่วน"); `ค่าเปิดคอส` 3%/8% paid when the
customer buys >1 session — applied unconditionally (conservative); `ค่าแนะนำ` referral 5–10%; `DF Fix พนักงาน` and
`หัตถการ 1500` (doctor-specific) are stored but NOT applied; notes containing "หักราคาต้นทุน" set `df_net=Y` — Radiesse
Face, Sygma Lift 5+, EndoliftX หน้า/Body), **DF_rate Srene** (403 IDs, 21/08/2025: referral %, DF fix ฿100/300 care fee
per visit, 3 DF % rows), **MasterService** (Tx/Nurse/PT/ATTM ฿ per case for ~40 IDs, ค่าเปิดคอส fallback). The
therapist "ค่ามือTX" sheets are by procedure NAME with tiers (CoolSculpting 300/500/700/900 by หนีบ count, MK halves,
2-person cases) — not mapped to IDs; the machine-level Q2 flat fees stay as fallback (see merge rules).
Pipeline: `load_fee_service()` + `merge_fee_profile(machine_prof, svc_prof)` — service `df_pct` present → DF %,
`referral`/`course_open` REPLACE the machine's pct extras (commission/agency/ดูแล); service tx/nurse/pt/attm replace
the machine's flat fees; **whenever the master covers the service (df_pct or Tx present) the Q2 machine-level flat fees
(tf 30–40, rev_share…) are DROPPED — owner 2026-09-10: "ค่า fee เล็ก ๆ ถูกยัดอยู่ใน Others 10% อยู่แล้ว"** (`fee_note` =
"ตัด tf จาก Q2 ราย machine ออก (อยู่ใน Others 10% แล้ว)"; ฉีดสิว จุดละ CM 22% → 56%); others_pct always from the machine; `fee_level` =
service / machine+service / machine; `fee_source` = "DFmaster:<sheet>". `PCT_FEES` now include referral, course_open;
`FLAT_FEES` include tx, attm. `apply_fees` prorates `df_flat` by `price/df_ref_price`. Coverage: 728 revenue services /
฿1.85B (61% of revenue; ฿1.51B of margined revenue at service level, ฿325M still machine-level). Effect: weighted CM
51.7% → **45.1%** (referral + course-open + higher DF on some lines: SylfirmX 12→17, V-Fat 8→20, Hair Transplant now 20%,
Snow White Premium 15→10). **CS Elite TF options** (owner: "เอาเป็นตัวเลือก แต่โชว์ worst case ก่อน"): CS Elite
services are NOT in the new master, so `FEE_ALT` (build_margin_data → `DATA.fee_alt`, machines Coolsculpting ELITE /
Cool Sculpting) offers Q2 ฿200/หนีบ vs the ค่ามือ TX tier per case (1–6 หนีบ ฿300 · 7–12 ฿500 · 13–18 ฿700 · 19+ ฿900);
the simulator card shows a "ค่ามือ/TF แบบ" select (`it.tfOpt`, default **worst** = the higher per-หนีบ figure for the
card's qty: ฿300 at 1 หนีบ, ฿200/หนีบ from 2 up; `applyAltFee`/`altFeePerUnit`, re-evaluated when qty changes, stored in
snapshots as `tfOpt`/`tfPick`). Baseline margin keeps Q2 ฿200/หนีบ. App: fee tab now starts with the searchable **service-level master table** (`#fsTable`,
`renderFeeSvc`, DATA.fee_service) above the machine table (labelled fallback); `feeDefaults()` note shows the
level/source and `fee_note`; product add-ons default to `fee_product` DF % (5%) instead of `PROD_FEE_DEFAULT` 15 when
the code is in the list. Re-run after a new workbook: `py build_fee_service.py "<xlsx>"` then `.\RUN.bat`.

## Owner fee overrides + learning from saved promos (2026-09-15, owner: "โปรที่ save ไว้มีปรับ DF/Fee … เผื่อ Q2 database ที่เราอ่านมันไม่ update")
**The masters go stale; his saved promos do not.** Every promo snapshot already records the DF / fee rate HE
decided to use for that service. That is the freshest signal in the system — fresher than the Q2 Peak workbook
(2025) and often fresher than the HR DF master. So the app now mines it.

- **`learnFromPromos()`** walks `promoLog`, compares each saved item's `feePct / feeBaht / nurse / therapist /
  dfNet` against what `feeDefaults()` currently resolves, and returns every service where he chose something
  different — with the promo ids, how many promos used it, and the MOST RECENT decision as the proposal (his
  latest thinking wins over the most frequent one).
- **Fee tab → 📚 เรียนรู้จากโปรที่บันทึกไว้** (`openLearnBox`) shows master-says vs you-used side by side.
  "ใช้ค่านี้" writes `feeSvcLocal[service_id]` (`localStorage['slc_fee_svc_local']`).
- **`feeSvcLocal` is the highest-precedence layer in `feeDefaults()`** — checked BEFORE the machine `feeLocal`,
  before `fee_service.csv`, before `fee_master.csv`; `src` reads "คุณกำหนดเอง".
- **⬇ `fee_service_override.csv`** (`feeOvrCSV`) → drop in BOM_COGS → `.\RUN.bat` makes it permanent for everyone.
  Pipeline: `load_fee_override()` + `apply_fee_override(prof, ov)` right after `merge_fee_profile`. Columns
  `service_id, df_pct, df_flat, nurse, therapist, others_pct, df_net, apply, note, source, updated`;
  **a blank cell inherits the master** (a row can override only DF% and leave the rest alone), `apply=N` is skipped,
  `fee_level` becomes `owner` and `fee_source` gains " +เจ้าของกำหนดเอง" so the drill still shows where it came from.
  `therapist` was added to `FLAT_FEES`.

### Nurse / Therapist fee fields (same date, owner: "เพิ่ม Field Nurse fee and therapist fee เผื่อบาง Package มี แต่ set default = 0")
Every simulator service card now has **Nurse ฿/หน่วย** and **Therapist ฿/หน่วย**, both ฿ per SOLD unit, both
default **0** — they are for packages whose real cost includes them but no master captures it (the workbook's
"ค่ามือTX" sheets are keyed by procedure NAME with tiers, never mapped to service IDs). They flow into `lineNT`
→ `lineDF` → the donut's DF slice, into `simParams().Cflat` (so break-even and tornado stay exact — verified
`cmAt(P) === lastSim.cm`), into snapshots / `loadPromo`, the A/B/C sub-lines, the detail table and the PDF.
**Double-count guard:** `feeDefaults()` returns `hasNurse` / `hasTx` when the resolved profile ALREADY folds a
nurse or Tx amount into Doctor Fee ฿; the card then shows a red "⚠ มีใน master" tag on that field. "↻ ใช้กับ
แพ็กเกจปัจจุบัน" deliberately does NOT overwrite nurse/therapist — they are hand-entered.

### DF % and ค่าแนะนำ+Comm % are SEPARATE inputs (2026-09-16, owner: "แยกได้ไหม ช่องค่า com/แนะนำ 1 ช่อง, DF อีก 1 ช่อง")
`feeDefaults()` used to return ONE `pct` = doctor fee + every pct extra (referral, ค่าเปิดคอส, commission, agency,
ค่าดูแล) fused together, so a card reading "DF 23%" was really 15% doctor + 8% course-open and the owner could not
tell or change them apart. It now returns **`dfPct`** (doctor only) and **`comPct`** (the whole referral+commission
bucket) alongside the legacy `pct = dfPct + comPct`, and the card has two inputs: **DF %** (`it.feePct`) and
**ค่าแนะนำ+Comm %** (`it.comPct`).

The split also FIXES a maths detail: `renderSim` now charges `DF% × dfBase` but `comPct% × alloc` —
**a referral fee is a share of what the customer paid, so "หัก Inv ก่อนคิด DF%" must not shrink it.** Before the
split, ticking that box wrongly discounted the referral too. `simParams` adds `comPct` into the price-linked rate
`f` (never into the dfNet `Cmat` adjustment), so break-even/tornado stay exact (`cmAt(P) === lastSim.cm`, verified).

**Backwards compatibility is exact**: a promo saved before this change has `feePct` = the old combined number and
no `comPct`; `loadPromo` sets `comPct: 0`, so the total and the CM are byte-identical to what he saved (tested:
old snapshot with feePct 23 → lineDF unchanged). The A/B/C sub-line and detail table print "DF 15% × ฿alloc +
แนะนำ/Comm 8% × ฿alloc". `learnFromPromos` compares `com` too, `feeSvcLocal` stores it, and
`fee_service_override.csv` gained a **`com_pct`** column — ONE number that REPLACES every `PCT_FEES` entry
(`apply_fee_override` clears commission/agency/ดูแล/referral/course_open, then sets commission = com_pct).

### Injectables run DF 12% (owner 2026-09-16: "พวกที่เป็นงานฉีด ส่วนใหญ่ DF 12%")
Confirmed against the data, and the app already matches: of the 147 injectable services with revenue (฿699M),
**94 services / ฿458M (66% of the group) are already at DF 12%**. The exceptions all come from the HR DF master
(`DFmaster:DF RATE SKIN`), so they are deliberate rate decisions, not gaps — treat 12% as the NORM and anything
else as needing a reason:
- **10%** — 13 services / ฿170M: Profhilo ฿88M, Baby Skin Booster ฿25.7M + ฿11.7M, Snow White Premium/Gold/Max, Juvelook
- **20%** — 19 services / ฿29M: the White Shot family, SLC White Complex Serum
- **15%** — 7 services / ฿12M (Glow Code) · **5%** 4 · **8%** 1 · **0%** 1
- **no DF at all** — 8 services / ฿24.8M, but the cause is NOT the fee master: they are `cost_tier=no_bom`, so
  `apply_fees` returns None and no margin is computed at all. Fixing them is a BOM job, not a fee job.

**Biggest single gap found while checking this: `NIJ011406` Botox Allergan 100U 1 ขวด, ฿20.2M revenue, NO BOM** —
yet its 82 single-service JOs show the recipe unambiguously: Allergan Botox `FGP-83-A03002-00` 41.81 units per sold
unit at ฿88/Unit (100% of JOs) + Dressing Set 0.38 (93%). That is ฿3,686/unit against a ฿18,932 price → **CM ≈58%
at DF 12% + Others 10%**. The ที่มา panel already offers 💾 บันทึก on those "missing" rows → `bom_overrides.csv`.
The other seven no-BOM injectables (RADIESSE Classic, Belotero Volume/Balance, Botox Allergan 50U, Ultracol®100)
have zero single-service JOs, so they need a BOM row typed by hand.

## DF from every source, highest by default — HR vs Revones set-up vs Revones JO actuals (2026-09-21)
Owner, round 1: *"update % DF Fee … อยู่ใน Revones MasterService … ตัวไหนเปลี่ยนก็เปลี่ยนตามมันไป"*. Round 2 the same day:
*"Revones อาจจะไม่ update — ใช้ตัวที่สูงที่สุด อยากดู worst case (conservative) และ remark ว่าเอามาจาก xxx และให้เลือกได้
เช่น Revones 12% HR 15% ค่าเฉลี่ยจาก JO 10.11% (คำนวณได้ไหม) ก็อาจเลือก 15%"*. So Revones is no longer an overlay:
**every source becomes an option and the pipeline uses the highest ฿ at the service's real price.**

### The three sources (+ what the app used before)
| key | source | where it comes from |
|---|---|---|
| `hr` | HR | fee_service.csv — "1SLC_ค่ามือTx DF ส่งให้โอ๊ค.xlsx", effective 01/05/2025 |
| `rev`, `rev:<v>`, `revb`, `both` | Revones set-up | MasterService › **Add Task** (Service Task) — `POST task_search_serviceid {p_serviceid: sys_id}` |
| `jo_rate` | JO ล่าสุด | the standard `DF SKIN` / `DF ศัลยแพทย์` % (not MK) on the most recent JO in the Service Commission Report |
| `jo_avg` | JO เฉลี่ย | Σ DF actually paid ÷ Σ line revenue over every doctor task row, Jan → 20 Sep 2026 |
| `machine` | Q2 (เดิม) | the machine DF % (+ HR ฿) the app used before — only when HR had no DF %; the placeholder default 12 % is listed but never counts as the max |
| `other` | owner | fee_df_choice.csv `pick=other` |

**Where the JO actuals live**: Revones › Backoffice › *Service Commission Report* (`/smartclinic/RawDataServiceReportBranch`)
→ `POST load_jobordertask {startdate, enddate, branch:'' (all), stafftype}`; **stafftype 2 = doctors**, 1 = therapists /
nurses. The page only sends one date, but the endpoint takes a range: one month ≈ 30 s and ~7k doctor rows; a quarter
returns HTTP 500 (server timeout), and a staff month (~25k rows) also 500s — fetch month by month. Row fields:
joborderno, createddate, branchprefix, customer (never stored), contractid, servicename, session, staff, position, task,
taskamount, taskunit, persession, total (= line revenue), comm, aestheticComm (= ฿ paid). The report has the service
NAME only → mapped to ServiceID through Jo_Master_data ServiceName (FNV-1a hash in the scrape file to keep it short).
60,011 doctor rows → 483 services. Findings: Sculptra JO 13 % (so Revones 13 % is live, HR 12 % is stale); Filler 1 ปี
JO 15 %; Ultera Prime 12 % set-up but 12.47 % average (MERZ 18 % cases); EndoliftX JO 16 % vs HR 30 %.
**The JO average is often ABOVE the set-up rate** because brand tasks (MERZ 18 %, Pico Plus ฿850) pay more; MK
(half rate) and "No DF" pull it down. Staff-side "No DF" rows were not fetched, so the average is over lines that
carried a doctor task — it leans high, which is the conservative side.

### Files
- `data/revones/revones_task_groups.txt` + `revones_task_dates.csv` — the Service Task scrape (see round 1).
- `data/revones/revones_df_actual_hashed.txt` → `revones_df_actual.csv` (service_id, lines, avg_pct, std_rate,
  std_rate_date, mix = MK share, period).
- `build_fee_revones.py` → **`fee_revones.csv`** = one row per service with the Revones set-up (`rev_df_pct` may be
  "15/30"), `rev_df_flat`, `rev_df_flat_suspect`, course-open, referral (`DF_SRN` %), nurse/therapist/pt, created date,
  and the JO actuals. It is a SOURCE, not a decision.
- **`fee_df_choice.csv`** (service_id, service_name, pick, df_pct, df_flat, note) — the owner's pick; pick = `max` |
  `hr` | `rev` | `rev:<v>` | `revb` | `both` | `jo_rate` | `jo_avg` | `machine` | `other`. Missing row = max.
  Seeded 2026-09-21: Hair Formula ×5 = `other` 10 % (Revones had "DF SKIN ฿10" — unit mis-keyed); ตัดหนังหน้าท้อง
  Extended = `rev` 30 % (Revones also has ฿50,000; `both` = 30 % + ฿50,000 is selectable); ค่าความเสี่ยงแพทย์ (20/30 %)
  and ตัดหนังใต้คาง (15/30 %) = `max` → 30 %.
- `build_margin_data.py`: `load_fee_revones`, `load_fee_choice`, `df_options()` (every option with `amt` = ฿ per unit
  at the service's price, `max_ok`), `resolve_df()` (pick = highest `amt` among `max_ok` options unless the choice file
  says otherwise; course-open / referral = max of HR and Revones; nurse/tx/pt only where HR already has the field, max
  of the two). Records carry **`fee_df_opts`**, **`fee_df_pick`**, **`fee_df_why`**; `fee_source` = "DF:<src> (สูงสุด
  (worst case) จาก HR/JO/Revones)", `fee_note` lists every option with ✔ on the one used. `DATA.fee_df_choice` = file rows.
- `max_ok = False` for: `both` (sum of two alternatives), a suspect Revones ฿, `jo_avg` > 60 %, and the placeholder
  default 12 %. **`keep_mflat`**: when HR had no DF % for a service, choosing a % option must not drop the machine
  extras (Q2 rev_share / tf / commission) the app always kept for it — C-Glow's rev_share ฿1,300 vanished once and CM
  jumped 26 % → 67 %; merge_fee_profile now honours the flag.
- S'Rene: `DF_SRN_n` % = referral; a `DF SKIN` % on a wellness service = **doctor fee** (owner: "S'Rene เป็นค่าหมอ"),
  except when it equals HR's referral and there is no DF_SRN row (then it IS the referral under another name).

### App
- Fee tab, top card **🧮 DF ทุกแหล่ง** (`renderDfOpts`): per service price, the value used (+ source tag, ★ = highest),
  HR / Revones / JO ล่าสุด / JO เฉลี่ย side by side, a select (pipeline default / ★ สูงสุดเสมอ / each option / Other…)
  and the full option list in the tooltip; filter "เฉพาะที่แหล่งไม่ตรงกัน" (830 services). Picks live in
  `localStorage['slc_df_pick']` (`dfPickLocal`) and change `feeDefaults()` immediately (the old `feeDefaults` is now
  `feeDefaults0`; the wrapper swaps the DF part and keeps the flat extras); **⬇ fee_df_choice.csv** (`dfChoiceCSV`) =
  file rows + local picks → BOM_COGS → RUN.bat. Overview / group margins change only after RUN.bat.
- Simulator card: **DF จาก** select (`dfCardSel`, shown when a service has >1 option) — each option shows ฿/unit and
  ★ สูงสุด; changing it sets `it.feePct` / `it.feeBaht` (flat extras kept) and `it.dfPick` (saved in snapshots).
  `dfSrc()` gives the short labels (HR / Revones / JO ล่าสุด / JO เฉลี่ย / Revones Both / Q2 (เดิม) / Other).

### Result (2026-09-21) — revenue-weighted CM, data_flag ok
HR only 46.1 % → Revones overlay (round 1) 45.2 % → **highest-of-all 44.9 %**. Material cost unchanged (anchors intact).
Used source by revenue: JO ฿1,385M (141 services) · Revones ฿666M (663) · HR ฿377M (235) · Q2 เดิม ฿151M (352) · owner
5. 354 services / ฿1,452M CM down vs HR-only; 23 / ฿48M up — all where the only DF was the placeholder default 12 %
and real sources say less (Mounja Hunger Reset programs: Revones ฿50 care fee, JO 0.3 % → CM 27 % → 39 %; Placenta
Therapy Revones/JO 5 %).

## Why manual customisation is EXPECTED here — the layer model (owner 2026-09-15: "ยังต้องมี manual custom แบบนี้อยู่ … บันทึกไว้เพื่อให้แม่นขึ้นในอนาคต")
This app sits on hand-maintained Excel masters, so a permanent hand-override layer is a FEATURE, not debt. Every
layer follows the same shape — **the app writes a CSV, he drops it in BOM_COGS, `.\RUN.bat` makes it permanent** —
because a static page cannot write files. Precedence, highest first:

| Layer | File | Fixes | Written from |
|---|---|---|---|
| Fee, per service | `fee_service_override.csv` | DF% / **com_pct** / DF฿ / nurse / therapist / others / df_net the masters got wrong or stale | Fee tab → 📚 เรียนรู้จากโปร |
| DF pick per service | `fee_df_choice.csv` | which DF source to use (default = highest of HR / Revones set-up / JO actual) | Fee tab → 🧮 DF ทุกแหล่ง |
| DF sources from Revones | `fee_revones.csv` | Revones set-up rates + JO actual DF (a source, not a decision) | `build_fee_revones.py` from the scrapes |
| Fee, per machine | `fee_master.csv` (+ `localStorage slc_fee_local`) | Q2-derived machine rates | Fee tab grid |
| BOM lines | `bom_overrides.csv` | material the BOM misses / lists but JOs never draw | ที่มา panel 💾 / ✕ |
| Buffet menu → standalone service | `bom_menu_map.csv` | service that IS one menu of a buffet | `build_menu_map.py` |
| Unit basis | `unit_map.csv` | BOM costs a vial/pack, Revones prices per unit | `build_unit_map.py` |
| Product names | `product_alias.csv` | JO export drops the brand word | 📇 ชื่อสินค้า |
| Per-line unit vs visit | `localStorage slc_line_basis` | dressing/cannula once per visit, not per unit | ที่มา build-up table |

**Rules learned the hard way — apply them to any future "fix":**
1. **Never generalise a fix across the catalogue without checking the services it also touches.** A
   `units_per_line >= 100` rule meant for hair-transplant grafts wiped ฿672M of cost (Oligio X ฿3.50 → ฿0.005).
   Always re-check the verified anchors: Oligio X 3.50 · Ulthera 35.52 · Dysport (U) 13.02 · Dysport 200U 12.996.
2. **Prefer a reviewable CSV row over a code rule** when the evidence is a handful of services. `apply=Y` only for
   an exact, evidenced match; everything else `apply=N` for him to approve.
3. **Validate against what the JOs actually drew**, not against the spreadsheet that produced the BOM
   (`dist_review.py` pattern), and de-duplicate Revones lines per JO×ServiceID before counting sessions.
4. **A stale master is normal.** When a figure looks wrong, ask which layer should own the correction before
   changing engine logic.

## Promo history: tick-to-select, one e-mail for many promos, bulk delete (2026-09-18)
Owner asked for three things in one go: *"ติ๊กถูกเลือกรายการได้ว่าจะส่งเมลรายการไหนให้หัวหน้าดู"*, *"กด Delete
รายการเก่า ๆ … มีปุ่มเลือกทั้งหมดด้วยก็ดี"*, and — for the second time — *"ฉันกดแก้ไขโปรไม่ได้"*.

**The edit button was never broken. It was off-screen.** The ✎ / ⧉ / ✕ cell was the LAST of 12 columns; his
screenshot ends at สถานะ with the actions past the right edge of the card. The wrapper has `overflow-x:auto`,
so it *could* be scrolled to — but **a control you must discover a horizontal scrollbar to reach is a control
that does not exist.** The actions column now sits at **position 4**, right after ชื่อโปร (~400 px in), and the
selection checkbox is column 1. Lesson for this table: the columns a person acts on go left; the numbers they
only read go right.

- **`histSel`** (a `Set` of promo ids) is **session-only, never persisted** — a tick that survives a reload is
  how someone deletes the wrong thing. Header checkbox `#histAll` selects/clears every row **currently visible
  under the search filter**, not the whole log.
- **`#histBulk`** appears above the table when anything is ticked: "เลือกไว้ N โปร · ราคาขายรวม · CM รวม · N โปร
  ต่ำกว่าเกณฑ์" plus ✉ ส่งเมลหัวหน้า (N) · ✕ ลบที่เลือก (N) · ล้างการเลือก. Bulk delete is the same two-click arm
  pattern as the single ✕ (no `confirm()` dialog anywhere in this app), and it re-arms after 4 s.
- **`mailBulk()`** builds ONE e-mail for every ticked promo — to `MAIL.boss.to` (louis.ns@slc-group.com),
  cc `MAIL.boss.cc` (oak.ss@slc-group.com). `mailBulkHTML()` is the Outlook-pasteable table (per promo: price,
  material, DF/fees, Others, **TikTok**, CM, CM%, status) copied to the clipboard by `copyRich` while the mailto
  opens. Every ticked promo still in สถานะ "ร่าง" flips to "ส่งหัวหน้าแล้ว".

### Date filter on the history (2026-09-21, owner: "filter ว่าเลือกเฉพาะวันที่บันทึก วันไหน เดือนไหน")
The history toolbar has, beside the search box: **📅 บันทึกล่าสุด / สร้างครั้งแรก** (which timestamp — `updated`, the
default, or `created`), a **month** select built from the months actually present (Thai month + BE year + count,
e.g. "ก.ย. 2569 (2)"), **from / to** date inputs (inclusive), **วันนี้** (from = to = today) and **✕ วันที่**. Month
and range combine with the text search. Dates are the LOCAL calendar day (`toLocaleDateString('sv-SE')`), not the
UTC date in the ISO string — a promo saved at 06:30 Bangkok is 23:30 UTC the day before. State `HD {basis, month,
from, to}` is remembered in `localStorage['slc_hist_date']`; "แสดง N จาก M โปร" shows while a date filter is on, and
the tick-all box / bulk mail / bulk delete act only on the rows the filter leaves visible (they already used `rows`).

### Sorting the history table (2026-09-22, owner: "ทำ sorting ให้หน่อย")
Every column except จัดการ is a clickable header (`th[data-hs]`, arrow ▲/▼, ⇅ when inactive). First click = the
natural direction for that column (text & status ▲ A→Z, numbers & dates ▼ big→small), second click flips.
`HS {key, dir}` (default `date` ▼ = newest first, the old order) is remembered in `localStorage['slc_hist_sort']`.
`hsVal(p,k)`: id / name / svc (joined item names) via `Intl.Collator('th', {numeric:true})` so "1.9 …" sorts before
"1.10 …"; price / cost / df / cm / cmp numeric; เกณฑ์ = pass first then CM %; สถานะ in workflow order ร่าง →
ส่งหัวหน้าแล้ว → อนุมัติ → ใช้งานจริง → ไม่อนุมัติ → ยกเลิก; date = updated || created. Ties break on id. Sorting runs after
the text + date filters (`sortHist(rows)` in renderHist), so tick-all / bulk mail / delete still act on what is shown.
The bulk mails keep their own order (ไม่ผ่าน → ปรับราคา → ผ่าน).

### The mail itself (revised 2026-09-18 on the owner's notes)
- **No monospace column padding in the plain body.** Mail clients render it in a proportional font, so the
  padded columns collapsed into the run-together line he screenshotted. One readable two-line block per
  promotion instead; the HTML version carries the real table.
- **`CM_BANDS` / `cmBand(v)`** — a fixed company scale he set: **green ≥ 40% · amber 31–39% · red < 31%**.
  This is deliberately NOT the same as `p.pass` (which compares against that promo's own saved target), so a
  promo saved with a 30% target still shows amber. The Ref cell, the CM% cell and the Status cell all carry the
  band colour, with a legend under the table — the eye should land on the problem promos first.
- **No personal signature.** "Kind regards / Veerachai S. / Head of Corporate Finance" is gone from the bulk
  mail (owner: "ลบ … ใน Body ออกไป") and replaced by a footer line: *"Prepared automatically by the **Finance and
  Demand Planning Bot** · SLC Margin Studio · <date>"*. The single-promo boss/secretary mails **keep** his
  signature (his explicit 2026-09-04 wording) and only gained the bot credit — if that ever needs to match the
  bulk mail, it is one line in `mailBody()`.
- Tone: plain, formal, no padding. No first person either, now that nobody signs it.

### "mail.Display → mail.Send" — `outlookPS1()`
Owner asked to skip the draft window. **A web page cannot send mail**: `mailto:` only ever opens a compose
window, and that is a browser security rule, not a gap in the app. The bridge is a generated **PowerShell
script** (🚀 ส่งเลยผ่าน Outlook (.ps1) in the mail modal) that drives the Outlook profile already signed in on his
PC — `GetActiveObject("Outlook.Application")` with a `New-Object` fallback, `CreateItem(0)`, To/CC/Subject/
HTMLBody, then **`$mail.Send()`**. No password, no SMTP server, no credentials stored anywhere. Subject and
HTML body travel **base64** inside the script so Thai text, quotes and newlines cannot break it. File name
`SLC_CM_Review_<date>_<n>promos.ps1`; the modal prints the right-click "Run with PowerShell" route and the
`-ExecutionPolicy Bypass` fallback for a locked-down machine.
- Inline styles in the e-mail HTML must set **`text-align:left` explicitly** on left cells — the app's own
  `table td` rule right-aligns, and the preview inherits it.

## Promo history must never be killed by one bad record (2026-09-18, owner: "ฉันกดแก้ไขประวัติโปรไม่ได้")
**Symptom**: every button in the 📚 ประวัติโปร tab dead — ✎ แก้ไข, ⧉, ✕, the row click, all of it.
**Cause**: `renderHist` built the whole table as one string with `p.items.map(...)` and no guard. A single
record missing `items` (an imported JSON, a record from an older build, a half-written save) threw partway
through, so `tb.innerHTML` was never assigned, **no** row handler was wired, and the tab looked frozen. One
corrupt row took out every other promo with it.
**Second bug found while fixing it**: `loadPromo` did `byId(it.id)` with no check. A service code can VANISH
between RUN.bat runs (the S'Rene/HCN work alone changed the catalogue), and `renderSimLines` then read
`.machine` off `undefined` — so reopening an older promo crashed even when the history table was fine.

Three defences, all in place:
1. **`normPromo(p)`** normalises a record the moment it enters `promoLog` — from `loadHist()`, from the JSON
   import, from anywhere: `items` / `prods` forced to arrays of well-formed entries, the numeric fields
   coerced, `othp` / `target` / `basis` / `status` / `name` defaulted. Records are repaired, never dropped.
2. **Each row is built inside its own try/catch.** A record that still fails renders as one red row —
   "⚠ ข้อมูลโปรนี้เสียหาย อ่านไม่ได้ (<reason>) — ลบทิ้งได้ด้วยปุ่ม ✕" — with a working ✕. The rest of the table
   and all its buttons are untouched.
3. **`loadPromo` filters out items whose service (or product) no longer exists**, opens the remainder, and
   toasts which codes were dropped; the whole body is wrapped in try/catch that toasts instead of dying
   silently. `snapshotPromo` filters the same way so a dead id can never be saved back in.

`document.querySelector('[data-v=sim]')` was also tightened to `.tab[data-v="sim"]` — `data-v` is not unique
to the tab bar any more.

**The general rule this is an instance of**: anything rendered from `localStorage` is user data of unknown
vintage — the app has shipped many shapes of it (comPct, visits, free, tfOpt, tt…). Normalise on read, build
per-row defensively, and degrade to a repairable row. Never let one record decide whether a whole tab works.

### `minPriceFor` can legitimately have NO answer now
With platform fees, `1 − DF% − Others% − TikTok%` can sit **below** the CM target, so no price reaches it.
`minPriceFor` returns `null` instead of 0, and the three callers say so in words: the boss e-mail ("cannot
reach CM 40% at any price: fees and Others already exceed 60% of the selling price"), the rich HTML version,
and the campaign planner's price advice. Printing "THB 0" there would have read as a bug.

## TikTok Shop platform fees in the simulator (2026-09-18, owner: "กรณีขายผ่าน Tiktok มันต้องมีค่า platform fee ต่างๆ ทำเป็น Checkbox โดย Fee ต่างๆ ให้แก้เลขได้ด้วย")
Selling a voucher/package through TikTok Shop, the platform deducts its cut **from GMV before the money
reaches SLC**, so it is a variable cost of exactly the same kind as DF: a % of what the customer paid. It was
missing entirely, which overstated the CM of every TikTok deal (see [[tiktok-voucher-channel]]).

**Where it lives** — a segmented control **ช่องทางขาย: 🏥 คลินิก / เซลล์ · 🛒 TikTok Shop** (`#chanSeg`) at the
**TOP of the build card**, directly under the title, with the fee table `#ttBox` right beneath it and a live chip
`🛒 ค่าธรรมเนียม TikTok −฿X` (`#ttChip`) beside the package price. The first version put it as a small checkbox
next to Others %, which is ~1,400 px down the page under the service cards and the add-on section — the owner
reported "ต้นทุน tiktok ไม่เห็นขึ้นเลย" the same day. **A switch that changes a third of the CM belongs where the
package is built, not at the bottom of the form.** `syncChan()` keeps the segment, the one-line hint and the chip
in step with `ttOn`; `renderTT` calls it. Defaults are the owner's own TikTok Seller Center screenshot, verified against it line by
line on a ฿4,000 order:

| row | kind | default | ฿ on a ฿4,000 order |
|---|---|---|---|
| Shipping (Packaging) | ฿/ออเดอร์ (× qty) | 10 | 10 |
| Marketplace Commission (Mall) | % | 13.9 | 555 |
| Affiliate Commission | % | 5.0 | 200 |
| Order Transaction Fee | % | 3.2 | 128 |
| Commerce Growth Fee | % | 8.0 **(cap ฿199)** | 199 ⛳ |
| LIVE Specials (LSP) | % | 4.3 | 171 |
| Brand Crazy Deals / Flash Sale | % | 3.2 | 128 |
| Payday / Double Digits | % | 1.0 | 40 |
| **total** | | **30.6% + ฿209** | **฿1,433** |

Every rate is editable, every row has its own tick (the conditional ones — **Affiliate Commission** when the
order came through a creator, LSP / Flash Sale / Payday when that campaign is actually joined — only apply to
the orders that earned them; Affiliate was added 2026-09-18 after the owner spotted it missing), `+ เพิ่มค่าธรรมเนียม` adds a custom row (VAT / WHT if he wants it),
`↺ ค่าเริ่มต้น` restores the table. Edits persist in `localStorage['slc_tiktok_fee']` (`{on, rows}`), so the
rates behave like a master he maintains once.

### Fee caps — every row can have one (2026-09-18, owner: "Commerce Growth Fee 8% มี CAP สูงสุด 199 ถ้ามันเกินให้ใช้ยอดนี้เลย")
Each row carries an optional `cap` (฿ per order, blank = none); **Commerce Growth Fee ships with `cap: 199`**.
`ttCalc` charges `min(rate × price, cap)` and marks the line `cap:true`, which the table shows as
`199 ⛳ เพดาน` with the uncapped figure in the tooltip, plus "⛳ N รายการชนเพดาน" on the summary line.

**A cap makes the fee PIECEWISE in price, and that broke the closed-form break-even.** Below the cap the fee
rides on price; at the cap it becomes a flat ฿ and stops growing, so `P = VarCost / (1 − rate)` is only right
on one side of it. Three changes keep everything exact:
1. `simParams()` no longer folds TikTok into `f` / `Cflat` (it still reports `ttPct/ttBaht/ttFee/ttCapped` at
   the current price, for the notes). 
2. `cmAt(P,q,…)` subtracts `ttFeeAt(P)` = `ttCalc(P).fee`, recomputed at whatever price is being tested — so
   it is exact on both sides of the cap (verified at ฿1,000 / ฿2,000 / ฿4,000 / ฿20,000: `cmAt(P) === lastSim.cm`).
3. `solveP(g)` replaces the algebra in `renderBreakEven` and `minPriceFor`: scan a ×1.25 grid for the first
   sign change, then 90 rounds of bisection. Returns null when the target is unreachable.

Consequence worth knowing: **above the cap, the platform's % of the ticket FALLS as the price rises** (฿4,000 →
30.8%, and dropping). `beNote` says so when a cap is biting, because it changes the pricing intuition — a bigger
TikTok basket is structurally better margin, not just more baht.

**Maths** (`ttCalc(price)` → `{on, pct, baht, fee, lines, capped}`): `ttFee = Σ min(pct% × price, cap) + Σ min(฿ × qty, cap)`, and
`cm = price − วัสดุ − DF − Others − ttFee`. It flows through everything: the donut gets a **TikTok fee** slice
(`--s-tt` #8f7ad6), the waterfall a block with one sub-line per fee, each service's own CM carries its share
(allocated the same way revenue is), and the PDF sheet, both e-mail versions, the history detail row and
`promo_history.csv` (new `tiktok_fee` column) all print it.

**Backwards compatible**: a promo saved before this change has no `tt` key, so `loadPromo` sets the channel OFF
and its numbers reload byte-identical (tested). `snapshotPromo` stores `ttFee` + the whole `tt` block (rates
included), so reopening a TikTok promo restores the exact rates that were used — not today's.

**Why this matters**: Pico Plus ทั่วหน้า sold as a ฿1,990 TikTok voucher goes from **CM 67% to CM 32.9%** — the
platform takes ~฿700 (CGF capped at ฿199; more with an affiliate order), more than DF (฿458) and Others (฿199) combined. Any TikTok pricing
decision made without this was wrong by roughly a third of the ticket.

## Costing a promo MEMO (`promo_memo/`) — SLC-SAL-142/2569, 2026-09-16
Owner: *"สรุป Cont Margin ของแต่ละอันให้หน่อยว่ากี่ % ทำทุกอัน … มันมีทั้งหมด 174 อัน"*. Sales sends a PDF memo
of promo packages (code + Thai description + price). **The package codes are a dead end**: PKHQ/PKWN/PKCN match
**0 of 174** against Revones `ContractID` (159,243 distinct) and `ownerContractID` (51,693), and 0 against the BOM
workbook's `Bom Package` sheet. `ownerContractName` is the CUSTOMER's name, not a package name. There is no
package→service master anywhere in the project, so the link has to be rebuilt from the DESCRIPTION.

`promo_memo/` holds the pipeline: `parse.py` → `pkg2.json` → `engine.py` (matcher) → `cm.py` → `xl.py` →
`dist/CM_SLC-SAL-142_2569.xlsx`.

### Parsing the PDF (two layout traps)
- A wrapped description sits on the line **BEFORE** its numbered line, not after.
- One row broke as `PKHQ025060002861 (Promotion Price)` / `16 6 90.00` — the number, then the price with a space
  inside it. Without handling it the parser returns 173 and the owner counted 174. **Always reconcile the row
  count against `re.findall(r'PK[A-Z0-9]{2}\w{8,}')` over the raw page text.**
- The PDF renders Thai with **re-ordered / space-separated combining marks** ("ครงั้" for "ครั้ง", "ผวิ ซปุ ตาร"
  for "ผิวซุปตาร์"). Two defences, both needed: drop every Thai mark before comparing, and **glue Thai fragments
  that are separated only by a space** (`_join_thai`) — otherwise "ผิวซุปตาร์" never matches anything.

### The matcher (`engine.py`)
Two things must be recovered per package: WHICH service, and HOW MANY UNITS.
- **Which** — idf-weighted token overlap over service names (both halves of "ไทย / English"). A match must share
  at least one DISTINCTIVE token (a brand), never just "facial"/"ทั่วหน้า". `ultracol200` is emitted as a token
  **and** as `ultracol`, so strength variants (Ultracol 100 vs 200) separate while the brand still matches.
- **How many** — a package is "base service × N". The service's OWN name also carries a quantity, and that
  quantity is sometimes the sale unit (Volnewmer "1 Shot ละ" = ฿8.19 per shot) and sometimes a whole session
  ("Thermage FLX Facial 900 shot" = one tip, ฿18,985). **Name alone cannot tell them apart**, so every candidate
  is PRICE-CHECKED: implied price per unit (pkg price ÷ units) against the service's realized price, best near
  0.55–1.25×. That is what separates 3,000 × ฿8.19 from 3.33 × ฿18,985.
- Scoring: name 2.0 · price sanity 1.6 · live service (has 2026 revenue) 0.7 · has cost 0.5 · **exact (qty,unit)
  match between package and service name 0.75** (this is what lands "Thermage FLX Facial 300 shots" on the
  300-shot code) · **the number the memo WROTE 0.55** (the price is only a tie-breaker — a promo's discount is
  unknown, so "2 Doses" must beat a price-implied "1 Dose").
- **Component split**: the delimiter says whether what follows is PAID (`+`) or FREE (`ฟรี / แถม / free / รับฟรี`).
  Do NOT split on a bare "และ" — the PDF's broken marks turn "หน้าและคอ" into "หนา้ และคอ", which split one
  service in two and matched Sylfirm's "คอ" to Morpheus8.
- ~30 rows are corrected by hand in `cm.FIX` (each checked against the catalogue). Aliases the memo uses that
  Revones does not: **"Ulthera Prime" = `NST170201 "Ultera Prime 1 line"`** (Revones misspells it and calls a shot
  a "line"; ฿285M service), **"Ulthera SPT" / bare "SPT" = `NS001010101 Ulthera Shot`**, "PP laser" = Pico Plus.

### The margin
Same model as the simulator: package price allocated across components by **paid units × realized price**
(free add-ons weight 0), `CM = price − Σ(units × act_material_cost) − DF − ค่าแนะนำ/Comm − Others%`, DF/com/others
resolved per service exactly as `apply_fees` does.

### Result (2026-09-16 run)
174 rows · ฿7.5M of ticket value. 105 rows (฿5.1M) have a trustworthy cost → **weighted CM 48.2%**.
47 rows sit on services with **no material cost at all** (`no_consumable`: Pico Plus ×12, Venus, Hair Removal,
Vitamin D3, T-Shot Andropause) so their 67–80% CM is overstated. 12 rows are Set/Program bundles the memo never
itemises (Set ผิวซุปตาร์ / นางเอก / ดารา S-M-L, Angel Perfect Skin ฿490k ×2, Quick Slim, Fast & Slim,
Cardiovascular Risk, Acne Reju, Acne Pico) — these need the component list from Sales.

### Two costing bugs this exposed (both worth fixing in the masters)
1. **`NIJ011701` Botox Hutox 1 unit carries `tx: ฿80` as a ฿-per-UNIT fee.** 50 units → ฿4,000 of ค่ามือ on a
   ฿3,500 package → CM −55%. Same shape as the ฉีดสิว จุดละ TF ฿40 the owner already caught: the Q2 model meant
   it per CASE. `cm.py` flags it (`flatrisk`) and prints the alternative CM (Hutox 50u: −55% → **+57%**).
   C-Glow is the fourth case.
2. **`NS005010201` Botox Xeomin เหมา 100u costs ฿70.12** for a whole 100-unit vial (price ฿19,414) → CM 78%.
   A Xeomin vial cannot cost ฿70 — the BOM's unit basis for that code is wrong. `NIJ011001` has the same figure.

## Fee Master (built ON the previous Finance model)
`fee_audit.py` reads every cost block in the Q2 Peak file (1,495 lines / 172 blocks) and
`build_fee_master.py` turns it into **`fee_master.csv`** — one editable row per machine with
`df_pct, df_flat, others_pct, tf, nurse, commission, pt, agency, ดูแล, rev_share, df_net` plus
`source / scope / confidence / verified`. The owner does NOT trust the old numbers blindly, so:
keep its STRUCTURE (which service carries which fee — hard-won knowledge), surface every value with
its source, and let him edit and tick `verified=Y`.

**Critical rule — attribute a fee by the entity in the label's brackets, not by the sheet.**
"- TF (CS Elite)" belongs to CS Elite; "- DF (Venus)" belongs to Venus. Without this, CoolSculpting
would wrongly inherit Venus's DF — in fact CS Elite has **no DF at all, only TF ฿200 per หนีบ**.
Fee types beyond DF/Others found in the old model: TF, Nurse, Commission, PT, Agency, ทีมปลูกผม,
ค่าดูแล, Rev Share, Therapist. DF% is NOT a flat 12% — it ranges 5%-30% by machine.

`build_margin_data.py` loads fee_master.csv (`load_fee_master` / `apply_fees`) so margin is
`price − inventory − DF − extra fees − Others` per service, and writes the resolved rates
(`fee_df_pct, fee_df_flat, fee_extra_rates/kind, fee_source`) into margin_data.json. Regenerate the
master with `python build_fee_master.py` after re-running fee_audit.py.

## DF on revenue NET of inventory — `df_net` (2026-09-10, owner: "บางกรณีพิเศษต้องหัก Inventory ก่อนคิดค่าแพทย์")
Audit of every DF formula in the Q2 Peak workbook (408 DF lines; strict test = the formula SUBTRACTS an
"- Inventory" row cell, e.g. `=($F$6-$F10-$F11)*$E$12`): **only the Juvgen sheet (14 lines, all "DF (Juvgen)") pays
DF on revenue − inventory**; every other DF line is rate × revenue. Beware look-alikes such as
`=(Z8/SUM(Z8:Z9))*Z5*Y10` — that is a revenue-allocation share (inventory value as weight), not net-of-inventory;
a naive "references the inventory row" test flags 47 lines, the strict subtraction test 14. Audit script output:
scratch `df_net_audit.csv`. Implementation: `fee_master.csv` column **`df_net` (Y/N)** — Y for Juvgen only
(`build_fee_master.DF_NET_MACHINES`); `load_fee_master` → `prof.df_net`; `apply_fees` uses
`df_base = max(price − inv, 0)` when set and writes `fee_df_net` per service (Juvgen 1 จุด: DF 6,544 → 4,230, CM
39.6% → 44.9%). App: `feeBreak` / `cmAtPrice` honour `fee_df_net`; the fee tab has a **DF หัก Inv** checkbox column
(feeLocal `df_net`, exported in `feeCSV`); `feeDefaults()` returns `dfNet` (fee_master row, local edits first) and
every simulator card has a **"หัก Inv ก่อนคิด DF%"** checkbox (`it.dfNet`, snapshot/loadPromo keep it, "↻ ใช้กับ
แพ็กเกจปัจจุบัน" re-applies). `renderSim`: `lineDF = feePct% × max(alloc − linePure, 0) + feeBaht × qty`; A/B/C
sub-line, detail table and PDF print "(15% × (฿alloc − วัสดุ ฿inv))" / "(หัก Inv)". `simParams` keeps break-even /
tornado consistent by moving the −r×mat part into the constant (`Cmat −= r × mat` for dfNet items) — verified
`cmAt(P) === lastSim.cm`. Note: the checkbox applies to the card's whole Doctor Fee % (DF + any pct extras);
only Juvgen has one today, so this is exact.

## COGS scope toggle (2026-09-08, owner: "รายการที่ไม่มี COGS ทำให้ CM สูงผิดปกติ ขอตัวกรอง")
348 services / ฿255M revenue are `data_flag=ok` but cost 0 (`cost_tier=no_consumable` — laser/hair-removal
machines whose BOM lists no consumable — plus 2 `partial` with nothing costed); they show CM ≈80% and pull every
aggregate up. The tab bar carries a segmented toggle **📦 ต้นทุน: รวมทั้งหมด / เฉพาะมี COGS** (`#cogsAll` /
`#cogsOnlyBtn`, state `cogsOnly`, persisted in `localStorage['slc_cogs_only']`, chip `#cogsNote` shows how many
services / ฿ are excluded or included). `hasCogs(s)` = `act_material_cost>0` OR a local BOM override cost;
`inScope(s)` = `!cogsOnly || hasCogs(s)` and is applied in `buildKPIs` (priced set + KPI labels), `aggByRev`
(overview chart/table), `groupMembers` + the drill header note (`exZero`), the services table filter, `renderGroups`
(product cards), and `renderBranch` (cell CM + branch summary). `setCogsOnly()` re-renders all of those and closes
open drill panels. Effect: 798 → 450 services, revenue-weighted CM 51.7% → 47.8% (matches the "excluding
no_consumable" figure the KPI already quoted), Hair Removal / Hair LED / Venus disappear from the ranking.
Simulator, history, fee tab are untouched (a zero-cost service can still be simulated — its card shows ⚠️).

## Price outliers (2026-09-08, owner: "น่าจะมี outlier — ขอดูได้ และเลือกตัด/ไม่ตัด")
Trigger was ฉีดสิว จุดละ (NS002040604): price 119.75, cost 17.12, CM only 20.72. It was NOT an outlier problem —
3,391 of 3,401 lines are exactly ฿120 — but the drill header omitted `b_extra`: fee_master "Acne Clear Treatment"
(Q2:Treatment, confidence range, verified N) carries **TF ฿40 flat per unit + commission 10%**, and ฿40 on a
฿120-per-spot service is 33% of price (Q2 almost certainly meant TF per visit, not per spot → owner to fix in the
fee tab). Drill header and the services table now show ค่าธรรมเนียมอื่น / "Fee อื่น" with the break-up and source.
`price_stats_by_service()` in build_margin_data.py (per service, Revones JO lines with sess>0): unit price = rev ÷
sess per line; outlier = outside the Tukey fence [Q1−1.5·IQR, Q3+1.5·IQR] **widened to at least
[median×`OUT_LO_MULT`=0.5, median×`OUT_HI_MULT`=2]** (IQR is often 0 because the list price is one number — without
the floor every promo/branch price became an outlier and Pico Plus lost 27% of revenue), plus free lines (rev ≤ 0,
sess > 0). Stored as `price_stats {n_lines, median, p10, p90, min, max, lo, hi, hist[10], hist_lo/hi (P1–P99 or a ±5%
window), n_out, n_free, out_rev, out_sess, rev_ex, sess_ex, price_ex, out_jos[≤8: jo, date, branch, rev, sess, unit,
kind high/low/free]}`; ~0.9 MB. 681 services / ฿48M (1.6% of revenue) have outlier lines (Pico Plus ฿16,128 for
1 session = a package allocated to one line; Ulthera shot ฿3.13).
App: tab-bar toggle **🎯 Outlier: รวม / ตัดออก** (`outlierEx`, localStorage `slc_outlier_ex`) + per-service
override in the drill (`outlierLocal` {sid:'ex'|'in'}, `slc_outlier_local`, buttons ตามสวิตช์รวม / ตัดออก / รวม).
`applyOutlierMode()` keeps each record's originals in `s._o` and, in 'ex' mode, swaps `price/revenue/sessions` for
`price_ex/rev_ex/sess_ex` and re-derives `b_df/b_extra/b_others/b_cm/b_cm_pct` with `feeBreak(s,p)` (JS twin of
`apply_fees`), so every existing render (KPI, overview, groups, services, branch, drill) works unchanged;
`rerenderAll(keepDrills)` is shared with the COGS toggle. `outlierHTML(s)` in the drill: histogram (median bin in
teal), stats line, "ถ้าตัดออก: price → price_ex, revenue →, CM% →", and the outlier JO table with type badges
(สูงผิดปกติ ×9.2 / ต่ำผิดปกติ 40% / แจกฟรี), JO rows expandable when the JO is in `jo_lines`. Toggling a single
service re-renders its `.svcdrill` block in place and refreshes KPIs/overview/branch (+ the active tab).

## Year filter (2026-09-08, owner: "ต้นทุนปี 25 กับ 26 ต่างกัน — ขอ filter 25+26 / 25 / 26")
Inputs: Revones revenue covers 2025-01 → 2026 YTD; JO_Inventory cost existed only as the 2026 file (which also
carries 11 stray lines dated 28–31 Dec 2025). `jo_io.py` is now the single JO loader: `read_jo(src, usecols)` takes
a path, a LIST of paths (main() globs **every** `*JO_Inventory_Detail*.xlsx` in the folder and concatenates them —
so a "…JO ปี 2025.xlsx" dropped beside the 2026 file is picked up automatically; never keep two versions of the
same year, they would double count) or a DataFrame, caches each workbook once (the 5 former `pd.read_excel` calls in
cost_engine / build_margin_data / bom_gap now go through it) and adds a `year` column. `jo_years()` lists years with
≥ `MIN_YEAR_LINES`=2,000 lines (so the stray Dec-2025 lines are not a "2025 cost"). main(): `cost_by_year` = the cost
engine run once per cost year on that year's JO lines (one JO file → that year's cost = the all-years cost);
`by_year` = revenue/sessions/n_jo/price + `price_stats_by_service` per revenue year. Each service carries
`years {Y: {revenue, sessions, n_jo, price, act_material_cost|null, avg_material_cost|null, price_stats}}`;
payload has `years {revenue:[…], cost:[…]}`. Adds ≈2.2 MB (standalone ≈13 MB).
App: tab-bar toggle **📅 ปี: รวม 25+26 / 2025 / 2026** (`yearMode`, localStorage `slc_year`, hidden when only one
revenue year). `applyModes()` (replaces `applyOutlierMode`, which is now an alias) restores every record from its
`_o` snapshot (`B_KEYS`), applies the year — swaps revenue/sessions/n_jo/price/price_stats, swaps cost only when
that year is in `DATA.years.cost` (else `cost_year_src='all'` and the drill/chip say "ต้นทุนใช้ JO 2026 (ไม่มีไฟล์ JO
ปี 2025)"), re-derives b_* with `feeBreak`; a service with no revenue that year gets revenue 0 / price null / b_*
null so it drops out of every aggregate — then applies the outlier rule on that year's `price_stats`. KPI labels,
drill header (📅 tag + "ต้นทุนรายปี: 2025 ฿— · 2026 ฿3,815.52"), simulator meta and the branch legend (heatmap is
still all-years — flagged in red) reflect the year. Top-JO list in the drill is the all-years top-12 filtered by
the year prefix. Findings: 2025 revenue ฿1.87B / CM 51.7%, 2026 YTD ฿1.19B / CM 50.4% — the gap is price/mix,
because both years still use the 2026 JO cost until a 2025 JO_Inventory file is added.

## Customer volume & visit density — tab 👥 ลูกค้า & Density (2026-09-08, owner: "ใช้บริการไหนเยอะ heatmap by branch + วันไหนลูกค้าเข้าเยอะ เพื่อ track โปร")
`traffic.py` reads the Revones parquet directly (Joborderno, Branch, Date, CustomerID, ServiceID, ServedSessionConvert,
Status): lines with Status≠Void and ServedSessionConvert>0, de-duplicated per JO×ServiceID (Revones repeats a
service per accounting line). **Visit = 1 JO** (one customer, one branch, one date), **customer = CustomerID**,
**new = first JO in the export** (data starts 2025-01 so Jan-2025 is "first seen"). No revenue rule — free / course
sessions count as traffic. Output `DATA.traffic` (~0.7 MB, 17 s): `dates[]` (full calendar 2025-01-01→last),
`branches[]`, `machines[]` (top-60 by JO + อื่นๆ), `groups[]`; int matrices `[date][col]`: `by_branch {jo, cust,
new, sess}`, `by_machine {jo, cust}`, `by_group {jo, cust}`; `monthly [[YYYY-MM, jo, cust, new]]`; `svc_top`
(top-80 services by JO: jo, cust, sess, by_branch{b:[jo,cust]}); `totals`. Services carry `n_visits` / `n_cust`.
Totals: 223,076 visits · 52,449 customers · 42 branches · 609 days · ≈366 visits/day · 4.25 visits/customer.
App (`initTraffic/renderTraffic/renderDensity/renderDayPanel/runPromoAnalysis`): KPI tiles + monthly bars
(visits, customers, new); top-40 services table (JO, customers, visits/customer, units, revenue, CM% — click →
`svcDrillHTML` in `#trSvcDrill`); heatmap service × branch (colour = share within the row, header click = one
branch, metric seg JO/ลูกค้า). **Density**: month select + dimension (ทั้งบริษัท / สาขา / เครื่อง top-60 / หมวด)
+ metric (ครั้ง / ลูกค้า / ลูกค้าใหม่ — new only for all/branch, others fall back to ครั้ง with a note); Monday-first
calendar with count and % vs month average, KPI (total, avg/day vs previous month, busiest/quietest day), weekday
averages; click a day → `renderDayPanel` (machines and branches that day vs the same weekday over the previous 4
weeks). **Promo analyzer**: from/to (or a saved promo — history entries now have `from`/`to` date fields in the
detail panel + "📆 ดู density ช่วงนี้"); baseline = same weekday in the 4 weeks before `from`; table of visits /
customers / new: total, avg/day, baseline/day, uplift %, extra; plus the machines that gained most vs expectation
(all-company / group dimension). Calendar outlines the promo days. Example: 2026-05-01→15 all-company +7.0% visits.

## CM level sanity (owner: company CM runs 30–45%)
Headline KPI is **revenue-weighted CM%** (≈53%), not the median (73%, inflated by many small no_consumable
services). The Q2 file itself, same formula, gives 46–48% over 363 blocks. Remaining gap: no_consumable
machine services costed 0 (≈฿255M at 75–80%; excluding them → 49%), partial coverage (≈฿830M), JO actual <
Q2 constants. Service-level CM (price − material − DF/fees − Others 10%) is before nurse/therapist wages,
branch costs, marketing → naturally above P&L CM; calibrate `others_pct` in fee_master.csv to close it.

## Finance proposed price + competitor market prices + negotiation mail (2026-09-21)
Owner: *"ราคาที่ Finance เสนอโดยคำนวณที่จุด Margin 40% ให้แก้ไขได้ด้วย เช่นต้องขาย 800 ถึงจะได้ 40% แต่ฉันอาจมองโลกในแง่ร้าย
กดเพิ่มเป็น 900 … research และโชว์ให้หน่อยว่าคู่แข่งขายเท่าไร (บางทีเราก็ต้องถล่มคู่แข่งเพื่อเอาลูกค้า)"* and *"ถ้ามีการ
negotiate ราคา ส่งเมลหาทีม Head of Sales … ภาษาไทย ทางการ สุภาพ ภาษาธรรมชาติ"*.

### 💡 ราคาที่ Finance เสนอ — `#finBox`, `renderFinPrice()` (called from renderSim right after renderBreakEven)
Three tiles: **ราคาที่ฝ่ายขายเสนอ** (= the package price, with its CM) · **ราคาขั้นต่ำที่ได้ CM เป้า** (exact,
`minPriceFor(target)` — the numeric, fee-cap-safe solver) · **ราคาที่ Finance เสนอ** = that figure rounded UP by
`niceUp()` (step ฿10 < 1k · ฿100 < 10k · ฿500 < 50k · ฿1,000 above) in an **editable input**. The target is the
existing break-even `#beTarget` (default 40), so there is one target in the app, not two.
- **`FIN = {price, manual}`**: typing a number sets `manual` — from then on the Finance price is HIS decision and
  does not move when the package or sales price changes; "↺ กลับไปใช้ราคาที่คำนวณ" drops back to auto. Reset on
  ➕ โปรใหม่; saved in snapshots as `finPrice` / `finManual` and restored by `loadPromo`.
- "ใช้ราคา Finance เป็นราคาแพ็กเกจ" pushes it into `#pkgPrice`.
- Unreachable target (fees + Others above 1 − target, typical with TikTok) → the tile says **ไปไม่ถึง** and why;
  no Finance price, no negotiate button.

### 🏷 Competitor prices — `market_prices.csv` → `build_market.py` → `public/market_prices.json`
- **The research (2026-09)**: 217 prices / 28 treatment keys from clinic price pages (V Square, DSK, Apex, Ren,
  Atita, Talisa, Doctor Tony, Vincent, Patcha, Privato, Mega, KKC, Metro, Amarante, Aura, Gangnam…) and GoWabi
  deal listings. Every row: `key, clinic, item (as published), price_thb, qty, unit, per_unit_thb, promo, url,
  seen, apply`. **Most are PROMO prices** — the market's asking price, not its average realised price.
- **HDmall rows were excluded on purpose (28 rows).** HDmall blocks automated access; one research agent got
  round the block through the user's own browser. Data gathered by working around a site's block is not used
  in this app. The owner's own clinic (a comparison-site row for SLC) is excluded too.
- `build_market.py` keeps rows whose unit ≠ the key's canonical unit (or that the researchers flagged, e.g. a
  ฿3,200 "CoolSculpting") **visible but out of the statistics**; computes n / min / P25 / median / P75 / max per
  key. `build_standalone.py` inlines it as `window.MARKET_DATA`; the served app fetches `market_prices.json`.
  **RUN.bat now runs `build_market.py`** before the bundle — edit the CSV (apply=N to drop a row) then RUN.bat.
- **Mapping** (`MKT_RULES` + `mktOf(s)`, JS): name/machine regex → key, plus `mult` = market units in ONE SLC sale
  unit (Allergan 100U 1 ขวด → 100 units; Sculptra "2 ขวด" → 2; Dysport priced per unit → 1). **Unit guard**: if
  SLC's own realised price is < 0.25× or > 4× the mapped market median, the line is flagged "หน่วยไม่ตรง" and left
  out (Venus: SLC sells a 15-minute block, the market sells a session).
- **Package market value** (`pkgMarket()`) = Σ every unit the customer RECEIVES (incl. แถม — a competitor would
  charge for all of them) × mult × market min / P25 / median / P75 / max, with coverage = share of the package
  price that has a comparable. Drawn as a band (IQR shaded, median tick) with pins for the Sales and the
  Finance price, a one-line reading ("ราคาฝ่ายขาย −36% จากค่ากลาง… กลยุทธ์ตัดราคา"), and a **ดูแหล่งที่มา**
  table per service: clinic, item as published, price, per unit, month seen, **ที่มา ↗ link**.
- Sanity check against SLC's own realised prices: Ultera Prime 0.81× market median, Ulthera 0.74×, Profhilo
  0.81×, Thermage FLX 900 0.80×, Oligio X 0.87×, Allergan 100U 1.05×, Xeomin 1.39×, Mounjaro 5 mg 1.16× — SLC
  generally sells BELOW the published market median.

### 🤝 Negotiation mail — `mailNego()` → `MAIL.sales`
To **kwan.kt@slc-group.com, koi.tt@slc-group.com** (the owner listed koi.tt twice — de-duplicated; add a third
address in `MAIL.sales.to` if someone was meant), CC **louis.ns@slc-group.com, oak.ss@slc-group.com, cream.pk@slc-group.com**
(น้อง Cream added 2026-09-22 as the coordinator — every Sales mail, single and bulk, uses `MAIL.sales.cc`).
**คุณ Burger (Thanaphat Yaomaneerat), burger.ty@slc-group.com, is on To** (added 2026-09-22) — he keys the sales codes
once Finance says a promo passes. `KEYER` holds his name/mail. Both Sales mails greet "เรียน ทีม Head of Sales และคุณ Burger…"
and end with a block addressed to him: the bulk mail lists every promo he may key now (**CM target met, OR status set to
"อนุมัติ" by the owner**) — "รายการที่ผ่านมี N รายการ สามารถคีย์รหัสขายได้เลยครับ" + id · name · price — or says there is
nothing to key yet; the single-promo mail says "ผ่านแล้วที่ราคา ฿P คีย์รหัสขายได้เลย" or "ยังไม่ผ่าน รอทีมขายยืนยันราคา".
Promos that only got a counter-price (ปรับราคา) are NOT on his list — Sales must accept the new price first. The button
appears only when a Finance price exists and differs from the sales price. It saves the promo first (so it has a
PRM id), writes `rec.nego = {to, finPrice, salesPrice, at}` into the history record, opens the mailto, copies a
Thai HTML version (price/CM table with the CM-band colours + market line) to the clipboard, and offers the same
🚀 `.ps1` Outlook `.Send()` script as the bulk mail (To/CC joined with `;` for Outlook).
**Wording is chosen by whether the SALES price already meets the target**, not by which price is higher — four
cases (below target & Finance higher / at target & Finance higher / below target & Finance lower / at target &
Finance lower). The first version keyed on `F > P` alone and told Sales their 68%-CM price was "below target".
Thai, formal, natural; "ครับ"; no personal signature — footer credits the **Finance and Demand Planning Bot**.

## 📈 Price curve — where TOTAL contribution peaks (2026-09-21, owner: "ทำเป็น Parabola curve ในราคา ว่าราคาใกล้จุดสูงสุดได้ %Cont margin เท่าไร")
CM % alone rises with price forever, so it has no peak. The peak exists for TOTAL contribution per month: a higher
price earns more per case but sells fewer cases. `renderCurve()` (card `#curveBox`, right under the Finance-price card,
re-rendered from renderSim / #beTarget / #finPrice / window resize):
- cases(P) = C0 × max(0, 1 + e × (P/P0 − 1)); **P0 = normalPrice()** (every unit at the realised price), **C0** = the
  campaign planner's cases/month (CP.base, else campBase = 3-month average JOs of the main service, else 100) —
  editable (`CV.c0`); **e** = price elasticity, default **−1.5**, presets −0.8 / −1.5 / −2.5 (`CV.e`).
- total(P) = cases(P) × cmAt(P, simParams()) — the same exact per-case CM as break-even (DF, Others, TikTok incl. the
  ฿199 CGF cap), so the curve is a parabola, piecewise where a cap bites.
- 240-point grid → ★ peak price + its CM % / cases / ฿ per month; the **≥95 %-of-peak band** (shaded) with its CM %
  range; the sales price and the Finance price as dashed markers with their gap to the peak. Hover = crosshair +
  tooltip (price, CM/case, CM %, cases, total). Drawn at the container's real pixel width (text never scales).
- A Finance price beyond the zero-demand price P0·(1 − 1/e) is left off-chart with a note (TikTok promos often need
  ฿100k+ to reach 40 %). Warns in red when even the peak is below the CM target ("fix cost/fees, not price").
- The elasticity is an ASSUMPTION the owner sets — nothing in the data identifies it yet (open question: estimate it
  from past promo periods with the density analyser's uplift figures).

## 🤝 One negotiation mail for many promos → Head of Sales (2026-09-21, owner: "ทีม sale ทำโปรกะให้บริษัทล้มละลาย ถ้าไล่
ส่งทีละโปรต้อง 20 mail+ … ราคาเดิม xxx Finance เสนอ xxx เนื่องจาก … ส่วนใหญ่แพงเพราะ TikTok เขียนสั้น ๆ ง่าย ๆ แต่สุภาพ")
History tab → tick promos → **🤝 เสนอราคาใหม่ Head of Sales (N)** in the bulk bar → `mailNegoBulk()`:
To `MAIL.sales.to`, CC `MAIL.sales.cc`, Thai, short: one headline ("N รายการต่ำกว่าเป้า ส่วนใหญ่เพราะค่าธรรมเนียม TikTok
~X% ของราคา" when TikTok is the main reason for at least half), then one 2-line entry per promo — below-target first —
"ราคาเดิม → Finance เสนอ (CM a% → b%) · เหตุผล", passing promos "ใช้ราคาเดิมได้". HTML table version (CM band colours,
Thai text forced to wrap: `white-space:normal;overflow-wrap:anywhere` because the app's `table td` is nowrap), clipboard
copy, mailto, and the 🚀 `.ps1` Outlook `.Send()` script. Each below-target promo gets `nego = {…, bulk:true}`.
**`promoReprice(p)`** re-prices a saved promo from its snapshot without reopening it:
CM(X) = X − material − (DF/price)·X − Others%·X − TikTok(X) + residual; TikTok(X) is recomputed by `ttFeeRows(p.tt, X)`
from the rates SAVED with the promo (caps included); residual makes CM(P) equal the saved CM exactly; DF (flat part too)
scales with price → errs towards a HIGHER Finance price. finManual prices are used as typed. Finance price =
niceUp(solveP(CM − target·X)). Reason = the largest driver: TikTok share (≥15 %, with "ถ้าขายที่คลินิกราคาเดิม CM y%"),
else material share, else DF share; unreachable target → "ต้องปรับส่วนผสมของโปร"; a Finance price > 2× the sales price
adds "ราคาที่ต้องใช้สูงเกินจริง แนะนำเปลี่ยนช่องทางขายหรือลดของในโปรแทน". Example: Volnewmer 800 shot TikTok ฿42,990
CM 29% → 40% needs ฿154,000 (TikTok 31% + DF 15% + Others 10% leave 44% of the price); at the clinic the same price is CM 60%.

### Raise cap → reject instead of counter-offer (2026-09-21, owner: "อันไหนที่ขึ้นราคามากกว่า 20%-30% น่าเกลียดไป ปัดลงไม่ผ่านไปเลย ให้เหตุผลว่าไม่คุ้ม")
`RAISE.cap` (default **25 %**, the middle of his 20–30 %; `setRaiseCap`, `localStorage['slc_raise_cap']`, editable in
the history bulk bar "ขึ้นราคาได้ไม่เกิน __%" and in the Finance-price card). `promoReprice` returns `up` (F/P − 1)
and **`reject` = below target AND (target unreachable OR up > cap)**. Three outcomes per promo, in this order in the mail:
**❌ ไม่ผ่าน** (no new price offered — "ต้องขึ้นราคา +N% (เป็น ฿F) ถึงจะคุ้ม ซึ่งแพงเกินไป ไม่คุ้มที่จะทำโปรนี้" + สาเหตุ),
**ปรับราคา** (Finance price within the cap), **ผ่าน** (keep the price). Subject/headline count all three ("ไม่ผ่าน 2 ·
ปรับราคา 0 · ผ่าน 1"); the closing line asks Sales to rework rejected promos (fewer freebies, another channel, a
higher-margin service). On send, rejected promos get `status = 'ไม่อนุมัติ'` and `reject = {at, needPct, finPrice, cap}`;
adjusted ones keep `nego`. The single-promo negotiation mail uses the same rule (verdict "ไม่คุ้มที่จะทำ" instead of a
counter-price) and the Finance card shows "❌ โปรนี้ไม่ผ่าน: ต้องขึ้นราคา +N% (เกิน 25%)". Replaces the earlier ">2× →
แนะนำเปลี่ยนช่องทาง" note. Tested: Filler ฿11,000 → +18% = ปรับราคา ฿13,000; Volnewmer TikTok +258% and Sculptra
TikTok +781% = ไม่ผ่าน.

### Peak-CM floor → reject (2026-09-21, owner: "อันไหนที่จุดสูงสุดในกราฟพาราโบล่ามันไม่เลย 30% ปัดตกลงเลย เสียเวลาทำราคา
เพราะนี่แค่ Cont Margin ยังไม่เจอ OPEX … ต่ำกว่า 40 ก็ไม่ค่อยสบายใจ")
`curvePeak(cmFn, P0, Pref, e)` = the price that maximises cases × CM on the same demand line as the price curve (400-pt
grid; C0 cancels out, so it needs only P0 and the elasticity) → `{x, cmp}` (`cmp:null` = no price makes money).
**`PEAK.floor` = 30 %** (`setPeakFloor`, `localStorage['slc_peak_floor']`; editable in the curve banner and the history
bulk bar). A promo that is **below target at its own price AND whose peak CM < floor** is rejected — no price can
rescue it. Precedence of reasons: peak floor first, then the raise cap. Where it shows:
- Curve card banner: ❌ ปัดตก (peak < 30 %, "ยังไม่รวม OPEX ไม่คุ้มเสียเวลาทำราคา") · ⚠ เฝ้าระวัง (30 % ≤ peak < target 40 %)
  · ✓ (peak ≥ target).
- Finance card: "❌ โปรนี้ไม่ผ่าน: ราคาที่ดีที่สุดตามเส้นโค้งราคา (฿x) ยังได้ CM แค่ y%".
- `promoReprice` → `peak`, `peakLow`, `rejWhy`; P0 for a saved promo = Σ saved item price × qty (+ product sell × qty).
  The bulk mail's ไม่ผ่าน rows print `rejWhy` ("ราคาที่ดีที่สุด (฿x) ยังได้ CM แค่ y% ต่ำกว่า 30% และยังไม่รวม OPEX"), the
  column reads "จุดดีสุด CM y%", the headline explains both rules; `reject` stores `peakCmp`, `floor`, `why`.
- Single negotiation mail: a peak-floor verdict ahead of the raise-cap verdict.
- Uses the curve's elasticity `CV.e`, now remembered in `localStorage['slc_curve_e']` so the mails and the card agree.
Tested: Volnewmer TikTok peak CM 24.8 % → ปัดตก; Sculptra TikTok peak 12 % → ปัดตก; Filler ฿11,000 → ปรับราคา ฿13,000.
Gotcha fixed on the way: inside `copyRich(...).then(ok=>…)` the name `ok` shadowed the passing-promo array
(the modal printed "ผ่าน undefined") — use `R.filter(x=>x.r.pass)` there.

### Finance price = the curve's peak, charm-rounded (2026-09-21, owner: "ราคาที่ Finance Setting ใช้เป็นราคาบนจุดสูงสุดของ
Model Parabola เลย ปัดเลขให้สวย ๆ เช่น 1990")
- **Finance card** (`renderFinPrice`): auto price = `charmPrice(curvePeak(x=>cmAt(x,q), normalPrice(), P, CV.e).x)`; the
  "ราคาขั้นต่ำที่ได้ CM 40%" tile stays as a reference only. Falls back to niceUp(min price at target) only when the curve
  has no peak. Typing a price still makes it manual (FIN.manual).
- **Bulk mail** (`promoReprice`): F = charmPrice(peak) (a promo's own typed finPrice still wins). The raise-cap rule now
  reads "the BEST price needs +N% > cap" (`capHit = !pass && up > cap`); the old "target unreachable" branch is gone
  because the offer no longer depends on the target. Footer: "ราคาเสนอ = ราคาที่ทำกำไรรวมได้มากที่สุดตามเส้นโค้งราคา
  (ความไวต่อราคา e) ปัดเป็นราคาสวย".
- **`charmPrice(v)`** = NEAREST "…90": step 100 below ฿10,000, 1,000 below ฿100,000, 5,000 above;
  `round((v+10)/step)·step − 10` (1,951 → 1,990 · 2,449 → 2,490 · 34,451 → 33,990 · 152,000 → 149,990). Nearest, not up:
  the curve is flat at the top, a few % either way costs almost nothing.
- Consequence to remember: the peak can sit ABOVE the realised price (Filler 1 ปี: realised ฿12,918, peak ≈ ฿13,700 at
  e = −1.5) — a promo sold at ฿11,000 now needs +27 % to reach the best price, so the 25 % cap rejects it, where the
  old min-price-at-40 % rule offered ฿13,000 (+18 %).
- **The maths** (for explaining it): x = package price; y = total CM per month = cases(x) × CM per case(x);
  cases(x) = C0·(1 + e·(x/P0 − 1)) (linear demand, zero at P0·(1 − 1/e)); CM per case(x) = a·x − b (a = 1 − DF% − com% −
  Others% − TikTok%, b = material + flat fees). Linear × linear = quadratic → a downward parabola; its top is the
  MIDPOINT between the break-even price b/a and the zero-demand price. Volnewmer TikTok example: zero-demand
  ฿53,579, break-even ≈ ฿15,300 → peak ≈ ฿34,450. A TikTok fee cap (CGF ฿199) makes it piecewise, which is why it is
  solved on a grid rather than by the formula.

## Full-width layout + fullscreen (2026-09-21, owner: "ขยายจอใหญ่ เต็มจอให้หน่อย")
The app used to sit in `.wrap{max-width:1280px}` — on his wide monitor that meant two empty gutters, and it is
partly why the history table's action column fell off the right edge. Now:
- **Full width is the default**: `.wrap{max-width:none; padding:0 clamp(16px,2.2vw,40px)}`.
- Header top-right, two buttons (`.viewctl`, `initViewCtl()`):
  **⇔ กว้างมาตรฐาน / ⇔ เต็มความกว้าง** toggles `body.narrow` (back to 1280px), remembered in
  `localStorage['slc_layout_narrow']`; **⛶ เต็มจอ / ⤡ ออกจากเต็มจอ** uses the browser Fullscreen API (hides the
  browser chrome; Esc leaves; hidden on browsers without the API, toast suggests F11 if refused).
- The modal box grew from 1040px to `min(1400px, 96vw)` (mail preview, ที่มา panels).

**Two things that broke only because the page got wider — check these whenever width changes:**
1. **SVG charts drawn on a fixed viewBox scale their TEXT with the container.** The overview ranking chart was
   `viewBox="0 0 880 …"` at `width:100%`; at 1920px it stretched 2.1× and every 12px label rendered ~25px. It is
   now drawn at the container's real pixel width (`#rankChart.clientWidth`, min 640) so text stays true size
   (verified: viewBox width = rendered width, scale 1.00), and a debounced `resize` listener redraws it when
   the width toggle / window / fullscreen changes. The tornado chart is small and explanatory, so it is simply
   capped (`max-width: W×1.35`). The donut already had a max-width.
2. **A CSS `display:` rule beats the `hidden` attribute.** `.ttchip{display:inline-flex}` made the hidden TikTok
   chip render as an empty lavender pill beside Others %. Global fix: `[hidden]{display:none!important}` — any
   future component that sets `display` on a class is now safe to hide with the attribute.

## Company per promo — 🏢 SLC / Lumie (2026-09-23, owner: "ในหน้าจำลองโปรโมชั่น มี Filter ตัวนึงให้กรอกว่าเป็นของบริษัทไร ทำเป็น Drop down ตอนนี้เอา [SLC,Lumie] ไปก่อน · หน้าประวัติโปรขอ Filter ด้วย · ส่งเมล/Export PDF พร้อมบอก Company")
- **One list, one place to extend:** `COMPANIES=['SLC','Lumie']` in index.html. Adding a company = add it there;
  the simulator dropdown, the history filter and the per-row select all build from it.
- **Simulator:** `<select id="promoCo">` sits right after `#promoName` in the result-card toolbar (owner: "วาง Filter
  ไว้เหนือตารางหลังจากชื่อโปร"). `simCo()` reads it, `setSimCo(c)` writes it and remembers the last choice in
  `localStorage['slc_promo_co']`; ➕ โปรใหม่ keeps the current company (a run of Lumie promos stays Lumie).
  `initPromoCo()` builds the options (idempotent; called from `initHist`).
- **Snapshot:** `snapshotPromo()` stores `company`; the save signature `sig` includes it, so changing only the
  company and saving bumps the version. `loadPromo` restores it with `setSimCo(coOf(p))`.
- **Old promos:** a snapshot saved before this field has no `company` → `normPromo()` infers it: "Lumie" in the name
  → `Lumie`, else `SLC` (PRM-2609-001 "โปร Lumie ขายทุกสาขา Hutox…" became Lumie by itself). `coOf(p)` is the safe
  reader everywhere (unknown/missing → SLC). Wrong guesses are fixed in the history table (below).
- **History tab:** `<select id="histCo">` next to the search box — "🏢 ทุกบริษัท (N)" / "🏢 SLC (n)" / "🏢 Lumie (n)",
  remembered in `localStorage['slc_hist_co']` (`HCO`, `syncHistCoUI`). It combines with the text search and the
  date filter; "แสดง X จาก Y โปร" now also shows when only the company filter is on. New sortable column **บริษัท**
  (`hsVal` key `co`) right after ชื่อโปร is an inline `<select data-co>` — changing it saves at once, clears `sig`,
  and syncs the simulator when that promo is open. The text search also matches the company name. Table now has
  14 columns (colspans updated, broken-row fallback has an extra "—" cell). Detail panel shows a 🏢 tag; CSV export
  gained a `company` column. "Select all" / bulk actions act on what the filter shows, as before.
- **Mail:** single boss/secretary — subject `[Finance] [Lumie] …`, plain body line `Company: Lumie`, rich HTML header
  "**Lumie** · promo name · ref." and "Company: **Lumie**" in the intro. Bulk boss mail — each line `PRM-… [Lumie] —`,
  HTML table shows the company under the ref. Negotiation mail (single) — subject `[Finance] [Lumie] ขอหารือราคา…`,
  body "(รหัส PRM-… · บริษัท Lumie)"; bulk negotiation — "(PRM-… · Lumie)" per line and under the ref in the table.
- **PDF:** the sheet sub-header starts "บริษัท **Lumie** · promo name (PRM-…)"; file name
  `PRM-YYMM-NNN_<company>_<promo name>_<date>.pdf` (auto-PDF on send uses the same name).
- Verified in Chromium (2026-09-23): save as Lumie → history filter Lumie shows it plus the inferred old Lumie promo,
  SLC filter shows the rest, mail subject/body/PDF name carry the company, no page errors.

## Lumie catalogue + 157 packages in the app (2026-09-23, owner: "เอารายการ package ทั้งหมดในไฟล์ 2 ไฟล์นี้ใส่ในโปรแกรม แยกตามประเภทที่เคยแยก")
Two Lumie workbooks (kept in `data/lumie/`): **`Lumie Service Package 10 Jun  P_L3.xlsx`** — Lumie's own P&L per package
(one free-form block per sheet: Titanium / Potenza / Ulthera Prime / MPT / Volnewmer / Filler / Botox / Sculptra / RADIESSE /
HArmonyCa / PROPHILO / Rejunran / PN / Meso / GLP-1 / 8.8 / Grand Opening XS-S-M-L) plus sheet **`TX`** = Lumie's service master
(87 `NPLH…` codes: price, DF %, therapist ค่ามือ tiers) — and **`Tiktok Lumie 2.xlsx`** — TikTok vouchers sold through Interlab
(ITL keeps 3 % + packaging; sheets 1–9 + M-Young / Push Blink / Mounjaro / Volnewmer / SO5, summary sheet " TikTok", Fee Matrix).
**Lumie's codes exist nowhere in SLC data** (not in Revones, BOM or JO), so this is a separate catalogue, not a mapping.

### Owner's decisions (asked 2026-09-23)
1. **Cost/unit = SLC JO price for the same material** (`slc_ref`), Lumie's own figure only where SLC has nothing, `cost_override`
   for hand-set values. 35 services on JO, 11 on the Lumie file (Yvoire 2,000 · Juvederm Volift/Ultra · V-Fat 321 · Potenza 2,600 ·
   Immune Booster · Emyoung · Fusion Glow · Aqualyx), 52 overrides (Titanium / hair-removal / Claire = 0, Skin Bright 1,941).
2. **Types both ways**: app group/subgroup by Lumie code prefix (IJ ยาฉีด · ST/RJ/CB/HR เครื่องมือพลังงาน · TM ทรีตเมนต์ · WN Wellness)
   AND every package carries `cat` = the sheet it came from (Botox, Filler, Grand Opening S, 8.8 Campaign, TikTok …).
3. **Packages become promos in the history** (ids `LUM-001…157`, company Lumie, status ร่าง) — openable in the simulator, mailable, PDF.
4. **TikTok promos include Interlab**: TT_DEF worst-case rows + `itl` "Interlab margin (ITL) 3 %", shipping ฿10, Others 5 % (as the file).

### Files
- `lumie_seed.py` — ONE-OFF transcription of the two workbooks → `lumie_catalog.csv` + `lumie_packages.csv` (`--force` to overwrite;
  the P&L blocks are free-form, so the package list is hand-transcribed with the sheet reference in `source`). After the seed the
  **CSVs are the masters** — edit them, not the seed.
- **`lumie_catalog.csv`** (98 rows): `code, name, group, subgroup, machine, unit, price, df_pct, df_flat, nurse (฿/case),
  therapist_tiers ("maxqty:fee;…;inf:fee" per case or "s:fee" per session), slc_ref (S:<service id> | P:<JO product code>, optional
  " xN" / " /N"), file_cost, cost_override, cost_note, provisional, source`. 11 **provisional** codes (`LUM-MJ-PEN-2.5`, `LUM-WG-SHOT-1`,
  `LUM-EMYOUNG`, `LUM-FUSION-GLOW`, `LUM-AQUALYX`, `LUM-THERAFILL`, `LUM-IV-FATBURN` …) for things Lumie sells but the TX master
  does not list — replace the code column when Lumie issues real ones (promos reference the code).
- **`lumie_packages.csv`** (157 rows): `pkg_id, cat, name, price, components "code*qty[+free] | …", channel clinic|tiktok, othp, note,
  source, apply`. `+free` = แถม units (cost yes, revenue weight no — same as the simulator).
- **`build_lumie.py`** → `public/lumie.json` `{services[], promos[], tt_rows, cats}`; RUN.bat runs it after build_market.py;
  `build_standalone.py` inlines it as `window.LUMIE_DATA`. `pure_cm()` mirrors `renderSim()` exactly (allocation by paid units ×
  list price, DF % on allocation, flat ฿ × qty, Others % × price, TikTok rows with caps) — verified in Chromium: LUM-092 Python
  9,325.74 vs simulator 9,325.738; TikTok LUM-139 280.45 vs 280.446. Therapist tiers are converted to ฿/unit = tier(qty) ÷ qty so
  the card's Therapist ฿/หน่วย field carries them; nurse likewise (IV ฿200/case, Quick Blink ฿150).

### App
- `mergeLumie()` (right after the data load, before any render) pushes `LUMIE.services` into `SVC` with `company:'Lumie'`,
  `revenue 0` (so no SLC aggregate moves), `price` = Lumie list price, `act/avg/std_material_cost` = resolved cost, `fee_df_pct`
  from TX, `fee_extra_rates {nurse}` for IV, `bom_detail` one line `cond:'lumie'`, `lumie {unit, slc_ref, cost_src, cost_src_note,
  slc_cost, file_cost, cost_note, tx_tiers, nurse_case, provisional, source}`. **`applyModes()` skips non-SLC records** — they have
  no `years`, and the year filter used to null the price of anything without that year's revenue.
- Simulator pool is now a FUNCTION: the 🏢 dropdown's company comes first (weight +1e12), the other company's services stay
  searchable with a "🏢 SLC/Lumie" tag in the meta line. Cards show a **🏢 Lumie** tag; "ที่มา" → `lumieProvHTML(s)` (cost used,
  where it came from, Lumie's own figure and the % gap, DF/ค่ามือ note, how to change it) instead of the JO drill.
- New **ประเภท** input (`#promoCat`, datalist of existing cats) beside the company dropdown; snapshots store `cat`, `sig` includes it.
- History: **ประเภท** filter (`#histCat`, counts per cat within the chosen company, `localStorage['slc_hist_cat']`), sortable
  editable column ประเภท (`data-cat`), detail-panel tags (cat + "📥 จากไฟล์ Lumie"), CSV column `cat`. Table = 15 columns.
- **Import once per browser**: `importLumiePromos(true)` in `initHist` adds every `LUMIE.promos` id not yet in `promoLog` and not in
  `localStorage['slc_lumie_seen']`; every id in the file is then marked seen, so a promo the owner DELETES does not come back.
  New rows added to lumie_packages.csv later show as a **📥 Lumie (N ใหม่)** button in the history toolbar.
- Services tab hides Lumie rows unless the search says "lumie" or the machine filter is a "Lumie …" machine; KPI tile 1 notes
  "+ แคตตาล็อก Lumie 98 บริการ (ในตัวจำลอง)".

### Result + things to confirm with Lumie
157 packages, ticket-weighted CM **48.7 %** at Lumie's list prices (SLC-cost basis). Clinic packages 35–84 %; **TikTok 24 promos mostly
below 30 %** (worst-case fees 41.6 % + ฿10 + ITL 3 %): Hutox 10U ฿999 → 28 %, MPT 150 ฿2,999 → 19 %, Volnewmer 100 ฿3,999 → 19 %,
SO5 ฿1,990 → −1 %, the ฿9 / ฿99 lures → deeply negative (they are traffic bait, 57 + 1 orders). Lumie's own sheet shows higher TikTok
CM because it uses the aggregated 17.12 % base + optional 8.5 % and no ITL / campaign rows.
Open questions recorded in `note` columns: Radiesse JO 6,517 vs Lumie 8,000 · Rejuran 4 syringes master ฿75,900 vs P&L ฿36,900 (P&L
used) · TikTok "Ulthera Prime 150" is costed as MPT in Lumie's file → treated as MPT · Fee Matrix says MPT 100 shots, sheets say 150 ·
sheet 3 "ดินสอดิ…" ฿790 = Wegovy 1 shot? · Set ผิว Skin Glow P&L uses Glow 0 cc / ฿4,900 vs name 3+3 cc / ฿5,999 · PN 1,971 vs 3,942 per
syringe inside the same file · Skin Bright has no cost in the file (Reju Shot + ~฿1,000 tip assumed) · Claire mask cost 0 · hair-removal
therapist "คนละ 15–30 บาท" not applied (no packages).

## Surgery DF 30 % rule + ผ่าตัดไฝ has a BOM now (2026-09-24, owner: "ทุกหัตถการที่เป็นการผ่าตัด เราจะเสียค่า DF 30% … ผ่าตัดไฝ ต้องใช้ความสามารถของแพทย์")
Trigger: `SOS0101002 (MP) ผ่าตัดไฝ 1 จุด (ปกติ)` opened in the simulator with **cost 0 and DF 12 %** — the placeholder default.
Two separate gaps, both fixed:

### 1. DF rule — `SURGERY_DF_PCT = 30` (build_margin_data.py) + `isSurgery()` (index.html)
- Scope the owner chose: **group ศัลยกรรม, excluding subgroup ค่าดมยา / OR / แอดมิท, and ONLY where no master gives a DF**
  (HR / Revones set-up / JO actual / a real Q2 machine row). A real rate always wins — Revones already sets **30 %** on
  most old surgery codes (ตัดหนังหน้าท้อง, Motiva, Subbrow, Endotine…), which is what the rule is modelled on. The new
  `(MP)` codes (SBS0101020, SFN0201001, SOS0101002 …) are NOT in the Revones scrape, so they used to fall to 12 %.
- Pipeline: group/subgroup are now classified **before** the fee loop (`_light` copy through `apply_category_map`, so
  category_map.csv overrides still apply); for a surgical service `surgery_option()` is appended to `fee_df_opts`
  (key `surgery`, `max_ok:false` so it never beats a real source in "highest of all"), and when `resolve_df` fell back
  to the **default** machine profile the DF becomes `surgery_profile()` → `fee_df_pct 30`, `fee_source
  "DF:กฎผ่าตัด 30% (ไม่มี DF จาก HR/Revones/JO)"`, `fee_level "rule"`. A `fee_df_choice.csv pick=other` row still wins.
  Console prints "surgery DF rule: N services". Expected today: **685 surgery services / ฿332M have no master DF**, but
  only those with a cost get a margin, so the visible CM change is small until surgery BOMs exist.
- App (`feeDefaults0`): when `fee_source` is empty/default and nothing resolved, it first honours a real option in
  `fee_df_opts` (highest `amt`, `max_ok`, not the default machine row — this also fixes non-margined services that DID have
  a Revones rate but showed 12 % on the card, e.g. Motiva Joy → 30 % Revones, Botox Allergan 100U → 15 %), then the surgery
  rule (30 %, src "กฎผ่าตัด 30%"), then 12 %. `dfSrc('surgery')` = "กฎผ่าตัด". Verified: SOS0101002 → 30 กฎผ่าตัด ·
  SBS010109 → 30 Revones · OPF0103016 (OR kit) → 12 · Botox → 15.

### 2. ผ่าตัดไฝ cost — searched EVERY workbook under Desktop\Project, nothing has it; built from the JOs instead
Owner: "หัวหน้าฉันเจอต้นทุนผ่าตัดไฝในไฟล์ Manual" — not found anywhere we can reach: BOM workbook (3 BOM sheets + item/package
sheets: only CO2 ไฝ = ไม่มี Consume), Q2 Peak (no surgery blocks), DIM (`1.package_data.xlsx` has the (PR)/(RV) packages
PKHP026020100420 39,000 − 27,000 discount = 12,000 — a PRICE, not a cost; `Dim_Master_audit.xlsx` lists SOS0101001/2/3 under
**no_bom**), UNIT_COST, Master_Package, PL_By_Branch/manual (allocation manuals). If the boss's file turns up, its numbers
go into `bom_overrides.csv` (or a BOM sheet) — nothing else needs to change.
The 2026 JOs of the mole codes are unambiguous once the big mixed ones are set aside: **8 clean JOs / 11 จุด** (JOHP026060639,
070650, 070110, 040071, 070791, 070146 for SOS0101002; 020071, 010083 for SOS010102) draw the same minor-surgery kit —
Straight Micro-Needle Electrode ฿802.50 + Electrosurgical Pencil ฿155 (in 7/8 JOs), 1–2 sutures (Prolene/Ethilon/Vicryl
฿170–330 each), gown, Amoxicillin-Clav, Reparil, Terramycin, Tylenol → **฿1,409 per จุด actual (Σ฿15,499 ÷ 11)**, ≈฿1,940
per JO. The app's `jo_actual_cost` ฿323.68 was revenue-allocated across the OR/ทำแผล/ตัดไหม lines on the same JO and is
meaningless here. `observed` was empty because those JOs carry OPF lines too (nsvc > 1), so bom_gap never saw them.
**`bom_overrides.csv` now carries a 14-line kit (share ≥ 25 %, qty = Σdrawn ÷ 11 จุด, ≈ ฿1,240/จุด at JO-latest prices)
for six codes**: SOS0101002 · SOS010102 · SU013010111 (ปกติ, evidence-based, apply=Y) and SOS0101003 · SOS010103 ·
SU013010112 (ใหญ่ — same kit as a floor, apply=Y with a note to confirm with the OR; its one 2026 JO is mixed with another
surgery). Result after RUN.bat: ผ่าตัดไฝ ปกติ ฿10,038 → material ฿1,240 · DF 30 % ฿3,012 · Others ฿1,004 → **CM ≈ ฿4,783 (47.7 %)**.
ติ่งเนื้อ (SOS0201002 / SOS020102 / SU013010102) and เยื่อบุตาขาว (SOS0101001) have no 2026 JO lines → still no cost.

## Promo groups — 👥 กลุ่มโปร: does the GROUP pass, and who is carrying whom (2026-09-24, owner: "โปรหลายโปรมาก อยากแยกกลุ่มว่าโปรนี้เป็นของกลุ่ม xxx จะได้ดูภาพรวมกลุ่มว่าผ่าน ไม่ผ่าน หรือมีตัวอื่นมาเฉลี่ยเลยไปรอด … ใน tab ประวัติโปรก็ Filter เลือกกลุ่มได้")
A campaign is usually several promos priced together: a loss-leader plus a couple of high-margin packages. Judging each
promo alone (the only view until now) rejects the loss-leader; judging the set answers the real question — *can the
others carry it?*

- **Field**: `grp` (free text) on every snapshot; `<input id="promoGrp" list="promoGrpList">` sits under the ประเภท input
  in the result-card toolbar. `simGrp()/setSimGrp()`; `fillGrpList()` offers every group name already in `promoLog`.
  `sig` includes it (re-saving with only the group changed bumps the version); `loadPromo` restores it; `normPromo`
  forces a string, so old records read as "no group". **➕ โปรใหม่ keeps the group** — like company, a run of promos for
  one campaign is the normal workflow; clearing the box is the way out.
- **Simulator card `#grpBox`** (`renderGrpBox`, called at the end of `renderSim` and on group/name input): hidden until a
  group name is typed. Rows = `grpMembers(g)` (saved promos with the same `grp`, **excluding สถานะ ยกเลิก** and the promo
  currently open, which is represented instead by the LIVE package under "กำลังทำ" — so an unsaved edit is judged with
  its siblings immediately). Per row: price, CM ฿, CM %, pass vs its own saved target, and **ผลต่อกลุ่ม (pt)** =
  `(CM − target × price) ÷ Σprice` — how many points of the group's CM % this promo adds or costs relative to the target,
  so the eye finds the carrier and the drag at once.
- **Group CM % = Σ CM ÷ Σ price** (`grpSummary`) — revenue-weighted with **each promo counted as ONE package sold**, then
  compared with the current CM target (`#beTarget`, the one target in the app). Verdicts: **✓ กลุ่มผ่าน** (every promo
  passes on its own) · **✓ กลุ่มรอด** (some fail alone, but the pool passes — names which promos carry it) · **✗ กลุ่มไม่ผ่าน**
  (short by ฿X; N of M below target). Link "เปิดกลุ่มนี้ในประวัติโปร ↗" sets the history filter and switches tab.
- **History tab**: `<select id="histGrp">` — "👥 ทุกกลุ่ม" / each group with its count / "(ไม่มีกลุ่ม)"; state `HGRP` in
  `localStorage['slc_hist_grp']`; `hgrpPass` in the filter chain after company/category, so it combines with search, date,
  company and cat. While a group is selected, `#histGrpSum` above the table renders the same table (`grpTableHTML`) for
  the filtered rows. New sortable, inline-editable column **กลุ่ม** (`data-grp`, `hsVal` key `grp`; editing saves at once,
  clears `sig`, syncs the simulator when that promo is open). The text search matches the group name; the detail panel
  shows a 👥 tag; `promo_history.csv` gained a `grp` column; table is 16 columns.
- **Why one package per promo**: nothing in a snapshot says how many the sales team expects to sell. If the owner wants a
  volume-weighted group CM, add an "expected cases" field per promo and weight Σ by it (the campaign planner's
  `CP.base` is a candidate default) — the maths in `grpSummary` is the only place to change.
- Verified in Chromium 2026-09-24: LUM-039/140/141 tagged "แคมเปญ 10.10" + an open promo → box shows 4 rows, group CM 36.5 %
  < 40 % → "✗ กลุ่มไม่ผ่าน (ขาด ฿556 · 2/4 โปรต่ำกว่าเกณฑ์)"; ➕ โปรใหม่ keeps the group; history filter "แคมเปญ 10.10 (3)"
  shows 3 rows + summary 29.4 %; no console errors.

## 🤖 AI command promo builder — build a promo from one free-text sentence (2026-09-25, owner: "อยากได้โปรนี้ โดยมี service1,2,3 และใช้ของ 1,2,3 และคำนวณ Cont ออกมาให้เลย")
A text box at the very top of the simulator card: type a promo as a sentence — services, quantities, free units,
price, company, group, category all in one line — and the app builds the package and shows CM immediately, no
manual searching/adding per service.

**What it actually is — set expectations correctly.** This is a **static offline HTML file with no server and no
LLM API key**, so it cannot call a real language model. What ships is a **rule-based text parser + the exact same
fuzzy name matcher `attachSuggest` already uses** (substring match first, then edit-distance against name/alt/code —
see the product-name-search section). It reads naturally-phrased Thai/English commands well for the vocabulary this
app already understands (service names, "ขวด/หน่วย/ครั้ง/shot/cc…", "แถม/ฟรี", "ราคา/ขาย", "บริษัท SLC/Lumie",
"กลุ่ม…", "ประเภท…", "ชื่อโปร…") but it is not a model that reasons about intent — **every match is a text guess
the owner reviews before it becomes a package**, exactly like the existing product-name fuzzy search. The UI says
so directly under the button so nobody assumes it is smarter than it is.

### Files / functions (all in `public/index.html`, no Python/pipeline change)
- **`aiParseCommand(text)`** — pulls out, in order (each removed from the text as it's found so later fields don't
  re-match the same words): price (`ราคา|ขาย|ตั้งราคา … ฿123,456`), company (`บริษัท SLC|Lumie`), group
  (`กลุ่ม(โปร)? …` up to the next keyword), category (`ประเภท …`), promo name (`ชื่อ(โปร)? …`). Strips filler
  phrases ("อยากได้", "ทำโปร", "โปรโมชั่น"…), then splits what's left on `, / newline / + / กับ / และ / รวมกับ /
  พร้อม / บวก` into item chunks.
- **`aiParseSegment(chunk)`** — turns one chunk into 1–2 `{query, qty, free}` entries. The one subtlety worth
  remembering: **a bare number right after "แถม" is the SAME item at a buy-N-get-M-free rate** ("Sculptra ซื้อ 2
  แถม 1" → one item, qty 3, free 1), but **a NAME after "แถม" is a DIFFERENT free gift item**, so the chunk is
  split at that word ("Skinvive 1 ขวด แถม Dressing Set 1" → two items: Skinvive qty 1, Dressing Set qty 1 free 1).
  Getting this wrong first draft collapsed both names into one bogus item "Skinvive Dressing Set 1, fully free" —
  fixed by testing the bare-number pattern FIRST and only falling back to the split when it doesn't match.
- **`aiBestMatch(query, pool)`** — same two-pass logic as `attachSuggest` (exact substring on
  name+alt+code+code-without-dashes, then `nearDist` edit-distance with `fuzzTol`), factored so it can run
  headless (no dropdown) against a pool built from `SVC`, weighted toward the parsed/current company via `coOfSvc`.
- **`aiRunCommand()` → `renderAiBox()`** — shows what was parsed as a plain-language summary line, then one row
  per item: query text, qty, 🎁 free tag, and a match badge — **✓ ตรง** (exact), **🔍 ใกล้เคียง — เช็คก่อนใช้**
  (fuzzy, needs a look), **✕ ไม่พบ** (a plain text search box to fix it by hand, Enter to confirm — same escape
  hatch as the ✕ ไม่พบ dropdown branch in the service/product pickers). Each row has a ✕ to drop it.
- **`aiApply(replace)`** — **✅ ใช้ (แทนที่แพ็กเกจปัจจุบัน)** clears `simItems`/`simProds` first; **➕ เพิ่มเข้า
  แพ็กเกจปัจจุบัน** keeps what's already there. Only rows with a resolved match are pushed (unresolved ones are
  skipped with a toast count, never guessed into the package); each becomes a normal `simItems` entry through
  `feeDefaults(s)` — **identical fields to every other add-service path** (DF%/com%/nurse/therapist/dfNet), so
  everything downstream (donut, break-even, TikTok fees, history, PDF) needs no special-casing. Sets `promoName`
  and, when parsed, company/group/category and a manual package price (`priceManual=true`), then calls
  `renderSim()` — the CM is on screen the instant the button is clicked.
- **Layout revised the same day (owner: "มันดูค่อนข้างยาก … ช่องพิมพ์ชื่อบริการหายไป")**: the AI box had pushed the
  plain service search below the fold, and he read it as gone. Order in the build card is now: **📦 `#pkgPick`**
  (new — a searchable picker over every saved promo in `promoLog`, PRM-… and the imported LUM-… packages, by
  name/id/company/cat/grp/item names, newest first; picking calls `loadPromo`) → **➕ `#simSearch` + เพิ่ม** (the
  original service search, back at the top) → the 🤖 box **inside a collapsed `<details id="aiWrap">`** ("หรือสั่งด้วย
  ประโยคเดียว — ทางเลือก"). Lesson: a power feature must never displace the two boxes he uses every time.
- **Second layout pass (owner: "มีปุ่มเพิ่ม Package ตรงนี้ · filter ทางขวาเอาออกให้หมด เหลือ Company กับประเภท แล้วย้ายมาซ้าย")**:
  the result-card toolbar (`.tb-left`) now holds ONLY the PRM id chip; **`#promoName` moved to the top row of the
  build card** and doubles as the package picker (`attachSuggest` over `promoLog`, `#pkgPickSug`; picking calls
  `loadPromo` in a `setTimeout` because attachSuggest clears the input right after `onPick`). Beside it: `#promoCo`,
  `#promoCat`, and **➕ เพิ่ม Package** (`addPackage()` — resets items/products/price/partner/group/PRM id but KEEPS the
  typed name, company and category; unlike `startNewPromo` which clears the name). **`#promoGrp` is now a hidden
  input** so `grp` still round-trips through snapshot/loadPromo and the 👥 group box/filter keep working; the group is
  set from the history table's กลุ่ม column (or the 🤖 command "กลุ่ม …"). The separate `#pkgPick` box is gone.
- **Third layout pass + typed services (owner: "ช่อง Service name ให้ฉันพิมพ์เองได้ · ปุ่ม 4 ปุ่มขวาย้ายมาซ้ายล่าง ขวาโชว์ Only Result")**:
  the whole `.toolbar` (PRM chip, ➕ โปรใหม่ / 💾 บันทึกโปร / 💾 เป็นโปรใหม่ / ✉ ส่งเมล / 📄 Export PDF) now sits at the
  BOTTOM of the build card; the result card is results only. **Typed services**: `addSim()` no longer alerts
  "ไม่พบบริการ" — text that matches nothing becomes a **custom service** (`addCustomSvc` → synthetic `SVC` record
  `CUS-<base36 time>`, `custom:true`, company = current dropdown, price 0, cost 0, machine "(กำหนดเอง)"). The card shows a
  ✎ กำหนดเอง tag, a **ราคาขาย/หน่วย ฿** input (`data-f="cprice"` → `setCustomPrice`, re-fills the auto package price) and
  the usual editable ต้นทุน/หน่วย (`baseOverride`, since autoCost is 0); no ที่มา button. Records persist in
  `localStorage['slc_custom_svc']` (`loadCustomSvc()` right after `mergeLumie()`); `loadPromo` rebuilds a missing
  `CUS-` record from the snapshot's name/price and restores the cost from `uc`, so a promo with typed lines opens on
  any browser. `applyModes` and the services-tab filter skip `s.custom` (revenue 0, no `years`). Use case: partner
  packages like "Winkplus รักแร้ขาว 1 ครั้ง มูลค่า 3,500" that exist in no SLC/Lumie catalogue.
- **The 3-box model (owner 2026-09-25: "ต้องมี 3 กล่อง — Package ใหญ่ · Service ใหญ่ (หลายตัว เช่น 1. รักแร้+Ulthera, พิมพ์ชื่อได้) · service ย่อย")**
  This is the mental model he actually works with, and it maps 1:1 onto data the app already had — nothing new is
  stored: **กล่อง 1 Package ใหญ่ = `grp`** (`#promoGrp`, now a visible top-row input with company + ประเภท + **➕ เพิ่ม
  Package**), **กล่อง 2 Service ใหญ่ = one promo record** (`#promoName`, its own PRM id / price / CM; picker lists saved
  promos with the current Package's first, `📦 grp` in the meta; **➕ เพิ่ม Service ใหญ่** resets the working promo but
  keeps Package/company/cat), **กล่อง 3 = `simItems`** (`#simSearch`, typed names allowed). Under box 2, `#pkgChips`
  (`renderPkgChips`, refreshed from `renderGrpBox` and `saveHist`) lists every saved Service ใหญ่ in the Package as
  ✓/✗ chips (name · price · CM %) — click opens it; the outlined chip is the one open. The result card's group box is
  relabelled **📦 ภาพรวม Package** and answers "does the campaign pass as a whole". So: CardX campaign = Package,
  each of its 4 deals = a Service ใหญ่ with its own price, the treatments inside = box 3. Both ➕ buttons share
  `resetWorkingPromo()`; `addPackage` keeps only what is typed in box 1 (+ co/cat), `addServiceBig` the same but is the
  "next deal in this campaign" gesture. Wording in the history tab still says กลุ่ม — same field.
- **Scope not covered in v1**: only matches against **services** (`SVC`), not add-on products (`DATA.products`) —
  "Dressing Set" as a standalone item won't match anything today because it's a BOM material inside a service's
  build-up, not a sellable service code; the row shows ✕ ไม่พบ and the owner adds it as a 🛍 product add-on
  afterward if that's really what was meant. Extending the parser to also search the product pool is a small
  follow-up if this comes up often.
- Tested in Chromium (2026-09-25): "Sculptra 2 ขวด กับ Skinvive 1 ขวด แถม Dressing Set 1 ราคาขาย 45000 ชื่อโปร
  เซ็ตหน้าใส บริษัท Lumie กลุ่ม แคมเปญทดสอบ" → 2 exact matches (Sculptra, Skinvive) + Dressing Set flagged
  unmatched with a working manual-fix box; applying set the name/company/group/price fields and rendered CM with
  no console errors. "Botox Allergan 100 units 1 ขวด ราคา 20000 ชื่อ ทดสอบบอท" → exact match, qty 100, correct
  price. Manual-fix Enter flow verified (types "Sculptra" → resolves and re-renders the row).

## 🤝 Partner subsidy — money a co-promo partner pays back to us (2026-09-25, owner: "Collab กับ บ.อื่น ลูกค้าจ่ายราคา Discount พันธมิตรจ่ายส่วนลดคืนเรา — ต้องบวกกลับใน Margin ไม่ใช่รายได้ ไม่งั้น DF/Other ที่คิด % จากรายได้จะ Over")
Trigger: CardX VISA "Beauty & Wellness Campaign" (Nov 2569 – Feb 2570): buy-1-get-1 packages in the thousands, **the bank
pays the clinic for the "แถม" unit**. The owner's accounting point is exactly right and is the whole design: DF %, ค่าแนะนำ %,
Others % and TikTok % are all charged on **what the customer paid**; the bank's money is not a sale, so it must never
enter `price`. It is a ฿ constant added back to CM after every %-based line.

- **Inputs** (simulator, row under ราคาขายแพ็กเกจ / Others %): `#partnerBaht` (฿ per package), `#partnerName` (free text
  with a datalist of names already used in the history), and three helpers — **= ค่าของแถม** (`partnerFreeValue()` =
  Σ free units × realised price — the CardX case), **= ส่วนลดจากราคาปกติ** (`normalPrice() − price` — partner refunds the
  whole discount), **✕**. A live hint (`renderPartnerHint`) prints the amount, its % of the customer price, the two
  reference figures, and a red ⚠ when the entered amount exceeds BOTH (typo or a contract worth re-reading).
- **Maths**: `renderSim`: `cm = price − วัสดุ − DF − Others − TikTok + partner`; `cmp = cm / price` (denominator stays the
  customer price — his standard). `simParams()` carries `part` and `cmAt(...) + q.part`, so break-even, Finance price,
  price curve, tornado and campaign planner all see it (verified `cmAt(P) === lastSim.cm`). Donut gets a slice
  "🤝 พันธมิตรจ่ายคืน" (ring total = price + partner, i.e. all money in); waterfall gets a "+" row; `drawDonut` loss-mode now
  excludes the CM slice by label instead of `slice(0,4)`.
- **Snapshot / history**: `partner`, `partnerName` saved; in `sig`; `normPromo` coerces (old promos → 0, numbers reload
  byte-identical); `loadPromo` → `setPartner()`; ➕ โปรใหม่ and the 🤖 "ใช้ (แทนที่)" reset it; detail panel shows a
  "🤝 CardX +฿18,686" tag; `promo_history.csv` gained `partner`, `partner_name`. `promoReprice` needs no change — its
  residual term already absorbs any ฿ constant, and a partner refund IS a constant when the price moves.
- **Mail / PDF**: boss plain mail "+ Partner reimbursement (CardX) THB … (added back to CM, not revenue)", rich HTML bar +
  breakdown line, PDF sheet row "+ พันธมิตรจ่ายคืน … บวกกลับ CM ไม่ใช่รายได้".
- **🤖 command parser** understands "CardX จ่ายคืน 20000" / "พันธมิตรคืน 3,000" / "ธนาคารออกค่าของแถม 2000" → `partner`,
  `partnerName` (generic words give an empty name).
- Test (Chromium): Sculptra ซื้อ 1 แถม 1 at ฿32,500 → CM 26.2 % alone; bank pays the free bottle ฿18,686 → CM ฿27,212 (83.7 %)
  with DF/Others unchanged (฿4,342 / ฿3,250); save → new → reload restores both fields.
- **Open questions for the owner** (asked 2026-09-25): does the partner deduct anything (WHT 3 %, a platform/admin fee) —
  if so the ฿ typed should be the NET received; is the refund per package or per unit (per package today; per-unit →
  type Σ); who pays the DF on the free unit — today DF % rides on revenue only, so the free unit carries just the flat
  DF ฿ × qty (doctor still works on it), which is the conservative reading.

## Tab สาขา × บริการ removed from the tab bar (2026-09-25, owner: "ไม่น่าได้ใช้ ลบออก")
Only the `<button class="tab" data-v="branch">` is gone (left as an HTML comment where it was) and `<section id="branch">`
is `hidden`. `renderBranch()`, `branch_matrix()` in the pipeline and `DATA.branch` are untouched — `rerenderAll` still calls
renderBranch into the hidden section harmlessly. To bring it back: restore the button line and drop the `hidden`
attribute. The tab bar now has 7 tabs: ภาพรวมราย Type · กลุ่ม Product · รายบริการ · จำลองโปรโมชั่น · 📚 ประวัติโปร ·
💼 ค่าธรรมเนียม (DF) · 👥 ลูกค้า & Density.

## History table: promo names wrap instead of being cut (2026-09-25, owner: "ขยายช่องข้อความ ข้อความมันขาด")
The ชื่อโปร cell was a 200 px single-line `<input>`, so long Service-ใหญ่ names ("Meso Nano ทั่วหน้า+คอ 1 ตัวยา 1 ครั้ง (…)")
were clipped. It is now a `<textarea class="hname">` 320 px wide that wraps (`white-space:normal`, `resize:none`), with
`rows = ceil(len/36)` set in the template — a JS auto-height on render does NOT work because the history tab is often
hidden when `renderHist` runs (scrollHeight is 0 there); `oninput` re-fits while typing. **Enter still saves and never
inserts a newline** (`preventDefault` + blur → the same `onchange` rename path). กลุ่ม widened 120 → 200 px, ประเภท
120 → 150 px (they stay `<input>` so their datalists keep working).

## 🏢 Lumie cost source switch — JO SLC vs Lumie's own file (2026-09-25, owner: "ต้นทุน SLC กับ Lumie ไม่เท่ากัน ขอ Filter แยก")
Trigger: IV Brain Booster (Lumie) costs ฿1,694.61 on the SLC JO basis but ฿1,024 in Lumie's P&L (+65 %). The catalogue
(`build_lumie.py`) resolves ONE cost per Lumie service (JO SLC for the same material → Lumie file → override), which is
the right default for Finance but hides Lumie's own view. Now a segmented control **🏢 ต้นทุน Lumie: ตาม JO SLC | ตามไฟล์
Lumie** (`#lumieCostSeg`) sits beside JO ล่าสุด / เฉลี่ยปี / Standard in the simulator.
- `LUMIE_COST` ('slc' default | 'lumie') — **NOT persisted** (changed same day: the owner saw Hutox 13.00 = Lumie file and
  said "ต้องได้ 13.31"; the switch had stuck on the file view from an earlier comparison via localStorage). Every page
  load starts on JO SLC and the old `slc_lumie_cost` key is removed; `loadPromo` always resets to JO SLC and only
  toasts if the promo had been saved on the file view. The file view is a click-to-compare, never a silent default; `autoCost(s)` returns `s.lumie.file_cost`
  when the mode is 'lumie', the service is `company==='Lumie'` and the file figure is > 0 (96 of 98 services have one;
  a 0 in the file falls back to the resolved cost). **SLC services are never affected** (verified). Everything that
  reads cost goes through autoCost, so card, donut, break-even, curve, PDF/mail all follow.
- `lumieProvHTML` shows three rows: cost used now, JO SLC / set value, Lumie file (+ % gap). `simMeta` names the mode
  when the package contains a Lumie service. Snapshots store `lumieCost`; `loadPromo` restores it when the promo has a
  Lumie line, so a promo reopens on the cost basis it was priced on.
- Permanent per-service choices still belong in `lumie_catalog.csv` (`cost_override`) → RUN.bat; the switch is for
  comparing the two views.

## BUG FIX — year filter undid the per-session repair (2026-09-25, owner: "ทำไมต้นทุน Hutox วิ่งไป 30.13 ทั้งที่ sum ได้แค่ 13.31")
**Symptom**: Botox Hutox 1 unit build-up lines = Hutox 13.01 + Dressing Set 0.30 (= ฿17.12 per JO ÷ 57 units) = **13.31**,
but the total row and the simulator said **30.13** whenever the 📅 year toggle was on **2026**.
**Cause**: `cost_by_year` (build_margin_data.py main) is taken from the cost engine **before** `apply_per_session`, so every
year entry kept the UNSCALED cost (13.01 + 17.12 = 30.13). `applyModes()` swaps `years[Y].act_material_cost` in when a year
is picked → the dressing set was charged per unit again. Hit **42 services / ฿120M revenue — all `unit_adj.mode =
per_session`** (Botox/Dysport per-unit lines, Hair Transplant per graft 371 → 989). The "รวม 25+26" view was always right.
**Fix (two layers)**:
1. Pipeline: `apply_per_session` records `PS_RATIO[sid] = (act ratio, avg ratio)`; right after it runs, every
   `cost_by_year[y][sid]` is multiplied by the same ratio (console: "per-year cost: per_session repair applied to N
   service-years"). Needs `.\RUN.bat` to reach margin_data.json.
2. App guard `psYearFix(s)` in `applyModes`: if a year cost equals the UNSCALED BOM total (Σ cost_per_session for
   per-session lines + cost for the rest, within 2 %) and not the headline, scale it by headline ÷ unscaled. A file built
   after the fix already carries the scaled figure (≈ headline) so the guard does nothing — no double scaling.
   Verified: 2026 mode now 0 mismatches vs headline (was 26 visible), Hutox 13.31, Hair Transplant 371.37.
**Lesson**: any repair applied to the headline cost AFTER the engine must also be applied to every derived copy of that
cost (per-year, per-branch…) — or the copy silently reintroduces the bug the repair fixed.

## Per-unit costs always print 2 decimals — `C2()` (2026-09-25, owner: "ขอทศนิยม 2 digit")
`F2` is `maximumFractionDigits:2` (13 → "13", 13.5 → "13.5") and is also used for quantities, where that is right. Money
per unit now uses **`C2(n)`** (min = max = 2 decimals → "13.00", "13.31"): the simulator card's ต้นทุน/หน่วย (incl. the live
update on qty change) and product-card cost, the detail tables' ต้นทุน/หน่วย / ราคาขาย/ชิ้น, the ที่มา build-up table
(each line + total, JO ล่าสุด and เฉลี่ยปี) and the Lumie cost panel. Quantities and ฿ totals are unchanged (F2 / F0).

## 2026-09-30 batch (owner's 17-point list) — what changed and why

### Simulator
- **Static descriptions removed** from the จำลองโปรโมชั่น tab (the long 💡 / 🛍 / 🤖 explainer paragraphs, the channel hint
  sentence). Dynamic notes that carry numbers (partner hint, campaign/curve advice) stay.
- **Channel switch acts on `pointerdown`** (bug: "ต้องกด 2 ครั้ง"). With `click`, a focused field blurred on mousedown, its
  change handler re-rendered, the button moved before mouseup and the browser dropped the click. `click` kept for keyboard,
  ignored within 800 ms of a pointerdown.
- **🛍 Lazada Live** channel (`data-ch="lazada"`). `ttOn` = sold on a platform, **`ttPlat`** = which one; `PLATS` names;
  `TT_ROWS[plat]` keeps a separate editable fee table per platform (`setPlat()` swaps `ttRows`). Lazada starts as a copy of
  the TikTok defaults ("เอาต้นทุนเหมือน tiktok ไปก่อน"). Storage `slc_tiktok_fee` gains `plat` + `rows_lz`; snapshots
  store `tt.plat`; every label (donut, waterfall, PDF, mails, history detail) uses `platName/platShort(p.tt.plat)`.
- **Sensitivity (tornado) removed** — `#tornadoBox` hidden, `renderTornado` no longer called (code kept).
- **Detail table** gained **Others** and **{platform} fee** columns (platform fee shared by revenue allocation, = `ttOf(r)`)
  and a **รวม** row.
- **🎁 Vendor แถม** (`vendorSub`, `localStorage['slc_vendor_sub']`, modal `openVSub`): per material/product code "buy X get
  Y free" → factor X/(X+Y). `vsubSave(s)` = share of a service's cost removed (each BOM line × (1 − mean factor of its
  codes)); `autoCost` applies it, `prodUnitCost` multiplies products directly; card tag "🎁 Vendor −x%"; ⬇
  vendor_subsidy.csv. What-if layer only — the pipeline does not read it yet.
- **🧾 Cost basis "ราคาซื้อ Odoo"** (`basis='po'`) + **รวม VAT** checkbox + **📋 เทียบ JO vs Odoo** modal; card badge
  "JO vs Odoo ±x%" (red beyond ±5 %, `PO_TOL`); the ที่มา build-up table has an **Odoo ซื้อ ฿** column. See the next section.

### Cost recheck: JO vs Odoo purchase vs Q2 (owner: "Oligio X ควร 13–14 บาท")
- **Root cause for Oligio X**: JO_Inventory values tip `FM2-79-W03005-04` at **฿3.50/shot on every JO** (stock valuation),
  but the tip costs **฿12.90 ex-VAT = ฿13.80 incl. 7 % VAT** — exactly Q2 Peak's 13.806/shot. Oligio Face Tip 600
  (`FM2-79-W03001-05`) same story (JO 4.23 vs 14.27). With the Odoo basis Oligio X (Facial) 1 Shot goes from CM 70.7 % to **49.2 %** (Q2 Peak: 52.9 %).
- **VAT is mixed inside JO values**: for most codes JO = purchase × 1.07 (Profhilo 6,666.70 = 6,230.56 × 1.07), for others
  JO = purchase ex-VAT (Ta-T 250 = 250). So comparisons default to incl-VAT and the checkbox flips it. Of 776 JO materials
  with a purchase price, **610 are within ±5 % incl-VAT**; the big outliers are Ulthera tips (JO 35.6 vs 29.4 incl), Dysport
  500U (12.91 vs 15.04), Radiesse, Belotero, Viveve, Thermage FLX tips.
- `build_purchase.py` → `public/purchase_price.json` `{src, vat_pct, prices{code:{ex, ex_avg, incl, date, n, vendor, src}}}`
  from **`data/odoo/purchase_lines.csv`** (new **`odoo_purchase.py`**, run by `.\RUN.bat odoo` after odoo_master.py:
  purchase.order.line state purchase/done, price per base unit = price_subtotal ÷ product_uom_qty, incl = price_total ÷
  qty, THB only) or, until that has run, **`..\UNIT_COST\Cost per unit.xlsx`** (Finance's ex-VAT list, incl = ×1.07).
  `build_standalone.py` inlines it as `window.PURCHASE_DATA` (and re-serialises margin_data compactly so the file stays
  < 20 MB). App: `poOf(code)`, `poLineRatio(b)` (purchase ÷ JO latest per line), `poRatio(s)`, `poCoverage(s)`.
- **`cost_recheck.py` → `dist/Cost_Recheck_Q2_JO_Odoo.xlsx`** (RUN.bat runs it last): 1_Materials (Q2 Unit Cost ↔ JO ↔
  Odoo, IN→FM via the BOM's item_SLC sheet — its headers are blank, columns are detected by content), 2_Services (JO vs
  Odoo-basis cost per unit, 147 of 536 margined services differ > 5 %), 3_DF (used DF vs Q2 machine / HR / Revones / JO
  actual). Gaps are formulas; red conditional format beyond ±5 %. **JO vs Q2 agree within 5 % on only 49 of 436 shared
  materials** — Q2 is a 2025 price set, so it is a sanity reference, not the master.
- `odoo_purchase.py` is written blind to the Odoo URL (it reads it from odoo_master.py / `data/odoo/_meta.json` / `--url`)
  — first run must be checked.

### History tab
- **Duplicate promo ids** (bug: "กดตัวเดียวขึ้น 2 รายการ"): `nextPromoId` was COUNT+1, so after any delete the next save reused
  a live id → ticking/opening/editing hit two records. Now MAX+1 and never reused; `dedupePromoIds()` in `loadHist()`
  renumbers stored duplicates (note "[เดิมรหัสซ้ำ …]", toast).
- **Search** `#histQ` is a wide search box matching id, name, company, cat, group, status, note, **every item/product name
  and code** and comment text; space-separated terms must all match ("pn" finds Rejuran PN promos).
- **Filters** `#histPass` (ทุกเกณฑ์ / ✓ ผ่าน / ✗ ต่ำกว่าเกณฑ์, with counts) and `#histSt` (every status with counts);
  `HPASS`/`HST` in localStorage `slc_hist_pass` / `slc_hist_st`.
- **💬 Comments** (`p.comments[] = {at, by, kind, text}`, kinds อนุมัติแบบมีเงื่อนไข / อนุมัติ / ไม่อนุมัติ / ขอแก้ไข / หมายเหตุ):
  table + add row in the detail panel (`commentsHTML`/`wireComments`; detail panel is now `openHistDetail(pid)`); an
  อนุมัติ* / ไม่อนุมัติ comment also sets สถานะ; new column **💬 ความเห็นล่าสุด**; CSV column `comments`; searchable.
- **Summary mail = table + result only** (`mailBulk` / `mailBulkHTML`): no greeting, no commentary, no methodology note;
  columns Promotion · Price · CM · CM % · Result + TOTAL, bot line. The Sales negotiation mails are unchanged.

### 🏥 Tab ศัลยกรรม / รพ. (surgery case book from JO)
- **`build_surgery.py` → `public/surgery.json`** (RUN.bat, after build_lumie). A case = one JO billing a surgical service
  (group ศัลยกรรม, not the ค่าดมยา/OR/แอดมิท subgroup); the procedure = the highest-revenue surgical line on the JO. Per
  procedure: price of the procedure line and of the whole JO (median / P25 / P75), co-billed services on the same JO (share
  of cases, avg ฿, hospital flag), every material drawn (JO_Inventory) per case with a keyword category (implant / suture /
  anaesthesia drug / drug / consumable / other), category totals, up to 12 sample cases. Materials come only from cases
  whose JO is in JO_Inventory (2025 JOs have no issue lines while only the 2026 file exists — counting them as ฿0 would
  halve the cost) and from **single-procedure JOs** when there are ≥ 3. Uses the Revones export when readable; otherwise
  falls back to margin_data `top_jos` (no co-billed services) — the cloud build here used the fallback, **the real one
  needs `.\RUN.bat` on the owner's PC**. Caps: 300 procedures, 40 materials, 12 cases.
- App (`initSurgery/openSurgery/renderSurgery/renderSgQuote/sgCalc/sgToSim`): search a procedure → KPI tiles, cost by
  category, material table (untick what this case won't use), co-billed services, sample JOs; right card = quote: procedure
  price, DF % (Fee Master / surgery rule 30 %) + DF ฿, each co-billed line with price and a **pay-out %** (anaesthetist /
  hospital share), material cost (editable), Others %, **typed add-ons** (name, price, cost, DF % — e.g. เหลากราม +20,000),
  → CM / CM % vs target. **➡ ส่งเข้าตัวจำลอง** turns it into typed-service lines (cost only on the procedure line, so JO
  materials are never double-counted) → save / mail / PDF as any promo.

## 2026-10-01 — cost basis choice, Shopee, BOM เสริม switches, collapsible fees, own git repo
- **Cost basis is a select** `#costBasisSel` (was the 4-button seg): JO ล่าสุด · JO เฉลี่ยทั้งปี · **JO เฉลี่ย (ไม่รวมของฟรี)** ·
  **JO Mode** · **JO Max** · **JO Min** (lowest PAID) · Standard · 🧾 ราคาซื้อ Odoo. Owner: "ได้ของแถม ของฟรีมา ไม่ relate กับความจริง".
  Lots issued with free/bonus units carry a low Unit Value and drag avg/latest down (Dysport 500U: min 3.64 · avg 17.45 ·
  mode/max 19.80). **`build_jo_stats.py` → `public/jo_price_stats.json`** {code:{min,max,mode,med,avgp,n,nfree}} over paid
  lines (value > 0; mode = most frequent 2-dp unit value, ties → higher), inlined as `window.JOSTAT_DATA`, RUN.bat runs it.
  App: `priceOfBasis(code,basis)`; **`lineCostNow(s,b)`** = one BOM line under the basis (ratio basis-price ÷ JO latest per
  code, pick-one lines averaged) × vendor-subsidy factor, 0 when it is a switched-off BOM เสริม line; **`basisFactor(s)`** =
  Σ lineCostNow ÷ Σ line base cost; `autoCost = headline cost × basisFactor`. This replaces the separate po/vsub scaling in
  autoCost (`poRatio` stays for the JO-vs-Odoo badge). `prodCost` uses `priceOfBasis(p._code,…)` (`_code` tagged at boot).
  A code with no price for the chosen basis keeps its JO latest cost.
- **🧡 Shopee Live** channel: third platform in `PLATS`, own fee table `TT_ROWS.shopee` (copy of TikTok until edited,
  stored as `rows_sp`).
- **BOM เสริม on/off** (`ovrOff`, `localStorage['slc_ovr_off']`, key `sid|code`): the observed-JO table shows a checkbox
  "📝 BOM เสริม (ใช้/ไม่ใช้)" instead of a badge for override rows, and the build-up table's override lines have one too.
  Unticked = the line costs 0 (`lineCostNow` for pipeline overrides, `localOvrCost` for local ones); ⬇ bom_overrides.csv
  writes `apply=N` for unticked rows so RUN.bat drops them for good. One document-level `change` listener handles both tables.
- **Platform fee table is collapsible** — `<details id="ttDet">` whose summary always shows "รวม x% + ฿y = −฿z"; collapsed by
  default, open state remembered (`slc_tt_open`); the summary total refreshes on the fast (no-rebuild) path too.
- **Git**: the old vee_Backup repo push is blocked by `Sale_Partner/data/combined/sales_master.db` (315 MB > GitHub 100 MB).
  BOM_COGS now pushes to its own repo **https://github.com/veerachai17449/Margin_Check.git** with **`push_git.ps1`** (init if
  needed, set origin, warn on > 95 MB files, add/commit, merge a README-initialised remote once, push). `.gitignore` per owner
  ("ไม่ต้อง ignore ยกเว้นไฟล์ Text data"): `__pycache__/`, `.wrangler/`, `profile/`, `~$*`, `data/**/*.txt`, `data/**/*.csv`.
- **dist size**: with the 28-Sep margin_data (22.4 MB) the double-click file is ~23 MB — above the 20 MB the cloud→PC
  bridge can write, so after cloud edits the owner runs `.\RUN.bat` (or just `py build_standalone.py`) to rebuild dist locally.

## 2026-10-02 — PO reference, Finance/campaign cards removed, curve left + formula, Efficient Frontier, CAPM
- **PO reference** (owner: "ราคาซื้อ Odoo ขอเลข PO Reference และกดเข้าไปดูได้ว่า PO นี้ประกอบด้วยอะไร"): `odoo_purchase.py` writes
  `order_id`; `build_purchase.py` (Odoo source only) adds `prices[code].ref` + `.refs` (latest 3 distinct POs, newest first) and a
  top-level `po` book `{ref:{id,d,v,c,st,cur,l:[[code,name≤80,qty,uom,price_unit,subtotal,total]]}}` holding every line of the
  referenced POs, plus `odoo_url`. App: `poRefsOf`, `poLink` (`[data-po]`, one capture-phase document click handler),
  `openPoDetail(ref,code)` modal (highlighted row, ← back to the compare modal via `PO_BACK`, "เปิดใน Odoo ↗" =
  `{odoo_url}/web#id={id}&model=purchase.order&view_type=form`). Compare modal has a "PO Reference" column; the build-up
  table shows the latest PO under the Odoo cell. Cost-per-unit fallback has no refs → "—".
- **Removed**: `#simWarn` text ("Description ราคา"); the 💡 Finance-price card — `#finBox` now renders only the 🏷 competitor
  band + sources (`FIN.price` still computed for `mailNego`); Finance pin/KPI on the curve; the 📣 campaign planner incl. the
  rule-based tips (ระดับส่วนลด / จังหวะเวลา / ฤดูกาล) — `#campBox` replaced by `#capmBox`, `renderCampaign` no longer called
  (`campMainItem/campBase` still feed the curve's C₀).
- **Layout**: left column is `.simleft` (build card + `#curveCard`), so the price curve is wide; `renderCurve` un-hides the card
  before measuring width, hides it when the sim is empty. Added `.cv-formula` box with the model's formulas.
- **Efficient Frontier** `renderFrontier({q,P,P0,C0,e,lo,hi})` (called at the end of renderCurve): 160 prices × 3 elasticity
  scenarios (e×0.5, e, e×1.5; w .25/.5/.25) → mean & σ of total CM/month; frontier = upper envelope after sorting by σ;
  marks ราคาเรา, ★ max expected, 🛡 max-min; view clipped at −30 % of the best expected profit (deep-loss prices noted
  as off-chart). With linear demand σ ∝ |P/P₀−1|·CM(P), so P₀ is the zero-risk end of the frontier.
- **CAPM card** `renderCapm` / `capmCalc` / `CAPM_DEF` (localStorage `slc_capm`, open state `slc_capm_open`): Re = Rf + β_L·ERP
  + premium; β_U = β_peer/(1+(1−t)D/E_peer), β_L = β_U(1+(1−t)D/E); WACC; investment annuity at monthly WACC ÷ CM per
  package = packages/month. Defaults researched 2026-10-01: Rf 2.32 % (Trading Economics TH10Y 30-Sep-2026), β 0.92 &
  D/E 0.15 (StockAnalysis, Master Style PCL, Aug-2026), ERP 6.30 % (Damodaran ctryprem Jan-2026: 4.23 + CRP 2.07),
  premium 3 % (judgement), Kd 6 % (assumption), t 20 %. Inputs re-render via `setTimeout` (re-rendering inside the
  blur→change event throws NotFoundError).

## 2026-10-02 (2) — Odoo purchase price: latest / mean / Max / Mode (owner: "อยากให้ PO เลือกได้ว่าเป็น Max, Mode, mean")
- `build_purchase.py` (Odoo source) adds per code `ex_max` and `ex_mode` (most frequent 2-dp ex-VAT base-unit price by line
  count, ties → higher) next to `ex` (latest PO day, qty-weighted) and `ex_avg` (qty-weighted mean over all confirmed lines).
- App: `PO_MODE` ∈ last/avg/max/mode (`PO_MODES` labels, `localStorage['slc_po_mode']`), select `#poModeSel` beside the VAT box;
  `poExOf(r)` picks the stat (falls back to `ex`), `poOf` = chosen ex × (incl/ex when VAT on, else 1). Everything that reads
  `poOf` follows (basis `po`, `poRatio` badge, build-up Odoo column, compare modal — its Odoo cell's title lists all four).
  Cost-per-unit fallback has one price, so all four modes are equal until `.\RUN.bat odoo` has run.

## 2026-10-02 (3) — Odoo purchase cost per PAID unit: free / "No Payment" / FOC excluded (all products)
- Owner: "skinvive มี Lot ที่เป็นของฟรี Comment ว่า No Payment ต้องไม่เอามาคิด … PO2609-0287 มีฟรี 20 ต้นทุนจริง = 66,500.71/20 … แก้ทุก
  Product · ระวังด้วย". PO2609-0287: line 20 (with [code] prefix) + line 40 (plain description), note "FOC 20 box (40syringes)";
  Odoo spreads the bill over all 60 → valuation ~1,036/unit. Correct = Σtotal ÷ paid qty = 66,500.71 ÷ 20 = 3,325.04 incl.
- `odoo_purchase.py` collects evidence only: line_id, discount, qty_invoiced, `po_note` (purchase.order.notes, HTML stripped),
  `lot_free_qty`/`lot_free_lots` (stock.lot text fields — name/ref/note/*comment*/*remark*/x_* — ilike No Payment/FOC/ฟรี/แถม →
  stock.move.line (quantity|qty_done) → stock.move.purchase_line_id). Every step is try/except so a missing model skips.
- `build_purchase.from_odoo` decides, per line: free if (1) price_unit ≤ 0 / subtotal ≤ 0 / discount ≥ 99.99, (2) own description
  matches `LINE_RX` (no payment, foc, free of charge, ฟรี, แถม) — qty AND money excluded, (3) lot_free_qty (capped at the line
  qty; money kept), (4) PO note numbers after a free word (`FREE_RX`, `_foc_numbers`) match a line's qty/base_qty in a PO with
  ≥ 2 lines of that product and no line already free → one line (cheapest, ties → last line_id) is free; money kept.
  Unmatched FOC notes are NOT guessed → `data/odoo/po_free_review.csv`. Then per PO × product: ex = Σsub_paid ÷ Σpaid_qty,
  incl = Σtot_paid ÷ Σpaid_qty; stats over POs: ex (latest day), ex_avg (Σsub/Σpaid), ex_max, ex_mode; `nfree` = POs with free
  qty. PO book lines gain `[7] free_base_qty, [8] why`, plus `note` and `e:{code:[paid,free,ex,incl]}`; old CSVs without the new
  columns still build (defaults 0/"").
- App `openPoDetail`: column "🎁 ฟรี (ไม่คิดต้นทุน)" with the reason, PO note, and a box "ต้นทุนจริงต่อหน่วย = มูลค่าที่จ่าย ÷ จำนวนที่จ่ายเงิน".
- JO Unit Value of such items is diluted the same way (stock valuation) — prefer the 🧾 Odoo basis for them.

## 2026-10-02 (4) — Skinvive ≠ 3,325 → fixes found on the REAL purchase_lines.csv (21,429 lines)
- Root causes: (1) PO-level "No Payment" notes (88 POs: swap case, claims, marketing support, supplier bonus) were priced as
  normal purchases — PO2609-0102 "No payment" 3,735.16 became the "latest" price; (2) rule 4 picked the *cheapest* matching line
  (1035.83 < 1035.84) → freed the 20 instead of the 40; (3) incl-VAT was ex × (incl/ex) of the latest PO, which had no VAT booked.
- `build_purchase.from_odoo` now: `NOPAY_RX` on `po_note` → whole PO free (qty and money out; `whole` column) unless `ITEMISED_RX`
  (item1/รายการที่ N → review file); rule 4 frees the **last** (max line_id) line whose qty ∈ {note numbers} ∪ {×pack size parsed
  from `[… x N]` in the product name} — proven on PO2508-0160 (100+40 = 100 × 3,490.80) and PO2601-0305 (100+20 = 100 × 3,037.39);
  rule 5 (`BUYFREE_RX` "ซื้อ X แถม Y"/"X free Y", single-product PO, qty % (X+Y) == 0) is only a candidate until the price check
  (paid unit price must move closer to the product's median of unflagged lines and land within ±25 %), else review.
  Price series are separate: `ex, ex_avg, ex_max, ex_mode` and `incl, incl_avg, incl_max, incl_mode` (incl = Σtotal ÷ paid qty, a PO
  without VAT booked simply has incl == ex). PO references now come from POs that have a paid price. `lot_free_*` found nothing in
  the real data (0 non-blank) — the "No Payment" evidence is the PO note.
- App `poOf`: reads `incl_*` when VAT is on (else `ex_*`) with `PO_MODE` suffix; falls back to ex × incl/ex for old json files.
- Verified on real data (incl VAT): Skinvive latest 3,325.04 · mean 3,399.14 · max 3,847.27 · mode 3,735.16. Mode = most
  frequent price over the year, NOT the latest — pick "ล่าสุด" for the newest PO.

## 2026-10-02 (5) — "price still not 3,325.04" was the PO-mode dropdown left on Mode (no code bug)
- Reproduced with the owner's real dist + purchase_price.json (Playwright): NIJ020118 cost under basis `po` — Mode 3,812.70 (the
  exact figure in his screenshot), latest 3,394.90, mean 3,490.17, max 4,201.15. Main material line under "latest" = 3,325.04 incl.
  VAT; the rest is the per-session consumables (~70) that also follow the Odoo basis.
- `BASIS_LBL.po` is now a getter returning `ราคาซื้อ Odoo · <PO_MODES[PO_MODE]>` so the cost field label shows which PO statistic is
  active. `slc_po_mode` is remembered per browser — a Mode picked while testing stays until changed.

## 💸 Promo Sacrifice Break-even + JO count + Doctor Fee ฿ removed (2026-10-02, owner: "ต้องขายกี่ชุดถึงคุ้มทุนเมื่อยอมเข้าเนื้อ · ช่อง count JO · ตัดช่อง Doctor Fee")

- **การ์ด `#sacBox` / `renderSacrifice()`** (ใต้ Break-even ในหน้าจำลอง). สูตร: CMn = cmAt(ราคาปกติ `normalPrice()`), CMp = cmAt(ราคาแพ็กเกจ). B = ยอดปกติ/เดือน (ช่องแก้ได้; ค่าเริ่มต้น = C0 ของการ์ดเส้นโค้ง หรือ JO เฉลี่ย 3 เดือน `campBase`), M = เดือนของโปร, s = Cannibal % (ลูกค้าเดิมที่หันมากินโปร), L = CM ซื้อซ้ำ/ลูกค้าใหม่, Fx = ค่าใช้จ่ายโปร.
  **ลูกค้าใหม่ที่ต้องได้ X\* = (s·B·M·(CMn−CMp)+Fx)/(CMp+L)** · **ขายโปรรวม N\* = s·B·M + X\*** · เสี่ยงสูงสุด = s·B·M·(CMn−CMp)+Fx · ถ้า CMp+L ≤ 0 → ไม่มีทางคุ้ม.
  X ที่คาดว่าจะได้ = (cases(P) − C0)·M จากเส้นโค้งความไวราคาเดียวกับการ์ดเส้นโค้ง (`CV.e`). ตารางสแกนส่วนลด 5–60 % + "ลึกสุดที่ยังคุ้ม" + กล่อง Strategy 6 ข้อ. ค่าตั้งเก็บ localStorage `slc_sac`.
- **ช่อง "ขายใน JO (ครั้ง)"** ในการ์ดบริการ (`joCounts(s)`): JO / หน่วย ตามปีที่เลือก + รวมทุกปี (ผลรวม `s.years`). หัวการ์ด sacBox แสดงของบริการหลัก (`joCountHTML`).
- **ตัดช่อง Doctor Fee ฿/หน่วย ออก** (แพทย์ใช้ DF % เท่านั้น). ถ้า master ยังมีค่าคงที่ ฿ (ค่ามือ/TF/พยาบาลที่ฝังใน feeBaht) จะแสดงแถบเตือนสีแดง + ปุ่ม "ล้างเป็น 0" แทน เพื่อไม่ให้คิดเงียบ ๆ. feeBaht ยังอยู่ใน calc/โปรโมที่บันทึก (โปรเก่าไม่พัง).
- ค้าง: ถามเจ้าของว่าจะตัด Nurse/Therapist ฿ ออกด้วยไหม; ค่า L (ซื้อซ้ำ) ควรคำนวณจาก JO จริงต่อ customer (ยังไม่มี customer id ใน JO stats).

## ✉ Summary mail v3: Package › Service group › Service, Price + Result only, To blank / CC Louis+Oak (2026-10-02)
- `mailBulkHTML` / `mailBulkText` (ใหม่) จัดกลุ่ม: **Package** (`p.grp`, ไม่มีใช้ชื่อโปร) › **Service group** (`service.group` ผ่าน `mailTree`) › **Service detail** (ชื่อ × จำนวน, +free). แสดงเฉพาะ **Price + Result** — ไม่มี CM/ต้นทุน/CM%.
- **Result** จากช่องสถานะ (`promoResult`): อนุมัติ=เขียว "Approved" · อนุมัติ + ความเห็นล่าสุด "อนุมัติแบบมีเงื่อนไข"=ส้ม "Approved with conditions" · ไม่อนุมัติ=แดง "Not approved" · ร่าง/ส่งหัวหน้าแล้ว=เทา "Pending" · ยกเลิก=เทา.
- Subject: `[Finance] Promotion price & approval status — N promotions — date`. หัวเมล "Promotion Price & Approval Status".
- ผู้รับ `MAIL.bulk` = To ว่าง, CC louis.ns; oak.ss (เฉพาะเมลสรุปหลายโปร; เมลโปรเดี่ยวยังใช้ `MAIL.boss`). `outlookPS1` ถ้า To ว่างจะ `.Display()` (เปิดร่างให้ใส่ผู้รับเอง) แทน `.Send()`.

## 🚀 Deploy cheat-sheet (PowerShell) — rebuild + push (2026-10-02, owner asked)
```powershell
cd "C:\Users\user\Desktop\SLC\vee_Backup\Project\BOM_COGS"
.\RUN.bat                # rebuild margin_data + dist\SLC_Margin_Studio.html  (ใช้ .\RUN.bat odoo ถ้าจะดึง Odoo ใหม่ก่อน)
powershell -ExecutionPolicy Bypass -File .\push_git.ps1   # git add/commit/pull/push → github.com/veerachai17449/Margin_Check
```
dist > 20 MB ส่งผ่านสะพานไม่ได้ จึง build บนเครื่องเจ้าของเสมอ; อย่าพิมพ์ `.ps1r` (พิมพ์ผิดเคยเกิดแล้ว).

## 📊 History footer summary + 🆕 สินค้าใหม่/บริการใหม่ ใส่ต้นทุนเอง (2026-10-09)
- **`renderHistFootSum(rows)`** (`#histFootSum` ใต้ตารางประวัติ) สรุปเฉพาะแถวที่ filter แสดงอยู่ (ไม่นับ "ยกเลิก"): ผ่าน/ไม่ผ่าน (CM% ≥ target ของโปรนั้น), CM รวม ฿, CM% ถ่วงน้ำหนัก = ΣCM÷Σราคา, CM% เฉลี่ยรายโปร (+ต่ำสุด/สูงสุด) และตารางแยกตามกลุ่มโปร (`p.grp`) เมื่อมีหลายกลุ่ม. ต่างจาก `renderHistGrpSum` (ด้านบน, ขึ้นเมื่อเลือกกลุ่ม).
- **ปุ่ม 🆕 บริการใหม่ / 🆕 สินค้าใหม่ (ใส่ต้นทุนเอง)** → `openNewItemBox(kind)` ฟอร์ม ชื่อ/ต้นทุน/ราคาขาย/จำนวน. บริการ → `addCustomSvc` (เดิม). สินค้า → `regCustomProd` สร้างเรคอร์ดใน `DATA.products['CUSP-…']` (`custom:true`, latest=avg=std=ต้นทุน) เก็บ localStorage `slc_custom_prod`. การ์ดสินค้าแสดงช่อง "ต้นทุน/ชิ้น (ใส่เอง 🆕)" แก้ได้ — แก้แล้วราคาขายคงเดิม (ปรับ Markup ฿ ชดเชย). โปรที่บันทึกพก `custom:{name,cost}` ใน `p.prods[]` เปิดได้ในทุกเครื่อง (loadPromo ลงทะเบียนให้ใหม่).
- ค้าง: สินค้าใหม่ไม่ถูกรวมใน export "ชื่อสินค้า"/PO; ถ้าจะถาวรต้องเพิ่มเข้า master (bom_overrides / Odoo).

## Tabs ภาพรวมราย Type + ลูกค้า & Density removed from the tab bar (2026-10-09, owner)
เอาปุ่ม tab ทั้งสองออก (เหลือ 6 tab: กลุ่ม Product · รายบริการ · **จำลองโปรโมชั่น (เปิดเป็นหน้าแรก)** · 🏥 ศัลยกรรม/รพ. · 📚 ประวัติโปร · 💼 ค่าธรรมเนียม (DF)). `<section id="overview">` และ `#traffic` ยังอยู่แต่ `hidden style="display:none"`; `renderOverview()`/`initTraffic()` ยังรันเข้า section ที่ซ่อน (ไม่มี error). ลิงก์ "ไป Density" ในรายละเอียดโปรถูกซ่อนเมื่อไม่มี tab. คืนค่า: ใส่ปุ่มเดิม (overview ให้ class `tab active` และถอด `active` ออกจาก sim/#sim) + ลบ `hidden`. ปีที่เลือก/KPI หัวหน้ายังอยู่เหนือ tab ตามเดิม.
**บทเรียน deploy:** ห้ามสั่ง `cp` ไฟล์เข้า staging พร้อมกับ `device_commit_files` ใน block เดียวกัน (race → ไฟล์เก่าถูกเขียน, เจอ 2026-10-09) — ส่งทีละขั้น แล้ว stage กลับมาเทียบขนาด.

## 2026-10-09 (2) History: top group overview removed + sortable footer · 💹 ตลาด & ยอดขายรายบริการ
- **ลบ "ภาพรวมกลุ่ม" ด้านบนตารางประวัติ** (`#histGrpSum` ถูกซ่อนตลอด; `renderHistGrpSum` ยังอยู่แต่ไม่ถูกเรียก — ซ้ำกับสรุปท้ายหน้า). ตารางประวัติหลักกดหัวคอลัมน์เรียงมาก→น้อย/น้อย→มากได้ทุกคอลัมน์อยู่แล้ว (`HS`, `setHistSort`); ตารางกลุ่มในสรุปท้ายหน้า (`#histFootSum`) กดหัวเรียงได้ด้วย (`HFS`, localStorage `slc_hfs`, ▲▼).
- **การ์ด `#svcMktBox` / `renderSvcMarket()`** (ใต้ราคาคู่แข่งในหน้าจำลอง, เรียกจาก renderSim): ต่อบริการ 1 บล็อก — (1) คู่แข่ง **5 ราย** จาก `market_prices.json` (`fiveComps`: 1 คลินิก = ประกาศล่าสุด, เรียงตามราคา/หน่วยของเรา แล้วเลือกกระจาย ต่ำ→สูง; ราคา = pu × mult จาก `mktOf`) + ราคาเรา (ปกติ/ในโปร) และ % จากกลางตลาด, ลิงก์ที่มา; (2) **ยอดขายจริง** จาก Revones/JO ตามปีที่เลือก: มูลค่า ฿, จำนวนครั้ง (JO), หน่วย, ลูกค้า, เฉลี่ย/เดือน (`campBase`) + อันดับเทียบทุกบริการที่มียอด (`svcRanks`) → tier (Top10%/Top25%/กลาง/น้อย); (3) **ข้อสรุป**: ถูกกว่าตลาด >10% + ขายดี → "ปล่อยได้ถ้า CM/หน่วย > 0" (CM/หน่วยโดยประมาณ = (alloc×(1−Others%)−วัสดุ−DF)/qty); ถูกแต่ขายไม่ดี → ลดไม่ช่วย; แพงแต่ขายดี → ไม่ต้องลด ฯลฯ.
- ข้อมูลตลาดครอบคลุม 27 key (MKT_RULES). บริการที่ไม่มีใน market_prices.csv จะบอกว่าไม่มีข้อมูล (ขอให้ Claude ค้นเพิ่มแล้วเติม csv → `build_market.py`). บางคีย์มีคู่แข่ง <5 ราย (เช่น Hydrafacial 2, Venus 2) จะเตือนว่าไม่ครบ.

## ⚠ Data-source rule from the owner: Q2 + JO_Inventory xlsx = STRUCTURE ONLY, cost truth = Odoo (2026-10-09)
Owner (looking at the RUN.bat log lines `Q2 : …Q2 - Y2025 Peak (1).xlsx` / `JO inv: …3_JO_Inventory_Detail_JO ปี 2026.xlsx`): **both files are out of date — keep them only as structure**; cost must come from **Odoo** and revenue/volume from the **Revones `Jo_Master_data.parquet`**.
What the code actually does today (verified 2026-10-09 in `build_margin_data.py` / `cost_engine.py`):
- `Q2 - Y2025 Peak (1).xlsx` sheet `Unit Cost` → STANDARD basis (IN→price) + Q2 back-test reference. Old (2025).
- `3_JO_Inventory_Detail_JO ปี 2026.xlsx` → **ACTUAL / AVERAGE / mode / min / max cost bases, observed qty per JO (unit split), JO stats, `years.cost=['2026']`**. Latest material draw date in it = **2026-07-31** (6,407 products; 517 of them last drawn Jul-2026) → stale vs today. It is still the DEFAULT cost basis (`#costBasisSel` = "act") — i.e. the app is NOT yet using Odoo as default.
- `Jo_Master_data.parquet` (Rental/data, 24 columns, 1.30 M rows, fresh) = Revones revenue / sessions / service mix / customers ONLY (`rc_amount_plan_a`, `ServedSessionConvert`, `ServiceID`, `CustomerID`, …) — **it has no material-cost column**, so it cannot supply cost.
- Fresh cost source = **Odoo `purchase.order.line`** (`odoo_purchase.py` → `purchase_price.json`, paid-unit rules for FOC/No-Payment) — selectable basis "ราคาซื้อ Odoo · ล่าสุด/เฉลี่ย/Max/Mode"; BOM structure (qty per service) still from `20260717_FinalBom.xlsx`.
Rule going forward: treat Q2/JO_Inventory as read-only structure/reference (do not refresh them, do not trust their prices); any new cost logic should read Odoo. **Decision (resolved 2026-10-09):** Odoo PO price is now the default basis, fallback to JO-inventory per material — see the next section.

## ✅ Default cost basis = ราคาซื้อ Odoo, fallback JO Inventory per material (2026-10-09, owner confirmed)
Resolves the "open decision" in the Data-source rule above. On load (after `PURCH` is read) `basis` = **`po`** when `purchase_price.json` has prices (`PURCH.n>0`), else `act`. The owner's own pick is remembered in localStorage `slc_basis` (restored if valid; `po` only when PO data exists). The dropdown label reads "🧾 ราคาซื้อ Odoo (ค่าเริ่มต้น · ไม่มี PO → JO)"; picking it toasts the fallback rule.
**Fallback is per material, already built in:** services → `lineCostNow` multiplies a BOM line by PO÷JO-latest only when that line's codes have BOTH prices (`poLineRatio`), otherwise the line keeps its JO-inventory cost (ratio 1); products → `prodCost` uses `priceOfBasis('po')` else JO latest/avg/std. `poCoverage(s)`/`poBadge` (the green/red tag on each service card) shows what % of a service's material cost is PO-priced — the rest is still the old JO price (inventory file ends 2026-07-31).
Check run (400 services with BOM, cloud copy of data): 297 change under Odoo, 46 unchanged (PO≈JO), 57 have no PO at all (full JO fallback). PO price still follows `#poModeSel` (ล่าสุด/เฉลี่ย/Max/Mode) and the VAT tick. Old saved promos keep the basis they were saved with (`p.basis`); new ones save `po`.
Not changed: pipeline margin_data (b_cm / overview KPIs / history CM) still computed from JO actual at build time — only the simulator uses the selectable basis. If the owner wants the pipeline itself on Odoo cost, `build_margin_data.py` must read `purchase_price.json` (not done).

## Manual product cost + simulate-tab cleanup (2026-10-09, owner: "SO.5 มีชื่อแล้วแต่ไม่มีต้นทุน … ใส่ใน BOM Overrides ก็ได้")
- **Product cost override per code** (`MAN_KEY='slc_cost_manual'`, `MAN_SEED`, `loadManCost/setManCost`, `p._man`): `prodCost()` returns `p._man` first
  (label "ใส่เอง"). A product card shows an editable "ต้นทุน/หน่วย (ใส่เอง ✍️)" input whenever the system cost is 0 or a manual cost exists;
  clear (0) = back to Odoo/JO. Stored in the browser only (localStorage) — seed defaults live in code so every browser starts with them.
- `MAN_SEED` (owner quote sheet, per piece incl. VAT): S50005-01 Toner 228 · S50003-01 Moisture Cream 222 · S50004-01 Melasma 1 259 ·
  S50002-01 Melasma 2 570 · S50006-01 Suncap 360 (Melasma1/Suncap code mapping by name — S6000x variants are NOT seeded; type them in).
- Not yet in `bom_overrides.csv`/RUN.bat (that file is per SERVICE material, not product price) — to make it permanent for the pipeline, add
  a product-cost CSV read by `build_purchase.py`. Asked owner.
- Simulate tab: removed the "Service ใหญ่ใน Package นี้" caption + "ดูภาพรวม Package ในประวัติโปร" link (chips only) and the whole `#grpBox`
  overview (`renderGrpBox` returns early; group overview = History tab).

## History: editable last comment + resizable columns (2026-10-09, owner: "ช่องความเห็นล่าสุด พิมพ์แก้ไขได้ … save ล่าสุดกี่โมง by ใคร / ยืด หุบ column")
- **Last comment cell** (`lastCommentEditHTML`, `saveLastComment`): textarea with the latest `comments[]` text + "โดย" input (`slc_cmt_by`) + 💾 button
  (appears only when changed; Ctrl+Enter also saves). Saving edits the last comment in place: `editedAt`, `editedBy`, old text pushed to `rev[]`
  (history kept). No comment yet → creates kind "หมายเหตุ". Meta line under the box: "✏️ แก้ล่าสุด <date time> · by <name>" or "บันทึก … · by …".
  Detail panel comment table shows the same ✏️ marker. `p.updated` bumps and `sig` is cleared.
- **Columns** (`HCOLS`, `histCols`, `hcApply`, key `slc_hist_cw`): table is `table-layout:fixed` with a `<colgroup>`; drag the right edge of any header
  to resize (min 60 px), double-click the edge to collapse (26 px, content hidden) / expand; "↔ รีเซ็ตความกว้างคอลัมน์" button resets. Inline inputs in
  cells are now `width:100%` (were fixed px). Widths are per-browser (localStorage).

## History status "Finance ขอเจรจา" (2026-10-09, owner request)
Status list is now ร่าง → ส่งหัวหน้าแล้ว → **Finance ขอเจรจา** → อนุมัติ → (ไม่อนุมัติ) → ใช้งานจริง → ยกเลิก. Edit in `HS_STATUS` (filter + sort order) and the
row `<select data-st>` list in `renderHist`. Summary mail `promoResult` shows it as "Finance negotiating" (blue tag). It does not change approval counts
(not อนุมัติ/ไม่อนุมัติ). Existing promos are unaffected.

## History: Finance-proposed price column + summary mail column (2026-10-09, owner: "ไม่ผ่าน แต่ Finance เสนอ xxx บาท เป็นอีก column")
- New history column **"Finance เสนอ ฿"** (after ราคาขาย; `p.finOffer`, `finOfferAt`, `finOfferBy`): numeric input per row, Enter/blur saves, empty clears.
  Placeholder = simulator's suggested Finance price `p.finPrice` when present (NOT used in the mail unless typed). Sortable (`hsVal` key `fin`),
  part of the resizable `HCOLS` (18 columns now — keep header/row/colgroup counts equal; error-row colspan 11, empty-row colspan 18).
- Summary mail (`mailBulkHTML`/`mailBulkText`): extra right-aligned column **"Finance proposal"** (price in teal, "—" when none); plain text adds
  " · Finance proposes THB x". Group header colspan 4. Result colour unchanged (e.g. red "Not approved" + proposal column beside it).
- Single boss mail (`MAIL.boss`) not changed.

## Summary mail v4: Status + Latest comment columns (2026-10-09, owner: "เอา Result ออก ใช้สถานะแทน … เพิ่ม column ความเห็นล่าสุด")
- `mailBulkHTML` columns now: Package › Service group › Service · Price · **Status** · Finance proposal · **Latest comment** ("Result" removed).
  Status = the history สถานะ text verbatim (`promoStatusTag`): ไม่อนุมัติ red · อนุมัติ/ใช้งานจริง green (amber + "(มีเงื่อนไข)" when the latest approval
  comment is อนุมัติแบบมีเงื่อนไข) · Finance ขอเจรจา blue · ร่าง/ส่งหัวหน้าแล้ว/ยกเลิก grey. Latest comment = last `comments[]` text (`lastCmtText`, uses edited
  text) + "— by name"; "—" if none. Plain-text version: "Status: … · Finance proposes THB … · Comment: …". Group header colspan 5, total row 5 cells.
- `promoResult()` still exists (used for colours / conditional detection). Single boss mail untouched. No cost/CM in the mail (owner rule).

## History status auto-save (2026-10-09, owner: "เปลี่ยนจากไม่อนุมัติเป็นอนุมัติ ให้ auto save เลย")
Changing the สถานะ dropdown in a history row now saves immediately (no button): sets `status`, `statusAt`, `statusBy` (name from `slc_cmt_by`), appends
`statusLog[]` `{at,by,from,to}`, bumps `updated`, clears `sig`, writes localStorage, shows toast "✓ บันทึกอัตโนมัติ · id: from → to · time · by name", re-renders (footer
summary / filter counts refresh, scroll kept) and flashes the row green. A small "✓ date · name" line sits under the dropdown. Before this, the status was saved
silently with no feedback and no refresh. Other inline edits (name, cat, group, company, Finance ฿, comment) already save on change/blur — the comment still needs 💾.

## Head-of-Sales price-check mail follows History status (2026-10-09, owner: "ทำไม Body mail ยังเป็นไม่ผ่าน ทั้งๆที่ฉันใส่อนุมัติแล้ว")
`mailNegoBulk()` (the 🤝 "ส่งเมลหน้า…/ผลตรวจราคาโปรโมชั่น" mail to Head of Sales + Burger) used to take the verdict ONLY from `promoReprice()` and, on send, force every
rejected promo to status ไม่อนุมัติ — overwriting the owner's own อนุมัติ. Now:
- Classification: `isAppr(p)` (status อนุมัติ / ใช้งานจริง) counts as ผ่าน even if the computed CM fails; subject/head counts (ไม่ผ่าน · ปรับราคา · ผ่าน) follow that.
- Columns (HTML, `<colgroup>` 27/13/12/14/34): **โปรโมชั่น · สถานะ · ราคาเดิม · ราคา Finance เสนอ · เหตุผล**. สถานะ = history status via `promoStatusTag` (coloured cell).
  ราคา Finance เสนอ = typed `p.finOffer`, else the computed adjust price (`r.F`) only for non-approved, non-rejected, non-pass promos; blank when passed/approved/rejected.
  เหตุผล = computed reason (+ 💬 latest comment); for approved promos = status + latest comment (the conditions). Plain text mirrors it (สถานะ / Finance เสนอ / เหตุผล / ความเห็น).
- On send, only promos still ร่าง/ส่งหัวหน้าแล้ว that are rejected flip to ไม่อนุมัติ (logged in `statusLog` by "auto (mail)"); any status the owner set is never touched.
- Burger's "key the sales code" list = pass OR อนุมัติ/ใช้งานจริง.

## 🤝 Revenue-split model — Lumie / SLC (2026-10-09, owner: "ธุรกิจมี Change Model … เงินเข้า Lumie 45% และ Lumie รับผิดชอบค่า TikTok · SLC 55% รับผิดชอบ Inventory, DF, Other … ทำเป็น Option")
- **Option per promo**: select `#revModel` next to the company box — 🏢 Model เดิม (single, default, numbers byte-identical to before) / 🤝 Model ใหม่ (split) + `#lumiePct` (default 45, 1–90).
  Remembered in localStorage `slc_revmodel`; saved with every promo (`model`, `lumiePct`, `lumieRev`, `lumieCm`) and restored by `loadPromo`; old promos load as single.
- **Math (owner's answers: CM% base = SLC revenue; DF & Others stay % of the FULL price)**: k = 1 − s.
  SLC CM = k·P − material − DF − Others (+ partner payback) — **no TikTok fee**; SLC CM% = CM ÷ (k·P). Lumie CM = s·P − TikTok fee (Lumie pays it). Two-company total = the old single-model CM (verified, also with TikTok on).
- **Engine**: `splitS()` (reads the DOM), `kOf(p)` (saved promo), `slcK()`; `simParams()` returns `{k,split}`; `cmAt(P,q)` uses `q.k` (revenue factor, TikTok skipped when k<1). Every "CM% = target" solver divides by k:
  `minPriceFor`, break-even `Pt`, discount test `cmdp`, `curvePeak(...,k)` (curve/Finance price), `promoReprice(p)` (history / price-check mail; `cmpP/cmpF` ÷ (P·k)), `mailNego` text. `renderSim` shows a 🤝 box `#splitBox`
  (Lumie / SLC / total lines), waterfall rows "− ส่วนแบ่ง Lumie" and "= รายได้ SLC", donut on SLC revenue, per-service CM% ÷ (alloc·k); print sheet (`buildPrintSheet`) has the same rows.
- **History**: promo detail shows tag "🤝 Lumie 45% / SLC 55% · Lumie CM ฿…"; group/footer summaries (`grpSummary`, `renderHistFootSum`) weight CM% by SLC revenue (price·k), so mixed groups stay comparable.
- **Known limits**: `cmAtPrice` (branch analysis) still uses the single-model cost view; TikTok panel still lets you configure the fee (it is shown as Lumie's). Single-service views are unaffected when model = single.
- **2026-10-09 cards follow the split model**: 💹 market/sales card (`pc()` = `u/(x*slcK())`, peak `pk.u/(pk.x*slcK())`), campaign planner (`cmp=CMp/(P*q.k)`, `cmN=CMn/(Pn*q.k)`) and CAPM card (uses `cmAt`, k-aware) now report CM% on SLC revenue (k·P). Single model unchanged (k=1).

## 🐞 DF คงที่ ฿/หน่วย กลับมาเป็นช่องกรอกในการ์ดบริการ (2026-10-09)
- Bug: `feeBaht` (ค่ามือ/TF จาก fee master เช่น ฿80/หน่วย) ถูกบวกใน Doctor Fee ฝั่งขวา (`lineDF = feePct%×… + feeBaht×qty`) แต่ฝั่งซ้ายมีแค่ข้อความเตือน + ปุ่ม "ล้างเป็น 0" → มองไม่เห็นที่มาของ DF.
- แก้: การ์ดบริการ (`renderSimLines`) แสดงช่อง **"DF คงที่ ฿/หน่วย"** (`data-f=feeBaht`, แก้ได้, แสดง "รวม ฿" = feeBaht×qty) เมื่อ `it.feeBaht>0` หรือ master `fd.baht>0` (ตั้งเป็น 0 แล้วช่องยังอยู่ เพื่อใส่กลับได้). ปุ่ม `data-clrbaht` ถูกถอดออก (handler เหลือไว้ไม่มีผล).
- ช่องนี้ใช้ handler generic เดิม (`it[f]=+inp.value`) — ไม่กระทบโปรที่บันทึกไว้.

## 🧹 ตัดรายการ chip ✓/✗ ใต้ช่อง Service ใหญ่ (2026-10-09)
- เจ้าของ: รายการ ✓/✗ ชื่อ·ราคา·CM% ของ Service ใหญ่ในแพ็กเกจ "เกะกะ" → `renderPkgChips()` ตอนนี้ซ่อน `#pkgChips` และคืนค่าทันที (ไม่วาดอะไร). ดูภาพรวมได้ที่แท็บประวัติโปร. ฟังก์ชันยังถูกเรียกอยู่ (no-op) จึงไม่กระทบ flow อื่น.

## 🛍 สินค้าพ่วง: ช่อง DF % + DF คงที่ ฿/ชิ้น เหมือน Service (2026-10-09)
- `simProds[]` เพิ่มฟิลด์ `dfPct` (Doctor Fee % ของรายได้ปันส่วน) และ `dfBaht` (฿/ชิ้น), ค่าเริ่มต้น 0; แยกจาก `feePct` เดิม (= "ค่าแนะนำ+Comm %"). โปรเก่าที่ไม่มีฟิลด์ = 0 (ไม่พัง).
- สูตร: `lineDF = (feePct+dfPct)/100 × alloc + dfBaht × qty` (renderSim); `simParams()` → f += (feePct+dfPct)/100 สัดส่วนน้ำหนัก, `Cflat += dfBaht×qty`. แถวตาราง/พิมพ์แสดง % รวม และ ฿ คงที่.
- บันทึก/โหลดโปร (`snapshotPromo`/`loadPromo`) เก็บ `dfPct`,`dfBaht` ใน `prods[]`. ทดสอบ: DF 10%+฿5×2 ชิ้น → CM ลดตามที่คาด, snapshot เก็บค่า.

## 💰 ราคาขาย JO ล่าสุด + 👥 แท็บราคาพนักงาน + แก้พิมพ์ % สินค้าพ่วง (2026-10-14)
- **`joPriceInfo(s)` / `joPriceBoxHTML(s)`**: กล่องในการ์ดบริการ (simulator + staff tab) แสดง "ราคาขาย JO ล่าสุด" = ราคาของปีล่าสุดใน `s.years` ที่มี JO (ปี · จำนวน JO), fallback `s.price`; ต่อด้วย median / P10–P90 (`price_stats`) และ Odoo list price. ไม่มีราคา → ข้อความ "ไม่มีราคาขายใน JO / Odoo".
- **แท็บ `👥 ราคาพนักงาน` (`#staff`, `initStaff/renderStaff/stUpdate/stCalc`)** — mini-simulator ช่องทางคลินิกเท่านั้น (ไม่ใช่ clone เต็มของ #sim): ค้นหาหัตถการ → จำนวน, ราคาปกติ/หน่วย (default = JO ล่าสุด แก้ได้), **Discount %** รวม (`#stDisc`) + override ต่อบรรทัด (ว่าง = ใช้ค่ารวม), Others % (`#stOth`, default 10). ราคาพนักงาน = ปกติ × (1−disc). CM = รายได้ − วัสดุ (`effCost`) − DF (`feeDefaults`: dfPct% [บน rev−mat ถ้า dfNet] + ฿คงที่ + nurse/therapist) − Others. **ไม่มี TikTok / ค่าแนะนำ / Lumie split**. state เก็บ localStorage `slc_staff` (disc, oth, items). ยังไม่บันทึกลงประวัติโปร/ไม่มีเมล/พิมพ์ (ถ้าต้องการให้ถามเจ้าของ).
- **Bug พิมพ์ % ยากในสินค้าพ่วง**: handler `input[data-i]` ของ `renderProdLines` เรียก re-render ทั้งการ์ดทุกครั้งที่พิมพ์ → focus หาย (พิมพ์ 12.5 ไม่ได้). แก้เป็น update ค่า + อัปเดตเฉพาะ `.psell` + `fillAutoPrice/renderSim` โดยไม่สร้าง DOM ใหม่. ทดสอบ type '12.5' ได้ครบ.

## 👥 Staff tab v2: DF หมอ/Therapist/Nurse, ผู้ขอราคา, ปัดราคาขึ้น, ตัดกล่องรายได้ (2026-10-15)
- ต่อบรรทัดมีช่อง **DF หมอ %**, **DF หมอ ฿/หน่วย**, **DF Therapist ฿/หน่วย**, **Nurse Fee ฿/หน่วย** (`stDefaults` ดึงค่าเริ่มต้นจาก `feeDefaults`; แก้แล้วเก็บเป็น override `it.dfPct/dfBaht/thr/nur`). DF รวม = หมอ% (บน rev หรือ rev−mat ถ้า dfNet) + ฿คงที่ + Therapist + Nurse (×จำนวน). สรุปขวาแสดง "DF รวม".
- **รายชื่อพนักงานที่ขอราคา** `#stWho` (textarea, เก็บ `slc_staff.who`) แสดงใต้สรุป.
- ตัดกล่อง "รายได้" ออก (ซ้ำกับราคาพนักงาน). ราคาพนักงาน/หน่วย **ปัดขึ้น** (`stRoundUp`): ตัวเลือก `#stRound` — อัตโนมัติ (<1k→10, <10k→100, <100k→1,000, ≥100k→10,000; default), ไม่ปัด, 10/100/500/1,000/5,000/10,000. ใช้ราคาที่ปัดแล้วคิดรายได้/CM; โชว์ "(ก่อนปัด ฿…)" และส่วนลดจริงในสรุป (ปัดขึ้นทำให้ลดจริงน้อยกว่าที่ใส่). ตัวอย่าง 55,384 → 56,000.

## 📌 Oligio X tip pinned to PO2511-0122 (2026-10-14)
- Owner: ราคาต้นทุน Oligio X ที่เคยเคาะ ≈ **5.18** (ไม่ใช่ 3.50 ของ JO และไม่ใช่ 12.90/13.8 จากบรรทัด Odoo ที่บิดเพราะซื้อเครื่องแถมหัว). อ้างอิง **PO2511-0122 เท่านั้น**: ยอดรวม incl. VAT ฿10,593,000.57 ÷ 2,046,000 ชิ้น = **฿5.1774/ชิ้น (incl. VAT)**; untaxed ฿9,900,000.50 ÷ 2,046,000 = **฿4.8387 (ex-VAT)**. รหัส `FM2-79-W03005-04`.
- ทำ 2 ชั้น: (1) `build_purchase.py` → `PINNED` + `apply_pins(prices)` (ทับ ex/ex_avg/ex_max/ex_mode/incl* + `ref/refs=['PO2511-0122']`, `pinned:true`) เรียกก่อน filter/เขียน JSON ทุกครั้งแม้ไม่มีแหล่งอื่น; (2) `index.html` `PIN_PO` ใช้ซ้ำหลังโหลด `PURCH` (ถ้า JSON เก่า/ไม่มี ก็ยังได้ค่านี้ทันที). ทุกโหมด PO (ล่าสุด/เฉลี่ย/Max/Mode) ได้ค่าเดียวกัน; ฐาน JO ยังเป็น 3.50 ตามข้อมูล JO.
- เพิ่มรหัสอื่นที่ต้อง pin ได้ที่ `PINNED` (py) + `PIN_PO` (html) — ต้องแก้ทั้งสองที่ให้ตรงกัน. หมายเหตุ: ตัวเลขเก่า 12.90/13.80 ในหัวข้อ "Cost recheck" ด้านบนเป็นประวัติ ไม่ใช้แล้วสำหรับรหัสนี้. Anchor ที่ต้องเช็กหลังแก้ pipeline: Oligio X (Odoo basis, incl VAT) = 5.18.

## 💾 Staff price: Save + 📒 ประวัติราคาพนักงาน tab (2026-10-15)
- แท็บ 👥 ราคาพนักงาน มีปุ่ม **💾 บันทึก** (`stSaveHist`) → เก็บ snapshot (ผู้ขอราคา, Discount/Others/ปัดเศษ, รายการ+DF override, ราคาปกติ/พนักงาน/ต้นทุน/DF/Others/CM) ลง `STLOG` (localStorage `slc_staff_log`), ID `ST-0001…`. ถ้าเปิดรายการเดิมด้วย 📂 (`curStId`) กด 💾 = บันทึกทับ (`upd/updBy`); ลิงก์ "🆕 เริ่มรายการใหม่" ล้างฟอร์ม. ป้ายสถานะ `#stCur`.
- แท็บใหม่ **📒 ประวัติราคาพนักงาน** (`#stlog`, `renderStLog`, clone-lite ของประวัติโปร): ตาราง ID / เมื่อไร-โดยใคร / ผู้ขอราคา / หัตถการ / Discount จริง / ราคาปกติ / ราคาพนักงาน / CM / **สถานะ** (ใช้ `HS_STATUS` เดียวกับประวัติโปร, เปลี่ยน = auto-save เก็บเวลา+ผู้เปลี่ยน+`statusLog`) / **ความเห็น** (พิมพ์แล้ว Enter หรือกดบันทึก → append `comments[]` เวลา+ผู้เขียน, แสดงล่าสุด) / 📂 เปิดกลับไปแก้ / 🗑 ลบ (confirm). ค้นหาตาม ID/ผู้ขอ/หัตถการ/สถานะ + ⬇ CSV (`staff_price_history.csv`). ชื่อผู้ใช้ = `slc_cmt_by` (ตัวเดียวกับประวัติโปร, default Veerachai).
- ข้อจำกัด: เก็บในเบราว์เซอร์เครื่องนี้เท่านั้น (ไม่แชร์ข้ามเครื่อง); ยังไม่มีเมลสรุป/ใบพิมพ์/ราคา Finance เสนอ/คอลัมน์ resize สำหรับประวัติพนักงาน (ถามเจ้าของก่อนทำ).

## ✉ ขออนุมัติ CFO — ติ๊กเลือกรายการในประวัติราคาพนักงาน (2026-10-15)
- แท็บ 📒 ประวัติราคาพนักงาน: คอลัมน์ checkbox (+ เลือกทั้งหมด `#slAll`), state `stSel` (Set ของ ID, คงอยู่ตอน re-render, ลบ ID ที่ถูกลบ), ปุ่ม **✉ ขออนุมัติ CFO (n)** (`#slCfo` → `stMailCfo`). ไม่ติ๊ก = toast เตือน.
- Modal: ช่อง **ถึง (อีเมล CFO)** (`#cfoTo`, จำใน localStorage `slc_cfo_to` — แอปไม่รู้อีเมล CFO จึงเว้นว่างให้พิมพ์ครั้งเดียว), CC = `MAIL.bulk.cc` (Louis + Oak). ปุ่ม: ⬇ สคริปต์ส่ง Outlook (`outlookPS1`), 📋 คัดลอกฉบับสวย HTML (`copyRich`), 📋 ข้อความธรรมดา, ✉ mailto.
- เนื้อเมล `stMailHTML/stMailText`: Dear Khun CFO + ตาราง Ref · ผู้ขอราคา · หัตถการ×จำนวน · ราคาปกติ · Discount จริง · ราคาพนักงาน · CM(฿/%) · ความเห็นล่าสุด + TOTAL; subject `[Finance] Staff price approval request — N requests — date`.
- เมื่อกดส่ง/คัดลอก: สถานะ "ร่าง" → "ส่งหัวหน้าแล้ว" อัตโนมัติ (บันทึก `statusLog` มี note 'ส่งขออนุมัติ CFO'); สถานะอื่นไม่ถูกเปลี่ยน. ทดสอบ: ติ๊ก ST-0001 + ST-0003 → เมลมีเฉพาะ 2 รายการ, ST-0002 ยังเป็น "ร่าง".
- ยังไม่ทำ (ถามเจ้าของ): ส่งเมลขออนุมัติโปรโมชั่น (ประวัติโปรปกติ) ถึง CFO แบบติ๊ก — ตอนนี้ทำเฉพาะราคาพนักงาน; อีเมล CFO ตายตัวใน `MAIL`.

## 💹 ประวัติโปร: "ถ้า Sales ยอมใช้ราคา Finance" คำนวณ CM ใหม่ + บันทึกในที่เดียว (2026-10-19)
- ใต้ช่อง **Finance เสนอ** ในตารางประวัติโปร (`finPreviewHTML`) แสดง "ถ้าใช้ ฿F: CM x% · ฿cm · ✓ ผ่าน/✗ ต่ำกว่าเป้า" โดยไม่ต้องเปิดโปรกลับไปตัวจำลอง. F = ราคาที่พิมพ์ในช่อง Finance เสนอ (`finOffer`) ไม่งั้นใช้ราคาแนะนำจากตัวจำลอง (`finPrice`); ซ่อนเมื่อ F = ราคาปัจจุบัน. ปุ่ม **✓ Sales ยอมรับ → บันทึก** (`finUse`, confirm ก่อน) เขียนทับราคา+ตัวเลขที่ขึ้นกับราคาในโปรนั้น (`promoApplyPrice`) แล้ว `saveHist()` ทันที; เก็บของเดิมใน `p.finAccepted` (price/cm/cmp/df/others/ttFee/pass/lumie*) + `p.priceLog[]` (เวลา/ผู้ทำ/ราคา/note) และมีลิงก์ **↩ คืนราคาเดิม** (`finUndo`). **ไม่เปลี่ยนสถานะ** (เจ้าของตั้งเอง).
- **`promoModelAt(p,x)`**: คำนวณจากสแนปช็อต — slope ต่อราคา = Σ(สัดส่วนน้ำหนักราคา × (DF% + Comm%)) (+DF% สินค้า) + Others% ; DF ฿คงที่/nurse/therapist คงที่ ; TikTok ผ่าน `ttFeeRows` (ศูนย์ใน split model; Lumie จ่าย) ; ใช้ residual ให้ตรงกับ CM ที่เก็บไว้ที่ราคาเดิมพอดี. รองรับ model split (`kOf`, CM% = CM ÷ (k·x), `lumieRev/lumieCm` อัปเดต).
- ทดสอบ Playwright: ราคา ×1.12 เทียบกับตัวจำลองจริง (ตั้ง pkgPrice เป็น F) → CM ต่างกัน 0.00 บาททั้ง single และ split; ใช้ราคา/คืนราคาเดิมกลับค่าเดิมครบ. คอลัมน์ Finance กว้างขึ้น 110→150px.
- **อัปเดต 2026-10-19 (ต่อ)**: กด ✓ Sales ยอมรับ → เปิด modal พร้อมช่อง **📝 หมายเหตุที่มาของราคา** (default "Sales ตกลงทางไลน์ วันที่ <วันนี้>", แก้ได้) แทน confirm เดิม; หมายเหตุเก็บใน `p.finAccepted.note` + `p.priceLog[].note` และแสดงใต้ "✅ ใช้ราคา Finance แล้ว". **สถานะไม่ถูกเปลี่ยน** (เจ้าของยืนยัน: คำนวณ margin อย่างเดียว เขา decision เอง) — ห้ามเพิ่ม auto-status ตรงนี้. ทดสอบ: สถานะ 'Finance ขอเจรจา' คงเดิมหลังยอมรับ.
- ข้อจำกัด: ถ้าราคาที่เปลี่ยนส่งผลต่อ cap ของค่าธรรมเนียม TikTok แบบไม่เชิงเส้น คำนวณผ่าน `ttFeeRows` แล้ว (ตรง); ส่วนลดรายบริการ/ราคารายบริการในสแนปช็อตไม่ถูกแก้ (ปันส่วนจะคำนวณใหม่ตอนเปิดโปรในตัวจำลอง).

## 📦 Surgery tab: second source = Revones Master Package (active only) beside the JO case book (2026-10-21)
Owner: *"Feature ศัลยกรรม/รพ ปกติ Data เอามาจาก JO ใช่ไหม ขอเพิ่มอีกช่องทางนึงคือ Master Package (clinic.revones.com/smartclinic/en/MasterPackage)
… จะได้รู้ราคาที่มันขาย และ Service ที่ทำ เพื่อคำนวนต้นทุนได้แม่นขึ้น · ใช้สถานะ 'ใช้งาน' เท่านั้น · ข้อมูล JO เดิมไม่ต้องลบ เก็บไว้เปรียบเทียบ"* (ตัวอย่าง Motiva Preserve Set: (PR) ฿320,000 / (RV) ฿310,000, 5 ส่วนประกอบ).
- **Revones endpoints (read-only, same calls the page makes; need the logged-in session + CSRF meta `_token` as `X-CSRF-TOKEN`)**:
  `POST package_search {p_CatID:''}` → every package (7,203; fields packageid, packagename, packageprice, productpricetotal, packageremark,
  **isvoid** (0 = "ใช้งาน" → 3,289), startdate, enddate, packagecategoryname, packagegroupname, packagestypename …);
  `POST packageproduct_search {p_packageid}` → components (productid = ServiceID / product code, productname, **transtype SV|PD**, qty,
  **packageunitprice = the LINE's share of the package (Σ = package price; NOT per unit — Botox Hutox 50 u → 2,900 = whole line)**,
  mpl_perunit (normal list price / unit), unitname, fix_qty, isvoid, discount …). Never call package_add/edit/delete/packageproduct_add/delete.
- **Load**: Revones answers a component call in 1–6 s and returned **HTTP 520** when hit with 4 parallel calls in office hours (2026-10-21).
  Use ≤ 2 parallel + 0.4 s pause + back-off; full pull of 3,289 active packages ≈ 1–2 h → run after hours.
- **Pipeline**: `tools/revones_master_package_export.js` (paste in Chrome DevTools console on the MasterPackage page; `ONLY_TYPE` filter) →
  downloads `master_package_raw.json` → put in `data/revones/` → `build_master_package.py` (RUN.bat, after build_cost_override) →
  `public/master_package.json` {generated, src, n, n_lines, n_missing, failed, pk:[{id,name,price,mpl,remark,cat,grp,type,start,end,
  lines:[[code,name,transtype,qty,line_price,mpl_per_unit,unit,fix_qty]]}]} — active packages that have fetched components only
  (`n_missing` = active packages whose components were not fetched). `build_standalone.py` inlines it as `window.MASTERPKG_DATA`.
- **First pull (2026-10-21, via Claude in Chrome, partial)**: 1,120+ of 3,289 active packages (all SLCH fetched first; SLCC 444, Hair 43,
  S'rene 0). Re-run the exporter after hours for the rest.
- **App (`#surgery`)**: toggle **🧾 JO (เคสจริง) | 📦 Master Package** (`setSgMode`, localStorage `slc_sg_mode`); JO flow untouched.
  MP mode: search (`#mpSearch`, filter `#mpGrp` default SLCH Package) → `openMP` → card (price, MPL total + discount, # lines,
  missing-cost count, CM) + same-name packages in other channels ((PR)/(RV)/…) + components table (on/off, qty, allocated price, MPL,
  **editable cost/unit, DF %, DF ฿/unit**, line CM after Others) + "🧾 เทียบกับ JO" (JO median price / bill / material for component
  ServiceIDs that have JO cases, link to open in JO mode). Right card (`renderMPQuote`): editable package price (re-allocated pro-rata),
  Others %, CM waterfall, ⚠ when services have no cost. **➡ ส่งเข้าตัวจำลอง** (`mpToSim`) = one typed service per line → CM matches exactly.
- **Cost defaults (`mpLineDefault`)**: SV → JO case avg material (`surgery.json`, same ServiceID; ⚠ that is the whole JO's materials — the
  card warns when ≥ 2 lines take it, possible double count) → BOM `effCost` → 0 ⚠ (type it, e.g. implant / hospital). PD → `prodCost`
  (most Revones product codes `IN…` are not in DATA.products → ⚠). DF → `feeDefaults` (% on the line's allocated price + ฿ flat).
- **Bug fixed on the way**: `addCustomSvc` made ids from `Date.now()` → several services added in the same millisecond (sgToSim / mpToSim
  loops) shared one id and `byId` returned the first → the JO-mode "ส่งเข้าตัวจำลอง" could mis-price lines. Now unique (`_cusSeq`).
- Device note: the device's `build_standalone.py` / `RUN.bat` also carry `cost_override.json` → `window.COSTOVR_DATA` (build_cost_override.py)
  which is NOT in the cloud copy — always stage the device file before editing those two.

## Branding / design
Brand colour is the SLC logo cyan **#28A8C8** (`--teal`), with a pastel-luxe palette (blush/lavender/mint/
peach/sky) and soft layered shadows — the audience is the (female) executive team, so the look is elegant,
airy and premium, not corporate-flat. The SLC logo is embedded as a base64 **data URI** in the header `<img>`
(so it works offline in the standalone and after Cloudflare deploy). To swap the logo, replace that data URI
in `public/index.html` (re-encode via PIL: trim transparent bbox, resize ~140px tall, base64) then
`build_standalone.py`. Chart marks still use legible data-viz colours; pastels are UI chrome only.

## Conventions (owner's)
- "Update deploy" = write changed files back into this folder; he runs deploy himself.
- Deploy target (his pattern): Cloudflare Pages, `wrangler pages deploy public --project-name slc-margin-studio`.
- Laptop is behind an HTTPS-inspecting proxy and blocks pyarrow's _parquet.pyd — never rely on pyarrow; the
  csvparts sidecar path is the safe one.

## 🪡 2026-10-22 — Observed-BOM gap fix: Long Hair Transplant FUE (HHT0103004) was missing the Punch Needle (฿4.4k)
**Owner report**: hair transplant cost should be ≈ ฿6,800 but the card showed 1,035.59 (JO Max). JO JOLH026070142 had
`Single Window Punch Needles FM2-79-M41012-04` ฿4,391.78 that the BOM does not contain.
- **Root causes (3)**:
  1. `bom_gap.py` kept only the top-15 observed materials per service (`TOP_ITEMS`) ranked by share → the needle (53% of JOs, ฿2.4k/unit) was cut
     because many small items outrank it. Fix: `MAX_ITEMS = 45`; keep ALL rows with share ≥ GAP_SHARE (0.5) first (`core`), then fill the rest
     with rare rows ranked by **฿ per unit** (`val_per_unit` = Σ`Total Value` ÷ Σ sessions), so expensive-but-rare consumables are not lost.
  2. The service's BOM never had the needle (it is only drawn in ~53% of JOs; branches post it inconsistently: Pakkret 100%, Onnut 89%,
     LaSalle 51%, Silom 34% → likely under-recorded). Fix: owner decision → `bom_overrides.csv` row HHT0103004 / FM2-79-M41012-04, qty 1 per case, mode fix, apply Y
     (if following actual draw rate use qty 0.5625).
  3. **`qty_per_unit` denominator bug**: Σsessions was taken over ALL JOs (incl. 2025, which are not in the 2026-only JO Inventory xlsx) → every observed `qty_per_unit`
     was understated ~2–3×. Now `sess_by_svc` counts only JOs present in the inventory (`in_inv`). Needle 0.27 → 0.5625.
- **App**: `observedHTML` ฿/หน่วย falls back to `val_per_unit` (marked `*`) when no product price exists.
- **Numbers (after RUN.bat)**: HHT0103004 act cost 988.73 → 5,380.51; JO Max 1,035.59 → 5,427.38; with "💾 บันทึกช่องว่างทั้งหมด" (7 meds/consumables) ≈ +327 → ≈ 5,755.
  JO actuals: needle-JOs avg 6,556 (median 5,900); all JOs avg 4,539. Gap to owner's ≈6,800 (~1,050) still unexplained → asked owner.
- Existing 84 override rows unaffected. Observed `qty_per_unit` values on every service change ~2–3× after the next RUN.bat (expected; BOM_Gap.xlsx rows carry `val_per_unit`).
- **Open**: sibling services also lack the needle (HHT0102007 FUE เหมากราฟ ไม่จำกัด, HHT0102005, HHT0202001/HHT0203001 eyebrow FUE …) — ask owner before adding.
- **Master Package update**: full pull done 2026-10-21/22 — 3,289 active packages, failed 0, file `data\revones\master_package_raw.json` (~6.2 MB). Earlier "partial 1,120+ of 3,289" notes are obsolete.
- Files: `proj/bom_gap.py` (CRLF kept), `proj/bom_overrides.csv` (CRLF+BOM), `public/index.html`.

## ⛳ 2026-10-26 — "ใช้เพดาน" checkbox on fee caps (Commerce Growth Fee ฿199)
**Owner**: TikTok may enforce the ฿199 Commerce Growth Fee ceiling but other platforms may not → wants a checkbox to use the ceiling or not, so he can price the worst case (full 8%).
- Each fee row with a cap now has `capOn` (default true; legacy saved rows without it behave as ON). New helper `capOf(r)` returns `null` when `capOn===false` or cap blank, else the cap — used by
  `ttCalc`, `ttCellHTML`, `ttFeeRows` (promo-history/mail recompute), so break-even (`solveP`), tornado, quotes and promo snapshots all follow it.
- UI: in the "เพดาน ฿" column of the fee table a checkbox sits left of the cap number (tooltip: ติ๊ก = ใช้เพดาน, ติ๊กออก = คิดเต็มตาม %). Header renamed "ใช้เพดาน ฿". Unticked → no ⛳ badge, row text shows plain `8%`.
- `TT_DEF` cgf row: `cap:199, capOn:true`. Persisted in `localStorage['slc_tiktok_fee']` inside each row (rows / rows_lz / rows_sp, so each platform keeps its own tick). `↺ ค่าเริ่มต้น` restores ticked.
- Tested (node, ttCalc @ price 15,900): ticked → fee 199 (1 capped); unticked → 1,272 (0 capped); legacy row w/o capOn → 199. `node --check` OK.
- Note: the checkbox shows only when the row has a cap value (blank cap = no checkbox, nothing to toggle).
- File: `public/index.html` only (no Python change; no RUN.bat step needed beyond rebuilding the dist).

## 🧰 2026-10-26 (2) — Hutox DF ฿80 removed · Lazada own fee table (18.71%) · 💾 save fee tables · history tab tweaks
Owner's 6-point request, all in `public/index.html` except #3 (data).
1. **History tab group dropdown (`histGrp`)** — now ordered by the day the group was FIRST created, oldest on top, **newest at the bottom**; each option shows `· สร้าง dd/mm/yyyy` and the tooltip shows first-created + last-edited dates (`syncHistGrpUI`, uses `p.created` / `p.updated`).
2. **Hutox DF**: `NIJ011701 Botox Hutox 1 unit` carried `tx = ฿80` per unit (fee_service.csv, source "DFmaster:DF RATE SKIN+MasterService") → the "DF คงที่ ฿/หน่วย รวม ฿80" box. Owner: Hutox has NO fixed DF. `tx` blanked in `fee_service.csv` (note written in the row). It was the only row with a `tx` on a Botox service.
   ⚠ `build_fee_service.py` regenerates fee_service.csv from the HR workbook and would bring the ฿80 back — delete it again (or add a `tx` column to `fee_service_override.csv`, not supported yet).
   Reconciles with the 2026-09 "flatrisk" note (Hutox 50u −55% CM → +57%): CM of Hutox packages rises after RUN.bat.
3. **History table**: column `ประเภท` removed (header, cell, error-row placeholder; colspans 18→17). The `ทุกประเภท` filter and the category field in the simulator stay (category can still be set there).
4. **Fee tables — 💾 บันทึกค่า Fee**: new button + status line in the fee box. Drafts still autosave per keystroke (`slc_tiktok_fee`); the button snapshots all three platform tables to `slc_tiktok_fee_saved` ({at, rows:{tiktok,lazada,shopee}}); status shows `● ยังไม่เคยบันทึก` / `● มีการแก้ที่ยังไม่ได้บันทึก (บันทึกล่าสุด …)` / `✓ บันทึกแล้ว …`. `↺ ค่าที่บันทึกไว้` = back to the saved snapshot (factory if none); new `↺ ค่าโรงงาน` = built-in rates. Both act on the current platform only.
5. **Lazada**: its own `TT_DEF_LZ` (was a TikTok copy): `Shipping (Packaging) ฿10` (clinic's own box), `Commission (LazMall) incl. VAT 15.5%` (14.5% +7% VAT), `Payment Fee incl. VAT 3.21%` (3% +7%) = **18.71% + ฿10**. Source: Lazada Seller Support chat 2026-10-26 ("campaign participation adds no fee: only commission, payment, VAT"). No LSP/Flash/Payday/Commerce Growth/Affiliate rows. `saveTT` writes `lzv:2`; older saved Lazada tables (TikTok copies) are discarded on load. Helpers: `defsOf(plat)`, `mergeRows(saved, defs)`.
   Verified (browser): Lazada @ ฿999 → fee ฿196.91 = 18.71% + ฿10.
6. Shopee still starts as a TikTok copy — owner has not supplied its rates.
- Delivered: `public/index.html`, `fee_service.csv`, `CLAUDE.md`, `SKILL.md`. Run `.\RUN.bat` (fee_service.csv is read by build_margin_data), then push, Ctrl+F5.

## 🛍 2026-10-26 (3) — Lazada fee table fixed (owner confirmation)
Owner: Lazada = **Commission 15.5% + Payment fee 3.21% + Packaging ฿10** only — FIXED for now, he will say when Lazada changes; keep the "+ เพิ่มค่าธรรมเนียม" button (add custom rows) as before.
Already the shape of `TT_DEF_LZ` from (2); this round only renamed the rows to `Commission` / `Payment fee` (notes say VAT included, fixed until Lazada tells otherwise). Add-row button works on Lazada (shared `ttAdd`); ↺ ค่าโรงงาน restores exactly these 3 rows. Total ≈ 18.71% + ฿10. No data/Python change; just RUN.bat + push + Ctrl+F5.

## 🔁 2026-10-26 (4) — Saved Lazada promos did not pick up the new Lazada fee table
**Symptom (owner screenshot)**: Lazada promo opened from the history still showed the old TikTok-style rows (Mall 13.9 / Affiliate 5 / OTF 3.2 / Commerce Growth 8 …, 30.1% + ฿10).
**Cause**: `loadPromo` restores the promo's own frozen `tt.rows` snapshot (by design, so old numbers reload identically) and those promos were saved while Lazada was a TikTok copy. `saveTT`/💾 could also re-persist those rows.
**Fix**: `LZ_LEGACY=['mall','aff','otf','cgf','lsp','flash','payday']`; `mergeRows(saved, TT_DEF_LZ)` now drops those keys (keeps packaging, Commission, Payment fee and any custom rows) — applies to the working draft, the 💾 snapshot and `↺ ค่าที่บันทึกไว้`. `loadPromo` of a Lazada promo carrying legacy rows migrates them to the new table and toasts "กด 💾 บันทึกโปร เพื่อทับ (v+1)". Promos on TikTok/Shopee still reload frozen.
**Note**: the history LIST numbers (price/cost/CM%) are snapshots taken at save time and do NOT change by themselves — open the promo (✎ แก้ไข) and press 💾 บันทึกโปร to refresh it (v+1). A bulk "recalculate selected promos" button does not exist yet (offered to owner).

## 🤝 2026-10-26 (5) — Lazada: editable "Affiliate Fee" row
Owner: add an Affiliate Fee line to the Lazada table — a number he can type, edit and save.
`TT_DEF_LZ` gained `{k:'lzaff', label:'Affiliate Fee', kind:'pct', val:0, on:true}` (default 0% = not charged; ticking/typing a % charges it on GMV like any % row). It is a normal row: the checkbox turns it off, 💾 บันทึกค่า Fee stores it in the saved standard, `↺ ค่าโรงงาน` resets it to 0. Saved Lazada tables from before this change simply gain the row (`mergeRows` adds missing default rows).
Verified: Commission 15.5 + Payment 3.21 + Affiliate 5 on ฿1,000 → 23.71% + ฿10 = ฿247.10. No data/Python change.

## 🩺 2026-10-28 — Staff-price tab: "แพทย์" mode + ➕ ค่าดมยา (anaesthesia) line
Owner: (1) add a tab called แพทย์ to the staff-price page; (2) surgery has anaesthesia, priced per hour — 1st hour ฿6,500, each following hour ฿3,000 — and the STAFF price is half (6,500/2 and 3,000/2) because only half is charged.
- **Mode switch** `#stModeSeg` (👥 พนักงาน | 🩺 แพทย์) at the top of the 👥 ราคาพนักงาน page. Two independent workspaces: `slc_staff` (staff) and `slc_staff_doc` (doctors) — own lines, Discount, Others, rounding, requester list (`#stWho`, label becomes "รายชื่อแพทย์ที่ขอราคา"); mode remembered in `slc_staff_mode`. Functions: `stLoad`, `stSave` (per `stKey()`), `stSetMode`, `stModeUI`. Same calculator/DF logic in both. History (📒): rows carry `mode`; doctor rows show "🩺 แพทย์" under the ID, are searchable by the word แพทย์/พนักงาน, and 📂 เปิด switches to the right mode. CFO mail unchanged (lists both).
- **➕ ค่าดมยา** (`#stAnes`, item `{id:'ANES',anes:true,hours,first,next,share,pay}`, `stAnesCalc`): full = first + next × (hours−1) with defaults `ANES={first:6500,next:3000,share:50}`; staff/doctor price = full × share% (50 → half): 1h 3,250 · 2h 4,750 · 3h 6,250. Hours are whole hours (2.2 → 3). No Discount %, NO price rounding (3,250 stays 3,250), no Others %, no material. Optional "จ่ายวิสัญญี ฿" (default 0) is shown as a cost → CM = price − payout. All four numbers are editable per line. Works in both modes; included in totals, snapshots and history (`💉 ค่าดมยา (n ชม.)`).
- Tested (browser): hours 1/2/3/2.2 → 3,250 / 4,750 / 6,250 / 6,250; payout 2,000 on 3h → CM 4,250; modes keep separate data; card renders and totals update on typing.
- Only `public/index.html` changed (no RUN.bat data step beyond the usual rebuild).

## 🩺💉 2026-10-28 (2) — CORRECTION: no doctor mode / no button — a "ชื่อแพทย์" box and a "ดมยา GA (ชม.)" field instead
Owner saw the previous round (mode switch + ➕ ค่าดมยา button) and said: the "แพทย์ tab" only meant **a box to type the doctor's name** (no separate page/workspace), and the anaesthesia must be a **field that calculates hours by his logic — no button, "ถ้าไม่มีใส่ 0"**. The section above ("🩺 2026-10-28 — Staff-price tab: แพทย์ mode + ➕ ค่าดมยา line") is SUPERSEDED: `stMode`, `#stModeSeg`, `slc_staff_doc`, `#stAnes`, the ANES line item and the 🩺 tag in the history were all removed (index.html restored from the pre-mode version and re-patched).
Current behaviour (👥 ราคาพนักงาน page, one workspace):
- **`#stDoc` "🩺 ชื่อแพทย์"** text box under the requester list; stored in `slc_staff.doc`, saved in the history snapshot (`doc`), shown under "ผู้ขอราคา" in 📒 ประวัติ (🩺 name), searchable, printed in the CFO mail (`Doctor: …`, HTML + text), shown in the summary card. Optional.
- **`#stGA` "💉 ดมยา GA (ชม.)"** number field in the top control row (default 0 = none; stored `slc_staff.ga`, snapshot `ga`). `stGACalc()`: hours rounded UP to whole hours; full = ฿6,500 + ฿3,000 × (h−1); **staff price = full × 50 % (÷2)** → 1 h 3,250 · 2 h 4,750 · 3 h 6,250 (constants `GA={first:6500,next:3000,share:50}`). Not discounted, not price-rounded, no Others %, no payout cost (CM = price, owner: "ถ้าไม่มีเดี๋ยวใส่ 0"). Added to the summary as its own row "💉 ดมยา GA n ชม. (฿6,500 + ฿3,000×(n−1) = ฿full ÷2)" and to ราคาปกติรวม / ราคาพนักงานรวม / CM; works with or without procedures (GA alone is saveable). History item "ดมยา GA n ชม.". `ล้างรายการ` / `🆕 เริ่มรายการใหม่` reset GA to 0.
- Tested (browser): 0/1/2/3/2.2 h → 0 / 3,250 / 4,750 / 6,250 / 6,250; totals row and snapshot (full 12,500, rev 6,250, doc, ga) correct. Only `public/index.html` changed.

## 🧾 2026-10-28 (3) — Latest JO + its INV cost per service, cost pulled LIVE from Odoo (`odoo_jo_inventory.py`, `build_jo_latest.py`)
Owner (staff-price tab screenshot, SFN0101010): "ขอเลข JO ล่าสุดด้วย … JO แต่ละอันน่าจะมี inv cost … หาใน 24HOS" then "ไม่ค่อยอยากใช้ 3_JO_Inventory_Detail_JO ปี 2026.xlsx เพราะมันไม่ update".
### What 24HOS (Revones) has — checked every report menu 2026-10-28 (read only)
NO report carries material cost. `Service Boms Detail` (ServiceBomsDetailReportBO → `POST load_service_bomsdetail_report {startdate, enddate, branch: '0'|'000'…}`) is JO × service × product × qty but is practically EMPTY (27/10: 754 rows / 229 JOs, 0 product lines — `notBom: Yes`). Stock History / Stock Movement Detail / Stock Balance = qty only; Master Product `Prod.Price` = selling price; Service Tools Detail = tools. **Revones does not hold the material draw value — Odoo does.**
### Where the cost really is — Odoo (found via JSON-RPC in the owner's logged-in Chrome, read only)
`stock.picking` of type **Withdraw** (`WID/<branch>-CNI-YYMM-NNNN`, one type per branch/company) → field **`ex_docs`** ("External Doc") = the Revones JO number (sometimes with a suffix, e.g. "JOS2024050066/TLC24000158/ไม่มีแพทย์" → regex `JO[A-Z0-9]{9,14}`). Each `stock.move` on it has a **`stock.valuation.layer`** (quantity −issued, unit_cost, value) = exactly the xlsx "Unit Value / Total Value" (verified: JOBK026010006 Restylane Kysse 5,521.20 / Dressing 17.12 / Cannula 58; JOSS026070669 total 5,949.09 = xlsx). The xlsx IS this Odoo data, exported once. Odoo is current to the day (latest withdrawal 2026-10-28; ~300k valuation rows since 2026-01-01, 68,490 JO pickings). Returns are not tagged with ex_docs (12 positive rows) — ignored. Dates are UTC in Odoo → +7 h.
### Files
- **`odoo_jo_inventory.py`** (new; run by `.\RUN.bat odoo` as step [0c], after odoo_purchase.py; reuses odoo_master's OdooSession/OdooRPC — Chrome profile, no password) → **`data/odoo/jo_inventory.csv`** with the SAME column names as the xlsx (`Job Order No, วันที่, เอกสาร (Reference), รหัสสินค้า, ชื่อสินค้า (Product), Lot (blank), Quantity, หน่วย, Unit Value, Total Value`) + `ex_docs, company, svl_id`. Domain `stock_move_id.picking_id.ex_docs =like 'JO%'`, `create_date >= --since` (default 2026-01-01); id-keyset paging 5,000 rows (≈60 pages, a few minutes). Product name = display_name with the leading [IN…][FM…] tags stripped.
- **`build_jo_latest.py`** (new; RUN.bat runs it after build_jo_stats.py) → **`public/jo_latest.json`** `{meta:{rev_last, inv_last, inv_src:'Odoo'|'xlsx', inv_files}, svc:{sid:{last:{jo,d,br,u,p,ns}, inv:{jo,d,br,u,ns,solo,cost,n,items[[code,name,qty,val]≤8]}, n_inv:[solo,all]}}}` (~1.1 MB). `last` = newest Revones JO of the service (revenue rule: AccountCode 4*, not CP, not Void; parquet or .csvparts). `inv` = newest JO of the service that has a withdrawal, **preferring a JO where it is the ONLY service** (materials are all its own), else the newest mixed JO (flagged). INV cost = Σ net value of every material on that JO. **Source = data/odoo/jo_inventory.csv when present, else the xlsx.** Takes ~50 s.
- `build_standalone.py` inlines it as `window.JOLATEST_DATA` (both outputs).
- App: `JOLAT` (fetch `jo_latest.json` when served), **`joLatestHTML(s)`** appended by `joPriceBoxHTML(s)` (old body = `joPriceBoxHTML0`) → shows on every service card in the simulator AND the 👥 staff-price tab, under "ราคาขาย JO ล่าสุด": 🧾 JO ล่าสุด (no., date, branch, ฿/unit, # services on the JO) · 📦 ต้นทุน INV (that JO or the newest JO with a withdrawal; ฿ total, n lines, ฿/unit when solo, tag JO เดี่ยว / ⚠ JO รวม N บริการ, ▸ top-8 materials) · source line (Odoo / xlsx + date).
- Examples (xlsx run): HHT0103004 latest JO JOSS026100613 (26/10, not yet withdrawn) → INV from JOSS026070669 solo ฿5,949.09 (punch needle 4,391.78); SFN0101010 latest JOHP026100659 (23/10) — Odoo already has ฿10,142.44 for it (29 lines), the xlsx stops at JOHP026070930 (13-service JO). Surgery JOs bundle OR/anaesthesia → usually "JO รวม".
### Not done (asked the owner)
The WHOLE cost pipeline (`jo_io.read_jo` → cost_engine act/avg bases, bom_gap observed BOM, build_jo_stats, years.cost) still reads the xlsx. Pointing `jo_io` at `data/odoo/jo_inventory.csv` would make every JO-based cost fresh, but it moves all JO bases at once (anchors Oligio X 3.50 · Ulthera 35.52 · Dysport 13.02 must be re-checked after) — owner's call.

## ✏️ 2026-10-28 (4) — Staff tab: ต้นทุนวัสดุ/หน่วย = latest-JO INV cost, editable
Owner: "ได้ข้อมูล JO ล่าสุดแล้ว ได้เลขต้นทุนแล้ว ก็ใส่เลขในช่องต้นทุนเลย แต่ขอแบบแก้ได้หน่อยนะ เผื่อมีอะไรแปลกๆโผล่มา".
- The read-only "ต้นทุนวัสดุ" box on each 👥 staff-price line is now an input **ต้นทุนวัสดุ/หน่วย ฿** (`data-stf="matU"`, per line `it.matU`).
- Default = **`stMatDefault(s)`**: `jo_latest.json` inv cost ÷ units of the service on that JO (the 📦 figure above it, Odoo when pulled) — even when the JO is mixed (e.g. SFN0101010 JOHP026100659 ฿10,142.44, JO รวม 11 บริการ; the hint says so); no JO data → the old BOM/JO basis `effCost`. Hint under the field: "ค่าเริ่มต้น ฿x · <source> · รวม ฿(× qty)".
- Typing a number overrides it (tag **แก้เอง**); clearing the field returns to the default (re-render on `change`). Material total = matU × qty → CM.
- Snapshots (💾 history) store `matU` (null = default), `matUsed`, `matSrc`; 📂 เปิด restores `matU`.
- Simulator tab cost is unchanged (still the BOM basis); only the staff tab uses the latest-JO cost.
- Tested (browser): SFN0101010 ฿68,000 −65 % → ฿24,000, DF 30 %: default ฿10,142.44 → CM ฿4,258 (17.7 %); typed 9,000 → CM ฿5,400 (22.5 %); cleared → back to 10,142.44.

## 📦🎯 2026-10-28 (5) — Staff tab: search the Package Master, price from the package, cost from the most-similar JO (`build_pkg_jo.py`)
Owner: "Search ราคาจาก Package master ได้ไหมว่ามันขายราคาเท่าไร และต้นทุนก็เอาจาก JO … เทียบ Similar score กันได้กี่ % เอาให้ Similar score มากที่สุด และเอา JO นั้นมาใช้เป็นต้นทุน ส่วนราคาก็เอาจาก Package Master".
### Pipeline — `build_pkg_jo.py` → `public/pkg_jo.json` (RUN.bat, right after build_master_package.py; ~45 s; ~2.6 MB; inlined as `window.PKGJO_DATA`)
- Package set P = ServiceIDs of the package's **SV** lines (PD product lines are not services → not scored). JO set J = ServiceIDs served on the JO (Revones parquet, Status ≠ Void, ServedSessionConvert > 0). Candidates = JOs that share ≥ 1 service with P AND have a material withdrawal (data/odoo/jo_inventory.csv, else the xlsx).
- **Similar score = Jaccard |P∩J| ÷ |P∪J| × 100** (100 = the JO did exactly the package's services). **cov** = |P∩J| ÷ |P| × 100. Rank: score ↓, cov ↓, newest.
- **Unit scaling**: JO cost is for the units served on THAT JO → × k = package qty ÷ JO units of the **main shared service** (highest package line price). Revones repeats lines per accounting entry → units = MAX per JO×ServiceID, never the sum. (Ulthera 1 shot vs a 200-shot JO → k 0.005 → ฿33.47/shot ≈ anchor 35.52; Diode "1 แถม 1" qty 2 vs 1 session → ×2.)
- **Robust pick**: among all JOs tied on the best score+cov, the one whose scaled cost is the MEDIAN is used (newest on a tie) — one odd JO (a Diode-laser JO with ฿21,596 of materials) cannot set the cost.
- Output `pk[pid] = {best:{jo,d,br,score,cov,cost(scaled),jo_cost,k,n,ns,miss[],extra[≤12],items[≤8]}, alt:[{jo,d,score,cov,cost}≤4], n_cand, same, med}`; meta {inv_src, inv_last, rev_last, n_pk, n_match}.
- First run (Odoo to 2026-10-28): **2,804 of 3,289** active packages matched; score 100 %: 1,227; ≥ 50 %: 1,866. Examples: Hutox 50 u ฿2,900 → 100 % / ฿667.62 (182 equal JOs); Skinvive 1+1 ฿15,000 → ฿6,534; [LUM] (RV) จมูก OPEN + หลังหู ฿149,000 → JOHP026070222 80 % (cov 100 %, JO also has OPF0302003/OPF0310001) ฿16,702.53.
### App (👥 ราคาพนักงาน)
- New search box **`#stPkgSearch`** "📦 ค้นหา Package Master" beside the service search (attachSuggest over `MPK.pk`; meta = price · type · 🎯 score % ทุน ฿). Picking adds item `{id:'PKG:<pid>', pkg:<pid>, jo:null}`.
- `stSvcOf(it)` (pseudo service for a package), `pkgDefaults(p)` (DF = Σ component DF % × line price ÷ package price → effective DF %, + Σ flat ฿ / therapist / nurse × qty, from `stDefaults` of each SV line), `pkgJoOpts`, `pkgMatDefault`, `pkgBoxHTML`. `stCalc` uses them; price default = package price (editable "ราคาปกติ/หน่วย"), Discount / rounding / Others as for any line.
- Card box: 📦 ราคา Package Master ฿ (type · id · MPL · # services/products, ▸ components with a red "ไม่มีใน JO" tag), 🎯 **JO ที่คล้ายที่สุด** select (best ★ + up to 4 alternatives, each "JO · score % · ฿cost"; choosing one sets `it.jo` and resets the cost field), Similar score % (green 100 / amber ≥ 50 / red), cov %, date/branch, cost used (= JO total × k), services missing from the JO, extra services on the JO (their materials are inside the cost), ▸ top-8 materials, # equally-similar JOs + their median, source/date.
- Cost field = the chosen JO's scaled cost, **editable** (same `matU` field as other lines; blank = back to the JO figure). Snapshots keep `pkg`, `jo`; 📂 เปิด restores them.
- Tested (browser): LUM จมูก OPEN package at 65 % off → ฿53,000, default cost ฿16,702.53; switching to the 77.8 % JO → ฿4,209.42, CM ฿43,491; snapshot carries pkg + jo.
- Limits: DF defaults need the component services to exist in margin data (Lumie `[LUM]` packages use SLC ServiceIDs, so they do); PD (product) lines are not costed separately — their material is whatever the JO withdrew.

## 📦 2026-10-28 (6) — Staff tab: Package search only, full width, full names
Owner: "เอาแค่ช่อง Package อย่างเดียวพอ และเอายาวๆหน่อย มันอ่านไม่หมด เอาให้อ่านครบ".
- The service search `#stSearch` is hidden (`.sugwrap hidden`; element and its attachSuggest wiring kept so nothing breaks and it can come back by removing `hidden`). Staff lines are now added from **📦 `#stPkgSearch` only**.
- `#stPkgSearch` takes the whole first row of the control bar (`flex:1 1 100%`), the Discount / Others / ปัดขึ้น / ดมยา GA / buttons wrap to the next row.
- Dropdown `#stPkgSug`: each result is two lines and WRAPS (no ellipsis) — full package name, then id · price · type · 🎯 score % ทุน ฿; list height 460 px. CSS next to `#ovSug`.
- Checked in Chromium (standalone build): "จมูก open ซี่โครง" shows the full (PR)/(RV) names with prices and scores.

## 💉 2026-10-28 (7) — GA ดมยา no longer inside "ราคาปกติรวม" / the discount %
Owner: "ผลต่าง 369000 − 387500 = 18500 มาจากไหน" → it was the GA full price (5 h = 6,500 + 3,000×4) added to ราคาปกติรวม, which also blended the GA's 50 % into "ส่วนลดพนักงาน −64.1 %". Fixed ("แก้เลย"):
- Summary card (`stUpdate`): ราคาปกติรวม = procedures only (฿369,000) → ส่วนลดพนักงาน % on procedures only (−64.8 % here = 65 % then rounded up 129,150 → 130,000) → **ราคาพนักงาน (หัตถการ)** (shown only when GA > 0) → **💉 ดมยา GA … +฿9,250** → ราคาพนักงานรวม ฿139,250 → cost / DF / Others → CM (unchanged ฿80,085; CM % on the total).
- Snapshot (`stSnapshot`): `full` = procedures only, `rev` = total incl. GA, new `ga_full`, `ga_rev`. `stEff(p)` = discount on procedures = 1 − (rev − ga_rev) ÷ full, used in 📒 history and both CFO mails; staff price cells add "รวมดมยา GA ฿x" / "incl. anaesthesia THB x" (`stGaNote`). Records saved before this change (full incl. GA, no ga_rev) still read with the old formula.

## 💰 2026-10-28 (8) — Staff tab: DF and Others are charged on the FULL price, the staff discount comes off afterwards
Owner: "การคำนวน Inventory, DF, Other จะคิดจากราคาเต็มเสมอ คิดเสร็จแล้วค่อยมาหักส่วนลด".
- `stCalc` (staff tab only): `full = normal price × qty`; **DF % base = full** (or full − material when dfNet), **Others = stOth % × full**; flat DF ฿ / therapist / nurse × qty unchanged; material unchanged (never price-linked). `cm = staff revenue − material − DF − Others` — i.e. the discount is borne entirely by the clinic's margin; the doctor's DF and Others do not shrink with the staff discount.
- Summary card is now a waterfall: ราคาปกติรวม (ราคาเต็ม) → −ต้นทุนวัสดุ → −DF รวม (คิดจากราคาเต็ม) → −Others % ของราคาเต็ม → **CM ก่อนหักส่วนลด** → −ส่วนลดพนักงาน % → +💉 ดมยา GA (if any) → **Contribution Margin**; info row "ราคาพนักงานรวม (ที่เก็บจริง)" (= procedures + GA). CM % = CM ÷ staff revenue actually collected.
- Line cards (DF รวม, CM) follow automatically; snapshots store the new df / oth_amt / cm. Records saved before this change keep their old numbers until reopened (📂) and re-saved.
- Example (owner's screen): ฿279,000, −80 % → ฿56,000, material 8,455, DF 30 %: before CM +฿34,395 (DF/Others on ฿56,000); now DF ฿83,700 + Others ฿27,900 on ฿279,000 → CM before discount ฿158,945 − discount ฿223,000 + GA ฿9,250 = **−฿54,805 (−84.0 % of ฿65,250)**.
- NOT changed: the promo simulator, Package-Master quotes, history repricing — they still charge DF/Others on the selling price (asked the owner).

## 🔎 2026-10-28 (9) — "ไม่พบใน JO": Odoo pull missed pharmacy withdrawals (JO in Source Document, not External Doc)
Owner compared the report (JO_Inventory_Detail, e.g. JOHP026050279) with the Odoo pull: the report lists 48 lines / ฿11,818.09, the pull had only the 20 OR lines (WID/ORD-JOB-CA07-2605-0006, ฿8,901.95). The missing 28 lines are the **pharmacy** withdrawals WID/TLH-PHM-2605-0221 / 0227 / 0230.
### Cause (explored in Odoo, read only; 24HOS has no cost data, BOM is not involved)
`stock.picking` stores the JO in different fields depending on who withdraws:
| where | example | value since 2026-01 (outgoing SVL) |
|---|---|---|
| `ex_docs` (External Doc) starts with JO — clinics / OR | "JOHP026050279" | ฿318.0 M · 299,767 rows (what the pull took) |
| **`origin` (Source Document)** — pharmacy PHM; ex_docs = the patient's name | "JOHP026050279/TL26000432/อนนท์/IPD", "…/or/rr/TLH-PHM" | **฿6.05 M · 25,476 rows (missed)** |
| `ex_docs` with a typo — stray Thai tone mark / lower case | "๋JOSS026060109", "Jocw026060005" | ฿1.73 M · 1,923 rows (missed) |
| `note` | — | ฿0.11 M · 224 rows (missed) |
That matches the monthly gap report vs pull (~฿0.6–1.1 M/month). The report's column "พบ JO ในคอลัมน์" = External Doc / External Doc (ซ่อมรหัส) / blank — blank (16,872 rows in the xlsx) is the "ไม่พบใน JO" part = JO found outside External Doc.
### Fix — `odoo_jo_inventory.py`
- Domain: `ex_docs ilike 'JO' OR origin ilike 'JO' OR note ilike 'JO'` (+ create_date ≥ since); per picking the JO is taken from ex_docs → origin → note, first match of `JO_RX = JO[A-Z][A-Z0-9]{0,3}?\d{7,10}(?!\d)` (raw text, then upper-cased / HTML-stripped = "(ซ่อมรหัส)"). Patient names, "INT/ORD-JOB-…" and "Joy" do not match.
- New CSV columns **`พบ JO ในคอลัมน์`** (External Doc / Source Document / Note, + " (ซ่อมรหัส)") and `origin`.
- Verified in Odoo: JOHP026050279 → **48 lines, ฿11,818.09 = the report exactly**.
- Needs `.\RUN.bat odoo` to re-pull; jo_latest / pkg_jo / staff costs then include pharmacy drugs (surgery JOs rise most).

## 🧾 2026-10-28 (10) — Staff tab: GA is a COST, deductions in red, Final staff price, simulator-style ➕ โปรใหม่ / 💾 บันทึกโปร
Owner (5 points): remove the "ล้างรายการ / 💾 บันทึก" buttons + the "กำลังแก้ ST-… · เริ่มรายการใหม่" line; add "บันทึกโปร, โปรใหม่ แบบ tab จำลองโปร"; "ค่าดมยาให้ไปหักก่อนลดราคาพนักงาน" — clarified: **"ไม่เก็บพนักงาน เอา 9,250 นี้ไปอยู่ในต้นทุนเหมือน DF, Inventory"**; deducted numbers in red; a second headline number = the FINAL staff price.
- **GA ดมยา = cost, not revenue** (supersedes 2026-10-28 (7)): `stGACalc().pu` (full ÷ 2, e.g. 5 h → ฿9,250) is deducted with material / DF / Others BEFORE the discount; the staff member pays nothing for it. `stUpdate`: `T.cm -= ga.pu`, revenue unchanged.
- Summary card: two headline tiles — **Contribution Margin** (฿ + CM %) and **ราคาพนักงาน Final (ที่เก็บจริง)** (+ "ลด x% จาก ฿full"); waterfall ราคาปกติรวม → −ต้นทุนวัสดุ → −DF (ราคาเต็ม) → −Others → −💉 ค่าดมยา GA (ต้นทุน ไม่เก็บพนักงาน) → CM ก่อนหักส่วนลด → −ส่วนลดพนักงาน → Contribution Margin → ราคาพนักงาน Final. Every deducted figure is red (`neg()`), a negative CM is red.
- Example (owner's case): ฿89,000, −49.4 % → Final ฿45,000; material 2,984, DF 26,700, Others 8,900, GA 9,250 → CM before discount ฿41,166 → **CM −฿2,834 (−6.3 %)** (was +฿15,666 when GA counted as income).
- Snapshot: `rev` = staff price only, `ga_cost`, `ga_full`, `ga_rev = 0`; GA item "ค่าดมยา GA n ชม. (ต้นทุน ฿x)" with `pu 0, cost`. A GA-only record can no longer be saved (needs a procedure/package). Old records keep their numbers until reopened and re-saved.
- Buttons: `#stClear`, the old `#stSaveBtn` and the `#stCur` hint line are gone from the control row. A bottom toolbar (same `.toolbar` markup as the simulator) holds the chip `#stCur` ("✎ กำลังแก้ ST-0005 ✕" — ✕ detaches, next save = new id) and **➕ โปรใหม่** (`#stNewBtn` → `stNewRecord()`: clears lines, requester, doctor, GA, current id) / **💾 บันทึกโปร** (`#stSaveBtn` → `stSaveHist`, overwrite when a record is open, else new ST id).


## 🏠🧪 Lumie House / Lumie Lab — revenue split when the company is Lumie (2026-10-30, owner: "ในกรณีเป็น บ. Lumie … แยกรายได้ไป 2 ทาง: Lumie House 55% (Inventory, DF 8%, Others 10%) · Lumie Lab 45% (Tiktok platform ทั้งหมด)")
- **Not a new engine.** It re-uses the 2026-10-09 split model (`#revModel` = `split`, `#lumiePct` = the Lab share, default 45): House = the old "SLC" side (K = 55 %), Lab = the old "Lumie" side (s = 45 %). Maths unchanged: House CM = K·P − inventory − DF − Others (+ partner payback); Lab CM = s·P − platform fee; DF and Others stay **% of the FULL price** (owner's sheet: 8 % × 4,999 = 400, 10 % = 500). Every solver (`cmAt`, `minPriceFor`, break-even, curve peak, history re-price) is untouched.
- **What changed (all in `public/index.html`)**
  1. `splitNames(co)` → `{lab, house, isLumie}`: company **Lumie** = "Lumie Lab" / "Lumie House", any other company keeps "Lumie" / "SLC". Used by `renderSim` (option text of `#revModel`, `#lblLab` / `#lblHouse` beside the % box, `simMeta`, waterfall rows "− ส่วนแบ่ง … / = รายได้ …"), the print sheet (`buildPrintSheet`, via `lastSim.nm`) and the history tag. `lastSim` now also carries `co` and `nm`.
  2. **Auto-on:** `initPromoCo` → `onchange` → `autoLumieModel()`: picking company **Lumie** switches `#revModel` to split (Lab % kept if already set, else 45) and sets **Others % = 10** once per Lumie selection (still editable). Switching back to another company reverts to single **only if the split was switched on automatically** (`revModel.dataset.auto`); a manual change of `#revModel` clears that flag, so a user's own choice is never overridden. `loadPromo` / `setSimCo` do NOT fire it (reopening a saved promo restores its own model).
  3. **`lumieSplitCard(x)`** (new, above `renderSim`) fills `#splitBox` for Lumie only: the sheet-style card — Revenue total · **House** (Revenue 55 % · Cost = Inventory + DF + Others · CM ฿ and % of House revenue) beside **Lab** (Revenue 45 % · Cost = every enabled platform-fee line from `ttCalc(price).lines`, packaging / Mall / Affiliate / Order fee / Commerce Growth Fee with its ฿199 cap … · CM ฿ and % of Lab revenue) · salmon bar **Contribution Margin เฉลี่ย** = `(CM%_House + CM%_Lab) ÷ 2` (**owner's choice: plain average, as in his sheet — (2 % + 42 %)/2 = 22 %**, NOT revenue-weighted; the weighted value would be 19.7 %). Tooltip shows both inputs; the bar also prints total profit ฿ (House + Lab).
  4. **DF default 8 % for Lumie:** `feeDefaults0` last fallback (`else dfPct=12`) → 8 for services of company Lumie **only when no DF source exists**. Lumie services normally carry DF from the Lumie file (`fee_source` "Lumie:TX sheet": 44 × 0 %, 27 × 8 %, 22 × 5 %, 5 × 10 %) — those still win (owner chose "ค่าตั้งต้นที่แก้ได้", not "บังคับทับทุกบริการ").
- **Check against the owner's sheet** (price 4,999, inventory 1,800, DF 8 %, Others 10 %, TikTok rows packaging 10 / Mall 13.9 % / Affiliate 5 % / Order 3.2 % / CGF 8 % cap 199): House revenue 2,749 · cost 2,700 · CM **50 (2 %)** · Lab revenue 2,250 · cost 1,314 · CM **936 (42 %)** · average **22 %** — the card reproduces every number (Chromium test, `lumieSplitCard` called with those inputs).
- **TikTok panel still has extra default rows** (LIVE Specials, Flash Sale, Payday …) that the sheet does not use → untick them to match the sheet; the card lists whatever is ticked.
- **Not changed / limits:** the history table and mail/PDF still show the single CM% of the House side (old behaviour); the new average is on the simulator card only (not stored in the snapshot). `cmAtPrice` (branch analysis) still uses the single-model view (same limit as 2026-10-09).
- **Tested (Chromium via Playwright, local http.server, real `public/*.json`):** picking Lumie → `revModel` = split, `othPct` = 10, labels House/Lab; picking SLC → back to single and card empty; manual split under SLC keeps the old "Lumie/SLC" wording; no page errors; syntax check of the inline script. ⚠ **Data note:** the staged `margin_data.json` (built 2026-10-28) contains 2,253 bare `NaN` tokens inside `services[].top_jos.jos[]` — `JSON.parse` / `fetch().json()` rejects that, so served over http the page shows "โหลดข้อมูลไม่ได้" (my test copy had NaN → null). The standalone `dist/` build is unaffected because it inlines the data as JS. If the live page ever shows that error, make `build_margin_data.py` write `null` (see the NaN rule near line 121).
- **Use:** save `index.html` (done by the assistant) → hard refresh (Ctrl+F5); if the owner uses the double-click build run `py build_standalone.py` to refresh `dist/`.

## 🔍 2026-10-30 — Staff tab: drill-down for EVERY JO choice + 📝 Remark field with save
Owner: "ตอนเลือก JO ต้นทุน Inventory ขอให้กด Dig down ได้ทุกช่อง อันนี้มัน Dig down ได้เฉพาะตัวที่ Recommend" · "ขอ Field ช่องหมายเหตุไว้บันทึกพวก Remark พร้อมปุ่มกด Save".
### Drill-down for any JO in the 🎯 select
- `build_pkg_jo.py`: each `alt` now carries the same fields as `best` (`br, jo_cost, k, n, ns, miss, extra`), and the file has a top-level **`jo: {JO: items[[code,name,qty,val]≤8]}`** for every JO referenced (best + alternatives; 3,206 JOs, shared between packages). pkg_jo.json ≈ 4.9 MB (was 2.6).
- `pkgBoxHTML`: works on `D` = the CHOSEN option (+ `items` from `PKJ.jo[jo]`), not `r.best` — so "= ต้นทุนทั้ง JO ฿x × k", services missing from the JO, extra services on the JO and ▸ วัสดุใน JO (สูงสุด 8) all follow the select. The components table's red "ไม่มีใน JO" tags already followed `cur.miss`.
- Needs RUN.bat (to rebuild pkg_jo.json); with an old pkg_jo.json the alternatives simply show no drill (no error).
### 📝 หมายเหตุ / Remark
- `#stRemark` textarea under ชื่อแพทย์ + **💾 บันทึกหมายเหตุ** (`#stRemarkSave` → `stSaveRemark`) + status `#stRemarkInfo` (`stRemarkInfo`: "✓ บันทึกแล้ว <time> · <by>" / "● มีการแก้ที่ยังไม่ได้บันทึก" / "ยังไม่ได้บันทึก — กด 💾 แล้วจะบันทึกทั้งรายการ").
- Draft kept in `slc_staff.remark` (state `stRemark`); snapshot field `remark` (+ `remarkAt`, `remarkBy`). The button writes the remark into the OPEN record (curStId) without re-saving its numbers; with no record yet it saves the whole record (needs ≥ 1 line). 💾 บันทึกโปร also stores the remark. ➕ โปรใหม่ clears it; 📂 เปิด restores it.
- 📒 history: remark shown under ผู้ขอราคา (📝, first 80 chars, full text in tooltip); CFO mail: HTML Note column = remark + latest comment, text mail line "Remark: …".
- Tested (Chromium, standalone): choose the 3rd JO → its materials and extra/missing services render; remark save creates ST-0001, edit shows "● มีการแก้…", save again → "✓ บันทึกแล้ว".

## 🧾 2026-11-10 — BelleGen RESCUE: "why ฿648.15 not ฿700?" — stale PO pull + wrong cost-source label
Owner: PO2611-0060 = ฿140,000.94 ÷ 200 ml = ฿700/ml, the add-on card showed **648.15 "(Odoo std cost)"**.
- **What the app actually used**: basis 🧾 ราคาซื้อ Odoo · ล่าสุด + VAT → `priceOfBasis('FGP-83-B34001-01','po')` = **฿648.15** from the LAST pulled POs, PO2610-0218 (฿175,000.50 ÷ 270 ml, "ราคารวม vat แล้ว 100 แถม 150 แถม 20") and PO2610-0689 (฿175,001.18 incl VAT ÷ 270 = 648.15; ex 163,552.50 ÷ 270 = 605.75) — purchase_lines.csv was pulled 2026-10-30. Odoo `standard_price` of the code is **0**, so the "(Odoo std cost)" label was simply wrong.
- **Odoo today** (checked read-only 2026-11-10): the two Oct POs are no longer confirmed; confirmed lines are **PO2611-0060** (200 ml, ex 130,842.00 → 654.21/ml, incl 140,000.94 → **700.00/ml**) and **PO2611-0031** (300 ml × 700, no VAT line → 700.00). After `.\RUN.bat odoo` the card = **฿700.00** (VAT ticked) / 654.21 (ex VAT, latest PO). The owner's arithmetic (Σ incl-VAT ÷ ALL units incl. แถม) is the same rule the app uses — "Buy 40 แถม 60" is spread over all 200 ml, not treated as FOC.
- **Fix**: `prodCostSrc(p)` now mirrors `prodCost(p)`: when the basis is a PO/JO-statistic basis and `priceOfBasis` returns a price, the label reads "ราคาซื้อ Odoo · <mode> · <PO ref> · ข้อมูลถึง <PURCH.asof>" (e.g. "· PO2611-0060 · ข้อมูลถึง 2026-11-10"), so a stale pull is visible on the card. Only `public/index.html` changed.
- Lesson: any label that names a cost source must be computed by the same branch order as the cost itself.

## 📦 2026-11-12 — Add-on product search: PKG (packaging) warning + full-width, full-name dropdown
Owner picked "Box-Jar Lumie PDRN Treatment Pad" (**PKG-29-L13007-01**, a paper box, PO2608-0045 ฿17,069.71 ÷ 3,010 = ฿5.67) instead of the pad itself (**FGC-01-L13002-01**, PO2610-0148 ฿34,442 ÷ 200 = ฿172.21 = quotation SO11922) — the names differ only by "Box-Jar". Asked for a PKG warning and a search box he can read in full.
- `isPkgCode(c)` = code starts with `PKG-`. In the 🛍 สินค้าพ่วง search (`prodPool`): PKG items are named "📦 [บรรจุภัณฑ์] …", meta ends "⚠ กล่อง/ขวด/ฉลาก ไม่ใช่ตัวสินค้า", weight −1e12 → always listed BELOW sellable goods. Picking one toasts a warning; the product card shows a red tag "📦 บรรจุภัณฑ์ — ไม่ใช่ตัวสินค้า".
- Meta now shows the cost the card will really use — `prodCost` + `prodCostSrc` ("ทุน ฿172.21/pc (ราคาซื้อ Odoo · PO ล่าสุด · PO2610-0148)") — instead of the old "Odoo std ฿0" (std cost is 0 for most Inter Lab goods); + # JO, + Odoo list price only when > ฿1.
- `#prodSearch` takes the whole first row (`flex:1 1 100%`, 14 px), buttons wrap below; `#prodSug` is two-line and wraps (full name, then code · cost · warnings), max-height 460 px (CSS next to `#stPkgSug`).
- Checked in Chromium: "PDRN" → the FGC pad first (฿172.21), the PKG box second with the warning.

## 🧾 2026-11-13 — MPT cartridge "฿3.09 not ฿4.48": machine-bundle POs + pick-one ratio fix + PO audit of every product
Owner: MPT 4D Lift (NST040101) card showed **ต้นทุน/หน่วย (ราคาซื้อ Odoo) ฿3.09**, the build-up linked PO2607-0106 whose 1.5 mm cartridge is ฿4.48; JO JOWG026110050 = ฿2,240 ÷ 500 = ฿4.48. Asked for a detailed check and a review of every Odoo product.
### Why ฿3.09 (reproduced exactly)
1. **Machine-bundle POs.** PO2610-0632 (Aesthetic Answer) and PO2610-0210 (Lumie House), 28 Oct 2026, Paragon Care: "สั่งเครื่อง MPT … 4 เครื่อง … ชำระแบ่งเป็น 18 งวด", cartridges 2.0/3.0/4.5 mm **฿2.30–2.47/shot** (normal ฿4.19–4.49), PO2610-0632 also has the machine line PPE-04 ฿757,987. They became the "latest PO" → 2.0 mm ฿2.46, 3.0 mm ฿2.47.
2. **Pick-one line ratio = plain mean of per-code PO÷JO.** The line (5 alternatives) is costed by JO as a USAGE-WEIGHTED average (cost_engine `compute_service_cost`, weight = qty drawn). The app scaled it by the plain mean of ratios: 1.5 mm 4.48/8.96 = 0.50 (rarely used — its JO valuation 8.96 is double), 2.0 mm 0.55, 3.0 mm 0.55, 4.5 mm 1.07, booster (no PO) dropped → mean 0.668 × 4.62 = **3.09**.
3. The build-up showed only the FIRST code's PO (PO2607-0106, ฿4.48), so the ฿3.09 looked like it came from that PO.
### Fix
- `build_purchase.py`: per PO × product `peer_med` = median ex of the product's OTHER paid POs within ±365 d (≥ 3), `dev` = ex ÷ peer_med − 1. **Bundle** = dev ≤ −25 % AND (the PO has a PPE-* line OR the note matches `BUNDLE_RX` สั่งเครื่อง/ซื้อเครื่อง/พร้อมเครื่อง/แบ่ง…งวด/ผ่อน/installment) → excluded from latest/mean/max/mode, kept as `prices[code].bund = [ref, ex, incl, date, dev, n]`. New fields: `med`, `med_incl`, `npeer`, `warn` (latest PO vs normal when |dev| > 25 % — NOT removed, a real price change looks the same), `ic = 1` (latest PO from a group company: เอสเทติก อานเซอร์ / เอสแอลซี อินเตอร์ แล็บ / แคลร์ เอสเทติก / ลูมิ เฮ้าส์ → transfer price). Pinned codes drop warn/ic/med. Result (12 Nov pull): 15 bundle PO × product rows on real materials (MPT ×6, Oligio RF Gas ×2, XERF Cryogen, Sterile-Strip ×2, nail supplies), 82 codes with `warn`, 124 with `ic`.
- `index.html`: `lineBasisRatio(b, getX)` = Σ w·price ÷ Σ w·JO over every alternative with a JO price (no price of that basis → keeps JO, ratio 1; w = `DATA.products[c].qty`, none → equal). Used by `lineCostNow` (every non-JO basis: PO, Mode, Min, Max, Median, avg-paid) and `poLineRatio` (badge, build-up, coverage). Build-up "Odoo ซื้อ" cell now lists **every alternative**: short code · ฿PO · PO link · red ⚠ with `poFlagTxt(c)` (bundle excluded / latest abnormal vs normal / group-company PO). `prodCostSrc` and the 📋 JO vs Odoo modal show the same flags.
- MPT now: 1.5 mm 4.48 (PO2607-0106), 2.0 mm 4.48 incl (PO2610-0494), 3.0 mm 4.49 (PO2610-0151), 4.5 mm 4.81 (PO2611-0046 — bought from เอสเทติก อานเซอร์, group), booster 5.98 (JO, no PO) → weighted **฿4.64** (JO 4.62). Old method across all services: 98 services moved > 5 % (33 up, 65 down) — sheet 7.
### `po_audit.py` → `output\PO_Audit_<date>.xlsx` (new; `RUN.bat odoo` runs it at the end; `py po_audit.py [old purchase_price.json]`)
Sheets: สรุป · ทุกสินค้า (2,206 products the app can price from Odoo; 480 flagged) · 1_PO_พร้อมเครื่อง · 2_ราคาล่าสุดผิดปกติ (60, with a ×n / ÷n unit guess) · 3_PO_vs_JO (68 > ±25 %; e.g. Radiesse Non-Lido PO ฿63,506.64 vs JO ฿6,420 ≈ ×10 = box vs syringe; Volnewmer S tip ÷2; Oligio X tip valuation 3.50 vs pinned 5.18) · 4_ซื้อในกลุ่ม (174; SLC Inter Lab 106, Aesthetic Answer 67, Claire 1) · 5_ของฟรีรอตรวจ (601) · 6_เงินตราต่างประเทศ (40, USD/EUR only → JO used) · 7_ผลต่อบริการ (before/after per service, basis PO latest + VAT).
### Open questions (asked 2026-11-13)
- Intercompany POs (`ic`): keep the transfer price as cost, or skip group-company POs and use the latest outside-supplier PO (MPT 4.5 mm would be 4.49 instead of 4.81)?
- `warn` products (latest PO ±25 % from normal): keep latest, or use the normal (median) price automatically until checked?
- When the 1.6 M bundle shots arrive the JO valuation will fall to ~฿2.46 — cost MPT at the bundle price then, or keep the normal ~฿4.48?
- Unit-of-measure suspects in sheet 3 (Radiesse, Volnewmer S, ET tubes, SLC masks …) need fixing in Odoo or a pin in `PINNED`.

## 🧾 2026-11-14 — "โชว์ทั้งหมดเลย" — วัสดุใน JO ไม่ถูกตัดเหลือ 8 รายการอีกต่อไป
Owner: JO ของ HP026090401 มี 12 รายการที่มีต้นทุน แต่การ์ดโชว์แค่ 8 (ตัดตามมูลค่า) หัวหน้าไม่เห็นรายการครบจึงไม่เชื่อ — "โชว์ทั้งหมดเลย ได้ไม่งง".
- **ต้นเหตุ:** ตัวเลข 8 อยู่ที่ข้อมูล ไม่ใช่ที่หน้าจอ: `build_pkg_jo.py` และ `build_jo_latest.py` เรียก `.head(8)` ตอนสร้าง `jo` / `items` ทำให้ `pkg_jo.json` (`jo[JO]`, `pk.best.items`) และ `jo_latest.json` (`svc[*].inv.items`) เก็บแค่ 8 แถว. (`index.html` ไม่ได้ slice เอง)
- **แก้ข้อมูล:** `MAX_JO_ITEMS = 500` ใน 2 สคริปต์ (ไม่จำกัดในทางปฏิบัติ; JO ที่มากสุดมี 61 รายการ). ไฟล์ `public/pkg_jo.json` และ `public/jo_latest.json` สร้างใหม่จาก `data/odoo/jo_inventory.csv` ด้วยสูตรเดียวกับสคริปต์ (net ต่อ JO × รหัส, ใช้ค่าสัมบูรณ์). ตรวจแล้ว `JOHP026090401` = 12 รายการ ฿2,462.76. jo_latest: 1,839 บริการที่มี INV ถูกอัปเดต `inv.items`/`inv.n` (ยอด `inv.cost` เดิมถูกต้องอยู่แล้ว).
- **แก้ UI (`index.html` 2 จุด):** ป้าย "(สูงสุด 8)" → "ทั้งหมด N รายการ · รวม ฿x" และเปิดรายการไว้เลย (`<details open>`) ไม่ต้องกดขยาย — ทั้งการ์ดจับคู่ JO (`pkgBoxHTML`, `D.items`) และรายการ INV ใน jo_latest (`I.items`).
- **ขนาด:** pkg_jo.json ~5 MB → ~7 MB, dist\SLC_Margin_Studio.html ~22 MB → ~33 MB (เกิน 20 MB ที่ส่งผ่านสะพานไม่ได้ — build บนเครื่องเจ้าของเสมอ ตามกฎเดิม).
- **ทดสอบ:** Chromium บน dist ใหม่ `PKJ.jo['JOHP026090401'].length === 12`, `max = 61`, ไม่มี page error.
- **ไม่ได้แก้:** การค้นหา JO ที่พิมพ์ผิดรูปแบบยังเหมือนเดิม (ดู 2026-10-28); ตัวเลขยอดเงินไม่เปลี่ยน.
- ไฟล์ที่เปลี่ยน: `index.html`, `build_pkg_jo.py`, `build_jo_latest.py`, `public/pkg_jo.json`, `public/jo_latest.json`. รัน `.\RUN.bat` ใหม่เพื่อให้สคริปต์และข้อมูลตรงกัน (ไม่ต้อง `odoo` ถ้าไม่ได้ดึงใหม่).

## 🔎 2026-11-24 — New tab "JO Inventory Cost" + Lumie DF ใหม่ (1 พ.ย. 2569) + push_git -Relogin
Owner: "สร้าง Tab ใหม่ ชื่อ JO Inventory Cost — JO ที่ค้นหามี Inventory Cost อะไรบ้าง รวมราคาเท่าไร ราคาขายเท่าไร คิดเป็น Margin กี่% … Text search ที่หา Similar Package และเลข JO ได้" · new DF % by procedure type (Filler 14 · Other Injection 12 · Device 12 · Botox 10 · Meso/Reju 10) + sheet `ค่ามือเริ่ม1พย26` · "git ก็ Re login ใหม่ไปเลย".
### Data — `build_jo_cost.py` → `public/jo_cost.bin` (new; RUN.bat runs it after build_jo_latest.py)
- Every JO since **2026-01-01**: Revones `Jo_Master_data` revenue lines (AccountCode 4*, Status ≠ Void) → selling price = Σ `rc_amount_plan_a`, units = max ServedSessionConvert per service; Odoo withdrawals (`data/odoo/jo_inventory.csv`, else the xlsx) net per JO × WID document × product, with the field the JO was found in (External Doc / Source Document / Note).
- Compact JSON `{meta, svc[[id,name]], mat[[code,name,uom]], doc[[WID,where]], br[], jo:{JO:[date, brIdx, co 0 SLC/1 Lumie/-1 unknown, revenue, [[svcIdx,units,rev]], [[matIdx,qty,value,docIdx]]]}}`, **gzip-compressed** (21 MB → 3.4 MB) because Cloudflare Pages refuses files > 25 MB. No customer name/ID (privacy). 120,152 JOs, 65,664 with a withdrawal (5,376 have a withdrawal but no 2026 revenue line).
- `build_standalone.py` inlines it as `window.JOCOST_B64` (base64 of the gzip); dist ≈ 43 MB.
### Tab `#jocost` (`index.html`)
- ONE search box `#jcQ` (owner left the choice to me): text with ≥ 3 digits or starting "JO" lists JO numbers (substring, newest first); any text also lists Master Packages (all words in name/id/type; packages that have a pkg_jo match first). Enter on an exact JO opens it.
- JO card: tiles **ราคาขาย** (Revones) · **ต้นทุนวัสดุ** (+ % of sales) · **Margin หลังหักวัสดุ** = (ราคาขาย − วัสดุ) ÷ ราคาขาย · **CM โดยประมาณ** = also − DF (`stDefaults` of each service: DF % × revenue + ฿ × units) − Others (service's Others %, default 10 %); services table; **every material grouped by WID document** with subtotal and the exact Odoo filter to find it ("Transfers → Filters → Add Custom Filter → External Doc contains <JO>"); source footnote; ⬇ CSV of the JO.
- Package: card with price + components, table of similar JOs from `pkg_jo.json` (JO, date/branch, Similar, INV of the JO, cost scaled to the package's units, JO selling price, Margin vs package price = (price − scaled cost) ÷ price); the best JO opens automatically, click any row to open another; the JO card then also shows the comparison line with the package.
- Loading is lazy (first click on the tab): `loadJoCost()` → `JOCOST_B64` or `fetch('./jo_cost.bin')` → `DecompressionStream('gzip')` (if a CDN already un-gzipped it, the bytes are parsed as JSON directly).
- Checked (Chromium, standalone and http): JOHP026090401 → ราคาขาย ฿88,999.97 · วัสดุ 12 รายการ ฿2,462.76 (WID/ORD-JOB-BX08-2609-0006 ฿1,894.37 External Doc + WID/TLH-PHM-2609-0255 ฿568.39 Source Document) · Margin หลังหักวัสดุ 97.2 % · CM ประมาณ 57.2 % (DF 30 % ฿26,700, Others ฿8,900); package "(PR) (จมูก Semi Open) ตะไบฐาน" lists 5 JOs; a Lumie JO works; no page errors.
### Lumie DF ใหม่ (effective 2026-11-01) — `lumie_catalog.csv`
- Source: owner's file (sheet `ค่ามือเริ่ม1พย26`, column "DFเรทใหม่"): all codes are NPLH… = Lumie House. 38 services changed: Filler 8 → **14**, Botox 8 → **10**, Biostimulator / skin booster / fat dissolving 8 or 5 → **12**, ST devices (Ulthera Prime, Titanium Lifting, MPT, Volnewmer) 10 → **12**, Titanium Rejuvenate/Brightening + All Mode 5 → **12**, Potenza 5 → **10**. By type (not in the sheet): LUM-THERAFILL 8 → 12, LUM-AQUALYX 8 → 12, LUM-FUSION-GLOW 8 → 10. Unchanged on purpose: Hair Removal 0, IV (sheet says ฿150 DF + 5 % ค่าแนะนำ — catalog keeps 5 %), GLP-1 5 %, masks. Log: `lumie_df_change_2611.csv`. Weighted CM of the Lumie promos 48.7 % → 45.8 %.
- 26 NPLH codes in the sheet are not in the catalog yet (BelleGen, Oligio X, ENN-Face lift, Ultraformer III, WegoMie, half-syringe sizes …) — they need group/unit/cost before they can be added.
- Lumie promos already imported into a browser's history keep their saved numbers (imported once per id); new imports use the new DF.
### `push_git.ps1 -Relogin`
- Clears the saved github.com login (`git credential reject` + `cmdkey /delete`), then pushes as usual → the GitHub sign-in window opens. Claude cannot run it (no shell on the owner's PC in this session): owner runs `powershell -ExecutionPolicy Bypass -File .\push_git.ps1 -Relogin`.
### Open questions (asked 2026-11-24)
- Do the new DF rates also apply to SLC clinic services (fee_master / fee_service), or Lumie House only? (Only Lumie changed.)
- IV Wellness: DF ฿150 flat + ค่าแนะนำ 5 % per the sheet vs 5 % DF in the catalog — switch to ฿150?
- Therapist/nurse fees in the new sheet (ค่ามือ Therapist ช่วยแพทย์/ยิงแทนแพทย์, พยาบาล) were not imported.
- pkg↔JO for single-service packages compares the package with whole multi-service JOs (Similar 33 %, k = 1) — consider restricting to JOs with the same main service.

## 🏢 2026-11-24 (2) — Lumie: IV DF ฿150 + ค่าแนะนำ 5 %, therapist / nurse fees imported, 26 new NPLH services, catalogue wins over Revones copy
Owner answers: (1) DF ใหม่ = Lumie only · (2) IV = DF ฿150 + ค่าแนะนำ 5 % · (3) import therapist and nurse fees from sheet `ค่ามือเริ่ม1พย26` · (4) add the 26 NPLH codes ("ต้นทุนมีอยู่ใน odoo แล้ว").
### `lumie_catalog.csv` (124 rows; every change in `lumie_catalog_change_20261124.csv`)
- New column **`ref_pct`** (ค่าแนะนำ %). IV NPLHWN0001–0004 (+ new 0005 Body Burn): df_pct 0, df_flat 150, ref_pct 5, nurse 200 → **150**. New WegoMie (NPLHBR…): DF ฿50 + ค่าแนะนำ 5 % + nurse ฿50 as in the sheet. LUM-IV-FATBURN / LUM-WG-* / LUM-MJ-* (not in the sheet) unchanged.
- **Therapist tiers** (ค่ามือ Therapist ช่วยแพทย์) parsed from the sheet's sub-rows: range label → upper bound ("ขึ้นไป" = inf), converted to the service's unit when the sheet counts in CC/Units (Nabota 100 U bottle → `1:30;2.5:60;inf:80`, Allergan 50 U → `2:30;5:60;inf:80`, Rejuran Classic 2 CC → `5:60;10:100;inf:120`, PN 2 ml → `5:60;10:100;inf:120`, V-Fat 10 ml → `2:20;3:40;4:60;5:80;6:100;inf:120`); "40 (คูณตาม Session)" / a single number → `s:40`. Hair Removal now `s:30` / `s:50` per area (was none); IV `s:50` / `s:30`. 54 rows changed. Nurse: IV 150, Push Blink 100, WegoMie 50, ATB IV 100.
- **Names** synced to the sheet / Revones (Titanium Lift - Hair Removal → Diode - Hair Removal, Glow Code → Lumie Glow, White Complex → Lumie White, Quick Blink → Lumie Push Blink, Claire Skin Mask → Lumie Skin Mask, IV Super Bright/Detox/Brain/Immune → Paper Glow/Reset/Focus/Power Blink, Protenza → Potenza).
- **Not touched — question open:** NPLHIJ001201001 is "Skin Bright 1 time (Bubble Shot)" ฿7,800 in the catalogue (promo LUM-114) but "Therafill 1 Syringe (1 ml)" ฿28,600 in the sheet.
- **26 new codes** (group/unit by sibling; price = sheet, else Revones median price per unit; cost from Odoo): Yvoire ไม่ระบุรุ่น = Yvoire Volume Plus file cost ฿2,000 · Therafill ½ / ¼ = SLC Therafill 1 syringe (NIJ310102) ÷ 2 / ÷ 4 · Lumie Glow 1.5 / 0.5 ml, Lumie White 2.5 ml = sibling × size · Potenza หน้า = Potenza หน้า+คอ · IV Body Burn = Lumie Fat Burn IV · Skin Glow = Lumie Glow 1 ml (provisional) · WegoMie 1.00 / 2.40 / 0.25 = Wegovy pen / shot (Odoo JO) · SylFirmX = SYLFIRM XE-25 tip ฿1,200 (provisional) · V-Fat ½ = V-Fat ÷ 2 · ENN-Face Lift ×4 = ฿0 (no tip found in Odoo, provisional) · Ultraformer III = ฿1.48/shot (median of 21 single-service JOs' Odoo withdrawals) · Elasty D Plus = PO ฿1,210.11 · Nabota 1 Unit = NIJ010901 · ค่าฉีดสลายฟิลเลอร์ = Liporase 1 ml ฿714 (provisional) · ATB IV = CefTRIaxone 2 g (provisional, DF 0 — sheet has none) · Oligio X = ฿5.1774 (owner-pinned PO2511-0122) · BelleGen Rescue PN = ฿700/ml (PO2611-0060) · SUR-LED = ฿0.
### `build_lumie.py`
- reads `ref_pct` → `fee_extra_rates['ค่าแนะนำ']` kind `pct` (the app's "ค่าแนะนำ+Comm %"), `lumie.ref_pct`; b_extra / CM count % on price; promos get `comPct` and `pure_cm` charges it on allocated revenue (same as renderSim). fee_note says therapist is applied automatically.
### `index.html`
- **`mergeLumie`**: margin_data.json now has 58 NPLH services from Revones (no company, no fees) that SHADOWED the catalogue (Lumie DF/cost were ignored in the simulator and the JO tab). The catalogue record now replaces them, keeping Revones activity fields (revenue, sessions, n_jo, years, price_stats, top_jos…). Effect on the KPI header: services with margin 936 → 993, CM% weighted 41.9 % → 43.0 % (Lumie services now have cost + fees).
- **Therapist auto-fee**: `thrUnit(it)` = typed "Therapist ฿/หน่วย" if the owner typed one (`it.txManual`), else `thrAuto(it)` from `s.lumie.tx_tiers` — `s:fee` = ฿/unit, tiers = fee of the case size (qty ÷ ครั้ง; ครั้ง blank = 1 case) ÷ qty. Used in renderSim (lineNT, rows), simParams (solver Cflat) and the promo snapshot. The input shows "อัตโนมัติ x" as placeholder; clearing it returns to automatic.
- Checked (Chromium): MPT 300 shots → ฿80 per case (0.27/shot) · IV Paper Glow → DF ฿150 + nurse ฿150 + ค่าแนะนำ 5 % + therapist ฿50 · Nabota 100 U ×1 → ฿30 · Hair removal Brazilian ×3 → ฿150 · Oligio X 200 shots → ฿80; all tabs open without errors. Lumie promos weighted CM 45.8 %.
### Open questions (2026-11-24)
- NPLHIJ001201001: Skin Bright or Therafill 1 Syringe?
- Provisional costs to confirm: ENN-Face Lift tip, SylFirmX tip per session, Liporase per point, ATB IV drug + DF.

## 📦 2026-11-25 — JO Inventory Cost: price source switch "🧾 JO | 📦 Master Package (24HOS)"
Owner: "ขอเพิ่มอีก Tab … ดึงราคามาจาก Master Package ในระบบ 24Hos เนื่องจากมี Comment ว่าราคาใน JO ที่เจออาจเป็นราคาไม่ล่าสุด".
- **UI**: under the search box `#jcSrc` (localStorage `slc_jc_src`): **🧾 JO (ขายจริงใน Revones)** = old behaviour · **📦 Master Package (24HOS)** = the same JO priced with the ACTIVE Master Package (`MPK`, master_package.json, isvoid = 0). Materials (Odoo) unchanged; Margin, DF estimate and Others are taken on the chosen price. Tile 1 shows the Master Package price and "JO ขายจริง ฿x · Master Package สูง/ต่ำกว่า y %".
- **Pricing rule (`renderJoCost`, `jcMpIndex`, `jcPickPkg`, `jcNewestSame`)**:
  1. Packages whose service set equals the JO's (`JC_MPSET`, PD lines ignored) → select `[data-jcex]`; default = the one whose price is closest to what the JO billed (same channel/doctor variant, e.g. (LA) อาจารย์แพทย์ ฿89,000 vs ทีมแพทย์ ฿49,000 vs หมอปลาวาฬ ฿39,000 for JOHP026090401), then the NEWEST package with the same normalised name (re-issued at a new price). The package price is split to services by its own line prices (`line_price`). "— ไม่ใช้ —" switches to per service.
  2. Otherwise per service: single-service packages (one SV line, no products) → closest quantity to the JO's units, then unit price closest to the JO's, then newest same-name → ฿/unit = package price ÷ qty; select `[data-jcsv]` lists every package + "ราคาปกติ MPL" (mpl_per_unit; one value per service in the data); not in Master Package → JO price (red note).
  - Choices are kept per JO for the session (`JC_PICK`). CSV gains the price source and the JO billed amount.
- **Data freshness**: master_package.json is from **2026-10-21** (3,289 active packages). For current prices re-run `tools/revones_master_package_export.js` in Chrome on the MasterPackage page (≈ 1–2 h, after hours), put `master_package_raw.json` in `data\revones\`, then `.\RUN.bat`.
- Checked (Chromium): JOHP026090401 → 7 exact-match packages, default ฿89,000 (= JO), Margin 97.2 %; JOR2026110003 (Botox Nabota 50 u + Wego 0.25 mg) → per service from Voucher Lumie packages ฿3,998 = JO; switching back to JO restores the old view; no page errors.

## 🔐 2026-12-01 — PIN login (pins.js) + roles · deploy_cloudflare.ps1
Owner: "ทำ Pins.js เพิ่ม User … login ใช้ pin 6 หลัก · Veerachai 620921 · Atom 123456 · veerachai ทำได้ทุกอย่างแค่คนเดียว · คนอื่นดูได้แค่ tab จำลองโปร (ดูราคาต้นทุนสินค้า/หัตถการ) ไม่มีสิทธิ์ save ใดๆ" + upload to Cloudflare with wrangler + push git with re-login, all through PowerShell.
- **`public/pins.js`**: `SLC_AUTH_SALT` + `SLC_USERS=[{name, role, pinHash}]`, pinHash = SHA-256 of `"<salt>:<PIN>"` (no plain PIN in the file; the PowerShell one-liner to make a new hash is in the file header). `build_standalone.py` inlines it (replaces `<script src="pins.js"></script>`).
- **`index.html`** (block before `</body>`): full-screen `#authGate` (PIN 6 digits, auto-submit at 6, 5 wrong → 30 s wait) · crypto.subtle SHA-256 with a pure-JS fallback · session = sessionStorage `slc_user` (this tab, 12 h) · bottom-right `#authBar` "👤 name · สิทธิ์ · ออกจากระบบ".
- **Roles**: admin ONLY when name = "Veerachai" and role = admin (hard rule, whatever pins.js says); everyone else = viewer → `body.viewer`: only the จำลองโปรโมชั่น tab (other tabs + sections hidden), header KPIs hidden, buttons hidden (💾 บันทึกโปร / เป็นโปรใหม่ / ➕ โปรใหม่ / ✉ ส่งเมล / 📄 Export PDF / 🆕 บริการใหม่ / 🆕 สินค้าใหม่ / 🎁 Vendor แถม / 📇 ชื่อสินค้า / BOM ตัดออก-เสริม / ต่อหน่วย-ต่อครั้ง toggles); `savePromo, savePromoAsNew, sendMail, exportPDF, dl, stSaveHist, stSaveRemark, saveFeeLocal, saveLocalOvr` replaced by a "🔒 สิทธิ์ดูอย่างเดียว" toast; **localStorage writes are ignored** (Storage.prototype.setItem/removeItem/clear patched for localStorage only). Viewer can still add services/products and change quantities/prices to see cost and CM (in memory only).
- **Security limit (told the owner)**: this is a screen gate in a static site — anyone with the URL can download `margin_data.json`, `pins.js` etc. directly, and a 6-digit PIN hash can be brute-forced in seconds. Real protection = **Cloudflare Zero Trust → Access** (free ≤ 50 users, e-mail one-time PIN) on the pages.dev domain.
- **`deploy_cloudflare.ps1`** (new): checks npx, public\index.html, pins.js and the 25 MB/file Pages limit; `wrangler whoami` → `wrangler login` if needed (`-Relogin` logs out first); `wrangler pages deploy public --project-name slc-margin-studio --branch main`.
- Checked (Chromium, standalone): wrong PIN → stays on gate; 123456 → Atom/viewer, 1 tab, no save/KPI, localStorage unchanged after setItem + savePromo; 620921 → Veerachai/admin, all 9 tabs; no page errors.


## 👥 2026-12-01 (2) — เพิ่มผู้ใช้ Nick (full access)
Owner: "ขอเพิ่มอีก User นึง ชื่อ [Nick:123457] ให้ full access ทุกอย่างเหมือนฉัน veerachai" · repo = https://github.com/veerachai17449/Margin_Check.git
- `public/pins.js`: + `{ name: "Nick", role: "admin", pinHash: sha256("slc-margin-studio-2026:123457") }`.
- `index.html`: the hard admin rule is now an allowlist `SLC_ADMINS = [\x27Veerachai\x27, \x27Nick\x27]` (`roleOf`: admin only when the name is in SLC_ADMINS AND pins.js says admin; anyone else = viewer). To add another admin later: add the user in pins.js with role admin AND add the name to SLC_ADMINS.
- Users now: Veerachai (admin) · Nick (admin) · Atom (viewer — จำลองโปร only, no save).
- Checked (Chromium, standalone): 123457 → Nick/admin, all 9 tabs, save buttons + KPIs visible; Atom still viewer; Veerachai admin; no page errors.


## 🌐 2026-12-01 (3) — Cloudflare showed "โหลดข้อมูลไม่ได้": NaN in margin_data.json
- **Cause**: `build_margin_data.py` wrote pandas NaN as bare `NaN` (e.g. `top_jos` rows) — valid for Python, invalid JSON → `fetch().json()` threw on slc-margin-studio.pages.dev (the double-click dist was fine because it inlines the data as JS). Known since 2026-10-30, now hit on the live site.
- **Fix 1 (app)**: `jsonSafe(text)` — JSON.parse, and on failure replace bare `NaN`/`Infinity` tokens with `null`; all 9 data fetches use `jsonSafe(await r.text())`.
- **Fix 2 (pipeline)**: `build_margin_data.py` cleans NaN/inf → None (recursive `_clean`, numpy floats too) and dumps with `allow_nan=False`.
- Checked: served over http with the current (NaN) margin_data.json + admin PIN → 4,460 services loaded, no error.


## 🔐 2026-12-01 (4) — Viewer (Atom) sees only กล่อง 3
Owner: "ในฝั่งของ User น้อง Atom เอาแค่กล่องที่ 3 ที่ใส่รายการหัตถการพอ".
- CSS under `body.viewer` (auth block before `</body>`): hides box 1 row (`#promoGrp` · บริษัท `#promoCo` · Model รายได้ `#revModel` · Lumie % · ประเภท · ➕ เพิ่ม Package), box 2 row (`#promoName` · ➕ เพิ่ม Service ใหญ่), `#pkgChips`, 🤖 `#aiWrap`, ช่องทางขาย `.chanrow` + `#ttBox`/`#ttChip`, the add-on product block (`#prodSearch`…), `#ovrPanel` (BOM เสริม), `#partnerRow`/`#partnerHint`, and the cost-basis / PO / Lumie-cost row (`.row:has(> #fillList)`). Left panel = กล่อง 3 (`#simSearch` + เพิ่ม) + item cards + ราคาขายแพ็กเกจ / Others %; the result panel on the right is unchanged. Uses `:has()` (Chrome/Edge/Safari, Firefox ≥ 121).
- Because those settings are hidden, `applyRole` forces them once for a viewer (`window._slcViewerInit`): company **SLC**, Model **single**, channel **คลินิก**, add-on products cleared, then `renderSim()` (Atom had been left on Lumie 45/55 split with a BelleGen product).
- Checked (Chromium): viewer → promoGrp/promoName/AI/channel/product/partner/cost-basis hidden, simSearch + pkgPrice + othPct visible, company forced SLC/single even after Lumie was pre-selected; adding Ulthera via box 3 works; admin (620921) sees everything; no page errors.


## 🔐 2026-12-01 (5) — Viewer: กล่อง 3 + สินค้าพ่วง
Owner: "ในฝั่งของ User น้อง Atom เอาแค่กล่องที่ 3 ที่ใส่รายการหัตถการ และเพิ่มสินค้าพ่วงพอ".
- The add-on product block (`#prodSearch` + `+ สินค้า` + product cards) is visible again for viewers; `🆕 สินค้าใหม่`, `🎁 Vendor แถม`, `📇 ชื่อสินค้า` stay hidden (they create/save data). The forced reset no longer clears add-on products (only company SLC · Model single · channel คลินิก).
- Viewer left panel now = กล่อง 3 + สินค้าพ่วง + item cards + ราคาขายแพ็กเกจ / Others %.
- Checked (Chromium): viewer → simSearch + prodSearch + addProd visible, newProdBtn/vsubBtn/prodNames/box 1/box 2/channel hidden; adding BelleGen via สินค้าพ่วง works; no page errors.


## 🔀 2026-12-01 (6) — Simulator columns resizable (all users)
Owner: "ในฝั่งของ User น้อง Atom เวลาเปิดมาจอมันแปลกๆ ทำให้มันยืดหดได้หน่อย ทุก User เลย" (builder squeezed to ~250 px, results took the rest).
- **Cause**: `.grid2{grid-template-columns:1.15fr .85fr}` — an `fr` column cannot shrink below its content, so the wide result panel pushed the builder narrow.
- **Fix**: `.grid2` → `minmax(0,1.15fr) minmax(0,.85fr)` (every tab); the simulator row is `#simGrid.simgrid` = `minmax(300px, var(--simL,54%)) 12px minmax(320px,1fr)` with a drag handle `#simSplit` (`.gsplit`) between `.simleft` and the result card (`.simright`). Drag = 22–75 % of the row, saved per browser (`localStorage`/`sessionStorage` `slc_sim_split`; a viewer cannot write localStorage, so it lasts for the tab); double-click = default 54 %; fires `resize` so charts redraw. ≤ 900 px: stacked, handle hidden.
- Script block placed before `<script src="pins.js">` (runs after the main script).
- Checked (Chromium, 1590 px): default builder 817 px / results 683 px for Atom and Veerachai; drag 300 px left → 516 / 984; 800 px → stacked; no page errors.


## 🔐 2026-12-01 (7) — Viewer (Atom): + ศัลยกรรม / รพ. + ประวัติโปร, can save promos; Break-even / CAPM / Efficient Frontier hidden
Owner: "เอา Feature นี้ออก [Break even point, CAPM — ต้นทุนส่วนของผู้ถือหุ้น & WACC, Efficient Frontier ของราคา] · เพิ่ม Tab ศัลยกรรม / รพ. · tab จำลองโปรให้มีปุ่มกด save, addnew แบบ Veerachai · เพิ่ม tab ประวัติโปรให้น้องดึง Report".
- Tabs for a viewer: **จำลองโปรโมชั่น · 🏥 ศัลยกรรม / รพ. · 📚 ประวัติโปร** (CSS `:not([data-v=sim]):not([data-v=surgery]):not([data-v=history])`). `applyRole` only jumps to จำลองโปร when the active tab is not one of these (it used to force sim every 0.5 s for 10 s).
- จำลองโปร: **💾 บันทึกโปร, ➕ โปรใหม่, 💾 เป็นโปรใหม่ visible**; hidden `#beBox` (Break-even), `#capmBox` (CAPM/WACC), `#frontBox` (Efficient Frontier); ✉ ส่งเมล and 📄 Export PDF still hidden.
- **localStorage is no longer blocked for viewers** (promo history `promoLog` lives there). Still blocked (function → toast "🔒 สิทธิ์ของผู้ใช้นี้ทำรายการนี้ไม่ได้"): `sendMail, exportPDF, stSaveHist, stSaveRemark, saveFeeLocal, saveLocalOvr`; `savePromo / savePromoAsNew / dl` are allowed again.
- ประวัติโปร: ⬇ CSV / ⬇ JSON allowed (report); hidden ⬆ นำเข้า JSON, 📥 Lumie, bulk "✉ ส่งเมลหัวหน้า" (`#hbMail`); status select `[data-st]` and comment cell `[data-cmtcell]` read-only (approval = admins).
- ⚠ Promo history is **per browser** (localStorage): what Atom saves is only in Atom's browser, Veerachai/Nick do not see it, and Atom sees only his own saves (+ the Lumie seed promos). Sharing needs a server store (e.g. Cloudflare KV/D1) or JSON export/import — asked the owner.
- Checked (Chromium, viewer): tabs sim/surgery/history; save → promoLog 157 → 158; history stays open (no bounce); CSV downloads promo_history.csv; import/mail hidden; surgery tab opens; Break-even/CAPM/Frontier hidden; no page errors.


## 🔐 2026-12-01 (8) — Viewer: no "คุ้มทุนเมื่อยอมเข้าเนื้อ", year = 2026 only
Owner: "ในฝั่งของ User น้อง Atom เอา Feature นี้ออก [คุ้มทุนเมื่อยอมเข้าเนื้อ — ต้องขายกี่ชุด?] · ตอนเลือกปีเอาแค่ 26".
- `body.viewer #sacBox` hidden (Promo Sacrifice Break-even, `renderSacrifice`).
- Year switch: `body.viewer #yearBtns button:not([data-y="2026"])` hidden; the one-time viewer init calls `setYearMode(\x272026\x27)` when the mode is not 2026 (so prices/units/JO costs follow 2026 only). Admins keep รวม 25+26 / 2025 / 2026. Note: setYearMode stores `slc_year`, so an admin logging in later on the same browser starts on 2026 (one click to change).
- Checked (Chromium): viewer → year buttons [2026], yearMode 2026, sacBox hidden; admin → [all, 2025, 2026], sacBox visible; no page errors.


## 🔐 2026-12-03 (9) — Viewer (Atom): choose company / Model Lumie Lab 45 · House 55 and channel TikTok Shop
Owner: "ในรหัสของ atom เพิ่ม Feature ให้เลือกเป็น tiktok ได้ และแยก Model Lumie Lab 45% Lumie 55% แบบที่ veerachai ทำได้".
- `body.viewer` rules changed (auth block before `</body>`): the old `.row:has(> #promoGrp)`, `.chanrow`, `#ttBox`, `#ttChip` hides were removed. Now visible to viewers: บริษัท `#promoCo`, Model รายได้ `#revModel` (+ `#lumieWrap` Lab % / House %), ช่องทางขาย `#chanSeg`, ตารางค่าธรรมเนียม `#ttBox`, chip `#ttChip`. Still hidden: ชื่อ Package `#promoGrp`, ประเภท `#promoCat`, ➕ `#addPkg`, Shopee / Lazada buttons (owner asked for TikTok only), partner row, BOM เสริม, 🤖.
- Picking company Lumie still auto-switches to split 45/55 and Others 10 (`autoLumieModel`).
- The one-time viewer init no longer forces SLC / single / clinic (the controls are visible now); it only forces year 2026, and if a Shopee/Lazada channel was left selected it falls back to clinic.
- TikTok fee edits are stored in the viewer's own localStorage (`slc_tiktok_fee`), like all viewer saves. The fee-table 💾 / ↺ buttons are local too (`slc_tiktok_fee_saved`) and are not blocked for viewers.
- Checked (Chromium, Atom 123456): promoCo/revModel/chanSeg/ttBox visible; Lumie → revModel=split, Lab 45 / House 55, Others 10; TikTok → fee box + chip, CM −22.6% on Ulthera Shot ฿22,110 test; no page errors.
