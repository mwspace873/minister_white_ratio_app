# Minister White Production — Cutting Ratio Automation Suite
**Complete Documentation & Plain-English Mechanism Guide**  
*Updated: 8 December 2026 · Version 4.0 (18-Shade & ERP Edition)*

---

## 1. What Was Built & Updated

Your cutting-ratio automation now runs on **three synchronized platforms**, all using the exact same **Exact-Match Band Engine**:

1. **Excel Workbook (`RATIO_QUALITY_AUTO_18SHADES.xlsx`)**
   - Upgraded from **12 shades → 18 shades** per quality sheet (rows 3–38; `TOTAL` moved to row 40; grouped engine rows moved to rows 50–1664).
   - Zero macros or add-ins — 100% pure Excel formulas.
   - Includes `HOW TO USE`, `CONSUMPTION`, `TEMPLATE`, and `STRONIC44 DEMO`.

2. **Google Sheets Version (`RATIO_GOOGLE_SHEETS_18SHADES.xlsx` + `Code_18shades.txt`)**
   - Template expanded from **12 shades → 18 shades** (rows 3–38; `TOTAL` on row 40).
   - Apps Script upgraded to `NSH = 18` with **batch read/write optimization** (reads all 18 shades in 1 call and writes all outputs in 2 calls — ~10× faster than cell-by-cell updates).
   - Auto-runs on edit and provides the **Ratio Tools** menu (`Generate cutting quantities (this sheet)` and `Generate all quality sheets`).

3. **Minister White Production ERP Web App (`index.html` — GitHub Pages Ready)**
   - Redesigned in a clean **Enterprise ERP interface** branded for **Minister White Production**.
   - **Live KPI Dashboard**: Active Shades, Total Cut Pieces (F/S + H/S), Total Issued Meters, Required Meters & Net DIFF, and Exact Match Rate.
   - **Built-in Consumption Preset Lookup**: Select Fit Type (Without Inner Pocket, With Inner Pocket, Smart/Slim Fit) and Fabric Width (34"–59") to auto-fill `H1` & `I1`.
   - **Upgraded Copy & Paste**:
     - Paste **2 rows × 6 columns** (F/S + H/S together) straight from Excel into any Stock or Projection box.
     - **Bulk Paste from Excel** modal to import up to 18+ shades at once.
     - One-click **Copy Cut (2×6)** per shade, **Copy All Cut Qty (D:I)** for Excel, **Copy Full Summary**, **Export CSV**, and **Print Cut Plan**.

---

## 2. How It Works — Explained Simply

### The Problem
For every shade of fabric, you are given a fixed amount of fabric (**Issued Meters**). You already have some finished shirts in **Stock** across 6 sizes (`36, 38, 40, 42, 44, 46`) for both **Full Sleeve (F/S)** and **Half Sleeve (H/S)**. You also have a **Projection %** telling you what share of each size you want at the end.

The engine answers one question automatically:
> **How many pieces of each size should we cut now so that we use almost all the issued fabric AND our final stock + cutting matches the projection % exactly?**

---

### The 5-Step Mechanism (How the Engine Thinks)

1. **Step 1 — Estimate the Total Final Pieces ($S_0$)**
   - The engine first estimates how many total pieces (cutting + stock) the issued fabric can support using 15 quick refinement rounds.
   - Sizes whose existing stock is already higher than their projection are treated as fixed (`cut = 0`).

2. **Step 2 — Test Nearby Totals ($S_0 - 12$ to $S_0 + 12$)**
   - Because shirts must be whole numbers, the engine tests **25 nearby total piece counts** around the estimate to find the tightest fabric fit.

3. **Step 3 — Find the Exact Allowed Band for Every Size**
   - A rounded percentage like `5%` allows any actual ratio from **`4.50%` to `5.49%`**.
   - For each candidate total $S$, the engine calculates the **minimum (`lo`)** and **maximum (`hi`)** final pieces for each size that still round to the exact projection %.
   - **Stock-Exceeded Exception:** If existing stock is already higher than `hi`, cutting cannot be negative, so that size is automatically fixed at `cut = 0` (`lo = hi = stock`) and flagged as **stock above projection**.

4. **Step 4 — Pick the Best F/S vs. H/S Split for Minimum `DIFF`**
   - The engine checks all valid F/S totals (`aMin` to `aMax`) that also match the F/S and H/S projection totals (`AM`).
   - Since F/S (`H1`, e.g., 1.38 m) and H/S (`I1`, e.g., 1.18 m) use slightly different fabric per piece, the engine picks the exact F/S total `a` that brings `DIFF = Issued − Required` as close to **`0.00 m`** as possible (within the allowed tolerance: larger of `5 m` or `1%` of issued meters).

5. **Step 5 — Distribute Pieces Inside the Bands & Subtract Stock**
   - Once the winning total $S$ and F/S total $a$ are chosen, the engine distributes the pieces smoothly inside each size's `[lo, hi]` band to get the final quantities $Y$, then calculates:
     $$\text{Cut Quantity } (D) = Y - \text{Stock } (Q)$$
   - **Fallback (`CLOSEST ONLY`):** If an exact 0% match is mathematically impossible (for example, a very small order under ~80 pieces, or heavy excess stock distorting all other sizes), the engine automatically switches to an 81-point search and outputs the nearest possible answer with a clear warning in `BD`.

---

## 3. All Calculations at a Glance

| Output | Formula / Meaning |
| :--- | :--- |
| **Sleeve Pieces (`J`)** | `SUM(D:I)` for that sleeve row |
| **Shade Grand Total (`K`)** | `F/S Pieces + H/S Pieces` |
| **Sleeve Meters (`L`)** | `F/S Pieces × H1` and `H/S Pieces × I1` |
| **Required Meters (`M`)** | `L(F/S) + L(H/S)` |
| **Fabric DIFF (`O`)** | `Issued Meters (N) − Required Meters (M)` (+ = leftover, − = short) |
| **Final Pieces (`Y:AD`)** | `Cut Quantity (D:I) + Stock (Q:V)` |
| **Shade Final Total (`AF`)** | `Sum of all 12 Final Pieces (Y)` |
| **Verify 1 (`AO:AU`)** | `Final Pieces (Y) ÷ Shade Final Total (AF)` (shown as %) |
| **Verify 2 (`AW:BB`)** | `Verify 1 − Projection %` (raw difference) |

---

## 4. Setup & Deployment Guide

### A. Excel (`RATIO_QUALITY_AUTO_18SHADES.xlsx`)
1. Open the workbook in Microsoft Excel.
2. Duplicate the `TEMPLATE` tab for each new quality.
3. Fill only the **yellow cells** (`H1`, `I1`, Quality/Shade names, Issued Meters `N`, Stock `Q:V`, Projection `AG:AM`).
4. Read cutting quantities in **green cells (`D:I`)** and verify status in **`BD`**. Do not edit rows 50 downward.

### B. Google Sheets (`RATIO_GOOGLE_SHEETS_18SHADES.xlsx` + `Code_18shades.txt`)
1. Upload `RATIO_GOOGLE_SHEETS_18SHADES.xlsx` to Google Drive and open with **Google Sheets**.
2. Go to **Extensions → Apps Script**, replace the editor content with `Code_18shades.txt`, and click **Save**.
3. Reload the spreadsheet. Use **Ratio Tools → Generate cutting quantities** (or simply edit any input cell to auto-run).

### C. Hosting the ERP Web App on GitHub Pages (`index.html`)
1. Open your GitHub repository where the web app is hosted.
2. Upload/replace `index.html` with the new Minister White ERP `index.html` file and commit the changes.
3. Go to **Settings → Pages** and confirm **Branch: `main` / `/ (root)`** is selected.
4. Wait ~1 minute and refresh your GitHub Pages URL (`Ctrl + Shift + R` to clear old browser cache).
