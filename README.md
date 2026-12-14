Here is the complete end-to-end implementation of the **Rate Section Horizontal Stacked Bar Graph (Bill Segment Status by Rate Schedule)** for Bulk Run, placed right above the collapsible `Per Bill Line Breakdown` table and **collapsed by default**.

---

### 1. Backend (`controller/bulk_route.py`)

#### A. Add `season_config` metadata loader & cache (place near `BULK_JOBS = {}` around line **65**)
This reuses `ibc_db.load_season_config_metadata()` if available, and falls back to reading `storage/db_storage.xlsx` (`season_config` sheet: Col A `Type`, Col B `Rate Schedule`, Col F `Meter Type`) with `openpyxl`, cached in memory so the 1.5s status poll adds zero disk overhead.

```python
_BULK_SEASON_CONFIG_CACHE = None

def get_bulk_season_config():
    global _BULK_SEASON_CONFIG_CACHE
    if _BULK_SEASON_CONFIG_CACHE is not None:
        return _BULK_SEASON_CONFIG_CACHE

    # 1. Try reusing the existing IBC metadata loader first
    try:
        from controller.ibc_db import load_season_config_metadata
        meta = load_season_config_metadata()
        if isinstance(meta, dict) and "rate_map" in meta:
            _BULK_SEASON_CONFIG_CACHE = meta
            return _BULK_SEASON_CONFIG_CACHE
    except Exception:
        pass

    # 2. Fallback: read storage/db_storage.xlsx (sheet: season_config) directly
    rate_map = {}
    types_set = set()
    meter_types_set = set()

    try:
        xlsx_path = os.path.join(get_base_dir(), "storage", "db_storage.xlsx")
        if os.path.exists(xlsx_path):
            wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
            if "season_config" in wb.sheetnames:
                ws = wb["season_config"]
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if not row or len(row) < 2:
                        continue
                    cat_val = str(row[0]).strip() if row[0] is not None else ""
                    rate_val = str(row[1]).strip().upper() if row[1] is not None else ""
                    meter_val = str(row[5]).strip() if len(row) > 5 and row[5] is not None else ""

                    if not rate_val:
                        continue
                    rate_map[rate_val] = {
                        "type": cat_val or "-",
                        "meter_type": meter_val or "-"
                    }
                    if cat_val:
                        types_set.add(cat_val)
                    if meter_val:
                        meter_types_set.add(meter_val)
            wb.close()
    except Exception as e:
        print(f"[bulk_route] Warning: Could not load season_config metadata: {e}")

    _BULK_SEASON_CONFIG_CACHE = {
        "rate_map": rate_map,
        "types": sorted(types_set),
        "meter_types": sorted(meter_types_set)
    }
    return _BULK_SEASON_CONFIG_CACHE
```

#### B. Include `season_config` in `BULK_JOBS[task_id]` inside `bulk_start()` (around line **1091**)

```python
        BULK_JOBS[task_id] = {
            "status": "processing",
            "current": 0,
            "total": total_rows,
            "matched": 0,
            "mismatched": 0,
            "current_sa": "",
            "current_bseg": "",
            "summary": [],
            "season_config": get_bulk_season_config(),
            "download_url": None,
            "summary_download_url": None,
            "error": None
        }
```

---

### 2. Frontend CSS & HTML (`web/templates/index.html`)

#### A. Add CSS inside `<style>` (right after `.bulk-summary-table-wrap`)

```css
/* Rate Schedule Horizontal Stacked Bar Section */
.bulk-rate-card {
  background: #ffffff;
  border: 1px solid #e2e8f0;
  border-radius: 6px;
  padding: 14px 16px;
  text-align: left;
}
.bulk-rate-filters {
  display: flex;
  align-items: flex-end;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
  margin-bottom: 12px;
  padding-bottom: 12px;
  border-bottom: 1px solid #f1f5f9;
}
.bulk-rate-filter-group {
  display: flex;
  align-items: flex-end;
  gap: 10px;
  flex-wrap: wrap;
}
.bulk-rate-filter-item {
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.bulk-rate-filter-item label {
  font-size: 11px;
  font-weight: 700;
  color: #475569;
  text-transform: uppercase;
  letter-spacing: 0.03em;
}
.bulk-rate-filter-item select {
  padding: 5px 10px;
  font-size: 12px;
  color: #1e293b;
  background: #f8fafc;
  border: 1px solid #cbd5e1;
  border-radius: 4px;
  min-width: 140px;
  cursor: pointer;
}
.bulk-rate-reset-btn {
  padding: 5px 10px;
  font-size: 12px;
  font-weight: 600;
  color: #475569;
  background: #ffffff;
  border: 1px solid #cbd5e1;
  border-radius: 4px;
  cursor: pointer;
  height: 29px;
}
.bulk-rate-reset-btn:hover {
  background: #f1f5f9;
  color: #0f172a;
}
.bulk-rate-mini-legend {
  display: flex;
  align-items: center;
  gap: 14px;
  font-size: 12px;
  font-weight: 600;
  color: #334155;
}
.bulk-rate-mini-legend span {
  display: inline-flex;
  align-items: center;
  gap: 6px;
}
.bulk-stacked-track {
  display: flex;
  width: 100%;
  height: 22px;
  background: #e2e8f0;
  border-radius: 4px;
  overflow: hidden;
}
.bulk-stacked-seg {
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  color: #ffffff;
  font-size: 11px;
  font-weight: 700;
  white-space: nowrap;
  overflow: hidden;
  cursor: pointer;
  transition: filter 0.12s ease;
  user-select: none;
}
.bulk-stacked-seg:hover {
  filter: brightness(1.08);
}
.bulk-stacked-seg.matched {
  background: #16a34a;
}
.bulk-stacked-seg.mismatched {
  background: #dc2626;
}
.bulk-rate-tooltip {
  position: fixed;
  display: none;
  pointer-events: none;
  z-index: 99999;
  background: #0f172a;
  color: #ffffff;
  font-size: 12px;
  line-height: 1.45;
  padding: 7px 11px;
  border-radius: 6px;
  box-shadow: 0 6px 16px rgba(15, 23, 42, 0.25);
  white-space: nowrap;
}
```

#### B. Insert `#bulkRateBreakdownArea` directly **above** `<div id="bulkSummaryArea" ...>` inside `#bulkProgressContainer`

```html
    <!-- Collapsible Rate Schedule Horizontal Stacked Bar Section (Collapsed by Default) -->
    <div id="bulkRateBreakdownArea" style="display: none; margin-top: 18px;">
      <div class="bulk-summary-header">
        <div class="bulk-summary-title-wrap">
          <h4 style="margin: 0; color: #1e293b; font-size: 14px;">Bill Segment Status by Rate Schedule</h4>
          <span id="bulkRateCountBadge" class="bulk-summary-badge">0 Rates</span>
        </div>
        <button type="button" id="toggleBulkRateBtn" class="bulk-collapse-btn" aria-expanded="false" onclick="toggleBulkRateSection()">
          <span id="toggleBulkRateIcon">&#9660;</span>
          <span id="toggleBulkRateLabel">Expand Rate Breakdown</span>
        </button>
      </div>

      <div id="bulkRateBreakdownWrap" class="bulk-rate-card" style="display: none;">
        <!-- 3 Independent Client-Side Dropdown Filters -->
        <div class="bulk-rate-filters">
          <div class="bulk-rate-filter-group">
            <div class="bulk-rate-filter-item">
              <label for="bulkRateSectionCategoryFilter">Type</label>
              <select id="bulkRateSectionCategoryFilter" onchange="renderBulkRateBreakdown()">
                <option value="ALL">All Types</option>
              </select>
            </div>
            <div class="bulk-rate-filter-item">
              <label for="bulkRateSectionMeterFilter">Meter Type</label>
              <select id="bulkRateSectionMeterFilter" onchange="renderBulkRateBreakdown()">
                <option value="ALL">All Meter Types</option>
              </select>
            </div>
            <div class="bulk-rate-filter-item">
              <label for="bulkRateSectionRateFilter">Rate Schedule</label>
              <select id="bulkRateSectionRateFilter" onchange="renderBulkRateBreakdown()">
                <option value="ALL">All Rate Schedules</option>
              </select>
            </div>
            <button type="button" class="bulk-rate-reset-btn" onclick="resetBulkRateFilters()">Reset</button>
          </div>

          <div class="bulk-rate-mini-legend">
            <span><i class="bulk-legend-dot" style="background: #16a34a;"></i>Matched</span>
            <span><i class="bulk-legend-dot" style="background: #dc2626;"></i>Mismatched</span>
          </div>
        </div>

        <div style="overflow-x: auto;">
          <table style="width: 100%; border-collapse: collapse; font-size: 12px; text-align: left; background: #fff; border: 1px solid #e2e8f0;">
            <thead>
              <tr style="background: #f8fafc; border-bottom: 2px solid #cbd5e1; color: #334155;">
                <th style="padding: 8px 10px;">Rate Schedule</th>
                <th style="padding: 8px 10px;">Type</th>
                <th style="padding: 8px 10px;">Meter Type</th>
                <th style="padding: 8px 10px; color: #16a34a; text-align: center;">Matched</th>
                <th style="padding: 8px 10px; color: #dc2626; text-align: center;">Mismatched</th>
                <th style="padding: 8px 10px; width: 38%; min-width: 220px;">Status Distribution</th>
              </tr>
            </thead>
            <tbody id="bulkRateBreakdownBody"></tbody>
          </table>
        </div>
      </div>
    </div>
```

---

### 3. Frontend JavaScript (`web/static/js/my_script.js`)

#### A. Add Rate Breakdown Engine, Filter Population, Collapse Toggle & Cursor-Tracking Tooltip (right below `renderBulkPieChart` and above `startBulkRun`)

```javascript
let _bulkRateCollapsed = true;
let _bulkSeasonConfig = { rate_map: {}, types: [], meter_types: [] };
let _bulkLatestSummary = [];
let _bulkRateFilterSignature = "";

function toggleBulkRateSection(forceExpand = null) {
  const wrap = document.getElementById("bulkRateBreakdownWrap");
  const btn = document.getElementById("toggleBulkRateBtn");
  const icon = document.getElementById("toggleBulkRateIcon");
  const label = document.getElementById("toggleBulkRateLabel");
  if (!wrap || !btn) return;

  _bulkRateCollapsed = forceExpand !== null ? !forceExpand : !_bulkRateCollapsed;

  if (_bulkRateCollapsed) {
    wrap.style.display = "none";
    btn.setAttribute("aria-expanded", "false");
    if (icon) icon.innerHTML = "&#9660;";
    if (label) label.textContent = "Expand Rate Breakdown";
  } else {
    wrap.style.display = "block";
    btn.setAttribute("aria-expanded", "true");
    if (icon) icon.innerHTML = "&#9650;";
    if (label) label.textContent = "Collapse Rate Breakdown";
  }
}

function _getBulkRateTooltipEl() {
  let el = document.getElementById("bulkRateChartTooltip");
  if (!el) {
    el = document.createElement("div");
    el.id = "bulkRateChartTooltip";
    el.className = "bulk-rate-tooltip";
    document.body.appendChild(el);
  }
  return el;
}

function showBulkRateTooltip(event, rateCode, statusLabel, segCount, totalCount, segPct, matchedCount, mismatchedCount) {
  const el = _getBulkRateTooltipEl();
  const dotColor = statusLabel === "Matched" ? "#22c55e" : "#ef4444";
  el.innerHTML = `
    <div style="font-weight: 700; margin-bottom: 3px; color: #f8fafc;">Rate: ${rateCode}</div>
    <div style="display: flex; align-items: center; gap: 6px;">
      <span style="display: inline-block; width: 8px; height: 8px; border-radius: 2px; background: ${dotColor};"></span>
      <span>${statusLabel}: <strong>${segCount}</strong> / ${totalCount} (${segPct}%)</span>
    </div>
    <div style="font-size: 11px; color: #cbd5e1; margin-top: 3px;">
      Matched: ${matchedCount} &nbsp;|&nbsp; Mismatched: ${mismatchedCount}
    </div>
  `;
  el.style.display = "block";
  moveBulkRateTooltip(event);
}

function moveBulkRateTooltip(event) {
  const el = document.getElementById("bulkRateChartTooltip");
  if (!el || el.style.display === "none") return;

  const offset = 14;
  let left = event.clientX + offset;
  let top = event.clientY + offset;

  const rect = el.getBoundingClientRect();
  if (left + rect.width > window.innerWidth - 10) {
    left = Math.max(10, event.clientX - rect.width - offset);
  }
  if (top + rect.height > window.innerHeight - 10) {
    top = Math.max(10, event.clientY - rect.height - offset);
  }

  el.style.left = `${left}px`;
  el.style.top = `${top}px`;
}

function hideBulkRateTooltip() {
  const el = document.getElementById("bulkRateChartTooltip");
  if (el) el.style.display = "none";
}

function _escapeAttr(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/'/g, "&#39;")
    .replace(/"/g, "&quot;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function _populateBulkRateDropdowns(summaryList, seasonConfig) {
  const catSel = document.getElementById("bulkRateSectionCategoryFilter");
  const meterSel = document.getElementById("bulkRateSectionMeterFilter");
  const rateSel = document.getElementById("bulkRateSectionRateFilter");
  if (!catSel || !meterSel || !rateSel) return;

  const uniqueRates = Array.from(
    new Set(summaryList.map(r => String(r.rate_type || "UNKNOWN").trim().toUpperCase()))
  ).sort();

  const types = Array.isArray(seasonConfig?.types) ? seasonConfig.types : [];
  const meterTypes = Array.isArray(seasonConfig?.meter_types) ? seasonConfig.meter_types : [];

  const sig = JSON.stringify({ types, meterTypes, uniqueRates });
  if (sig === _bulkRateFilterSignature) return;
  _bulkRateFilterSignature = sig;

  const prevCat = catSel.value || "ALL";
  const prevMeter = meterSel.value || "ALL";
  const prevRate = rateSel.value || "ALL";

  catSel.innerHTML = `<option value="ALL">All Types</option>` +
    types.map(t => `<option value="${_escapeAttr(t)}">${_escapeAttr(t)}</option>`).join("");
  meterSel.innerHTML = `<option value="ALL">All Meter Types</option>` +
    meterTypes.map(m => `<option value="${_escapeAttr(m)}">${_escapeAttr(m)}</option>`).join("");
  rateSel.innerHTML = `<option value="ALL">All Rate Schedules</option>` +
    uniqueRates.map(rc => `<option value="${_escapeAttr(rc)}">${_escapeAttr(rc)}</option>`).join("");

  if ([...catSel.options].some(o => o.value === prevCat)) catSel.value = prevCat;
  if ([...meterSel.options].some(o => o.value === prevMeter)) meterSel.value = prevMeter;
  if ([...rateSel.options].some(o => o.value === prevRate)) rateSel.value = prevRate;
}

function resetBulkRateFilters() {
  const catSel = document.getElementById("bulkRateSectionCategoryFilter");
  const meterSel = document.getElementById("bulkRateSectionMeterFilter");
  const rateSel = document.getElementById("bulkRateSectionRateFilter");
  if (catSel) catSel.value = "ALL";
  if (meterSel) meterSel.value = "ALL";
  if (rateSel) rateSel.value = "ALL";
  renderBulkRateBreakdown();
}

function updateBulkRateSection(statusData) {
  const area = document.getElementById("bulkRateBreakdownArea");
  if (!area) return;

  if (statusData?.season_config) {
    _bulkSeasonConfig = statusData.season_config;
  }

  const summaryList = Array.isArray(statusData?.summary) ? statusData.summary : [];
  _bulkLatestSummary = summaryList;

  if (summaryList.length === 0) {
    area.style.display = "none";
    return;
  }

  area.style.display = "block";
  _populateBulkRateDropdowns(summaryList, _bulkSeasonConfig);
  renderBulkRateBreakdown();
}

function renderBulkRateBreakdown() {
  const tbody = document.getElementById("bulkRateBreakdownBody");
  const countBadge = document.getElementById("bulkRateCountBadge");
  if (!tbody) return;

  const catFilter = document.getElementById("bulkRateSectionCategoryFilter")?.value || "ALL";
  const meterFilter = document.getElementById("bulkRateSectionMeterFilter")?.value || "ALL";
  const rateFilter = document.getElementById("bulkRateSectionRateFilter")?.value || "ALL";
  const rateMap = _bulkSeasonConfig?.rate_map || {};

  const grouped = {};

  _bulkLatestSummary.forEach(item => {
    const rc = String(item.rate_type || "UNKNOWN").trim().toUpperCase();
    const meta = rateMap[rc] || { type: "-", meter_type: "-" };
    const itemType = meta.type || "-";
    const itemMeter = meta.meter_type || "-";

    if (catFilter !== "ALL" && itemType !== catFilter) return;
    if (meterFilter !== "ALL" && itemMeter !== meterFilter) return;
    if (rateFilter !== "ALL" && rc !== rateFilter) return;

    if (!grouped[rc]) {
      grouped[rc] = {
        rate: rc,
        type: itemType,
        meter_type: itemMeter,
        matched: 0,
        mismatched: 0
      };
    }

    if (item.bill_status === "MATCH") {
      grouped[rc].matched += 1;
    } else {
      grouped[rc].mismatched += 1;
    }
  });

  const rows = Object.values(grouped).sort((a, b) => a.rate.localeCompare(b.rate));

  if (countBadge) {
    countBadge.textContent = `${rows.length} Rate${rows.length === 1 ? "" : "s"}`;
  }

  if (rows.length === 0) {
    tbody.innerHTML = `
      <tr>
        <td colspan="6" style="padding: 14px; text-align: center; color: #64748b; font-style: italic;">
          No bill segments match the selected filters.
        </td>
      </tr>`;
    return;
  }

  tbody.innerHTML = rows.map(row => {
    const m = row.matched;
    const mm = row.mismatched;
    const tot = m + mm;
    const mPct = tot > 0 ? ((m / tot) * 100).toFixed(1) : "0.0";
    const mmPct = tot > 0 ? ((mm / tot) * 100).toFixed(1) : "0.0";
    const safeRate = _escapeAttr(row.rate);

    const matchedSegHtml = m > 0 ? `
      <div class="bulk-stacked-seg matched"
           style="width: ${mPct}%;"
           onmouseover="showBulkRateTooltip(event, '${safeRate}', 'Matched', ${m}, ${tot}, '${mPct}', ${m}, ${mm})"
           onmousemove="moveBulkRateTooltip(event)"
           onmouseleave="hideBulkRateTooltip()">
        ${parseFloat(mPct) >= 12 ? m : ""}
      </div>` : "";

    const mismatchedSegHtml = mm > 0 ? `
      <div class="bulk-stacked-seg mismatched"
           style="width: ${mmPct}%;"
           onmouseover="showBulkRateTooltip(event, '${safeRate}', 'Mismatched', ${mm}, ${tot}, '${mmPct}', ${m}, ${mm})"
           onmousemove="moveBulkRateTooltip(event)"
           onmouseleave="hideBulkRateTooltip()">
        ${parseFloat(mmPct) >= 12 ? mm : ""}
      </div>` : "";

    return `
      <tr style="border-bottom: 1px solid #e2e8f0; color: #0f172a;">
        <td style="padding: 8px 10px; font-weight: 700;">${safeRate}</td>
        <td style="padding: 8px 10px; color: #334155;">${_escapeAttr(row.type)}</td>
        <td style="padding: 8px 10px; color: #334155;">${_escapeAttr(row.meter_type)}</td>
        <td style="padding: 8px 10px; text-align: center; font-weight: 700; color: #15803d;">${m}</td>
        <td style="padding: 8px 10px; text-align: center; font-weight: 700; color: #b91c1c;">${mm}</td>
        <td style="padding: 8px 10px;">
          <div class="bulk-stacked-track">
            ${matchedSegHtml}
            ${mismatchedSegHtml}
          </div>
        </td>
      </tr>`;
  }).join("");
}
```

#### B. Wire into `startBulkRun()`
1. **Reset state** right next to `toggleBulkSummaryTable(false);` at the start of `startBulkRun()`:
```javascript
const rateArea = document.getElementById("bulkRateBreakdownArea");
if (rateArea) rateArea.style.display = "none";
_bulkLatestSummary = [];
_bulkRateFilterSignature = "";
resetBulkRateFilters();
toggleBulkRateSection(false);
```

2. **Inside `pollInterval`**, right below `renderBulkPieChart(statusData);` (and also inside the error & completion blocks right next to `renderBulkPieChart(statusData);`):
```javascript
updateBulkRateSection(statusData);
```

#### C. Expose the new handlers in `EXPOSE FUNCTIONS` (around line **1128**)
```javascript
window.startBulkRun            = startBulkRun;
window.toggleBulkSummaryTable  = toggleBulkSummaryTable;
window.toggleBulkRateSection   = toggleBulkRateSection;
window.renderBulkRateBreakdown = renderBulkRateBreakdown;
window.resetBulkRateFilters    = resetBulkRateFilters;
window.showBulkRateTooltip     = showBulkRateTooltip;
window.moveBulkRateTooltip     = moveBulkRateTooltip;
window.hideBulkRateTooltip     = hideBulkRateTooltip;
```
