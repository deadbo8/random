Here is the updated `bulk_template()` function for **`controller/bulk_route.py`** matching your exact 9 input columns and `Sheet1` layout:

```python
@bulk_bp.route("/api/bulk-template", methods=["GET"])
def bulk_template():
    wb = openpyxl.Workbook()

    # Sheet 1: Exact input template structure
    ws = wb.active
    ws.title = "Sheet1"

    headers = [
        "S. No.",
        "service_agreement",
        "bill_segment",
        "rate_schedule",
        "start_date",
        "end_date",
        "bill_type",
        "true_up_flag",
        "true_up_date"
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    col_widths = [10, 20, 20, 16, 14, 14, 22, 14, 16]

    for col_idx, width in enumerate(col_widths, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    # Prevent scientific notation (e.g. 5.15102E+11) & leading-zero loss on IDs,
    # and format date columns cleanly so pd.read_excel parses them as YYYY-MM-DD
    for row_idx in range(2, 502):
        ws.cell(row=row_idx, column=2).number_format = "@"           # service_agreement
        ws.cell(row=row_idx, column=3).number_format = "@"           # bill_segment
        ws.cell(row=row_idx, column=5).number_format = "yyyy-mm-dd"  # start_date
        ws.cell(row=row_idx, column=6).number_format = "yyyy-mm-dd"  # end_date

    # Sheet 2: Instructions (ignored by pd.read_excel which reads Sheet1 by default)
    ws_info = wb.create_sheet(title="Instructions")
    ws_info.append(["Column Name", "Required", "Format / Accepted Values", "Example"])
    for col_idx, width in enumerate([22, 12, 58, 22], start=1):
        c = ws_info.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws_info.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

    instructions_rows = [
        ["S. No.", "No", "Row serial number (1, 2, 3, ...).", "1"],
        ["service_agreement", "Yes", "10-digit CC&B Service Agreement ID (formatted as Text).", "5158218984"],
        ["bill_segment", "Yes", "12-digit CC&B Bill Segment ID (formatted as Text).", "86943126150"],
        ["rate_schedule", "Yes", "CC&B Rate Schedule code.", "HETL"],
        ["start_date", "Yes", "Bill segment start date (YYYY-MM-DD or Excel Date).", "2026-06-26"],
        ["end_date", "Yes", "Bill segment end date (YYYY-MM-DD or Excel Date).", "2026-07-26"],
        ["bill_type", "No", "normal_bill (default), rate_value_change, or seasonal_crossover.", "normal_bill"],
        ["true_up_flag", "No", "0 or 1 (use 0 if not applicable).", "0"],
        ["true_up_date", "No", "Date or N/A if not applicable.", "N/A"]
    ]
    for r in instructions_rows:
        ws_info.append(r)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    return send_file(
        buf,
        as_attachment=True,
        download_name="Bulk_Rate_Check_Template.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
```

**Why this helps avoid input errors:**
- `service_agreement` and `bill_segment` are pre-formatted as **Text (`@`)**, so Excel will not turn 11/12-digit `bill_segment` numbers into `5.15102E+11` or drop leading zeros.
- `start_date` and `end_date` are pre-formatted as **`yyyy-mm-dd`** (not Text), so dates entered in Excel still convert cleanly to `YYYY-MM-DD` when `pd.read_excel(..., dtype=str)` reads them in `bulk_route.py`.












No backend changes are needed since everything is working properly—these updates are only in **`web/templates/index.html`** and **`web/static/js/my_script.js`**.

Here is what this fixes:
1. **Collapsed by default:** The `Per Bill Line Breakdown` table now starts collapsed (`display: none`) and stays collapsed during live updates until you click **▼ Expand Table**.
2. **Prominent, polished Pie Chart:** Instead of squeezing a small pie chart into the corner, the progress bar and download buttons span cleanly across the top, followed by a full-width **Overall Run Summary** card featuring a larger **200×200 SVG Pie Chart** (subtle depth gradients, soft shadow, direct `%` labels inside slices, hover tooltips) paired beside clean KPI metric tiles and proportional legend bars.

---

### 1. Update CSS & HTML (`web/templates/index.html`)

#### A. Replace your `.bulk-overview-grid` through `.bulk-summary-table-wrap` CSS block in `<style>` with:

```css
.bulk-top-bar {
  text-align: left;
}
.bulk-top-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
}
.bulk-download-actions {
  display: flex;
  gap: 10px;
  flex-wrap: wrap;
  align-items: center;
}
.bulk-download-actions .download-zip-btn {
  margin-top: 0;
}
.download-summary-btn {
  display: inline-block;
  padding: 10px 18px;
  background: #ffffff;
  color: #007bff;
  border: 1px solid #007bff;
  font-weight: 600;
  border-radius: 4px;
  text-decoration: none;
  font-size: 14px;
  transition: background 0.15s ease, color 0.15s ease;
}
.download-summary-btn:hover {
  background: #eef6ff;
}

/* Prominent Overall Summary & Pie Chart Card */
.bulk-chart-card {
  margin-top: 18px;
  background: #ffffff;
  border: 1px solid #e2e8f0;
  border-radius: 8px;
  padding: 18px 22px;
  text-align: left;
  color: #1e293b;
  box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
  box-sizing: border-box;
}
.bulk-chart-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  margin-bottom: 16px;
  padding-bottom: 10px;
  border-bottom: 1px solid #f1f5f9;
}
.bulk-chart-title {
  font-size: 15px;
  font-weight: 700;
  color: #1e293b;
}
.bulk-pass-pill {
  font-size: 12px;
  font-weight: 700;
  padding: 4px 12px;
  border-radius: 999px;
  background: #f1f5f9;
  color: #334155;
}
.bulk-chart-body {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 28px;
  flex-wrap: wrap;
}
.bulk-pie-wrap {
  position: relative;
  width: 204px;
  height: 204px;
  flex-shrink: 0;
  margin: 0 auto;
}
.bulk-pie-svg {
  width: 204px;
  height: 204px;
  display: block;
  overflow: visible;
  filter: drop-shadow(0 6px 14px rgba(15, 23, 42, 0.12));
}
.bulk-pie-slice {
  cursor: pointer;
  transition: transform 0.18s ease, filter 0.18s ease;
  transform-origin: 102px 102px;
}
.bulk-pie-slice:hover,
.bulk-pie-slice.active {
  transform: scale(1.04);
  filter: brightness(1.06);
}
.bulk-pie-label {
  pointer-events: none;
  font-size: 12px;
  font-weight: 700;
  fill: #ffffff;
  text-anchor: middle;
  dominant-baseline: central;
  text-shadow: 0 1px 2px rgba(0, 0, 0, 0.35);
}
.bulk-pie-label.dark {
  fill: #334155;
  text-shadow: none;
}
.bulk-pie-tooltip {
  position: absolute;
  left: 50%;
  top: -8px;
  transform: translate(-50%, -100%);
  background: #0f172a;
  color: #ffffff;
  font-size: 12px;
  font-weight: 600;
  padding: 5px 10px;
  border-radius: 5px;
  white-space: nowrap;
  pointer-events: none;
  opacity: 0;
  transition: opacity 0.12s ease;
  z-index: 10;
  box-shadow: 0 4px 10px rgba(0, 0, 0, 0.2);
}

.bulk-chart-insights {
  flex: 1 1 360px;
  display: flex;
  flex-direction: column;
  gap: 14px;
  min-width: 0;
}
.bulk-kpi-grid {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
  gap: 10px;
}
.bulk-kpi-box {
  background: #f8fafc;
  border: 1px solid #e2e8f0;
  border-radius: 6px;
  padding: 10px 12px;
}
.bulk-kpi-box.pass {
  background: #f0fdf4;
  border-color: #bbf7d0;
}
.bulk-kpi-box.fail {
  background: #fef2f2;
  border-color: #fecaca;
}
.bulk-kpi-box.lines {
  background: #f0f9ff;
  border-color: #bae6fd;
}
.bulk-kpi-label {
  font-size: 11px;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.03em;
  color: #64748b;
  margin-bottom: 4px;
}
.bulk-kpi-value {
  font-size: 20px;
  font-weight: 800;
  color: #0f172a;
  line-height: 1.15;
}
.bulk-kpi-sub {
  font-size: 11px;
  color: #475569;
  margin-top: 2px;
  font-weight: 600;
}

.bulk-legend {
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.bulk-legend-row {
  display: flex;
  flex-direction: column;
  gap: 4px;
  padding: 5px 8px;
  border-radius: 5px;
  transition: background 0.12s ease;
}
.bulk-legend-row:hover {
  background: #f8fafc;
}
.bulk-legend-top {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  font-size: 13px;
}
.bulk-legend-label {
  display: flex;
  align-items: center;
  gap: 8px;
  font-weight: 600;
  color: #334155;
}
.bulk-legend-dot {
  width: 11px;
  height: 11px;
  border-radius: 3px;
  flex-shrink: 0;
}
.bulk-legend-val {
  font-weight: 700;
  color: #0f172a;
  font-variant-numeric: tabular-nums;
}
.bulk-legend-bar-bg {
  height: 6px;
  width: 100%;
  background: #f1f5f9;
  border-radius: 999px;
  overflow: hidden;
}
.bulk-legend-bar-fill {
  height: 100%;
  border-radius: 999px;
  transition: width 0.3s ease;
}

.bulk-summary-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  margin-bottom: 10px;
  flex-wrap: wrap;
}
.bulk-summary-title-wrap {
  display: flex;
  align-items: center;
  gap: 8px;
}
.bulk-summary-badge {
  background: #e2e8f0;
  color: #334155;
  font-size: 11px;
  font-weight: 700;
  padding: 2px 8px;
  border-radius: 10px;
}
.bulk-collapse-btn {
  background: #ffffff;
  color: #334155;
  font-size: 12px;
  font-weight: 600;
  border: 1px solid #cbd5e1;
  padding: 5px 12px;
  border-radius: 4px;
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  transition: background 0.15s ease, border-color 0.15s ease;
}
.bulk-collapse-btn:hover {
  background: #f1f5f9;
  border-color: #94a3b8;
}
.bulk-summary-table-wrap {
  overflow-x: auto;
}
```

#### B. Replace `<div id="bulkProgressContainer" ...>` in `web/templates/index.html` with:

```html
  <!-- status and progress-->
  <div id="bulkProgressContainer" class="progress-box" style="display: none;">
    <div class="bulk-top-bar">
      <div class="bulk-top-header">
        <div id="bulkStatusText" style="font-weight: 600; color: #2d2748;">Initializing Batch...</div>
        <div class="stats-badge-row" style="margin-top: 0;">
          <span>Processed:<strong id="bulkProcessedCount">0</strong>/<strong id="bulkTotalCount">0</strong> (<span id="bulkPercentText">0%</span>)</span>
          <span style="color: green;">Matches:<strong id="bulkMatchCount">0</strong></span>
          <span style="color: #e53e3e;">Mismatches:<strong id="bulkMismatchCount">0</strong></span>
        </div>
      </div>

      <div class="progress-bar-bg">
        <div id="bulkProgressBar" class="progress-bar-fill"></div>
      </div>

      <div id="bulkDownloadArea" style="display: none; margin-top: 12px;">
        <div class="bulk-download-actions">
          <a id="bulkDownloadBtn" class="download-zip-btn" href="#">Download All Comparison Report (.zip)</a>
          <a id="bulkSummaryDownloadBtn" class="download-summary-btn" href="#" style="display: none;">Download BSEG Summary (.xlsx)</a>
        </div>
      </div>
    </div>

    <!-- Prominent Overall Pie Chart Card -->
    <div id="bulkChartCard" class="bulk-chart-card">
      <div class="bulk-chart-header">
        <span class="bulk-chart-title">Overall Run Summary</span>
        <span id="bulkChartPassRate" class="bulk-pass-pill">Pass Rate: 0%</span>
      </div>
      <div class="bulk-chart-body">
        <div id="bulkPieChartContainer" class="bulk-pie-wrap">
          <div id="bulkPieTooltip" class="bulk-pie-tooltip"></div>
        </div>
        <div class="bulk-chart-insights">
          <div id="bulkKpiGrid" class="bulk-kpi-grid"></div>
          <div id="bulkPieLegend" class="bulk-legend"></div>
        </div>
      </div>
    </div>

    <!-- Collapsible Per Bill Line Breakdown (Collapsed by Default) -->
    <div id="bulkSummaryArea" style="display: none; margin-top: 18px;">
      <div class="bulk-summary-header">
        <div class="bulk-summary-title-wrap">
          <h4 style="margin: 0; color: #1e293b; font-size: 14px;">Per Bill Line Breakdown</h4>
          <span id="bulkSummaryRowCount" class="bulk-summary-badge">0 BSEGs</span>
        </div>
        <button type="button" id="toggleBulkTableBtn" class="bulk-collapse-btn" aria-expanded="false" onclick="toggleBulkSummaryTable()">
          <span id="toggleBulkTableIcon">&#9660;</span>
          <span id="toggleBulkTableLabel">Expand Table</span>
        </button>
      </div>
      <div id="bulkSummaryTableWrap" class="bulk-summary-table-wrap" style="display: none;">
        <table style="width: 100%; border-collapse: collapse; font-size: 12px; text-align: left; background: #fff; border: 1px solid #e2e8f0;">
          <thead>
            <tr style="background: #f8fafc; border-bottom: 2px solid #cbd5e1; color: #334155;">
              <th style="padding: 8px 10px;">BSEG ID</th>
              <th style="padding: 8px 10px;">Rate</th>
              <th style="padding: 8px 10px;">Total Lines</th>
              <th style="padding: 8px 10px; color: #16a34a;">Matched Lines</th>
              <th style="padding: 8px 10px; color: #d22626;">Mismatched Lines</th>
              <th style="padding: 8px 10px;">Bill Status</th>
              <th style="padding: 8px 10px; text-align: center;">Report</th>
            </tr>
          </thead>
          <tbody id="bulkSummaryBody"></tbody>
        </table>
      </div>
    </div>
  </div>
```

---

### 2. Update JavaScript (`web/static/js/my_script.js`)

#### A. Replace `_bulkTableCollapsed`, `toggleBulkSummaryTable`, and `renderBulkPieChart` with:

```javascript
let _bulkTableCollapsed = true;

function toggleBulkSummaryTable(forceExpand = null) {
  const wrap = document.getElementById("bulkSummaryTableWrap");
  const btn = document.getElementById("toggleBulkTableBtn");
  const icon = document.getElementById("toggleBulkTableIcon");
  const label = document.getElementById("toggleBulkTableLabel");
  if (!wrap || !btn) return;

  _bulkTableCollapsed = forceExpand !== null ? !forceExpand : !_bulkTableCollapsed;

  if (_bulkTableCollapsed) {
    wrap.style.display = "none";
    btn.setAttribute("aria-expanded", "false");
    if (icon) icon.innerHTML = "&#9660;";
    if (label) label.textContent = "Expand Table";
  } else {
    wrap.style.display = "block";
    btn.setAttribute("aria-expanded", "true");
    if (icon) icon.innerHTML = "&#9650;";
    if (label) label.textContent = "Collapse Table";
  }
}

function _polarToCartesian(cx, cy, r, angleDeg) {
  const rad = ((angleDeg - 90) * Math.PI) / 180.0;
  return {
    x: cx + r * Math.cos(rad),
    y: cy + r * Math.sin(rad)
  };
}

function _describePieSlice(cx, cy, r, startAngle, endAngle) {
  const start = _polarToCartesian(cx, cy, r, startAngle);
  const end = _polarToCartesian(cx, cy, r, endAngle);
  const largeArcFlag = endAngle - startAngle > 180 ? "1" : "0";
  return [
    "M", cx, cy,
    "L", start.x.toFixed(3), start.y.toFixed(3),
    "A", r, r, 0, largeArcFlag, 1, end.x.toFixed(3), end.y.toFixed(3),
    "Z"
  ].join(" ");
}

function renderBulkPieChart(statusData) {
  const pieWrap = document.getElementById("bulkPieChartContainer");
  const legendEl = document.getElementById("bulkPieLegend");
  const kpiGridEl = document.getElementById("bulkKpiGrid");
  const passPill = document.getElementById("bulkChartPassRate");
  if (!pieWrap || !legendEl) return;

  const total = Math.max(0, Number(statusData?.total || 0));
  const matched = Math.max(0, Number(statusData?.matched || 0));
  const rawMismatched = Math.max(0, Number(statusData?.mismatched || 0));
  const summaryList = Array.isArray(statusData?.summary) ? statusData.summary : [];

  const errorCount = summaryList.filter(item => item.bill_status === "ERROR").length;
  const mismatched = Math.max(0, rawMismatched - errorCount);
  const processedDone = matched + mismatched + errorCount;
  const isCompleted = statusData?.status === "completed";
  const pending = isCompleted ? 0 : Math.max(0, total - processedDone);

  const denominator = Math.max(processedDone + pending, 1);

  // Compute line totals
  let totalLinesSum = 0;
  let matchedLinesSum = 0;
  summaryList.forEach(item => {
    totalLinesSum += Number(item.total_lines || 0);
    matchedLinesSum += Number(item.matched_lines || 0);
  });

  const passRateNum = processedDone > 0 ? (matched / processedDone) * 100 : null;
  const lineAccNum = totalLinesSum > 0 ? (matchedLinesSum / totalLinesSum) * 100 : null;

  if (passPill) {
    if (passRateNum !== null) {
      passPill.textContent = `Pass Rate: ${passRateNum.toFixed(1)}%`;
      passPill.style.background = matched === processedDone ? "#dcfce7" : (matched === 0 ? "#fee2e2" : "#e0f2fe");
      passPill.style.color = matched === processedDone ? "#166534" : (matched === 0 ? "#991b1b" : "#0369a1");
    } else {
      passPill.textContent = "Pass Rate: --";
      passPill.style.background = "#f1f5f9";
      passPill.style.color = "#475569";
    }
  }

  // Render KPI summary cards
  if (kpiGridEl) {
    const mismatchRateText = processedDone > 0
      ? `${((rawMismatched / processedDone) * 100).toFixed(1)}% of Processed`
      : "0.0% of Processed";

    kpiGridEl.innerHTML = `
      <div class="bulk-kpi-box pass">
        <div class="bulk-kpi-label">BSEG Match Rate</div>
        <div class="bulk-kpi-value" style="color: #15803d;">${passRateNum !== null ? passRateNum.toFixed(1) + "%" : "--"}</div>
        <div class="bulk-kpi-sub">${matched} of ${processedDone || total} BSEGs Matched</div>
      </div>
      <div class="bulk-kpi-box ${rawMismatched > 0 ? "fail" : ""}">
        <div class="bulk-kpi-label">Mismatched / Issues</div>
        <div class="bulk-kpi-value" style="color: ${rawMismatched > 0 ? "#b91c1c" : "#334155"};">${rawMismatched}</div>
        <div class="bulk-kpi-sub">${mismatchRateText}</div>
      </div>
      <div class="bulk-kpi-box lines">
        <div class="bulk-kpi-label">Line Accuracy</div>
        <div class="bulk-kpi-value" style="color: #0369a1;">${lineAccNum !== null ? lineAccNum.toFixed(1) + "%" : "--"}</div>
        <div class="bulk-kpi-sub">${matchedLinesSum} / ${totalLinesSum} Lines Matched</div>
      </div>
    `;
  }

  const slices = [
    { key: "matched", label: "Matched", count: matched, color: "#16a34a", grad: "url(#pieGradMatched)", darkText: false },
    { key: "mismatched", label: "Mismatched", count: mismatched, color: "#dc2626", grad: "url(#pieGradMismatched)", darkText: false }
  ];
  if (errorCount > 0) {
    slices.push({ key: "error", label: "Error", count: errorCount, color: "#f59e0b", grad: "url(#pieGradError)", darkText: false });
  }
  if (pending > 0 || (processedDone === 0 && total === 0)) {
    slices.push({ key: "pending", label: "Pending", count: pending, color: "#cbd5e1", grad: "url(#pieGradPending)", darkText: true });
  }

  const activeSlices = slices.filter(s => s.count > 0);
  const cx = 102, cy = 102, r = 92;
  let svgShapes = "";
  let svgLabels = "";

  if (activeSlices.length === 0) {
    svgShapes = `<circle cx="${cx}" cy="${cy}" r="${r}" fill="#e2e8f0" />`;
  } else if (activeSlices.length === 1) {
    const s = activeSlices[0];
    svgShapes = `
      <circle
        class="bulk-pie-slice"
        data-slice-key="${s.key}"
        data-label="${s.label}"
        data-count="${s.count}"
        data-pct="100.0"
        cx="${cx}" cy="${cy}" r="${r}"
        fill="${s.grad}"
      />`;
    svgLabels = `<text class="bulk-pie-label ${s.darkText ? "dark" : ""}" x="${cx}" y="${cy}">100%</text>`;
  } else {
    let currentAngle = 0;
    activeSlices.forEach(s => {
      const sliceAngle = (s.count / denominator) * 360;
      const endAngle = currentAngle + sliceAngle;
      const midAngle = (currentAngle + endAngle) / 2;
      const pct = ((s.count / denominator) * 100).toFixed(1);
      const pathD = _describePieSlice(cx, cy, r, currentAngle, endAngle);

      svgShapes += `
        <path
          class="bulk-pie-slice"
          data-slice-key="${s.key}"
          data-label="${s.label}"
          data-count="${s.count}"
          data-pct="${pct}"
          d="${pathD}"
          fill="${s.grad}"
          stroke="#ffffff"
          stroke-width="2"
        />`;

      // Show percentage label inside slices >= ~8% (28 degrees)
      if (sliceAngle >= 28) {
        const lblPos = _polarToCartesian(cx, cy, r * 0.62, midAngle);
        svgLabels += `
          <text
            class="bulk-pie-label ${s.darkText ? "dark" : ""}"
            x="${lblPos.x.toFixed(2)}"
            y="${lblPos.y.toFixed(2)}"
          >${pct}%</text>`;
      }

      currentAngle = endAngle;
    });
  }

  pieWrap.innerHTML = `
    <div id="bulkPieTooltip" class="bulk-pie-tooltip"></div>
    <svg class="bulk-pie-svg" viewBox="0 0 204 204" role="img" aria-label="Bulk run overall pie chart">
      <defs>
        <linearGradient id="pieGradMatched" x1="0%" y1="0%" x2="0%" y2="100%">
          <stop offset="0%" stop-color="#22c55e" />
          <stop offset="100%" stop-color="#15803d" />
        </linearGradient>
        <linearGradient id="pieGradMismatched" x1="0%" y1="0%" x2="0%" y2="100%">
          <stop offset="0%" stop-color="#ef4444" />
          <stop offset="100%" stop-color="#b91c1c" />
        </linearGradient>
        <linearGradient id="pieGradError" x1="0%" y1="0%" x2="0%" y2="100%">
          <stop offset="0%" stop-color="#fbbf24" />
          <stop offset="100%" stop-color="#d97706" />
        </linearGradient>
        <linearGradient id="pieGradPending" x1="0%" y1="0%" x2="0%" y2="100%">
          <stop offset="0%" stop-color="#e2e8f0" />
          <stop offset="100%" stop-color="#cbd5e1" />
        </linearGradient>
      </defs>
      ${svgShapes}
      ${svgLabels}
    </svg>
  `;

  legendEl.innerHTML = slices.map(s => {
    const pct = total > 0 || processedDone > 0
      ? ((s.count / denominator) * 100).toFixed(1)
      : "0.0";
    return `
      <div class="bulk-legend-row" data-slice-key="${s.key}">
        <div class="bulk-legend-top">
          <span class="bulk-legend-label">
            <span class="bulk-legend-dot" style="background: ${s.color};"></span>
            <span>${s.label}</span>
          </span>
          <span class="bulk-legend-val">${s.count} (${pct}%)</span>
        </div>
        <div class="bulk-legend-bar-bg">
          <div class="bulk-legend-bar-fill" style="width: ${pct}%; background: ${s.color};"></div>
        </div>
      </div>`;
  }).join("");

  const tooltip = document.getElementById("bulkPieTooltip");
  pieWrap.querySelectorAll(".bulk-pie-slice").forEach(sliceEl => {
    sliceEl.addEventListener("mouseenter", () => {
      if (!tooltip) return;
      tooltip.textContent = `${sliceEl.getAttribute("data-label")}: ${sliceEl.getAttribute("data-count")} (${sliceEl.getAttribute("data-pct")}%)`;
      tooltip.style.opacity = "1";
    });
    sliceEl.addEventListener("mouseleave", () => {
      if (tooltip) tooltip.style.opacity = "0";
    });
  });

  legendEl.querySelectorAll(".bulk-legend-row").forEach(rowEl => {
    const key = rowEl.getAttribute("data-slice-key");
    rowEl.addEventListener("mouseenter", () => {
      const matchSlice = pieWrap.querySelector(`.bulk-pie-slice[data-slice-key="${key}"]`);
      if (matchSlice) {
        matchSlice.classList.add("active");
        if (tooltip) {
          tooltip.textContent = `${matchSlice.getAttribute("data-label")}: ${matchSlice.getAttribute("data-count")} (${matchSlice.getAttribute("data-pct")}%)`;
          tooltip.style.opacity = "1";
        }
      }
    });
    rowEl.addEventListener("mouseleave", () => {
      const matchSlice = pieWrap.querySelector(`.bulk-pie-slice[data-slice-key="${key}"]`);
      if (matchSlice) matchSlice.classList.remove("active");
      if (tooltip) tooltip.style.opacity = "0";
    });
  });
}
```

#### B. In `startBulkRun()`, ensure the table resets to **collapsed** (`false` instead of `true`)
Change the line inside `startBulkRun()` right after `summaryBody.innerHTML = "";` from `toggleBulkSummaryTable(true);` to:

```javascript
toggleBulkSummaryTable(false);
```
