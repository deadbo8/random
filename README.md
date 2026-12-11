

#### A. Add a reusable summary DataFrame helper & fix completion ordering
Right above `process_bulk_batch` (or inside `process_bulk_batch` around lines **815–847**), replace the summary creation and completion block with:

```python
def _build_summary_dataframe(summary_rows):
    summary_df = pd.DataFrame(summary_rows)
    summary_df = summary_df.drop(columns=["download_url", "filename"], errors="ignore")
    summary_df = summary_df.rename(columns={
        "bseg_id": "BSEG ID",
        "rate_type": "Rate Type",
        "total_lines": "Total Lines",
        "matched_lines": "Matched Lines",
        "mismatched_lines": "Mismatched Lines",
        "bill_status": "Status"
    })
    return summary_df
```

Inside `process_bulk_batch` (lines **819–846**), update to:

```python
        if job["summary"]:
            summary_df = _build_summary_dataframe(job["summary"])

            # Save to Disk
            with pd.ExcelWriter(summary_path, engine="openpyxl") as writer:
                summary_df.to_excel(writer, index=False, sheet_name="Run Summary")
            print(f"[Bulk Job {task_id}] Summary saved to {summary_path}")
            job["summary_download_url"] = f"/api/bulk-summary-download/{task_id}"

        zip_path = os.path.join(base_dir, "output", f"bulk_reports_{task_id}.zip")
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zip_out:
            for root, _, files in os.walk(task_output_dir):
                for f in files:
                    zip_out.write(os.path.join(root, f), arcname=f)

        job["version"] = APP_VERSION
        job["download_url"] = f"/api/bulk-download/{task_id}"
        job["status"] = "completed"
```
> *Note: Setting `download_url` and `summary_download_url` **before** setting `job["status"] = "completed"` prevents a race condition if `/api/bulk-status` polls right between those lines.*

#### B. Initialize `"summary_download_url"` in `bulk_start()` (line **1100**)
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
            "download_url": None,
            "summary_download_url": None,
            "error": None
        }
```

#### C. Add `/api/bulk-template` and `/api/bulk-summary-download/<task_id>` (after line **1148**)
All required modules (`io`, `os`, `openpyxl`, `Font`, `PatternFill`, `Alignment`, `pd`, `send_file`, `jsonify`) are already imported at the top of `bulk_route.py`:

```python
@bulk_bp.route("/api/bulk-template", methods=["GET"])
def bulk_template():
    wb = openpyxl.Workbook()

    # Sheet 1: Clean input sheet (only headers so blank/sample rows aren't processed)
    ws = wb.active
    ws.title = "Bulk_Input"

    headers = [
        "Service Agreement",
        "Bill Segment",
        "Rate Schedule",
        "Start Date",
        "End Date",
        "Bill Type"
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    col_widths = [22, 22, 18, 16, 16, 22]

    for col_idx, width in enumerate(col_widths, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    # Format ID & date columns as Text so Excel keeps leading zeros and YYYY-MM-DD
    for row_idx in range(2, 502):
        for col_idx in (1, 2, 4, 5):
            ws.cell(row=row_idx, column=col_idx).number_format = "@"

    # Sheet 2: Instructions (ignored by pd.read_excel which reads Sheet 1 by default)
    ws_info = wb.create_sheet(title="Instructions")
    ws_info.append(["Column Name", "Required", "Format / Accepted Values", "Example"])
    for col_idx, width in enumerate([24, 12, 55, 24], start=1):
        c = ws_info.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws_info.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

    instructions_rows = [
        ["Service Agreement", "Yes", "10-digit CC&B SA ID (alias: sa_id). Keep leading zeros.", "0123456789"],
        ["Bill Segment", "Yes", "12-digit CC&B BSEG ID (alias: bseg_id). Keep leading zeros.", "012345678901"],
        ["Rate Schedule", "Yes", "CC&B Rate Schedule code (alias: rate_type).", "B-19"],
        ["Start Date", "Yes", "Bill segment start date in YYYY-MM-DD format.", "2025-01-01"],
        ["End Date", "Yes", "Bill segment end date in YYYY-MM-DD format.", "2025-01-31"],
        ["Bill Type", "No", "normal (default), seasonal / seasonal_crossover / 1, or rate_change / rvc / 2", "normal"]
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


@bulk_bp.route("/api/bulk-summary-download/<task_id>", methods=["GET"])
def bulk_summary_download(task_id):
    base_dir = get_base_dir()
    summary_path = os.path.join(
        base_dir,
        "output",
        "Bulk_Summary",
        f"Bulk_Summary_{APP_VERSION}_{task_id}.xlsx"
    )
    download_filename = f"Bulk_Summary_{APP_VERSION}_{task_id[:8]}.xlsx"

    if os.path.exists(summary_path):
        return send_file(
            summary_path,
            as_attachment=True,
            download_name=download_filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    # Fallback: build dynamically from in-memory job summary if available
    job = BULK_JOBS.get(task_id)
    if job and job.get("summary"):
        summary_df = _build_summary_dataframe(job["summary"])
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            summary_df.to_excel(writer, index=False, sheet_name="Run Summary")
        buf.seek(0)
        return send_file(
            buf,
            as_attachment=True,
            download_name=download_filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    return jsonify({"error": "BSEG Summary file not found or not ready."}), 404
```

---

### 2. Frontend CSS & HTML (`web/templates/index.html`)

#### A. Add Styles inside `<style>` (right after `.download-zip-btn:hover` around line **192**)

```css
.bulk-template-btn {
  color: #007bff;
  font-size: 13px;
  font-weight: 600;
  text-decoration: none;
  border: 1px solid #007bff;
  padding: 5px 12px;
  border-radius: 4px;
  white-space: nowrap;
  background: #ffffff;
  transition: background 0.15s ease, color 0.15s ease;
}
.bulk-template-btn:hover {
  background: #eef6ff;
}

.bulk-overview-grid {
  display: flex;
  gap: 20px;
  align-items: stretch;
  justify-content: space-between;
  flex-wrap: wrap;
}
.bulk-overview-left {
  flex: 1 1 380px;
  display: flex;
  flex-direction: column;
  justify-content: center;
  text-align: left;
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

.bulk-chart-card {
  flex: 0 0 auto;
  min-width: 310px;
  max-width: 100%;
  background: #ffffff;
  border: 1px solid #e2e8f0;
  border-radius: 6px;
  padding: 12px 16px;
  text-align: left;
  color: #1e293b;
  box-sizing: border-box;
}
.bulk-chart-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  margin-bottom: 10px;
  padding-bottom: 8px;
  border-bottom: 1px solid #f1f5f9;
}
.bulk-chart-title {
  font-size: 13px;
  font-weight: 700;
  color: #1e293b;
}
.bulk-pass-pill {
  font-size: 11px;
  font-weight: 700;
  padding: 2px 8px;
  border-radius: 12px;
  background: #f1f5f9;
  color: #334155;
}
.bulk-chart-body {
  display: flex;
  align-items: center;
  gap: 18px;
}
.bulk-pie-wrap {
  position: relative;
  width: 132px;
  height: 132px;
  flex-shrink: 0;
}
.bulk-pie-svg {
  width: 132px;
  height: 132px;
  display: block;
  overflow: visible;
}
.bulk-pie-slice {
  cursor: pointer;
  transition: transform 0.16s ease, filter 0.16s ease;
  transform-origin: 66px 66px;
}
.bulk-pie-slice:hover,
.bulk-pie-slice.active {
  transform: scale(1.04);
  filter: brightness(1.06);
}
.bulk-pie-tooltip {
  position: absolute;
  left: 50%;
  top: -8px;
  transform: translate(-50%, -100%);
  background: #1e293b;
  color: #ffffff;
  font-size: 11px;
  font-weight: 600;
  padding: 4px 8px;
  border-radius: 4px;
  white-space: nowrap;
  pointer-events: none;
  opacity: 0;
  transition: opacity 0.12s ease;
  z-index: 10;
  box-shadow: 0 2px 6px rgba(0, 0, 0, 0.18);
}
.bulk-legend {
  display: flex;
  flex-direction: column;
  gap: 6px;
  min-width: 145px;
  font-size: 12px;
}
.bulk-legend-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  color: #334155;
  cursor: default;
  padding: 2px 4px;
  border-radius: 4px;
  transition: background 0.12s ease;
}
.bulk-legend-row:hover {
  background: #f8fafc;
}
.bulk-legend-label {
  display: flex;
  align-items: center;
  gap: 7px;
  font-weight: 600;
}
.bulk-legend-dot {
  width: 10px;
  height: 10px;
  border-radius: 2px;
  flex-shrink: 0;
}
.bulk-legend-val {
  font-weight: 700;
  color: #0f172a;
  font-variant-numeric: tabular-nums;
}
.bulk-legend-footer {
  margin-top: 4px;
  padding-top: 6px;
  border-top: 1px solid #f1f5f9;
  font-size: 11px;
  color: #64748b;
  font-weight: 600;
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

#### B. Update `#bulkSection` Header (lines **254–259**)
Replace lines 255–259 with:
```html
  <div class="bulk-title" style="display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-wrap: wrap;">
    <span>Bulk Rate Check</span>
    <a href="/api/bulk-template" download="Bulk_Rate_Check_Template.xlsx" class="bulk-template-btn">Download Template</a>
  </div>
```

#### C. Update `#bulkProgressContainer` (lines **288–319**)
Replace lines 288–319 (keep the closing `</div>` of `#bulkSection` on line 320):
```html
  <!-- status and progress-->
  <div id="bulkProgressContainer" class="progress-box" style="display: none;">
    <div class="bulk-overview-grid">
      <div class="bulk-overview-left">
        <div id="bulkStatusText" style="font-weight: 600; color: #2d2748;">Initializing Batch...</div>
        <div class="progress-bar-bg">
          <div id="bulkProgressBar" class="progress-bar-fill"></div>
        </div>
        <div class="stats-badge-row">
          <span>Processed:<strong id="bulkProcessedCount">0</strong>/<strong id="bulkTotalCount">0</strong> (<span id="bulkPercentText">0%</span>)</span>
          <span style="color: green;">Matches:<strong id="bulkMatchCount">0</strong></span>
          <span style="color: #e53e3e;">Mismatches:<strong id="bulkMismatchCount">0</strong></span>
        </div>
        <div id="bulkDownloadArea" style="display: none; margin-top: 15px;">
          <div class="bulk-download-actions">
            <a id="bulkDownloadBtn" class="download-zip-btn" href="#">Download All Comparison Report (.zip)</a>
            <a id="bulkSummaryDownloadBtn" class="download-summary-btn" href="#" style="display: none;">Download BSEG Summary (.xlsx)</a>
          </div>
        </div>
      </div>

      <!-- Overall Pie Chart -->
      <div id="bulkChartCard" class="bulk-chart-card">
        <div class="bulk-chart-header">
          <span class="bulk-chart-title">Overall Run Summary</span>
          <span id="bulkChartPassRate" class="bulk-pass-pill">Pass Rate: 0%</span>
        </div>
        <div class="bulk-chart-body">
          <div id="bulkPieChartContainer" class="bulk-pie-wrap">
            <div id="bulkPieTooltip" class="bulk-pie-tooltip"></div>
          </div>
          <div id="bulkPieLegend" class="bulk-legend"></div>
        </div>
      </div>
    </div>

    <!-- Collapsible Per Bill Line Breakdown -->
    <div id="bulkSummaryArea" style="display: none; margin-top: 20px;">
      <div class="bulk-summary-header">
        <div class="bulk-summary-title-wrap">
          <h4 style="margin: 0; color: #1e293b; font-size: 14px;">Per Bill Line Breakdown</h4>
          <span id="bulkSummaryRowCount" class="bulk-summary-badge">0 BSEGs</span>
        </div>
        <button type="button" id="toggleBulkTableBtn" class="bulk-collapse-btn" aria-expanded="true" onclick="toggleBulkSummaryTable()">
          <span id="toggleBulkTableIcon">&#9650;</span>
          <span id="toggleBulkTableLabel">Collapse Table</span>
        </button>
      </div>
      <div id="bulkSummaryTableWrap" class="bulk-summary-table-wrap">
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

### 3. Frontend JavaScript (`web/static/js/my_script.js`)

#### A. Add Pie Chart, Collapse Toggle & Reset Helpers (right above `startBulkRun()` around line **948**)

```javascript
let _bulkTableCollapsed = false;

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

  // Pass rate pill based on completed BSEGs so far
  if (passPill) {
    if (processedDone > 0) {
      const passRate = ((matched / processedDone) * 100).toFixed(1);
      passPill.textContent = `Pass Rate: ${passRate}%`;
      passPill.style.background = matched === processedDone ? "#dcfce7" : (matched === 0 ? "#fee2e2" : "#e0f2fe");
      passPill.style.color = matched === processedDone ? "#166534" : (matched === 0 ? "#991b1b" : "#0369a1");
    } else {
      passPill.textContent = "Pass Rate: --";
      passPill.style.background = "#f1f5f9";
      passPill.style.color = "#475569";
    }
  }

  const slices = [
    { key: "matched", label: "Matched", count: matched, color: "#16a34a" },
    { key: "mismatched", label: "Mismatched", count: mismatched, color: "#dc2626" }
  ];
  if (errorCount > 0) {
    slices.push({ key: "error", label: "Error", count: errorCount, color: "#f59e0b" });
  }
  if (pending > 0 || (processedDone === 0 && total === 0)) {
    slices.push({ key: "pending", label: "Pending", count: pending, color: "#cbd5e1" });
  }

  const activeSlices = slices.filter(s => s.count > 0);
  const cx = 66, cy = 66, r = 58;
  let svgShapes = "";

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
        fill="${s.color}"
      />`;
  } else {
    let currentAngle = 0;
    svgShapes = activeSlices.map(s => {
      const sliceAngle = (s.count / denominator) * 360;
      const endAngle = currentAngle + sliceAngle;
      const pct = ((s.count / denominator) * 100).toFixed(1);
      const pathD = _describePieSlice(cx, cy, r, currentAngle, endAngle);
      currentAngle = endAngle;
      return `
        <path
          class="bulk-pie-slice"
          data-slice-key="${s.key}"
          data-label="${s.label}"
          data-count="${s.count}"
          data-pct="${pct}"
          d="${pathD}"
          fill="${s.color}"
          stroke="#ffffff"
          stroke-width="1.5"
        />`;
    }).join("");
  }

  pieWrap.innerHTML = `
    <div id="bulkPieTooltip" class="bulk-pie-tooltip"></div>
    <svg class="bulk-pie-svg" viewBox="0 0 132 132" role="img" aria-label="Bulk run overall pie chart">
      ${svgShapes}
    </svg>
  `;

  // Line-level overall accuracy footer
  let totalLinesSum = 0;
  let matchedLinesSum = 0;
  summaryList.forEach(item => {
    totalLinesSum += Number(item.total_lines || 0);
    matchedLinesSum += Number(item.matched_lines || 0);
  });

  const lineSummaryHtml = totalLinesSum > 0
    ? `<div class="bulk-legend-footer">Lines Matched: ${matchedLinesSum}/${totalLinesSum} (${((matchedLinesSum / totalLinesSum) * 100).toFixed(1)}%)</div>`
    : `<div class="bulk-legend-footer">Total BSEGs: ${total}</div>`;

  legendEl.innerHTML = slices.map(s => {
    const pct = total > 0 || processedDone > 0
      ? ((s.count / denominator) * 100).toFixed(1)
      : "0.0";
    return `
      <div class="bulk-legend-row" data-slice-key="${s.key}">
        <span class="bulk-legend-label">
          <span class="bulk-legend-dot" style="background: ${s.color};"></span>
          <span>${s.label}</span>
        </span>
        <span class="bulk-legend-val">${s.count} (${pct}%)</span>
      </div>`;
  }).join("") + lineSummaryHtml;

  // Bind hover tooltips cleanly
  const tooltip = document.getElementById("bulkPieTooltip");
  pieWrap.querySelectorAll(".bulk-pie-slice").forEach(sliceEl => {
    sliceEl.addEventListener("mouseenter", () => {
      if (!tooltip) return;
      const lbl = sliceEl.getAttribute("data-label");
      const cnt = sliceEl.getAttribute("data-count");
      const pct = sliceEl.getAttribute("data-pct");
      tooltip.textContent = `${lbl}: ${cnt} (${pct}%)`;
      tooltip.style.opacity = "1";
    });
    sliceEl.addEventListener("mouseleave", () => {
      if (tooltip) tooltip.style.opacity = "0";
    });
  });

  // Highlight pie slice when hovering legend row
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

#### B. Hook into `startBulkRun()` (lines **970–1100**)

1. Near line **983**, add lookups for the new elements:
```javascript
const summaryDownloadBtn = document.getElementById("bulkSummaryDownloadBtn");
const summaryRowCount = document.getElementById("bulkSummaryRowCount");
```

2. Right after resetting `summaryBody.innerHTML = "";` (around line **1001**), reset the new UI state:
```javascript
if (summaryDownloadBtn) {
  summaryDownloadBtn.style.display = "none";
  summaryDownloadBtn.href = "#";
}
if (summaryRowCount) summaryRowCount.textContent = "0 BSEGs";
toggleBulkSummaryTable(true);
renderBulkPieChart({ total: 0, matched: 0, mismatched: 0, summary: [], status: "processing" });
```
Also right after `totalCount.textContent = data.total_rows || "0";` (around line **1025**):
```javascript
renderBulkPieChart({ total: data.total_rows || 0, matched: 0, mismatched: 0, summary: [], status: "processing" });
```

3. Inside `pollInterval`:
- In the error block (lines **1035–1042**), render any partial summary/chart before returning so partial progress isn't lost:
```javascript
if (!statusRes.ok || statusData.error || statusData.status == "error") {
  clearInterval(pollInterval);
  sessionStorage.removeItem("activeBulkTaskId");
  if (statusData && (statusData.total || (statusData.summary && statusData.summary.length > 0))) {
    renderBulkPieChart(statusData);
    if (statusData.summary && statusData.summary.length > 0 && summaryDownloadBtn && downloadArea) {
      summaryDownloadBtn.href = statusData.summary_download_url || `/api/bulk-summary-download/${taskId}`;
      summaryDownloadBtn.style.display = "inline-block";
      downloadArea.style.display = "block";
    }
  }
  const errorMsg = statusData.error || "Batch Failed";
  statusText.textContent = `Error: ${errorMsg}`;
  runBtn.disabled = false;
  runBtn.textContent = "Run Bulk Rate Check";
  alert(`Bulk Run Error:\n\n${errorMsg}`);
  return;
}
```
- Right after updating `mismatchCount.textContent = ...` (around line **1052**), call:
```javascript
renderBulkPieChart(statusData);
```
- Inside `if (statusData.summary && statusData.summary.length > 0 && summaryBody && summaryArea)` (around line **1060**), update the row count pill:
```javascript
if (summaryRowCount) {
  summaryRowCount.textContent = `${statusData.summary.length} BSEG${statusData.summary.length === 1 ? "" : "s"}`;
}
```
- Inside the completion block (lines **1086–1099**), wire up `#bulkSummaryDownloadBtn` and do a final chart render:
```javascript
if (statusData.status == "completed") {
  clearInterval(pollInterval);
  sessionStorage.removeItem("activeBulkTaskId");
  statusText.textContent = "Bulk Processing completed!";
  progressBar.style.width = "100%";
  percentText.textContent = "100%";
  runBtn.disabled = false;
  runBtn.textContent = "Run Bulk Rate Check";
  renderBulkPieChart(statusData);

  if (statusData.download_url) {
    downloadBtn.href = statusData.download_url;
    downloadArea.style.display = "block";
  }
  if (summaryDownloadBtn && (statusData.summary_download_url || (statusData.summary && statusData.summary.length > 0))) {
    summaryDownloadBtn.href = statusData.summary_download_url || `/api/bulk-summary-download/${taskId}`;
    summaryDownloadBtn.style.display = "inline-block";
    downloadArea.style.display = "block";
  }
}
```

#### C. Expose `toggleBulkSummaryTable` on `window` (around line **1128**)
```javascript
window.startBulkRun           = startBulkRun;
window.toggleBulkSummaryTable = toggleBulkSummaryTable;
```

> *Tip:* If lines 1–945 of `my_script.js` contain a page-reload handler that resumes polling from `sessionStorage.getItem("activeBulkTaskId")`, call `renderBulkPieChart(statusData)` and set `summaryDownloadBtn.href` there too so resumed runs show the exact same chart and download button.
