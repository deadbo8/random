The simplest way is **2 `<select>` dropdowns** right above the table inside `#bulkSummaryTableWrap` and a small **`renderBulkSummaryTable()`** function that filters `_bulkLatestSummary` client-side.

---

### 1. HTML (`web/templates/index.html`)
Add these two dropdowns inside `<div id="bulkSummaryTableWrap" ...>` right above `<table ...>`:

```html
      <div id="bulkSummaryTableWrap" class="bulk-summary-table-wrap" style="display: none;">
        <div style="display: flex; align-items: center; gap: 10px; flex-wrap: wrap; margin-bottom: 10px;">
          <select id="bulkTableStatusFilter" onchange="renderBulkSummaryTable()" style="padding: 5px 10px; font-size: 12px; border: 1px solid #cbd5e1; border-radius: 4px; background: #fff; color: #1e293b; cursor: pointer;">
            <option value="ALL">All Status</option>
            <option value="MATCH">Match</option>
            <option value="MISMATCH">Mismatch</option>
          </select>

          <select id="bulkTableRateFilter" onchange="renderBulkSummaryTable()" style="padding: 5px 10px; font-size: 12px; border: 1px solid #cbd5e1; border-radius: 4px; background: #fff; color: #1e293b; cursor: pointer;">
            <option value="ALL">All Rates</option>
          </select>
        </div>

        <table style="width: 100%; ...">
```

---

### 2. JavaScript (`web/static/js/my_script.js`)

#### A. Add these two small functions (right above `startBulkRun()`)

```javascript
let _bulkTableRateSig = "";

function populateBulkTableRateFilter(summaryList) {
  const rateSel = document.getElementById("bulkTableRateFilter");
  if (!rateSel) return;

  const rates = Array.from(
    new Set(summaryList.map(r => String(r.rate_type || "").trim().toUpperCase()).filter(Boolean))
  ).sort();

  const sig = rates.join("|");
  if (sig === _bulkTableRateSig) return;
  _bulkTableRateSig = sig;

  const prev = rateSel.value || "ALL";
  rateSel.innerHTML = `<option value="ALL">All Rates</option>` +
    rates.map(rc => `<option value="${rc}">${rc}</option>`).join("");
  if ([...rateSel.options].some(o => o.value === prev)) rateSel.value = prev;
}

function renderBulkSummaryTable() {
  const summaryBody = document.getElementById("bulkSummaryBody");
  const summaryRowCount = document.getElementById("bulkSummaryRowCount");
  if (!summaryBody) return;

  const statusVal = document.getElementById("bulkTableStatusFilter")?.value || "ALL";
  const rateVal = document.getElementById("bulkTableRateFilter")?.value || "ALL";

  const filtered = _bulkLatestSummary.filter(item => {
    const statusOk =
      statusVal === "ALL" ||
      (statusVal === "MATCH" && item.bill_status === "MATCH") ||
      (statusVal === "MISMATCH" && item.bill_status !== "MATCH");

    const itemRate = String(item.rate_type || "").trim().toUpperCase();
    const rateOk = rateVal === "ALL" || itemRate === rateVal;

    return statusOk && rateOk;
  });

  if (summaryRowCount) {
    const total = _bulkLatestSummary.length;
    summaryRowCount.textContent = filtered.length === total
      ? `${total} BSEG${total === 1 ? "" : "s"}`
      : `${filtered.length} / ${total} BSEGs`;
  }

  if (filtered.length === 0) {
    summaryBody.innerHTML = `
      <tr>
        <td colspan="7" style="padding: 12px; text-align: center; color: #64748b; font-style: italic;">
          No matching records found.
        </td>
      </tr>`;
    return;
  }

  summaryBody.innerHTML = filtered.map(item => `
    <tr style="border-bottom: 1px solid #e2e8f0; color: #000000;">
      <td style="padding: 8px 10px; font-weight: 700; color: #000000;">${item.bseg_id}</td>
      <td style="padding: 8px 10px; font-weight: 600; color: #000000;">${item.rate_type}</td>
      <td style="padding: 8px 10px; font-weight: 600; color: #000000;">${item.total_lines}</td>
      <td style="padding: 8px 10px; color: #15803d; font-weight: bold;">${item.matched_lines}</td>
      <td style="padding: 8px 10px; color: #b91c1c; font-weight: bold;">${item.mismatched_lines}</td>
      <td style="padding: 8px 10px;">
        <span style="padding: 2px 7px; border-radius: 4px; font-size: 11px; font-weight: bold; background: ${item.bill_status === 'MATCH' ? '#dcfce7' : '#fee2e2'}; color: ${item.bill_status === 'MATCH' ? '#166534' : '#991b1b'};">
          ${item.bill_status}
        </span>
      </td>
      <td style="padding: 8px 10px; text-align: center;">
        ${item.download_url
          ? `<a href="${item.download_url}" target="_blank" download style="color: #2563eb; text-decoration: underline;">Download</a>`
          : `<span style="color: #94a3b8;">N/A</span>`
        }
      </td>
    </tr>
  `).join("");
}
```

#### B. Replace the `summaryBody.innerHTML = ...` block inside `pollInterval` (around lines **1058–1082**) with:

```javascript
      if (statusData.summary && statusData.summary.length > 0 && summaryBody && summaryArea) {
        summaryArea.style.display = "block";
        _bulkLatestSummary = statusData.summary;
        populateBulkTableRateFilter(_bulkLatestSummary);
        renderBulkSummaryTable();
      }
```

#### C. Reset on new run (inside `startBulkRun()` reset block) & expose on `window`:
```javascript
// Inside startBulkRun() reset block:
_bulkTableRateSig = "";
const tblStatus = document.getElementById("bulkTableStatusFilter");
const tblRate = document.getElementById("bulkTableRateFilter");
if (tblStatus) tblStatus.value = "ALL";
if (tblRate) tblRate.innerHTML = `<option value="ALL">All Rates</option>`;
```

```javascript
// In EXPOSE FUNCTIONS:
window.renderBulkSummaryTable = renderBulkSummaryTable;
```
