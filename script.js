let workbookData = {};
let chartInstance = null;

// Load Excel
fetch("data/Intern_Assignment_Data_v3.xlsx")
  .then(res => res.arrayBuffer())
  .then(data => {
    const workbook = XLSX.read(data, { type: "array" });
    workbook.SheetNames.forEach(sheet => {
      workbookData[sheet] = XLSX.utils.sheet_to_json(
        workbook.Sheets[sheet]
      );
    });
    updateDashboard();
  });
// Helpers
function normalizePhone(phone) {
  return phone ? phone.toString().replace(/\D/g, "").slice(-10) : null;
}

function getTimeKey(dateValue, granularity) {
  const date = new Date(dateValue);
  if (granularity === "daily")
    return date.toISOString().split("T")[0];

  if (granularity === "monthly")
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;

  const temp = new Date(date);
  temp.setDate(temp.getDate() + 4 - (temp.getDay() || 7));
  const yearStart = new Date(temp.getFullYear(), 0, 1);
  const week = Math.ceil((((temp - yearStart) / 86400000) + 1) / 7);
  return `${temp.getFullYear()}-W${week}`;
}
// Aggregation
function aggregateData(data, view, granularity) {
  const entityMap = {};

  data.forEach(row => {
    let entity, dateKey;

    if (view === "sessions") {
      entity = row.device_id;
      dateKey = getTimeKey(row.date, granularity);
    } else if (view === "orders") {
      entity = normalizePhone(row.phone);
      dateKey = getTimeKey(row.order_date, granularity);
    } else {
      entity = normalizePhone(row.phone);
      dateKey = getTimeKey(row.call_date, granularity);
    }

    if (!entity || !dateKey) return;

    const key = `${entity}_${dateKey}`;
    entityMap[key] = (entityMap[key] || 0) + 1;
  });
  const summary = {};
  Object.keys(entityMap).forEach(k => {
    const time = k.split("_").pop();
    summary[time] = (summary[time] || 0) + entityMap[k];
  });

  return summary;
}
// Derived metric
function calculateDerivedMetric(granularity) {
  const orders = aggregateData(workbookData.Orders, "orders", granularity);
  const calls = aggregateData(workbookData.Calls, "calls", granularity);

  const result = {};
  Object.keys(orders).forEach(t => {
    result[t] = orders[t] / (calls[t] || 1);
  });

  return result;
}
// Chart
function renderChart(data, label) {
  const ctx = document.getElementById("chart").getContext("2d");
  if (chartInstance) chartInstance.destroy();

  chartInstance = new Chart(ctx, {
    type: "line",
    data: {
      labels: Object.keys(data),
      datasets: [{
        label: label,
        data: Object.values(data),
        borderWidth: 2
      }]
    }
  });
}
// Update dashboard
function updateDashboard() {
  const granularity = document.getElementById("granularity").value;
  const view = document.getElementById("view").value;

  let data, label;

  if (view === "orders") {
    data = calculateDerivedMetric(granularity);
    label = "Orders per Call";
  } else if (view === "sessions") {
    data = aggregateData(workbookData.Sessions, "sessions", granularity);
    label = "Total Sessions";
  } else {
    data = aggregateData(workbookData.Calls, "calls", granularity);
    label = "Total Calls";
  }

  renderChart(data, label);
}
// Events
document.getElementById("granularity").addEventListener("change", updateDashboard);
document.getElementById("view").addEventListener("change", updateDashboard);
