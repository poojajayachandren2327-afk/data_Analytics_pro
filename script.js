let chartInstance = null;

document.getElementById("process-btn").addEventListener("click", () => {
  const fileInput = document.getElementById("excelFile");
  const statusMsg = document.getElementById("status-msg");

  if (!fileInput.files || fileInput.files.length === 0) {
    statusMsg.textContent = "Please choose an Excel file first!";
    return;
  }

  const file = fileInput.files[0];
  const reader = new FileReader();

  reader.onload = (e) => {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: "array", cellDates: true });

      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const rows = XLSX.utils.sheet_to_json(worksheet, { raw: false });

      if (!rows || rows.length === 0) {
        statusMsg.textContent = "No data found in the Excel sheet.";
        return;
      }

      statusMsg.textContent = `Loaded ${rows.length} rows from "${firstSheetName}".`;
      renderTable(rows);
      renderChart(rows);
    } catch (err) {
      console.error(err);
      statusMsg.textContent = "Error reading Excel file. Check console for details.";
    }
  };

  reader.readAsArrayBuffer(file);
});

function formatCellValue(val) {
  if (val === undefined || val === null) return "";

  if (val instanceof Date && !isNaN(val.getTime())) {
    const day = String(val.getDate()).padStart(2, "0");
    const month = String(val.getMonth() + 1).padStart(2, "0");
    const year = val.getFullYear();
    return `${day}-${month}-${year}`;
  }

  return String(val);
}

function renderTable(rows) {
  const container = document.getElementById("table-container");
  const headers = Object.keys(rows[0]);

  let html = "<table><thead><tr>";
  headers.forEach((h) => {
    html += `<th>${escapeHTML(String(h))}</th>`;
  });
  html += "</tr></thead><tbody>";

  rows.forEach((row) => {
    html += "<tr>";
    headers.forEach((h) => {
      const formatted = formatCellValue(row[h]);
      html += `<td>${escapeHTML(formatted)}</td>`;
    });
    html += "</tr>";
  });

  html += "</tbody></table>";
  container.innerHTML = html;
}

function renderChart(rows) {
  const ctx = document.getElementById("myChart").getContext("2d");
  const headers = Object.keys(rows[0]);

  const labelKey = headers[0];
  const labels = rows.map((r) => formatCellValue(r[labelKey]));

  const numericKeys = headers.slice(1).filter((key) =>
    rows.some(
      (r) =>
        typeof r[key] === "number" ||
        (!(r[key] instanceof Date) && r[key] !== "" && r[key] !== null && !isNaN(Number(r[key])))
    )
  );

  const colors = ["#2563eb", "#16a34a", "#f59e0b", "#dc2626", "#7c3aed"];

  const datasets = numericKeys.map((key, idx) => ({
    label: key,
    data: rows.map((r) => {
      if (r[key] instanceof Date) return 0;
      const num = Number(r[key]);
      return isNaN(num) ? 0 : num;
    }),
    backgroundColor: colors[idx % colors.length],
  }));

  if (chartInstance) {
    chartInstance.destroy();
  }

  chartInstance = new Chart(ctx, {
    type: "bar",
    data: {
      labels: labels,
      datasets: datasets,
    },
    options: {
      responsive: true,
      scales: {
        y: {
          beginAtZero: true,
        },
      },
    },
  });
}

function escapeHTML(str) {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}