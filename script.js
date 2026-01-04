const fileInput = document.getElementById("fileInput");
const tableBody = document.getElementById("tableBody");

const invoiceCount = document.getElementById("invoiceCount");
const quotationCount = document.getElementById("quotationCount");
const taxValue = document.getElementById("taxValue");

fileInput.addEventListener("change", handleFile);

function handleFile(e) {
  const reader = new FileReader();
  reader.onload = function (e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet);
    renderTable(rows);
  };
  reader.readAsArrayBuffer(e.target.files[0]);
}

function renderTable(data) {
  tableBody.innerHTML = "";

  let taxSum = 0;
  let invoiceTotal = 0;

  quotationCount.innerText = data.length;

  data.forEach(row => {
    const total = Number(row.sub_total) + Number(row.tax);
    taxSum += Number(row.tax);

    if (row.invoice_id) invoiceTotal++;

    const tr = document.createElement("tr");

    tr.innerHTML = `
      <td>${row.customer_name}</td>
      <td>${row.quotation_id}</td>
      <td>${row.sub_total}</td>
      <td>${row.tax}</td>
      <td>${total}</td>
      <td>${row.date}</td>
      <td class="${isExpired(row.expiry_date) ? 'expired' : ''}">
        ${row.expiry_date}
      </td>
      <td>
        ${row.invoice_id ? `<span class="tag invoiced">Invoiced - ${row.invoice_id}</span>` : ""}
        ${row.status === "Accepted" ? `<span class="tag accepted">Accepted</span>` : ""}
      </td>
    `;

    tableBody.appendChild(tr);
  });

  invoiceCount.innerText = invoiceTotal;
  taxValue.innerText = taxSum;
}

function isExpired(date) {
  return new Date(date) < new Date();
}
