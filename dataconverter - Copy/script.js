const excelInput = document.getElementById("excelFile");
const templateSelect = document.getElementById("template");
const generateBtn = document.getElementById("generateBtn");
const printBtn = document.getElementById("printBtn");
const statement = document.getElementById("statement");
const statusText = document.getElementById("status");

let workbookData = null;

const DEFAULT_OPENING_BALANCE = 4657.0;

/* =====================================
   HELPER FUNCTIONS
===================================== */

function normalize(value) {
  return String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function safe(value) {
  return String(value ?? "").replace(
    /[&<>"']/g,
    (char) =>
      ({
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&#39;",
      })[char],
  );
}

function numberValue(value) {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }

  const cleaned = String(value ?? "")
    .replace(/,/g, "")
    .replace(/[₹$]/g, "")
    .replace(/[^\d.-]/g, "");

  const result = Number(cleaned);

  return Number.isFinite(result) ? result : 0;
}

function money(value) {
  return numberValue(value).toLocaleString("en-IN", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function getValue(row, aliases) {
  if (!row) return "";

  const keys = Object.keys(row);

  for (const alias of aliases) {
    const wanted = normalize(alias);
    const key = keys.find((item) => normalize(item) === wanted);

    if (key && row[key] !== undefined && row[key] !== null) {
      return row[key];
    }
  }

  return "";
}

function getSummaryValue(summary, aliases) {
  const wanted = aliases.map(normalize);

  const row = summary.find((item) => {
    const field = normalize(
      getValue(item, ["Field", "Key", "Name", "Parameter"]),
    );

    return wanted.includes(field);
  });

  return row ? getValue(row, ["Value", "Details", "Data"]) : "";
}

function setStatus(message, error = false) {
  statusText.textContent = message;
  statusText.classList.toggle("error", error);
}

function formatDate(value) {
  if (!value) return "";

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${String(value.getDate()).padStart(2, "0")}-${String(value.getMonth() + 1).padStart(2, "0")}-${value.getFullYear()}`;
  }

  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);

    if (!parsed) return String(value);

    return `${String(parsed.d).padStart(2, "0")}-${String(parsed.m).padStart(2, "0")}-${parsed.y}`;
  }

  const text = String(value).trim();
  const parsed = new Date(text);

  if (Number.isNaN(parsed.getTime())) return text;

  return `${String(parsed.getDate()).padStart(2, "0")}-${String(parsed.getMonth() + 1).padStart(2, "0")}-${parsed.getFullYear()}`;
}

function formatTime(value) {
  if (!value) return "";

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.toLocaleTimeString("en-IN", {
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
      hour12: false,
    });
  }

  if (typeof value === "number" && value >= 0 && value < 1) {
    const seconds = Math.round(value * 86400);
    const h = String(Math.floor(seconds / 3600)).padStart(2, "0");
    const m = String(Math.floor((seconds % 3600) / 60)).padStart(2, "0");
    const s = String(seconds % 60).padStart(2, "0");

    return `${h}:${m}:${s}`;
  }

  const text = String(value).trim();
  const timeMatch = text.match(/(\d{1,2}:\d{2}(?::\d{2})?)/);
  return timeMatch ? timeMatch[1] : text;
}

function isCredit(nature) {
  const value = normalize(nature);

  return (
    value.includes("credit") ||
    value === "cr" ||
    value.includes("recharge") ||
    value.includes("refund") ||
    value.includes("deposit")
  );
}

function isDebit(nature) {
  const value = normalize(nature);

  return (
    value.includes("debit") ||
    value === "dr" ||
    value.includes("toll") ||
    value.includes("deduction") ||
    value.includes("payment") ||
    value.includes("swipe")
  );
}

/* =====================================
   REMOVE NETLIFY BADGE
===================================== */

function removeNetlifyBadge() {
  document.querySelectorAll("*").forEach((el) => {
    const tag = el.tagName ? el.tagName.toLowerCase() : "";
    const text = el.textContent ? el.textContent.trim() : "";
    if (
      tag.includes("netlify") ||
      text === "Powered by Netlify" ||
      (el.shadowRoot && el.shadowRoot.textContent.includes("Netlify"))
    ) {
      el.remove();
    }
  });
}

window.addEventListener("load", () => setTimeout(removeNetlifyBadge, 500));
window.addEventListener("beforeprint", removeNetlifyBadge);

/* =====================================
   SMART EXCEL PARSER HELPERS
===================================== */

function extractTopSummary(rows) {
  const summaryMap = [];

  for (const row of rows) {
    for (let i = 0; i < row.length - 1; i++) {
      const label = String(row[i] ?? "").trim();
      const value = row[i + 1];

      if (!label) continue;

      if (
        value !== undefined &&
        value !== null &&
        String(value).trim() !== ""
      ) {
        summaryMap.push({
          Field: label,
          Value: value,
        });
      }
    }
  }

  return summaryMap;
}

function findHeaderRowIndex(rows) {
  return rows.findIndex((row) => {
    const normalizedCells = row.map((cell) => normalize(cell));

    return (
      (normalizedCells.includes("processingtime") &&
        normalizedCells.includes("transactionid")) ||
      (normalizedCells.includes("txndateandtime") &&
        normalizedCells.includes("txnid")) ||
      (normalizedCells.includes("datetime") &&
        normalizedCells.includes("uniquetransactionid")) ||
      (normalizedCells.includes("date") &&
        normalizedCells.includes("transactionid")) ||
      (normalizedCells.includes("transactiondatetime") &&
        normalizedCells.includes("transactionid"))
    );
  });
}

/* =====================================
   TRANSACTION MAPPING
===================================== */

function mapTransaction(row) {
  // 1. Processing Time -> Transaction Date Time / Processing Time
  const processingRaw = getValue(row, [
    "Processing Time",
    "Processing Date",
    "Processing Date Time",
    "Transaction Date Time",
    "DateTime",
    "Date & Time",
    "Transaction Date",
    "Txn Date",
    "Txn Date and Time",
    "Date",
  ]);

  // 2. Transaction Time -> Toll Reader Date Time / Transaction Time
  const tollReaderRaw = getValue(row, [
    "Toll Reader Date Time",
    "Transaction Time",
    "Txn Time",
  ]);

  const procDate = formatDate(processingRaw);
  const procTime = formatTime(processingRaw);

  const hasTollReader = String(tollReaderRaw ?? "").trim() !== "";
  const finalTxRaw = hasTollReader ? tollReaderRaw : processingRaw;

  const txDate = formatDate(finalTxRaw);
  const txTime = formatTime(finalTxRaw);

  const nature = getValue(row, [
    "Nature",
    "Transaction Type",
    "Type",
    "Nature (C/D)",
    "Nature (CR/DR)",
    "Transaction Type (C/D)",
  ]);

  const amount = numberValue(
    getValue(row, ["Amount", "Transaction Amount", "Txn Amount", "Amount (₹)"]),
  );

  const explicitCredit = getValue(row, [
    "Credit",
    "Credit Amt",
    "Credit Amount",
    "Amount CR",
    "Amount (Rs.) (CR)",
  ]);

  const explicitDebit = getValue(row, [
    "Debit",
    "Debit Amt",
    "Debit Amount",
    "Amount DR",
    "Amount (Rs.) (DR)",
  ]);

  let credit = 0;
  let debit = 0;

  if (explicitCredit !== "") {
    credit = numberValue(explicitCredit);
  }

  if (explicitDebit !== "") {
    debit = numberValue(explicitDebit);
  }

  if (explicitCredit === "" && explicitDebit === "") {
    if (isCredit(nature)) {
      credit = amount;
    } else if (isDebit(nature)) {
      debit = amount;
    }
  }

  const autoNature =
    nature || (credit > 0 ? "Credit" : debit > 0 ? "Debit" : "Non-Financial");

  const description = getValue(row, [
    "Description",
    "Transaction Description",
    "Payment Through",
    "Narration",
    "Details",
    "Toll Plaza",
    "Toll Plaza Name",
  ]);

  const transactionId = getValue(row, [
    "Transaction ID",
    "Unique Transaction ID",
    "Txn ID",
    "Reference Number",
  ]);

  const activity = getValue(row, [
    "Activity",
    "Nature",
    "Txn Nature",
    "Transaction Type",
    "Type",
  ]);

  const tollPlaza = getValue(row, [
    "Toll Plaza",
    "Toll Plaza Name",
    "Payment Through",
  ]);

  return {
    date: procDate,
    time: procTime,
    processingDate: procDate,
    processingTime: procTime,
    transactionDate: txDate,
    transactionTime: txTime,
    nature: autoNature,
    activity: activity || autoNature,
    amount: amount || credit || debit,
    credit,
    debit,
    description,
    id: transactionId,
    tollPlaza,
    openingBalance: getValue(row, ["Opening Balance", "Opening Balance (₹)"]),
    closingBalance: getValue(row, ["Closing Balance", "Closing Balance (₹)"]),
  };
}

/* =====================================
   TRANSACTION DATE SORTING
===================================== */

function getTransactionTimestamp(row) {
  const dateParts = String(row.date || "").split("-");
  const timeParts = String(row.time || "00:00:00").split(":");

  if (dateParts.length !== 3) {
    return 0;
  }

  const day = Number(dateParts[0]);
  const month = Number(dateParts[1]);
  const year = Number(dateParts[2]);

  const hours = Number(timeParts[0] || 0);
  const minutes = Number(timeParts[1] || 0);
  const seconds = Number(timeParts[2] || 0);

  return new Date(year, month - 1, day, hours, minutes, seconds).getTime();
}

/* =====================================
   LOAD EXCEL FILE
===================================== */

excelInput.addEventListener("change", async function () {
  workbookData = null;
  printBtn.disabled = true;

  const file = this.files[0];

  if (!file) {
    setStatus("Please select an Excel file.", true);
    return;
  }

  try {
    if (typeof XLSX === "undefined") {
      throw new Error(
        "Excel library did not load. Check your internet connection.",
      );
    }

    const buffer = await file.arrayBuffer();

    const workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true,
    });

    if (!workbook.SheetNames.length) {
      throw new Error("No worksheets found.");
    }

    const selectedSheetName =
      workbook.SheetNames.find((name) => normalize(name) === "transactions") ||
      workbook.SheetNames[0];

    const sheet = workbook.Sheets[selectedSheetName];

    const rawRows = XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      defval: "",
    });

    const headerRowIndex = findHeaderRowIndex(rawRows);

    let summary = [];
    let transactions = [];

    if (headerRowIndex !== -1) {
      const summaryRows = rawRows.slice(0, headerRowIndex);

      summary = extractTopSummary(summaryRows);

      const headers = rawRows[headerRowIndex].map((h) =>
        String(h ?? "").trim(),
      );

      for (let i = headerRowIndex + 1; i < rawRows.length; i++) {
        const row = rawRows[i];

        const isEmpty = row.every((cell) => String(cell ?? "").trim() === "");

        if (isEmpty) continue;

        const isTotalRow = row.some((cell) => normalize(cell) === "total");

        if (isTotalRow) continue;

        const obj = {};

        headers.forEach((header, colIndex) => {
          if (header) {
            obj[header] = row[colIndex] ?? "";
          }
        });

        transactions.push(obj);
      }
    } else {
      transactions = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    }

    const summarySheetName = workbook.SheetNames.find(
      (name) => normalize(name) === "summary",
    );

    if (summarySheetName) {
      const extraSummary = XLSX.utils.sheet_to_json(
        workbook.Sheets[summarySheetName],
        { defval: "" },
      );

      summary = [...summary, ...extraSummary];
    }

    if (!transactions.length) {
      throw new Error("No transaction records found in the Excel file.");
    }

    workbookData = {
      transactions,
      summary,
    };

    setStatus(
      `Excel uploaded successfully. ${transactions.length} transaction records found.`,
    );
  } catch (error) {
    workbookData = null;
    setStatus(error.message, true);
  }
});

/* =====================================
   COMMON DATA AND RUNNING BALANCE
===================================== */

function prepareData() {
  const summary = workbookData.summary;

  const tx = workbookData.transactions.map(mapTransaction);

  const totalCredit = tx.reduce((sum, row) => sum + row.credit, 0);

  const totalDebit = tx.reduce((sum, row) => sum + row.debit, 0);

  const openingAliases = [
    "Opening Balance",
    "Opening Balance (Rs.)",
    "Opening Balance (₹)",
    "Opening Bal",
    "Opening",
  ];

  const summaryOpening = getSummaryValue(summary, openingAliases);

  const transactionOpening = getValue(
    workbookData.transactions[0],
    openingAliases,
  );

  let opening;
  let usedDefaultOpening = false;

  if (
    summaryOpening !== "" &&
    summaryOpening !== null &&
    summaryOpening !== undefined
  ) {
    opening = numberValue(summaryOpening);
  } else if (
    transactionOpening !== "" &&
    transactionOpening !== null &&
    transactionOpening !== undefined
  ) {
    opening = numberValue(transactionOpening);
  } else {
    opening = DEFAULT_OPENING_BALANCE;
    usedDefaultOpening = true;
  }

  const chronologicalTransactions = tx
    .map((row, index) => ({
      row,
      index,
      timestamp: getTransactionTimestamp(row),
    }))
    .sort((a, b) => {
      return a.timestamp - b.timestamp || a.index - b.index;
    });

  let runningBalance = opening;

  chronologicalTransactions.forEach((item) => {
    const row = item.row;

    row.openingBalance = runningBalance;

    runningBalance += row.credit - row.debit;

    row.closingBalance =
      Math.round((runningBalance + Number.EPSILON) * 100) / 100;
  });

  const closing = Math.round((runningBalance + Number.EPSILON) * 100) / 100;

  const firstRow = workbookData.transactions[0];

  return {
    summary,
    tx,
    totalCredit,
    totalDebit,
    opening,
    closing,
    usedDefaultOpening,

    customer: getSummaryValue(summary, ["Customer Name"]),

    mobile: getSummaryValue(summary, ["Customer Mobile", "Mobile Number"]),

    vehicle:
      getSummaryValue(summary, [
        "Vehicle Number",
        "Truck Number",
        "Licence Plate No",
        "License Plate No",
      ]) || getValue(firstRow, ["Vehicle No", "Vehicle Number"]),

    owner: getSummaryValue(summary, ["Truck Owner Name", "Owner Name"]),

    account: getSummaryValue(summary, [
      "Tag Account No",
      "Tag Account Number",
      "Account Number",
      "Tag ID",
    ]),

    serial: getSummaryValue(summary, ["Serial Number", "Tag ID"]),

    group: getSummaryValue(summary, ["Group"]) || "Default",

    tripCount:
      getSummaryValue(summary, ["Trip Count"]) ||
      tx.filter((row) => row.debit > 0).length,

    duration: getSummaryValue(summary, [
      "Statement Duration",
      "Statement Period",
      "Report Period",
    ]),

    reportTime: getSummaryValue(summary, [
      "Report Generation Time",
      "Generated On",
      "Report Generated On",
    ]),

    provider:
      getSummaryValue(summary, ["Provider", "Bank", "Bank / Platform"]) ||
      "FASTag Statement",
  };
}

/* =====================================
   FORMAT 1 - WHEELSEYE STYLE
===================================== */

function generateWheels(data) {
  const transactionRows = data.tx
    .map(
      (row) => `
        <tr>
            <td>${safe(row.date)}<br>${safe(row.time)}</td>
            <td>${safe(row.nature || "D")}</td>
            <td>${safe(row.activity || row.nature || "Toll Deduction")}</td>
            <td>${safe(row.tollPlaza || row.description)}</td>
            <td>${money(row.amount)}</td>
            <td>${money(row.openingBalance)}</td>
            <td>${money(row.closingBalance)}</td>
            <td>${safe(row.id)}</td>
        </tr>
    `,
    )
    .join("");

  return `
        <div class="report wheels">

            <div class="wheels-top">
                <div class="wheels-brand">WHEELSEYE</div>
                <div class="wheels-generated">
                    Generated on ${safe(data.reportTime || "")}
                </div>
            </div>

            <h2 class="wheels-title">
                Fastag ${safe(data.vehicle || data.account)} Account Summary
            </h2>

            <div class="wheels-meta">
                <div>Customer Name : <strong>${safe(data.customer || data.owner)}</strong></div>
                <div>Mobile Number : <strong>${safe(data.mobile)}</strong></div>
                <div>Vehicle Number : <strong>${safe(data.vehicle)}</strong></div>
                <div>Serial Number : <strong>${safe(data.serial)}</strong></div>
                <div>Total Debit Amount : <strong>${money(data.totalDebit)}</strong></div>
                <div>Total Debit Transaction Count : <strong>${data.tx.filter((r) => r.debit > 0).length}</strong></div>
                <div>Total Credit Amount : <strong>${money(data.totalCredit)}</strong></div>
                <div>Total Credit Transaction Count : <strong>${data.tx.filter((r) => r.credit > 0).length}</strong></div>
                <div>Statement Duration : <strong>${safe(data.duration)}</strong></div>
                <div>Report Generation Time : <strong>${safe(data.reportTime)}</strong></div>
            </div>

            <table class="report-table">
                <thead>
                    <tr>
                        <th>Txn Date and Time</th>
                        <th>Transaction Type (C/D)</th>
                        <th>Txn Nature</th>
                        <th>Toll Plaza Name</th>
                        <th>Txn Amount</th>
                        <th>Opening Balance</th>
                        <th>Closing Balance</th>
                        <th>Txn ID</th>
                    </tr>
                </thead>

                <tbody>
                    ${transactionRows}
                </tbody>
            </table>
        </div>
    `;
}

/* =====================================
   FORMAT 2 - ACCOUNT SUMMARY STYLE
===================================== */

function generateBank(data) {
  const transactionRows = data.tx
    .map(
      (row) => `
        <tr>
            <td>${safe(row.processingDate)}<br>${safe(row.processingTime)}</td>
            <td>${safe(row.transactionDate)}<br>${safe(row.transactionTime)}</td>
            <td>${safe(row.nature)}</td>
            <td>${money(row.amount)}</td>
            <td>${money(row.closingBalance)}</td>
            <td>${safe(row.description)}</td>
            <td>${safe(row.id)}</td>
        </tr>
    `,
    )
    .join("");

  return `
        <div class="report bank">

            <div class="bank-header">
                <div class="bank-title">FASTAG ACCOUNT SUMMARY</div>

                <div class="bank-logo-wrap">
                    <img
                        class="bank-logo"
                        src="idfc-blackbuck-logo.webp"
                        alt="IDFC First Bank and BlackBuck logo"
                    >
                </div>
            </div>

            <div class="report-meta">
                <div>Customer Name : <strong>${safe(data.customer)}</strong></div>
                <div>Customer Mobile : <strong>${safe(data.mobile)}</strong></div>
                <div>Truck Number : <strong>${safe(data.vehicle)}</strong></div>
                <div>Truck Owner Name : <strong>${safe(data.owner)}</strong></div>
                <div>Statement Duration : <strong>${safe(data.duration)}</strong></div>
            </div>

            <div class="report-totals">
                <div>
                    Credit (Recharge) in ₹
                    <strong>${money(data.totalCredit)}</strong>
                </div>

                <div>
                    Debit (Swipe) in ₹
                    <strong>${money(data.totalDebit)}</strong>
                </div>
            </div>

            <table class="report-table">
                <thead>
                    <tr>
                        <th>Processing Time</th>
                        <th>Transaction Time</th>
                        <th>Nature (C/D)</th>
                        <th>Amount</th>
                        <th>Closing Balance</th>
                        <th>Description</th>
                        <th>Transaction ID</th>
                    </tr>
                </thead>

                <tbody>
                    ${transactionRows}
                </tbody>
            </table>
        </div>
    `;
}

/* =====================================
   FORMAT 3 - FASTAG E-STATEMENT
===================================== */

function generateEft(data) {
  const transactionRows = data.tx
    .map(
      (row) => `
        <tr>
            <td>${safe(row.date)} ${safe(row.time)}</td>
            <td>${safe(row.activity || row.nature)}</td>
            <td>${safe(row.id)}</td>
            <td>${safe(row.description)}</td>
            <td class="amount">${money(row.credit)}</td>
            <td class="amount">${money(row.debit)}</td>
        </tr>
    `,
    )
    .join("");

  return `
        <div class="report eft">

            <div class="eft-header">
                <div class="eft-title">
                    <span class="eft-mark"></span>
                    FASTag E-Statement
                </div>

                <div class="eft-logo-wrap">
                    <img
                        src="idfc-blackbuck-logo.webp"
                        alt="IDFC First Bank and BlackBuck logo"
                    >
                </div>
            </div>

            <div class="eft-report-info">
                <span>Customer name: <strong>${safe(data.customer || "")}</strong></span>
                <span>Statement Period: <strong>${safe(data.duration || "")}</strong></span>
            </div>

            <div class="eft-section vehicle-heading">
                Vehicle Summary
            </div>

            <table class="eft-table vehicle-table">
                <thead>
                    <tr>
                        <th>Tag Account No.</th>
                        <th>Licence Plate No.</th>
                        <th>Group</th>
                        <th>Trip Count</th>
                        <th>Opening Balance (Rs.)</th>
                        <th>Credit (Rs.)</th>
                        <th>Debit (Rs.)</th>
                        <th>Closing Balance (Rs.)</th>
                    </tr>
                </thead>

                <tbody>
                    <tr>
                        <td>${safe(data.account)}</td>
                        <td>${safe(data.vehicle)}</td>
                        <td>${safe(data.group)}</td>
                        <td>${safe(data.tripCount)}</td>
                        <td>${money(data.opening)}</td>
                        <td>${money(data.totalCredit)}</td>
                        <td>${money(data.totalDebit)}</td>
                        <td>${money(data.closing)}</td>
                    </tr>

                    <tr class="eft-total-row">
                        <td colspan="3">Total</td>
                        <td>${safe(data.tripCount)}</td>
                        <td>${money(data.opening)}</td>
                        <td>${money(data.totalCredit)}</td>
                        <td>${money(data.totalDebit)}</td>
                        <td>${money(data.closing)}</td>
                    </tr>
                </tbody>
            </table>

            <div class="eft-section transaction-heading">
                Transaction Details
            </div>

            <div class="eft-vehicle-label">
                ${safe(data.vehicle)} - ${safe(data.account)}
            </div>

            <table class="eft-table transaction-table">
                <thead>
                    <tr>
                        <th style="width:15%">Date & Time</th>
                        <th style="width:15%">Activity</th>
                        <th style="width:18%">Unique Transaction ID</th>
                        <th style="width:28%">Transaction Description</th>
                        <th style="width:12%">Amount (Rs.) (CR)</th>
                        <th style="width:12%">Amount (Rs.) (DR)</th>
                    </tr>
                </thead>

                <tbody>
                    ${transactionRows}
                </tbody>
            </table>
        </div>
    `;
}

/* =====================================
   GENERATE SELECTED FORMAT
===================================== */

generateBtn.addEventListener("click", function () {
  if (!workbookData) {
    setStatus("Please upload an Excel file first.", true);
    return;
  }

  try {
    const data = prepareData();
    const selectedFormat = templateSelect.value;

    let html = "";

    if (selectedFormat === "wheels") {
      html = generateWheels(data);
    } else if (selectedFormat === "bank") {
      html = generateBank(data);
    } else {
      html = generateEft(data);
    }

    statement.className = "statement";
    statement.innerHTML = html;

    printBtn.disabled = false;

    const balanceMessage = data.usedDefaultOpening
      ? " Default Opening Balance ₹4,657 used."
      : " Opening Balance read from Excel.";

    setStatus(
      `Statement generated successfully. ${data.tx.length} transactions included.${balanceMessage} Calculated Closing Balance: ₹${money(data.closing)}`,
    );
  } catch (error) {
    printBtn.disabled = true;

    setStatus(error.message || "Unable to generate statement.", true);
  }
});

/* =====================================
   PRINT / SAVE PDF
===================================== */

printBtn.addEventListener("click", function () {
  if (!workbookData) return;

  removeNetlifyBadge();
  window.print();
});