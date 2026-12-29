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
    .replace(/rs\.?/gi, "") // Strips "Rs." or "Rs" so no extra dot remains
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
  const dateOnlyMatch = text.match(/^(\d{2}-\d{2}-\d{4})/);
  if (dateOnlyMatch) return dateOnlyMatch[1];

  const parsed = new Date(text);
  if (Number.isNaN(parsed.getTime())) return text.split(" ")[0];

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
  const timeMatch = text.match(/(\d{1,2}:\d{2}(?::\d{2})?(?:\s*[ap]m)?)/i);
  return timeMatch ? timeMatch[1].trim() : text;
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
        normalizedCells.includes("transactionid")) ||
      // Kotak Excel format detection
      ((normalizedCells.includes("dateandtime") ||
        normalizedCells.includes("dateanno") ||
        normalizedCells.includes("datetime")) &&
        (normalizedCells.includes("plazaname") ||
          normalizedCells.includes("vehicleno"))) ||
      // Paytm Excel format detection
      (normalizedCells.includes("datetime") &&
        (normalizedCells.includes("transactiondetails") ||
          normalizedCells.includes("txndetails")))
    );
  });
}

/* =====================================
   TRANSACTION MAPPING
===================================== */

function mapTransaction(row) {
  const processingRaw = getValue(row, [
    "Processing Time",
    "Processing Date",
    "Processing Date Time",
    "Transaction Date Time",
    "DateTime",
    "Date & Time",
    "Date and Time",
    "Date an. No.",
    "Transaction Date",
    "Txn Date",
    "Txn Date and Time",
    "Date",
  ]);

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

  const rawAmountValue = getValue(row, [
    "Amount",
    "Transaction Amount",
    "Txn Amount",
    "Amount (₹)",
  ]);
  const rawAmountText = String(rawAmountValue ?? "").trim();
  const amount = numberValue(rawAmountValue);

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
    if (isCredit(nature) || rawAmountText.startsWith("+")) {
      credit = Math.abs(amount);
    } else if (
      isDebit(nature) ||
      rawAmountText.startsWith("-") ||
      amount < 0
    ) {
      debit = Math.abs(amount);
    }
  }

  const autoNature =
    nature || (credit > 0 ? "Credit" : debit > 0 ? "Debit" : "Non-Financial");

  const description = getValue(row, [
    "Description",
    "Transaction Description",
    "Transaction Details",
    "Txn Details",
    "Payment Through",
    "Narration",
    "Details",
    "Toll Plaza",
    "Toll Plaza Name",
    "Plaza Name",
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
    "Plaza Name",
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
    amount: Math.abs(amount) || credit || debit,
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

    // Kotak specific optional summary fields
    chassisNo: getSummaryValue(summary, ["Chassis No", "Chassis Number"]),
    engineNo: getSummaryValue(summary, ["Engine No", "Engine Number"]),
    address: getSummaryValue(summary, ["Address", "Customer Address"]),
    regnDate: getSummaryValue(summary, [
      "Date of Regn",
      "Registration Date",
      "Regn Date",
    ]),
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
   FORMAT 4 - KOTAK MAHINDRA BANK
===================================== */

function generateKotak(data) {
  const ROWS_PER_PAGE = 10;
  const pages = [];

  for (let i = 0; i < data.tx.length; i += ROWS_PER_PAGE) {
    pages.push(data.tx.slice(i, i + ROWS_PER_PAGE));
  }

  const txPagesHtml = pages
    .map((pageRows, pageIndex) => {
      const rowsHtml = pageRows
        .map(
          (row) => `
            <tr>
                <td>${safe(row.date)}<br>${safe(row.time)}</td>
                <td class="center">${safe(data.vehicle)}</td>
                <td class="center">${safe(row.nature)}</td>
                <td class="center">${safe(row.tollPlaza || row.description)}</td>
                <td class="amount">${money(row.amount)}</td>
            </tr>
        `,
        )
        .join("");

      if (pageIndex === 0) {
        return `
            <div class="kotak-tx-page">
                <div class="kotak-red-banner">
                    <div class="kotak-logo-box">
                        <div class="kotak-infinity-circle">&infin;</div>
                        <div class="kotak-logo-text">
                            <div class="k-main">kotak</div>
                            <div class="k-sub">Kotak Mahindra Bank</div>
                        </div>
                    </div>
                </div>

                <div class="kotak-title-block">
                    <h2>FASTag Statement</h2>
                    <p>${safe(data.duration || "")}</p>
                </div>

                <div class="kotak-meta-grid">
                    <div>
                        <div class="k-name">${safe(data.customer || data.owner)}</div>
                        <div class="k-veh">${safe(data.vehicle)}</div>
                    </div>
                    <div class="kotak-meta-right">
                        ${data.chassisNo ? `<div>Chassis No : <strong>${safe(data.chassisNo)}</strong></div>` : ""}
                        ${data.engineNo ? `<div>Engine No: <strong>${safe(data.engineNo)}</strong></div>` : ""}
                        ${data.address ? `<div>Address &nbsp;&nbsp;&nbsp;&nbsp;: <strong>${safe(data.address)}</strong></div>` : ""}
                        ${data.regnDate ? `<div>Date of Regn: ${safe(data.regnDate)}</div>` : ""}
                    </div>
                </div>

                <div class="kotak-section-red-bar">Statement Of Account</div>

                <table class="kotak-table">
                    <thead>
                        <tr>
                            <th style="width:16%">Date and Time</th>
                            <th style="width:16%">Vehicle No.</th>
                            <th style="width:11%">Nature<br>(C/D)</th>
                            <th style="width:43%">Plaza Name</th>
                            <th style="width:14%">Amount</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${rowsHtml}
                    </tbody>
                </table>

                <div class="kotak-gen-line">
                    Statement Generated on ${safe(data.reportTime || "")}
                </div>
            </div>
        `;
      }

      return `
            <div class="kotak-page-break kotak-tx-page">
                <table class="kotak-table">
                    <thead>
                        <tr>
                            <th style="width:16%">Date and Time</th>
                            <th style="width:16%">Vehicle No.</th>
                            <th style="width:11%">Nature<br>(C/D)</th>
                            <th style="width:43%">Plaza Name</th>
                            <th style="width:14%">Amount</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${rowsHtml}
                    </tbody>
                </table>

                <div class="kotak-gen-line">
                    Statement Generated on ${safe(data.reportTime || "")}
                </div>
            </div>
        `;
    })
    .join("");

  return `
        <div class="report kotak">
            ${txPagesHtml}

            <!-- Page: Hausla Banner & Assistance -->
            <div class="kotak-page-break">
                <div class="kotak-sub-header">
                    Account Statement <strong>${safe(data.duration || "")}</strong>
                </div>

                <div class="kotak-end-block">
                    <div class="kotak-end-title">End of Statement</div>
                    <p>
                        Any discrepancy in the statement should be brought to the notice of Kotak Mahindra Bank Ltd. within<br>
                        one month from the date of receipt of the statement.<br>
                        This is a system generated report and does not require signature and stamp.
                    </p>
                </div>

                <div class="kotak-hausla-banner">
                    <img src="hustel.png" alt="Hausla hai toh ho jayega" class="kotak-hausla-img">
                </div>

                <div class="kotak-red-strip">For assistance, reach out to us at:</div>

                <div class="kotak-contact-row">
                    <div>
                        <div class="k-icon">&#9742;</div>
                        <div>Contact Us</div>
                        <div><strong>1800 4100</strong></div>
                        <div>(Toll-free number)</div>
                    </div>
                    <div>
                        <div class="k-icon">&#127974;</div>
                        <div>Branch</div>
                    </div>
                    <div>
                        <div class="k-icon">&#128222;</div>
                        <div>Branch Phone Number</div>
                    </div>
                </div>

                <div class="kotak-remember-box">
                    <div>
                        <div class="kotak-remember-title">Remember!</div>
                        <div class="kotak-remember-text">
                            Never share personal/sensitive information like PIN, CVV, OTP<br>or passwords with anyone.
                        </div>
                    </div>
                    <div class="kotak-qr-area">
                        <img src="Qr.png" alt="Scan for safe banking tips" class="kotak-qr-img">
                        <div>Scan for<br>more safe<br>banking tips</div>
                    </div>
                </div>

                <div class="kotak-legal-footer">
                    Kotak Mahindra Bank Ltd. | CIN: L65110MH1985PLC038137<br>
                    Registered Office: 27 BKC, C 27, G Block, Bandra Kurla Complex, Bandra (E), Mumbai - 400 051. www.kotak.bank.in
                </div>
            </div>

            <!-- Page: Important Information & Commonly Used Narrations -->
            <div class="kotak-page-break">
                <div class="kotak-sub-header">
                    Account Statement <strong>${safe(data.duration || "")}</strong>
                </div>

                <div class="kotak-red-strip">Important Information</div>

                <div class="kotak-info-box">
                    <ul>
                        <li>RBI mandates Positive Pay for high-value cheques from Jan 1, 2021. Customers must submit cheque details via Net/Mobile Banking or at the branch on the day of issuance or before handing it to the beneficiary. For more details, visit www.kotak.bank.in.</li>
                        <li>From October 4, 2025, same-day cheque clearing will be implemented across all banks. Cheques will be credited or debited within a few hours of issuance.</li>
                        <li>Complimentary insurance cover on Kotak Debit Cards (linked to Saving and Current accounts) will be discontinued w.e.f. July 20, 2025. All claims will be accepted until July 20, 2025, as per the existing process. Salary account holders may view their insurance covers under Debit Card Services in the Cards &amp; FASTag section on the web portal.</li>
                        <li>TDS is applicable from time to time as per the Income Tax Act, 2025 (IT Act) and Income Tax Rules, 2026. Currently, TDS is deducted when the aggregate interest paid/credited across all FDs, RDs exceeds the threshold limit of Rs. 50,000/- for residents and Rs. 1,00,000/- for resident senior citizens in a financial year (FY) for a customer.</li>
                        <li>You can avail a Tax Deduction at Source (TDS) exemption on the interest earned on your existing or new Fixed Deposits for the current financial year by submitting Form 121 (earlier Form 15G/15H). A fresh Form 121 must be submitted at the beginning of each financial year for Fixed Deposits and Recurring Deposits.</li>
                        <li>RBI, vide its circular DOR.CRE.REC.23/21.08.008/2022-23 dated April 19, 2022, has issued guidelines pertaining to the opening and maintenance of Current Account(s) of customers who have availed various credit facilities from the banking system.</li>
                        <li>Corporate Salary Account holders can view complete details of the General Schedule of Features and Charges (GSFC) related to balance maintenance, debit card usage, transactions, and more by visiting: https://www.kotak.bank.in/en/personal-banking/accounts/savings-account/saving-accounts-fees-and-charges.html</li>
                        <li>Starting December 2025, you will receive 30 free SMS alerts per month for transaction updates. To avoid charges beyond this limit, please maintain a combined balance of ₹10,000 across your Savings and Term Deposits, or ensure regular salary credits in your salary account. If these conditions are not met, a nominal fee of ₹0.15 per SMS will apply.</li>
                        <li>Deposits of up to ₹5,00,000 per depositor are fully insured by the Deposit Insurance and Credit Guarantee Corporation, under the Deposit Insurance Scheme.</li>
                        <li>Keep your account active for uninterrupted access to your funds: Inoperative accounts can be easily reactivated by submitting a signed request along with valid KYC documents.</li>
                        <li>Registering a nominee is strongly recommended: A nominee can help your family access funds lying in your inoperative account smoothly.</li>
                        <li>Goods and Services Tax (GST), at the applicable rate of 18%, is levied on relevant service charges.</li>
                        <li>Dear Customer, any inaccurate, incomplete or false disclosure of statement of financial transaction or reportable account by you would lead to penal consequence on the Bank under applicable law.</li>
                        <li>Please note: This statement/ advice should not be construed as a Tax Invoice under the Goods and Services Tax Act.</li>
                        <li>Effective 1 August 2026, the Dynamic Currency Conversion (DCC) fee on Kotak Debit Card transactions will be 3.5% + GST of the transaction amount (earlier 1% + GST).</li>
                    </ul>
                </div>

                <div class="kotak-red-strip" style="margin-bottom:0;">Commonly Used Narrations</div>
                <table class="kotak-narration-table">
                    <tbody>
                        <tr>
                            <td>AP - Autopay for Billpay</td>
                            <td>Netcard - Netc@rd transaction</td>
                        </tr>
                        <tr>
                            <td>ATL - ATM withdrawal done from other bank ATM machine</td>
                            <td>OS - Online Shopping transaction</td>
                        </tr>
                        <tr>
                            <td>ATW - ATM withdrawal done from Kotak ATM machine</td>
                            <td>OT - Online Trading transaction via Payment Gateway</td>
                        </tr>
                        <tr>
                            <td>BP - Bill Pay transaction</td>
                            <td>PB - Transaction done through Phone Banking (IVR)</td>
                        </tr>
                        <tr>
                            <td>CDM - Kotak Cash Deposit Machine</td>
                            <td>PCI/PCD - POS transaction</td>
                        </tr>
                        <tr>
                            <td>CMS - Cash Management Service</td>
                            <td>RTGS - Real Time Gross Settlement</td>
                        </tr>
                        <tr>
                            <td>IB - Transaction done on Kotak Net Banking</td>
                            <td>UPI - Unified Payment Interface</td>
                        </tr>
                        <tr>
                            <td>IMPS - Immediate Payment Service</td>
                            <td>VISACCPAY - Visa Credit Card Payment</td>
                        </tr>
                        <tr>
                            <td>IMT - Instant Money Transfer</td>
                            <td>VMT - VISA Money Transfer</td>
                        </tr>
                        <tr>
                            <td>KB - Billpay transaction via Keya Chatbot</td>
                            <td>WB - Billpay transaction via WhatsApp Banking</td>
                        </tr>
                        <tr>
                            <td>MB - Transaction done on Mobile banking</td>
                            <td>Int. Pd. - Interest credited on your savings account balance</td>
                        </tr>
                        <tr>
                            <td>NACH - National Automated Clearing House</td>
                            <td>Sweep transfer to - Booking new Term Deposit</td>
                        </tr>
                        <tr>
                            <td>NEFT - National Electronic Funds Transfer</td>
                            <td>Sweep transfer from - Broken existing Term Deposit</td>
                        </tr>
                    </tbody>
                </table>
            </div>
        </div>
    `;
}

/* =====================================
   FORMAT 5 - PAYTM WALLET STATEMENT
===================================== */
/* =====================================
   FORMAT 5 - PAYTM PAYMENTS BANK
   (EXACT SCREENSHOT LAYOUT)
===================================== */

function formatPaytmDate(dateStr) {
  if (!dateStr) return "";
  const months = [
    "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
  ];
  const parts = String(dateStr).split("-");
  if (parts.length === 3) {
    const day = parts[0];
    const monthIndex = Number(parts[1]) - 1;
    if (monthIndex >= 0 && monthIndex < 12) {
      return `${day} ${months[monthIndex]}`;
    }
  }
  return dateStr;
}

function formatPaytmTime(timeStr) {
  if (!timeStr) return "";
  if (/am|pm/i.test(timeStr)) return timeStr;
  const match = String(timeStr).match(/(\d{1,2}):(\d{2})/);
  if (!match) return timeStr;
  let hours = Number(match[1]);
  const mins = match[2];
  const ampm = hours >= 12 ? "PM" : "AM";
  hours = hours % 12 || 12;
  return `${String(hours).padStart(2, "0")}:${mins} ${ampm}`;
}

function getPaytmIconSvg(isFirst) {
  if (isFirst) {
    return `
      <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="#002e6e" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round">
        <rect x="3" y="7" width="14" height="12" rx="2" stroke="#0055a5"/>
        <path d="M13 7V3h6v6" stroke="#0055a5"/>
        <path d="M19 3l-5 5" stroke="#0055a5"/>
        <text x="7" y="16" font-size="7" fill="#002e6e" stroke="none" font-family="Arial">₹</text>
      </svg>`;
  }
  return `
    <svg width="28" height="26" viewBox="0 0 28 26" fill="none" stroke="#002e6e" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
      <line x1="4" y1="3" x2="4" y2="21"/>
      <line x1="4" y1="5" x2="17" y2="12" stroke="#00baf2" stroke-width="1.8"/>
      <rect x="9" y="13" width="14" height="8" rx="2"/>
      <path d="M11 13l1.5-4h7l1.5 4"/>
      <circle cx="12.5" cy="17.5" r="1" fill="#002e6e"/>
      <circle cx="19.5" cy="17.5" r="1" fill="#002e6e"/>
      <line x1="11" y1="21" x2="11" y2="23"/>
      <line x1="21" y1="21" x2="21" y2="23"/>
    </svg>`;
}

function generatePaytm(data) {
  const FIRST_PAGE_ROWS = 4;
  const OTHER_PAGE_ROWS = 8;
  const pages = [];

  if (data.tx.length <= FIRST_PAGE_ROWS) {
    pages.push(data.tx);
  } else {
    pages.push(data.tx.slice(0, FIRST_PAGE_ROWS));
    for (let i = FIRST_PAGE_ROWS; i < data.tx.length; i += OTHER_PAGE_ROWS) {
      pages.push(data.tx.slice(i, i + OTHER_PAGE_ROWS));
    }
  }

  const totalPages = pages.length;
  const openingDateLabel = data.duration ? String(data.duration).split(/\s+to\s+|\s*-\s*/i)[0].trim() : "";

  const pagesHtml = pages
    .map((pageRows, pageIndex) => {
      const rowsHtml = pageRows
        .map((row, idx) => {
          const isCr = row.credit > 0;
          const amountText = isCr
            ? `+ Rs.${money(row.credit)}`
            : `- Rs.${money(row.debit || row.amount)}`;
          const amountClass = isCr ? "paytm-amt-credit" : "paytm-amt-debit";
          const desc = row.tollPlaza || row.description || "FASTag Toll Payment";
          const iconSvg = getPaytmIconSvg(pageIndex === 0 && idx === 0);

          return `
            <tr>
              <td>
                <div class="paytm-date">${safe(formatPaytmDate(row.date))}</div>
                <div class="paytm-time">${safe(formatPaytmTime(row.time))}</div>
              </td>
              <td>
                <div class="paytm-detail-cell">
                  <div class="paytm-icon-box">${iconSvg}</div>
                  <div>
                    <div class="paytm-desc-main">${safe(desc)}</div>
                    ${row.id ? `<div class="paytm-txn-id">Wallet Txn ID-${safe(row.id)}</div>` : ""}
                  </div>
                </div>
              </td>
              <td class="amount ${amountClass}">${amountText}</td>
            </tr>
          `;
        })
        .join("");

      const pageClass = pageIndex === 0 ? "paytm-page" : "paytm-page paytm-page-break";

      const headerHtml =
        pageIndex === 0
          ? `
            <div class="paytm-top-banner">
              <div>
                <div class="paytm-brand-row">
                  <div class="paytm-logo">
                    <span class="p-dark">pay</span><span class="p-light">tm</span>
                  </div>
                  <div class="paytm-bank-text">
                    Payments<br>Bank
                  </div>
                </div>
                <div class="paytm-address">
                  V.J Business Towers, Sector 125,<br>
                  Uttar Pradesh 201303
                </div>
              </div>
              <div class="paytm-customer-name">
                ${safe(data.customer || data.owner || "")}
              </div>
            </div>

            <div class="paytm-body">
              <div class="paytm-period-line">
                <span class="p-lbl">Wallet statement for</span>
                <span class="p-val">${safe(data.duration || "")}</span>
              </div>

              <div class="paytm-cards-wrap">
                <div class="paytm-card paytm-card-opening">
                  <div class="c-amt">Rs.${money(data.opening).replace(/,/g, "")}</div>
                  <div class="c-title">Opening Balance</div>
                  <div class="c-sub">Combined Wallet<br>Balance as on<br>${safe(openingDateLabel)}</div>
                </div>

                <div class="paytm-card paytm-card-small">
                  <div class="c-green">${safe(data.vehicle || "")}</div>
                  <div class="c-lbl">Regn. Number</div>
                </div>

                <div class="paytm-card paytm-card-small">
                  <div class="c-green">Rs.0.00</div>
                  <div class="c-lbl">Cashback</div>
                </div>

                <div class="paytm-card paytm-card-small">
                  <div class="c-green">${safe(data.regnDate || "-")}</div>
                  <div class="c-lbl">Date Of Regn.</div>
                </div>

                <div class="paytm-card paytm-card-small">
                  <div class="c-green">Rs.0.00</div>
                  <div class="c-lbl">Refund</div>
                </div>
              </div>
            </div>

            <div class="paytm-divider-cyan"></div>
            <div class="paytm-divider-navy"></div>
          `
          : "";

      return `
        <div class="${pageClass}">
          ${headerHtml}

          <div class="paytm-table-wrap">
            <table class="paytm-table">
              <thead>
                <tr>
                  <th style="width:17%">DATE &amp; TIME</th>
                  <th style="width:57%">TRANSACTION DETAILS</th>
                  <th style="width:26%" class="amount">AMOUNT</th>
                </tr>
              </thead>
              <tbody>
                ${rowsHtml}
              </tbody>
            </table>
          </div>

          <div class="paytm-footer">
            <span>Page ${pageIndex + 1} of ${totalPages}</span>
            <span>Need Help? Call us at +0120-4456456.</span>
          </div>
        </div>
      `;
    })
    .join("");

  return `<div class="report paytm">${pagesHtml}</div>`;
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
    } else if (selectedFormat === "kotak") {
      html = generateKotak(data);
    } else if (selectedFormat === "paytm") {
      html = generatePaytm(data);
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
