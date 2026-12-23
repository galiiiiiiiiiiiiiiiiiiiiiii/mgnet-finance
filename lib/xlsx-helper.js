const ExcelJS = require("exceljs");

const MONTHS_FULL_ID = [
  "Januari",
  "Februari",
  "Maret",
  "April",
  "Mei",
  "Juni",
  "Juli",
  "Agustus",
  "September",
  "Oktober",
  "November",
  "Desember",
];

const MONTHS_SHORT_ID = [
  "Jan",
  "Feb",
  "Mar",
  "Apr",
  "Mei",
  "Jun",
  "Jul",
  "Agu",
  "Sep",
  "Okt",
  "Nov",
  "Des",
];

const MONTHS_SHORT_EN = [
  "Jan",
  "Feb",
  "Mar",
  "Apr",
  "May",
  "Jun",
  "Jul",
  "Aug",
  "Sep",
  "Oct",
  "Nov",
  "Dec",
];

const MONTH_TOKEN_MAP = {
  jan: 1,
  januari: 1,
  january: 1,
  feb: 2,
  februari: 2,
  february: 2,
  mar: 3,
  maret: 3,
  march: 3,
  apr: 4,
  april: 4,
  mei: 5,
  may: 5,
  jun: 6,
  juni: 6,
  june: 6,
  jul: 7,
  juli: 7,
  july: 7,
  agu: 8,
  ags: 8,
  agst: 8,
  agustus: 8,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  okt: 10,
  oktober: 10,
  oct: 10,
  october: 10,
  nov: 11,
  nop: 11,
  november: 11,
  des: 12,
  desember: 12,
  dec: 12,
  december: 12,
};

function getPrevPeriod(year, month) {
  if (month === 1) return { year: year - 1, month: 12 };
  return { year, month: month - 1 };
}

function parseMonthToken(text) {
  if (!text) return null;
  const cleaned = String(text)
    .trim()
    .toLowerCase()
    .replace(/[^a-z]/g, "");
  if (MONTH_TOKEN_MAP[cleaned]) return MONTH_TOKEN_MAP[cleaned];
  const prefix = cleaned.slice(0, 3);
  return MONTH_TOKEN_MAP[prefix] || null;
}

function unwrapCellValue(val) {
  if (val === null || val === undefined) return "";
  if (val instanceof Date) return val;
  if (typeof val === "object") {
    if ("result" in val && val.result !== undefined && val.result !== null) {
      return val.result;
    }
    if ("richText" in val && Array.isArray(val.richText)) {
      return val.richText.map((t) => t.text || "").join("");
    }
    if ("text" in val && val.text !== undefined) {
      return val.text;
    }
    return "";
  }
  return val;
}

function cellToString(cell) {
  const raw = unwrapCellValue(cell ? cell.value : "");
  if (raw === null || raw === undefined) return "";
  if (raw instanceof Date) return formatDateDisplay(raw, false);
  return String(raw).trim();
}

function formatDateDisplay(date, english = false) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return "";
  const d = String(date.getUTCDate()).padStart(2, "0");
  const m = english
    ? MONTHS_SHORT_EN[date.getUTCMonth()]
    : MONTHS_SHORT_ID[date.getUTCMonth()];
  const y = date.getUTCFullYear();
  return `${d} ${m} ${y}`;
}

function parseMoneyInt(val) {
  const raw = unwrapCellValue(val);
  if (typeof raw === "number" && Number.isFinite(raw)) {
    return raw >= 0 ? Math.round(raw) : null;
  }
  if (typeof raw === "string") {
    const s = raw.trim();
    if (!s) return null;
    // Strip currency prefix like "Rp" and whitespace
    const stripped = s.replace(/^rp\.?\s*/i, "").trim();
    // Accept pure integer or formatted with commas/dots (e.g. "125,000" or "125.000")
    if (/^\d{1,3}([.,]\d{3})*$/.test(stripped) || /^\d+$/.test(stripped)) {
      const digits = stripped.replace(/[.,]/g, "");
      const num = Number(digits);
      if (Number.isSafeInteger(num) && num >= 0) return num;
    }
  }
  return null;
}

function parsePaymentCell(cell) {
  const raw = unwrapCellValue(cell ? cell.value : "");
  if (raw === null || raw === undefined || raw === "") {
    return { value_raw: "", amount: null, status: "" };
  }
  if (typeof raw === "number" && Number.isFinite(raw) && raw >= 0) {
    const amount = Math.round(raw);
    return { value_raw: String(amount), amount, status: "PAID" };
  }
  const text = String(raw).trim();
  if (!text) return { value_raw: "", amount: null, status: "" };
  const parsed = parseMoneyInt(text);
  if (parsed !== null) {
    return { value_raw: String(parsed), amount: parsed, status: "PAID" };
  }
  const upper = text.toUpperCase();
  const status = upper.startsWith("OFF") ? "OFF" : "NOTE";
  return { value_raw: text.slice(0, 60), amount: null, status };
}

function extractNoteText(cell) {
  if (!cell || !cell.note) return "";
  let raw = "";
  if (typeof cell.note === "string") {
    raw = cell.note;
  } else if (Array.isArray(cell.note.texts)) {
    raw = cell.note.texts.map((t) => t.text || "").join("");
  }
  if (!raw) return "";
  // Strip Excel threaded comment boilerplate
  const commentIdx = raw.indexOf("Comment:");
  if (commentIdx !== -1) {
    raw = raw.slice(commentIdx + "Comment:".length);
  }
  return raw.replace(/\s+/g, " ").trim();
}

function hasOrangeHighlight(row, cols) {
  for (const c of cols) {
    const fill = row.getCell(c).fill;
    if (fill && fill.fgColor && fill.fgColor.argb) {
      const argb = String(fill.fgColor.argb).toUpperCase();
      if (argb.endsWith("FF9900") || argb.endsWith("F59E0B") || argb.endsWith("FFA500")) {
        return true;
      }
    }
  }
  return false;
}

function isRowFormulaSummary(row, noCol, nameCol, priceCol) {
  const noVal = cellToString(row.getCell(noCol));
  const nameVal = cellToString(row.getCell(nameCol)).toUpperCase();
  const priceCell = row.getCell(priceCol).value;
  const hasSumFormula =
    priceCell &&
    typeof priceCell === "object" &&
    "formula" in priceCell &&
    /\bSUM\s*\(/i.test(String(priceCell.formula || ""));
  if (hasSumFormula && (!nameVal || nameVal === "TOTAL / SELISIH" || nameVal === "TOTAL" || nameVal === "JUMLAH")) {
    return true;
  }
  if (!noVal && (nameVal === "TOTAL / SELISIH" || nameVal === "TOTAL" || nameVal === "JUMLAH")) {
    return true;
  }
  if (!nameVal && priceCell && typeof priceCell === "object" && "formula" in priceCell) {
    return true;
  }
  return false;
}

async function parseWorkbookBuffer(buffer, defaults = {}) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);

  const defaultYear = defaults.year || new Date().getFullYear();
  const defaultMonth = defaults.month || new Date().getMonth() + 1;
  const prevDefault = getPrevPeriod(defaultYear, defaultMonth);

  const result = {
    sheets: wb.worksheets.map((ws) => ws.name),
    hasInputData: false,
    hasPppSecrets: false,
    detectedPrevMonth: prevDefault.month,
    detectedCurrMonth: defaultMonth,
    customers: [],
    pppSecrets: [],
    warnings: [],
  };

  // --- Sheet 1: INPUT DATA ---
  const inputSheet =
    wb.worksheets.find((ws) => ws.name.trim().toUpperCase() === "INPUT DATA") ||
    wb.worksheets.find((ws) =>
      ws.name.trim().toUpperCase().includes("INPUT DATA"),
    ) ||
    wb.worksheets.find((ws) =>
      ws.name.trim().toUpperCase().includes("CUSTOMER"),
    );

  if (inputSheet) {
    result.hasInputData = true;
    let headerRowIdx = -1;
    const colMap = {
      no: 1,
      name: 2,
      address: 3,
      phone: 4,
      activation: 5,
      pkg: 6,
      price: 7,
      prev: 8,
      curr: 9,
      method: 10,
    };

    // Locate header row in first 10 rows
    const maxScan = Math.min(10, inputSheet.rowCount);
    for (let r = 1; r <= maxScan; r++) {
      const row = inputSheet.getRow(r);
      let foundName = false;
      let foundPrice = false;
      row.eachCell({ includeEmpty: false }, (cell, colNum) => {
        const h = cellToString(cell).toLowerCase();
        if (h === "no" || h === "no.") colMap.no = colNum;
        else if (h.includes("nama") || h === "name") {
          colMap.name = colNum;
          foundName = true;
        } else if (h.includes("alamat") || h.includes("address")) {
          colMap.address = colNum;
        } else if (
          h.includes("phone") ||
          h.includes("hp") ||
          h.includes("telp") ||
          h.includes("wa")
        ) {
          colMap.phone = colNum;
        } else if (h.includes("aktivasi") || h.includes("regist")) {
          colMap.activation = colNum;
        } else if (h.includes("paket") || h.includes("package")) {
          colMap.pkg = colNum;
        } else if (h.includes("harga") || h.includes("price") || h.includes("tarif")) {
          colMap.price = colNum;
          foundPrice = true;
        } else if (h.includes("metode") || h.includes("method") || h.includes("payment")) {
          colMap.method = colNum;
        }
      });
      if (foundName && foundPrice) {
        headerRowIdx = r;
        // Detect all month columns between price and method
        const monthCols = [];
        for (let c = colMap.price + 1; c < colMap.method; c++) {
          const text = cellToString(row.getCell(c));
          const m = parseMonthToken(text);
          if (m) monthCols.push({ colNum: c, month: m, label: text });
        }
        colMap.monthCols = monthCols;
        if (monthCols.length >= 2) {
          const lastTwo = monthCols.slice(-2);
          colMap.prev = lastTwo[0].colNum;
          colMap.curr = lastTwo[1].colNum;
          result.detectedPrevMonth = lastTwo[0].month;
          result.detectedCurrMonth = lastTwo[1].month;
        } else if (monthCols.length === 1) {
          colMap.prev = null;
          colMap.curr = monthCols[0].colNum;
          result.detectedCurrMonth = monthCols[0].month;
        } else {
          colMap.prev = colMap.price + 1;
          colMap.curr = colMap.price + 2;
        }
        break;
      }
    }

    if (headerRowIdx === -1) {
      result.warnings.push(
        `Header tabel pada sheet "${inputSheet.name}" tidak ditemukan. Pastikan terdapat kolom Nama dan Harga.`,
      );
    } else {
      let sortOrder = 0;
      for (let r = headerRowIdx + 1; r <= inputSheet.rowCount; r++) {
        const row = inputSheet.getRow(r);
        if (isRowFormulaSummary(row, colMap.no, colMap.name, colMap.price)) continue;

        const name = cellToString(row.getCell(colMap.name));
        if (!name) continue;

        const noRaw = unwrapCellValue(row.getCell(colMap.no).value);
        const noParsed =
          typeof noRaw === "number" && Number.isInteger(noRaw) && noRaw >= 0
            ? noRaw
            : /^\d+$/.test(String(noRaw ?? "").trim())
              ? Number(String(noRaw).trim())
              : null;

        const address = cellToString(row.getCell(colMap.address));
        const phone = cellToString(row.getCell(colMap.phone));
        const activationCell = row.getCell(colMap.activation);
        const activationRaw = unwrapCellValue(activationCell.value);
        const activation_date =
          activationRaw instanceof Date
            ? formatDateDisplay(activationRaw, false)
            : String(activationRaw ?? "").trim();

        const package_name = cellToString(row.getCell(colMap.pkg));
        const priceVal = parseMoneyInt(row.getCell(colMap.price).value);
        const price = priceVal !== null ? priceVal : 0;

        const prevPayment = colMap.prev
          ? parsePaymentCell(row.getCell(colMap.prev))
          : { value_raw: "", amount: null, status: "" };
        const currPayment = colMap.curr
          ? parsePaymentCell(row.getCell(colMap.curr))
          : { value_raw: "", amount: null, status: "" };
        const payment_method = cellToString(row.getCell(colMap.method));

        const payments = (colMap.monthCols && colMap.monthCols.length > 0)
          ? colMap.monthCols.map((mc) => ({
              month: mc.month,
              payment: parsePaymentCell(row.getCell(mc.colNum)),
              note: extractNoteText(row.getCell(mc.colNum)),
            }))
          : [
              ...(colMap.prev ? [{ month: result.detectedPrevMonth, payment: prevPayment, note: "" }] : []),
              ...(colMap.curr ? [{ month: result.detectedCurrMonth, payment: currPayment, note: "" }] : []),
            ];

        const noteParts = [];
        const priceNote = extractNoteText(row.getCell(colMap.price));
        const nameNote = extractNoteText(row.getCell(colMap.name));
        if (nameNote) noteParts.push(nameNote);
        if (priceNote) noteParts.push(`Harga: ${priceNote}`);
        for (const p of payments) {
          if (p.note) noteParts.push(`${MONTHS_SHORT_ID[p.month - 1]}: ${p.note}`);
        }

        const isOff =
          currPayment.status === "OFF" ||
          hasOrangeHighlight(row, [colMap.name, colMap.curr].filter(Boolean));

        sortOrder += 1;
        result.customers.push({
          customer_no: noParsed,
          name: name.slice(0, 120),
          address: address.slice(0, 200),
          phone: phone.slice(0, 40),
          activation_date: activation_date.slice(0, 40),
          package_name: package_name.slice(0, 40),
          price,
          payment_method: payment_method.slice(0, 40),
          notes: noteParts.join(" | ").slice(0, 500),
          status: isOff ? "OFF" : "ACTIVE",
          sort_order: sortOrder,
          prev_payment: prevPayment,
          curr_payment: currPayment,
          payments,
        });
      }
    }
  }

  // --- Sheet 3: PPP Secrets ---
  const pppSheet = wb.worksheets.find((ws) =>
    ws.name.trim().toUpperCase().includes("PPP"),
  );

  if (pppSheet) {
    result.hasPppSecrets = true;
    let headerRowIdx = -1;
    const colMap = {
      no: 1,
      username: 2,
      profile: 3,
      ip: 4,
      regist: 5,
      comment: 6,
    };

    const maxScan = Math.min(10, pppSheet.rowCount);
    for (let r = 1; r <= maxScan; r++) {
      const row = pppSheet.getRow(r);
      let foundUser = false;
      row.eachCell({ includeEmpty: false }, (cell, colNum) => {
        const h = cellToString(cell).toLowerCase();
        if (h === "no" || h === "no.") colMap.no = colNum;
        else if (h.includes("username") || h === "user") {
          colMap.username = colNum;
          foundUser = true;
        } else if (h.includes("profile") || h.includes("paket")) {
          colMap.profile = colNum;
        } else if (h.includes("ip")) {
          colMap.ip = colNum;
        } else if (h.includes("tgl") || h.includes("regist") || h.includes("date")) {
          colMap.regist = colNum;
        } else if (h.includes("comment") || h.includes("catatan") || h.includes("note")) {
          colMap.comment = colNum;
        }
      });
      if (foundUser) {
        headerRowIdx = r;
        break;
      }
    }

    if (headerRowIdx === -1) {
      result.warnings.push(
        `Header tabel pada sheet "${pppSheet.name}" tidak ditemukan. Pastikan terdapat kolom Username.`,
      );
    } else {
      let sortOrder = 0;
      for (let r = headerRowIdx + 1; r <= pppSheet.rowCount; r++) {
        const row = pppSheet.getRow(r);
        const username = cellToString(row.getCell(colMap.username));
        if (!username) continue;

        const noRaw = unwrapCellValue(row.getCell(colMap.no).value);
        const noParsed =
          typeof noRaw === "number" && Number.isInteger(noRaw) && noRaw >= 0
            ? noRaw
            : /^\d+$/.test(String(noRaw ?? "").trim())
              ? Number(String(noRaw).trim())
              : null;

        const registRaw = unwrapCellValue(row.getCell(colMap.regist).value);
        const registered_date =
          registRaw instanceof Date
            ? formatDateDisplay(registRaw, true)
            : String(registRaw ?? "").trim();

        sortOrder += 1;
        result.pppSecrets.push({
          secret_no: noParsed,
          username: username.slice(0, 120),
          profile: cellToString(row.getCell(colMap.profile)).slice(0, 80),
          ip_address: cellToString(row.getCell(colMap.ip)).slice(0, 60),
          registered_date: registered_date.slice(0, 40),
          comment: cellToString(row.getCell(colMap.comment)).slice(0, 250),
          sort_order: sortOrder,
        });
      }
    }
  }

  return result;
}

const THIN_BORDER = {
  top: { style: "thin", color: { argb: "FFE2E8F0" } },
  left: { style: "thin", color: { argb: "FFE2E8F0" } },
  bottom: { style: "thin", color: { argb: "FFE2E8F0" } },
  right: { style: "thin", color: { argb: "FFE2E8F0" } },
};

async function buildWorkbookBuffer({
  year,
  month,
  scope = "all",
  customers = [],
  pppSecrets = [],
  monthlyRecords = [],
  includeFinance = true,
  isTemplate = false,
}) {
  const wb = new ExcelJS.Workbook();
  wb.creator = "MGNET Finance";
  wb.created = new Date();

  const wantCustomers = scope === "all" || scope === "customers";
  const wantPpp = scope === "ppp";
  const wantFinance = (scope === "all" || scope === "finance") && includeFinance;

  const isFullYear = month === "all";
  const numericMonth = isFullYear ? 12 : Number(month);
  const prev = getPrevPeriod(year, numericMonth);
  const prevLabel = MONTHS_SHORT_ID[prev.month - 1];
  const currLabel = MONTHS_SHORT_ID[numericMonth - 1];
  const currFullUpper = isFullYear ? String(year) : MONTHS_FULL_ID[numericMonth - 1].toUpperCase();

  const colLetter = (n) => {
    let s = "";
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };

  let sumCurr = 0;
  if (wantCustomers) {
    // --- Sheet 1: INPUT DATA ---
    const ws = wb.addWorksheet("INPUT DATA", {
      views: [{ state: "frozen", xSplit: 2, ySplit: 2 }],
    });

    if (isFullYear) {
      ws.columns = [
        { key: "no", width: 7 },
        { key: "name", width: 22 },
        { key: "address", width: 18 },
        { key: "phone", width: 18 },
        { key: "activation", width: 15 },
        { key: "pkg", width: 11 },
        { key: "price", width: 14 },
        ...MONTHS_SHORT_ID.map((m) => ({ key: m.toLowerCase(), width: 13 })),
        { key: "method", width: 13 },
      ];
    } else {
      ws.columns = [
        { key: "no", width: 7 },
        { key: "name", width: 22 },
        { key: "address", width: 18 },
        { key: "phone", width: 18 },
        { key: "activation", width: 15 },
        { key: "pkg", width: 11 },
        { key: "price", width: 14 },
        { key: "prev", width: 14 },
        { key: "curr", width: 14 },
        { key: "method", width: 13 },
      ];
    }

    const totalCols = isFullYear ? 20 : 10;
    const lastPayCol = isFullYear ? 19 : 9;
    const methodCol = totalCols;

    // Header row (Row 1) — matches original black header
    const headerRow = ws.getRow(1);
    headerRow.values = isFullYear
      ? ["No", "Nama", "Alamat", "Phone", "Aktivasi", "Paket", "Harga", ...MONTHS_SHORT_ID, "Metode"]
      : ["No", "Nama", "Alamat", "Phone", "Aktivasi", "Paket", "Harga", prevLabel, currLabel, "Metode"];
    headerRow.height = 24;
    headerRow.eachCell((cell, colNum) => {
      cell.font = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF000000" },
      };
      cell.alignment = {
        vertical: "middle",
        horizontal: colNum >= 7 && colNum <= lastPayCol ? "right" : "left",
      };
      cell.border = THIN_BORDER;
    });

    const sumPrice = customers.reduce((s, c) => s + (Number(c.price) || 0), 0);
    const sumPrev = customers.reduce(
      (s, c) => s + (c.prev_amount !== null && c.prev_amount !== undefined ? Number(c.prev_amount) : 0),
      0,
    );
    sumCurr = customers.reduce(
      (s, c) => s + (c.curr_amount !== null && c.curr_amount !== undefined ? Number(c.curr_amount) : 0),
      0,
    );
    const lastDataRow = Math.max(3, customers.length + 2);

    // Summary row (Row 2) — matches original Excel formulas
    const summaryRow = ws.getRow(2);
    summaryRow.height = 22;
    summaryRow.getCell(7).value = {
      formula: `SUM(G3:G${lastDataRow})`,
      result: sumPrice,
    };
    if (isFullYear) {
      for (let m = 1; m <= 12; m++) {
        const colIdx = 7 + m;
        const letter = colLetter(colIdx);
        const sumM = customers.reduce((s, c) => {
          const p = c.months && c.months[m];
          return s + (p && p.amount !== null && p.amount !== undefined ? Number(p.amount) : 0);
        }, 0);
        summaryRow.getCell(colIdx).value = {
          formula: `SUM(${letter}3:${letter}${lastDataRow})`,
          result: sumM,
        };
      }
    } else {
      summaryRow.getCell(8).value = {
        formula: `SUM(H3:H${lastDataRow})`,
        result: sumPrev,
      };
      summaryRow.getCell(9).value = {
        formula: `SUM(I3:I${lastDataRow})`,
        result: sumCurr,
      };
      summaryRow.getCell(10).value = {
        formula: "G2-I2",
        result: sumPrice - sumCurr,
      };
    }

    for (let c = 1; c <= totalCols; c++) {
      const cell = summaryRow.getCell(c);
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFF1F5F9" },
      };
      cell.font = { bold: true, size: 10, color: { argb: "FF0F172A" } };
      cell.border = THIN_BORDER;
      if (c >= 7 && (c <= lastPayCol || !isFullYear)) {
        cell.numFmt = "#,##0";
        cell.alignment = { vertical: "middle", horizontal: "right" };
      }
    }
    summaryRow.getCell(2).value = isFullYear ? "TOTAL" : "TOTAL / SELISIH";
    summaryRow.getCell(2).font = {
      bold: true,
      italic: true,
      size: 9,
      color: { argb: "FF64748B" },
    };
    summaryRow.getCell(2).alignment = { vertical: "middle", horizontal: "left" };

    ws.autoFilter = `A2:${colLetter(totalCols)}${lastDataRow}`;

    const writePaymentValue = (cell, rawVal, amountVal) => {
      if (amountVal !== null && amountVal !== undefined && rawVal !== "") {
        cell.value = Number(amountVal);
        cell.numFmt = "#,##0";
        cell.alignment = { vertical: "middle", horizontal: "right" };
      } else if (rawVal) {
        cell.value = String(rawVal);
        cell.alignment = { vertical: "middle", horizontal: "center" };
      } else {
        cell.value = "";
      }
    };

    if (isTemplate && customers.length === 0) {
      const sample = ws.getRow(3);
      sample.values = isFullYear
        ? [1, "Contoh Nama", "Az5/10", "0812-3456-7890", `03 ${currLabel} ${year}`, "10mbps", 125000, ...Array(12).fill(125000), "Cash"]
        : [1, "Contoh Nama", "Az5/10", "0812-3456-7890", `03 ${currLabel} ${year}`, "10mbps", 125000, 125000, 125000, "Cash"];
      for (let c = 7; c <= lastPayCol; c++) sample.getCell(c).numFmt = "#,##0";
      sample.eachCell((cell) => {
        cell.border = THIN_BORDER;
        cell.font = { color: { argb: "FF64748B" }, italic: true, size: 10 };
      });
    } else {
      customers.forEach((c, idx) => {
        const r = ws.getRow(idx + 3);
        r.height = 19;
        r.getCell(1).value = c.customer_no ?? idx + 1;
        r.getCell(2).value = c.name || "";
        r.getCell(3).value = c.address || "";
        r.getCell(4).value = c.phone || "";
        r.getCell(5).value = c.activation_date || "";
        r.getCell(6).value = c.package_name || "";
        r.getCell(7).value = Number(c.price || 0);
        r.getCell(7).numFmt = "#,##0";
        r.getCell(7).alignment = { vertical: "middle", horizontal: "right" };
        if (isFullYear) {
          for (let m = 1; m <= 12; m++) {
            const p = c.months && c.months[m];
            writePaymentValue(r.getCell(7 + m), p ? p.value_raw : "", p ? p.amount : null);
          }
        } else {
          writePaymentValue(r.getCell(8), c.prev_value_raw, c.prev_amount);
          writePaymentValue(r.getCell(9), c.curr_value_raw, c.curr_amount);
        }
        r.getCell(methodCol).value = c.payment_method || "";

        const isOff =
          c.status === "OFF" ||
          String(c.curr_value_raw || "")
            .toUpperCase()
            .startsWith("OFF");

        for (let col = 1; col <= totalCols; col++) {
          const cell = r.getCell(col);
          cell.border = THIN_BORDER;
          cell.font = { size: 10, color: { argb: "FF18243A" } };
          if (isOff && (col >= 2 && col <= 6 || (!isFullYear && (col === 8 || col === 9)))) {
            cell.fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: "FFFF9900" },
            };
          }
        }

        if (c.notes) {
          r.getCell(2).note = c.notes;
        }
      });
    }
  }

  // --- Sheet 2: PERHITUNGAN HASIL <BULAN> (for single-month export) ---
  if (wantFinance && !isFullYear) {
    const calcWs = wb.addWorksheet(`PERHITUNGAN HASIL ${currFullUpper}`);
    calcWs.columns = [
      { width: 22 },
      { width: 16 },
      { width: 5 },
      { width: 18 },
      { width: 16 },
    ];
    const rec = monthlyRecords.find((r) => r.month === numericMonth) || {
      income: sumCurr,
      isp_payment: 0,
      operational_expense: 0,
    };
    const pemasukan = sumCurr > 0 ? sumCurr : Number(rec.income || 0);
    const isp = Number(rec.isp_payment || 0);
    const ops = Number(rec.operational_expense || 0);
    const sewa = 0;
    const listrik = 0;
    const total = pemasukan - isp - ops - sewa - listrik;
    const basis = Math.max(0, total);
    const ijan = Math.round(basis * 0.3);
    const galih = Math.round(basis * 0.1);
    const bersih = total - ijan - galih;

    calcWs.getCell("A2").value = "Pemasukan";
    calcWs.getCell("B2").value = wantCustomers
      ? { formula: "'INPUT DATA'!I2", result: sumCurr }
      : pemasukan;
    calcWs.getCell("A3").value = "ISP";
    calcWs.getCell("B3").value = isp;
    calcWs.getCell("A4").value = "Operasional";
    calcWs.getCell("B4").value = ops;
    calcWs.getCell("A5").value = "Sewa Tempat";
    calcWs.getCell("B5").value = sewa;
    calcWs.getCell("A6").value = "Listrik";
    calcWs.getCell("B6").value = listrik;
    calcWs.getCell("A7").value = "TOTAL";
    calcWs.getCell("B7").value = {
      formula: "B2-B3-B4-B5-B6",
      result: total,
    };
    calcWs.getCell("A9").value = "FEE";
    calcWs.getCell("A10").value = "Ijan (30%)";
    calcWs.getCell("B10").value = {
      formula: "B7*30%",
      result: ijan,
    };
    calcWs.getCell("A11").value = "Galih (10%)";
    calcWs.getCell("B11").value = {
      formula: "B7*10%",
      result: galih,
    };
    calcWs.getCell("A13").value = "HASIL BERSIH";
    calcWs.getCell("B13").value = {
      formula: "B7-B10-B11",
      result: bersih,
    };

    for (const addr of ["B2", "B3", "B4", "B5", "B6", "B7", "B10", "B11", "B13"]) {
      const c = calcWs.getCell(addr);
      c.numFmt = "#,##0";
      c.alignment = { horizontal: "right" };
      c.border = THIN_BORDER;
    }
    for (const addr of ["A2", "A3", "A4", "A5", "A6", "A7", "A9", "A10", "A11", "A13"]) {
      const c = calcWs.getCell(addr);
      c.border = THIN_BORDER;
    }
    for (const rowNum of [7, 9, 13]) {
      calcWs.getCell(`A${rowNum}`).font = { bold: true };
      calcWs.getCell(`B${rowNum}`).font = { bold: true };
    }
    calcWs.getCell("A13").fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFE8F7F0" },
    };
    calcWs.getCell("B13").fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFE8F7F0" },
    };
  }

  // --- Sheet 3: PPP Secrets ---
  if (wantPpp) {
    const pppWs = wb.addWorksheet("PPP Secrets", {
      views: [{ state: "frozen", ySplit: 1 }],
    });
    pppWs.columns = [
      { key: "no", width: 7 },
      { key: "username", width: 24 },
      { key: "profile", width: 18 },
      { key: "ip", width: 16 },
      { key: "regist", width: 15 },
      { key: "comment", width: 32 },
    ];
    const pppHeader = pppWs.getRow(1);
    pppHeader.values = [
      "No",
      "Username",
      "Profile",
      "IP Address",
      "Tgl_regist",
      "Comment",
    ];
    pppHeader.height = 24;
    pppHeader.eachCell((cell) => {
      cell.font = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF1A222E" },
      };
      cell.alignment = { vertical: "middle", horizontal: "left" };
      cell.border = THIN_BORDER;
    });

    if (isTemplate && pppSecrets.length === 0) {
      const sample = pppWs.getRow(2);
      sample.values = [
        1,
        "contoh_az5",
        "10Mbps",
        "15.1.10.2",
        `03 Oct ${year}`,
        `03 Okt ${year}`,
      ];
      sample.eachCell((cell) => {
        cell.border = THIN_BORDER;
        cell.font = { color: { argb: "FF64748B" }, italic: true, size: 10 };
      });
    } else {
      pppSecrets.forEach((s, idx) => {
        const r = pppWs.getRow(idx + 2);
        r.height = 19;
        r.values = [
          s.secret_no ?? idx + 1,
          s.username || "",
          s.profile || "",
          s.ip_address || "",
          s.registered_date || "",
          s.comment || "",
        ];
        r.eachCell((cell) => {
          cell.border = THIN_BORDER;
          cell.font = { size: 10, color: { argb: "FF18243A" } };
        });
      });
    }
  }

  // --- Sheet 4: RINGKASAN KEUANGAN <YEAR> ---
  if (wantFinance) {
    const finWs = wb.addWorksheet(`KEUANGAN ${year}`, {
      views: [{ state: "frozen", ySplit: 1 }],
    });
    finWs.columns = [
      { width: 15 },
      { width: 16 },
      { width: 16 },
      { width: 16 },
      { width: 16 },
      { width: 16 },
      { width: 16 },
      { width: 32 },
    ];
    const finHeader = finWs.getRow(1);
    finHeader.values = [
      "Bulan",
      "Pemasukan",
      "Pembayaran ISP",
      "Operasional",
      "Fee Ijan (30%)",
      "Fee Galih (10%)",
      "Hasil Bersih",
      "Catatan",
    ];
    finHeader.height = 24;
    finHeader.eachCell((cell, colNum) => {
      cell.font = { bold: true, color: { argb: "FFFFFFFF" }, size: 10 };
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF101D35" },
      };
      cell.alignment = {
        vertical: "middle",
        horizontal: colNum >= 2 && colNum <= 7 ? "right" : "left",
      };
      cell.border = THIN_BORDER;
    });

    const byMonth = new Map(monthlyRecords.map((r) => [r.month, r]));
    let totInc = 0,
      totIsp = 0,
      totOps = 0,
      totIjan = 0,
      totGalih = 0,
      totNet = 0;

    MONTHS_FULL_ID.forEach((mName, idx) => {
      const m = idx + 1;
      const rec = byMonth.get(m) || {
        income: 0,
        isp_payment: 0,
        operational_expense: 0,
        notes: "",
      };
      const basis = Math.max(
        0,
        rec.income - rec.isp_payment - rec.operational_expense,
      );
      const ijan = Math.round(basis * 0.3);
      const galih = Math.round(basis * 0.1);
      const net =
        rec.income - rec.isp_payment - rec.operational_expense - ijan - galih;
      totInc += rec.income;
      totIsp += rec.isp_payment;
      totOps += rec.operational_expense;
      totIjan += ijan;
      totGalih += galih;
      totNet += net;

      const rowNum = idx + 2;
      const row = finWs.getRow(rowNum);
      row.values = [
        mName,
        rec.income,
        rec.isp_payment,
        rec.operational_expense,
        { formula: `ROUND(MAX(0,B${rowNum}-C${rowNum}-D${rowNum})*0.3,0)`, result: ijan },
        { formula: `ROUND(MAX(0,B${rowNum}-C${rowNum}-D${rowNum})*0.1,0)`, result: galih },
        { formula: `B${rowNum}-C${rowNum}-D${rowNum}-E${rowNum}-F${rowNum}`, result: net },
        rec.notes || "",
      ];
      for (let col = 1; col <= 8; col++) {
        const cell = row.getCell(col);
        cell.border = THIN_BORDER;
        cell.font = { size: 10 };
        if (col >= 2 && col <= 7) {
          cell.numFmt = "#,##0";
          cell.alignment = { horizontal: "right" };
        }
      }
    });

    const totalRow = finWs.getRow(14);
    totalRow.values = [
      `TOTAL ${year}`,
      { formula: "SUM(B2:B13)", result: totInc },
      { formula: "SUM(C2:C13)", result: totIsp },
      { formula: "SUM(D2:D13)", result: totOps },
      { formula: "SUM(E2:E13)", result: totIjan },
      { formula: "SUM(F2:F13)", result: totGalih },
      { formula: "SUM(G2:G13)", result: totNet },
      "",
    ];
    for (let col = 1; col <= 8; col++) {
      const cell = totalRow.getCell(col);
      cell.border = THIN_BORDER;
      cell.font = { bold: true, size: 10 };
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFF1F5F9" },
      };
      if (col >= 2 && col <= 7) {
        cell.numFmt = "#,##0";
        cell.alignment = { horizontal: "right" };
      }
    }
  }

  return wb.xlsx.writeBuffer();
}

module.exports = {
  MONTHS_FULL_ID,
  MONTHS_SHORT_ID,
  getPrevPeriod,
  parseWorkbookBuffer,
  buildWorkbookBuffer,
};
