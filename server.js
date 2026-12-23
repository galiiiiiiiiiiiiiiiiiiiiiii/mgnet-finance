require("dotenv").config();
const express = require("express");
const session = require("express-session");
const helmet = require("helmet");
const rateLimit = require("express-rate-limit");
const Database = require("better-sqlite3");
const path = require("path");
const fs = require("fs");
const crypto = require("crypto");
const multer = require("multer");
const {
  MONTHS_FULL_ID,
  MONTHS_SHORT_ID,
  getPrevPeriod,
  parseWorkbookBuffer,
  buildWorkbookBuffer,
} = require("./lib/xlsx-helper");

const app = express();
const PORT = Number(process.env.PORT || 3000);
const USERNAME = process.env.ADMIN_USERNAME || "admin";
const PASSWORD = process.env.ADMIN_PASSWORD;
const SESSION_SECRET = process.env.SESSION_SECRET;

if (!PASSWORD || !SESSION_SECRET || SESSION_SECRET.length < 32) {
  console.error(
    "Konfigurasi belum lengkap. Isi ADMIN_PASSWORD dan SESSION_SECRET (minimal 32 karakter) di .env",
  );
  process.exit(1);
}

const dataDir = path.join(__dirname, "data");
fs.mkdirSync(dataDir, { recursive: true });
const db = new Database(path.join(dataDir, "mgnet-finance.sqlite"));
db.pragma("journal_mode = WAL");
db.pragma("foreign_keys = ON");
db.exec(`
  CREATE TABLE IF NOT EXISTS monthly_records (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    year INTEGER NOT NULL,
    month INTEGER NOT NULL CHECK(month BETWEEN 1 AND 12),
    income INTEGER NOT NULL DEFAULT 0 CHECK(income >= 0),
    isp_payment INTEGER NOT NULL DEFAULT 0 CHECK(isp_payment >= 0),
    operational_expense INTEGER NOT NULL DEFAULT 0 CHECK(operational_expense >= 0),
    notes TEXT NOT NULL DEFAULT '',
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(year, month)
  );

  CREATE TABLE IF NOT EXISTS customers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    customer_no INTEGER,
    name TEXT NOT NULL,
    address TEXT NOT NULL DEFAULT '',
    phone TEXT NOT NULL DEFAULT '',
    activation_date TEXT NOT NULL DEFAULT '',
    package_name TEXT NOT NULL DEFAULT '',
    price INTEGER NOT NULL DEFAULT 0 CHECK(price >= 0),
    payment_method TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'ACTIVE',
    sort_order INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS customer_payments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    customer_id INTEGER NOT NULL,
    year INTEGER NOT NULL,
    month INTEGER NOT NULL CHECK(month BETWEEN 1 AND 12),
    value_raw TEXT NOT NULL DEFAULT '',
    amount INTEGER,
    status TEXT NOT NULL DEFAULT '',
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(customer_id, year, month),
    FOREIGN KEY (customer_id) REFERENCES customers(id) ON DELETE CASCADE
  );

  CREATE TABLE IF NOT EXISTS ppp_secrets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    secret_no INTEGER,
    username TEXT NOT NULL,
    profile TEXT NOT NULL DEFAULT '',
    ip_address TEXT NOT NULL DEFAULT '',
    registered_date TEXT NOT NULL DEFAULT '',
    comment TEXT NOT NULL DEFAULT '',
    sort_order INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  );
`);

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ext = path.extname(file.originalname || "").toLowerCase();
    if (ext !== ".xlsx") {
      return cb(new Error("Hanya file .xlsx yang didukung."));
    }
    cb(null, true);
  },
});

function parsePaymentInput(val) {
  if (val === null || val === undefined) {
    return { value_raw: "", amount: null, status: "" };
  }
  const s = String(val).trim();
  if (!s) return { value_raw: "", amount: null, status: "" };
  const stripped = s.replace(/^rp\.?\s*/i, "").trim();
  if (/^\d{1,3}([.,]\d{3})*$/.test(stripped) || /^\d+$/.test(stripped)) {
    const num = Number(stripped.replace(/[.,]/g, ""));
    if (Number.isSafeInteger(num) && num >= 0) {
      return { value_raw: String(num), amount: num, status: "PAID" };
    }
  }
  const upper = s.toUpperCase();
  return {
    value_raw: s.slice(0, 60),
    amount: null,
    status: upper.startsWith("OFF") ? "OFF" : "NOTE",
  };
}

function cleanStr(val, max = 200) {
  if (val === null || val === undefined) return "";
  return String(val).trim().slice(0, max);
}

function renumberTable(table, noCol) {
  const rows = db
    .prepare(
      `SELECT id FROM ${table} ORDER BY COALESCE(${noCol}, 999999) ASC, sort_order ASC, id ASC`,
    )
    .all();
  const upd = db.prepare(
    `UPDATE ${table} SET ${noCol} = ?, sort_order = ? WHERE id = ?`,
  );
  rows.forEach((r, idx) => {
    upd.run(idx + 1, idx + 1, r.id);
  });
}

function fetchCustomersForPeriod(year, month) {
  const prev = getPrevPeriod(year, month);
  const rows = db
    .prepare(
      `
      SELECT
        c.id,
        c.customer_no,
        c.name,
        c.address,
        c.phone,
        c.activation_date,
        c.package_name,
        c.price,
        c.payment_method,
        c.notes,
        c.status,
        c.sort_order,
        c.updated_at,
        COALESCE(pp.value_raw, '') AS prev_value_raw,
        pp.amount AS prev_amount,
        COALESCE(pp.status, '') AS prev_status,
        COALESCE(cp.value_raw, '') AS curr_value_raw,
        cp.amount AS curr_amount,
        COALESCE(cp.status, '') AS curr_status
      FROM customers c
      LEFT JOIN customer_payments pp
        ON pp.customer_id = c.id AND pp.year = ? AND pp.month = ?
      LEFT JOIN customer_payments cp
        ON cp.customer_id = c.id AND cp.year = ? AND cp.month = ?
      ORDER BY COALESCE(c.customer_no, 999999) ASC, c.sort_order ASC, c.id ASC
    `,
    )
    .all(prev.year, prev.month, year, month);

  let sumPrice = 0;
  let sumPrev = 0;
  let sumCurr = 0;
  let activeCount = 0;
  let offCount = 0;
  let paidCount = 0;
  let unpaidCount = 0;
  let freeCount = 0;

  for (const r of rows) {
    const isFree = String(r.package_name || "").trim().toUpperCase() === "FREE";
    const isOff =
      r.status === "OFF" ||
      String(r.curr_value_raw || "").toUpperCase().startsWith("OFF");
    sumPrice += Number(r.price || 0);
    if (r.prev_amount !== null && r.prev_amount !== undefined) {
      sumPrev += Number(r.prev_amount);
    }
    if (r.curr_amount !== null && r.curr_amount !== undefined) {
      sumCurr += Number(r.curr_amount);
    }
    if (isOff) offCount += 1;
    else activeCount += 1;
    if (isFree) freeCount += 1;
    else if (isOff) {
      // OFF customers excluded from unpaid count
    } else if (r.curr_amount !== null && r.curr_amount !== undefined && Number(r.curr_amount) > 0) {
      paidCount += 1;
    } else {
      unpaidCount += 1;
    }
  }

  return {
    year,
    month,
    prevYear: prev.year,
    prevMonth: prev.month,
    prevLabel: MONTHS_SHORT_ID[prev.month - 1],
    currLabel: MONTHS_SHORT_ID[month - 1],
    customers: rows,
    totals: {
      count: rows.length,
      activeCount,
      offCount,
      paidCount,
      unpaidCount,
      freeCount,
      sumPrice,
      sumPrev,
      sumCurr,
      balance: sumPrice - sumCurr,
    },
  };
}

function upsertCustomerPayment(customerId, year, month, paymentObj) {
  if (!paymentObj) return;
  if (!paymentObj.value_raw && paymentObj.amount === null) {
    db.prepare(
      "DELETE FROM customer_payments WHERE customer_id = ? AND year = ? AND month = ?",
    ).run(customerId, year, month);
    return;
  }
  db.prepare(
    `
    INSERT INTO customer_payments (customer_id, year, month, value_raw, amount, status, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
    ON CONFLICT(customer_id, year, month) DO UPDATE SET
      value_raw = excluded.value_raw,
      amount = excluded.amount,
      status = excluded.status,
      updated_at = CURRENT_TIMESTAMP
  `,
  ).run(
    customerId,
    year,
    month,
    paymentObj.value_raw,
    paymentObj.amount,
    paymentObj.status,
  );
}

app.disable("x-powered-by");
app.set("trust proxy", 1);
app.use(helmet({ contentSecurityPolicy: false }));
app.use(express.json({ limit: "30kb" }));
app.use(
  session({
    name: "mgnet.sid",
    secret: SESSION_SECRET,
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: true,
      sameSite: "strict",
      secure: process.env.NODE_ENV === "production" ? "auto" : false,
      maxAge: 8 * 60 * 60 * 1000,
    },
  }),
);

const loginLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 10,
  standardHeaders: true,
  legacyHeaders: false,
});
const auth = (req, res, next) =>
  req.session?.authenticated
    ? next()
    : res.status(401).json({ error: "Sesi berakhir. Silakan login kembali." });

function safeEqual(a, b) {
  const aa = Buffer.from(String(a));
  const bb = Buffer.from(String(b));
  return aa.length === bb.length && crypto.timingSafeEqual(aa, bb);
}
function validYear(y) {
  return Number.isInteger(y) && y >= 2000 && y <= 2100;
}
function validMonth(m) {
  return Number.isInteger(m) && m >= 1 && m <= 12;
}
function cleanMoney(v) {
  return Number.isSafeInteger(v) && v >= 0 && v <= 9000000000000000;
}

app.post("/api/login", loginLimiter, (req, res) => {
  const { username, password } = req.body || {};

  if (
    safeEqual(username || "", USERNAME) &&
    safeEqual(password || "", PASSWORD)
  ) {
    req.session.regenerate((err) => {
      if (err) {
        return res.status(500).json({ error: "Gagal membuat sesi." });
      }

      req.session.authenticated = true;

      req.session.save((saveErr) => {
        if (saveErr) {
          return res.status(500).json({ error: "Gagal menyimpan sesi." });
        }

        res.json({ ok: true });
      });
    });
  } else {
    res.status(401).json({ error: "Username atau password salah." });
  }
});
app.post("/api/logout", auth, (req, res) =>
  req.session.destroy(() => res.json({ ok: true })),
);
app.get("/api/session", (req, res) =>
  res.json({ authenticated: !!req.session?.authenticated }),
);

app.get("/api/records/:year", auth, (req, res) => {
  const year = Number(req.params.year);
  if (!validYear(year))
    return res.status(400).json({ error: "Tahun tidak valid." });
  const rows = db
    .prepare(
      "SELECT month, income, isp_payment, operational_expense, notes, updated_at FROM monthly_records WHERE year = ? ORDER BY month",
    )
    .all(year);
  const records = Array.from({ length: 12 }, (_, i) => {
    const found = rows.find((r) => r.month === i + 1);
    return (
      found || {
        month: i + 1,
        income: 0,
        isp_payment: 0,
        operational_expense: 0,
        notes: "",
        updated_at: null,
      }
    );
  });
  res.json({ year, records, fees: { ijan: 30, galih: 10 } });
});

app.put("/api/records/:year/:month", auth, (req, res) => {
  const year = Number(req.params.year),
    month = Number(req.params.month);
  if (!validYear(year) || !validMonth(month))
    return res.status(400).json({ error: "Tahun atau bulan tidak valid." });
  const {
    income,
    isp_payment,
    operational_expense,
    notes = "",
  } = req.body || {};
  if (![income, isp_payment, operational_expense].every(cleanMoney)) {
    return res
      .status(400)
      .json({ error: "Nominal harus berupa angka bulat non-negatif." });
  }
  if (typeof notes !== "string" || notes.length > 500)
    return res.status(400).json({ error: "Catatan maksimal 500 karakter." });

  db.prepare(
    `
    INSERT INTO monthly_records (year, month, income, isp_payment, operational_expense, notes, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
    ON CONFLICT(year, month) DO UPDATE SET
      income=excluded.income,
      isp_payment=excluded.isp_payment,
      operational_expense=excluded.operational_expense,
      notes=excluded.notes,
      updated_at=CURRENT_TIMESTAMP
  `,
  ).run(year, month, income, isp_payment, operational_expense, notes.trim());
  res.json({ ok: true });
});

app.delete("/api/records/:year", auth, (req, res) => {
  const year = Number(req.params.year);
  if (!validYear(year))
    return res.status(400).json({ error: "Tahun tidak valid." });
  db.prepare("DELETE FROM monthly_records WHERE year = ?").run(year);
  res.json({ ok: true });
});

app.get("/api/export/:year", auth, (req, res) => {
  const year = Number(req.params.year);
  if (!validYear(year)) return res.status(400).send("Tahun tidak valid.");
  const rows = db
    .prepare(
      "SELECT month, income, isp_payment, operational_expense, notes FROM monthly_records WHERE year = ? ORDER BY month",
    )
    .all(year);
  const byMonth = new Map(rows.map((r) => [r.month, r]));
  const months = [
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
  const csvRows = [
    [
      "Bulan",
      "Pemasukan",
      "Pembayaran ISP",
      "Pengeluaran Operasional",
      "Fee Ijan (30%)",
      "Fee Galih (10%)",
      "Hasil Bersih",
      "Catatan",
    ],
  ];
  let totalIncome = 0;
  let totalIsp = 0;
  let totalOperational = 0;
  let totalIjan = 0;
  let totalGalih = 0;
  let totalNet = 0;
  months.forEach((name, i) => {
    const r = byMonth.get(i + 1) || {
      income: 0,
      isp_payment: 0,
      operational_expense: 0,
      notes: "",
    };
    const basis = Math.max(0, r.income - r.isp_payment - r.operational_expense);
    const feeIjan = Math.round(basis * 0.3),
      feeGalih = Math.round(basis * 0.1);
    const net =
      r.income - r.isp_payment - r.operational_expense - feeIjan - feeGalih;
    totalIncome += r.income;
    totalIsp += r.isp_payment;
    totalOperational += r.operational_expense;
    totalIjan += feeIjan;
    totalGalih += feeGalih;
    totalNet += net;
    csvRows.push([
      name,
      r.income,
      r.isp_payment,
      r.operational_expense,
      feeIjan,
      feeGalih,
      net,
      r.notes,
    ]);
  });
  csvRows.push([
    `TOTAL ${year}`,
    totalIncome,
    totalIsp,
    totalOperational,
    totalIjan,
    totalGalih,
    totalNet,
    "",
  ]);
  const csv =
    "\uFEFF" +
    csvRows
      .map((row) =>
        row.map((v) => `"${String(v ?? "").replace(/"/g, '""')}"`).join(","),
      )
      .join("\r\n");
  res.setHeader("Content-Type", "text/csv; charset=utf-8");
  res.setHeader("Cache-Control", "no-store");
  res.setHeader(
    "Content-Disposition",
    `attachment; filename="MGNET_Keuangan_${year}.csv"`,
  );
  res.send(csv);
});

// ==================== CUSTOMERS API ====================
app.get("/api/customers", auth, (req, res) => {
  const year = Number(req.query.year) || new Date().getFullYear();
  const month = Number(req.query.month) || new Date().getMonth() + 1;
  if (!validYear(year) || !validMonth(month)) {
    return res.status(400).json({ error: "Tahun atau bulan tidak valid." });
  }
  res.json(fetchCustomersForPeriod(year, month));
});

app.post("/api/customers", auth, (req, res) => {
  const body = req.body || {};
  const name = cleanStr(body.name, 120);
  if (!name) return res.status(400).json({ error: "Nama customer wajib diisi." });

  let customerNo =
    body.customer_no === "" || body.customer_no === null || body.customer_no === undefined
      ? null
      : Number(body.customer_no);
  if (customerNo !== null && (!Number.isInteger(customerNo) || customerNo < 0)) {
    return res.status(400).json({ error: "Nomor customer harus angka bulat." });
  }
  if (customerNo === null) {
    const maxNoRow = db.prepare("SELECT COALESCE(MAX(customer_no), 0) AS m FROM customers").get();
    customerNo = (maxNoRow ? maxNoRow.m : 0) + 1;
  }

  const price = Number(body.price || 0);
  if (!cleanMoney(price)) {
    return res.status(400).json({ error: "Harga harus berupa angka bulat non-negatif." });
  }

  const status = cleanStr(body.status, 20).toUpperCase() === "OFF" ? "OFF" : "ACTIVE";
  const maxOrderRow = db.prepare("SELECT COALESCE(MAX(sort_order), 0) AS m FROM customers").get();
  const sortOrder = (maxOrderRow ? maxOrderRow.m : 0) + 1;

  const year = Number(body.year) || new Date().getFullYear();
  const month = Number(body.month) || new Date().getMonth() + 1;
  const prev = getPrevPeriod(year, month);

  const tx = db.transaction(() => {
    const info = db
      .prepare(
        `INSERT INTO customers (customer_no, name, address, phone, activation_date, package_name, price, payment_method, notes, status, sort_order)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      )
      .run(
        customerNo,
        name,
        cleanStr(body.address, 200),
        cleanStr(body.phone, 40),
        cleanStr(body.activation_date, 40),
        cleanStr(body.package_name, 40),
        price,
        cleanStr(body.payment_method, 40),
        cleanStr(body.notes, 500),
        status,
        sortOrder,
      );
    const id = info.lastInsertRowid;
    if (validYear(year) && validMonth(month)) {
      if ("prev_payment" in body) {
        upsertCustomerPayment(id, prev.year, prev.month, parsePaymentInput(body.prev_payment));
      }
      if ("curr_payment" in body) {
        const currPay = parsePaymentInput(body.curr_payment);
        upsertCustomerPayment(id, year, month, currPay);
        if (currPay.status === "OFF") {
          db.prepare("UPDATE customers SET status = 'OFF' WHERE id = ?").run(id);
        }
      }
    }
    return id;
  });

  const id = tx();
  res.status(201).json({ ok: true, id });
});

app.put("/api/customers/:id", auth, (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    return res.status(400).json({ error: "ID customer tidak valid." });
  }
  const existing = db.prepare("SELECT id FROM customers WHERE id = ?").get(id);
  if (!existing) return res.status(404).json({ error: "Customer tidak ditemukan." });

  const body = req.body || {};
  const name = cleanStr(body.name, 120);
  if (!name) return res.status(400).json({ error: "Nama customer wajib diisi." });

  let customerNo =
    body.customer_no === "" || body.customer_no === null || body.customer_no === undefined
      ? null
      : Number(body.customer_no);
  if (customerNo !== null && (!Number.isInteger(customerNo) || customerNo < 0)) {
    return res.status(400).json({ error: "Nomor customer harus angka bulat." });
  }
  if (customerNo === null) {
    const maxNoRow = db.prepare("SELECT COALESCE(MAX(customer_no), 0) AS m FROM customers").get();
    customerNo = (maxNoRow ? maxNoRow.m : 0) + 1;
  }

  const price = Number(body.price || 0);
  if (!cleanMoney(price)) {
    return res.status(400).json({ error: "Harga harus berupa angka bulat non-negatif." });
  }

  const status = cleanStr(body.status, 20).toUpperCase() === "OFF" ? "OFF" : "ACTIVE";
  const year = Number(body.year) || new Date().getFullYear();
  const month = Number(body.month) || new Date().getMonth() + 1;
  const prev = getPrevPeriod(year, month);

  const tx = db.transaction(() => {
    db.prepare(
      `UPDATE customers SET
        customer_no = ?, name = ?, address = ?, phone = ?, activation_date = ?,
        package_name = ?, price = ?, payment_method = ?, notes = ?, status = ?,
        updated_at = CURRENT_TIMESTAMP
       WHERE id = ?`,
    ).run(
      customerNo,
      name,
      cleanStr(body.address, 200),
      cleanStr(body.phone, 40),
      cleanStr(body.activation_date, 40),
      cleanStr(body.package_name, 40),
      price,
      cleanStr(body.payment_method, 40),
      cleanStr(body.notes, 500),
      status,
      id,
    );
    if (validYear(year) && validMonth(month)) {
      if ("prev_payment" in body) {
        upsertCustomerPayment(id, prev.year, prev.month, parsePaymentInput(body.prev_payment));
      }
      if ("curr_payment" in body) {
        upsertCustomerPayment(id, year, month, parsePaymentInput(body.curr_payment));
      }
    }
  });

  tx();
  res.json({ ok: true });
});

app.patch("/api/customers/:id/payment", auth, (req, res) => {
  const id = Number(req.params.id);
  const { year, month, value, payment_method, update_status } = req.body || {};
  const y = Number(year);
  const m = Number(month);
  if (!Number.isInteger(id) || id <= 0 || !validYear(y) || !validMonth(m)) {
    return res.status(400).json({ error: "Parameter tidak valid." });
  }
  const existing = db.prepare("SELECT id FROM customers WHERE id = ?").get(id);
  if (!existing) return res.status(404).json({ error: "Customer tidak ditemukan." });

  const parsed = parsePaymentInput(value);
  const tx = db.transaction(() => {
    upsertCustomerPayment(id, y, m, parsed);
    if (payment_method !== undefined) {
      db.prepare(
        "UPDATE customers SET payment_method = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
      ).run(cleanStr(payment_method, 40), id);
    }
    if (update_status) {
      const nextStatus = parsed.status === "OFF" ? "OFF" : "ACTIVE";
      db.prepare(
        "UPDATE customers SET status = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
      ).run(nextStatus, id);
    }
  });
  tx();
  res.json({ ok: true, payment: parsed });
});

app.delete("/api/customers/:id", auth, (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    return res.status(400).json({ error: "ID customer tidak valid." });
  }
  const tx = db.transaction(() => {
    db.prepare("DELETE FROM customers WHERE id = ?").run(id);
    renumberTable("customers", "customer_no");
  });
  tx();
  res.json({ ok: true });
});

app.post("/api/customers/sync-income", auth, (req, res) => {
  const year = Number(req.body?.year);
  const month = Number(req.body?.month);
  if (!validYear(year) || !validMonth(month)) {
    return res.status(400).json({ error: "Tahun atau bulan tidak valid." });
  }
  const data = fetchCustomersForPeriod(year, month);
  const income = data.totals.sumCurr;
  db.prepare(
    `INSERT INTO monthly_records (year, month, income, isp_payment, operational_expense, notes, updated_at)
     VALUES (?, ?, ?, 0, 0, '', CURRENT_TIMESTAMP)
     ON CONFLICT(year, month) DO UPDATE SET
       income = excluded.income,
       updated_at = CURRENT_TIMESTAMP`,
  ).run(year, month, income);
  res.json({ ok: true, year, month, income });
});

// ==================== PPP SECRETS API ====================
app.get("/api/ppp-secrets", auth, (req, res) => {
  const rows = db
    .prepare(
      "SELECT id, secret_no, username, profile, ip_address, registered_date, comment, sort_order, updated_at FROM ppp_secrets ORDER BY COALESCE(secret_no, 999999) ASC, sort_order ASC, id ASC",
    )
    .all();
  res.json({ secrets: rows, count: rows.length });
});

app.post("/api/ppp-secrets", auth, (req, res) => {
  const body = req.body || {};
  const username = cleanStr(body.username, 120);
  if (!username) return res.status(400).json({ error: "Username wajib diisi." });
  let secretNo =
    body.secret_no === "" || body.secret_no === null || body.secret_no === undefined
      ? null
      : Number(body.secret_no);
  if (secretNo !== null && (!Number.isInteger(secretNo) || secretNo < 0)) {
    return res.status(400).json({ error: "No harus angka bulat." });
  }
  if (secretNo === null) {
    const maxSecretRow = db.prepare("SELECT COALESCE(MAX(secret_no), 0) AS m FROM ppp_secrets").get();
    secretNo = (maxSecretRow ? maxSecretRow.m : 0) + 1;
  }
  const maxOrder = db.prepare("SELECT COALESCE(MAX(sort_order), 0) AS m FROM ppp_secrets").get();
  const info = db
    .prepare(
      `INSERT INTO ppp_secrets (secret_no, username, profile, ip_address, registered_date, comment, sort_order)
       VALUES (?, ?, ?, ?, ?, ?, ?)`,
    )
    .run(
      secretNo,
      username,
      cleanStr(body.profile, 80),
      cleanStr(body.ip_address, 60),
      cleanStr(body.registered_date, 40),
      cleanStr(body.comment, 250),
      (maxOrder ? maxOrder.m : 0) + 1,
    );
  res.status(201).json({ ok: true, id: info.lastInsertRowid });
});

app.put("/api/ppp-secrets/:id", auth, (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    return res.status(400).json({ error: "ID tidak valid." });
  }
  const body = req.body || {};
  const username = cleanStr(body.username, 120);
  if (!username) return res.status(400).json({ error: "Username wajib diisi." });
  let secretNo =
    body.secret_no === "" || body.secret_no === null || body.secret_no === undefined
      ? null
      : Number(body.secret_no);
  if (secretNo !== null && (!Number.isInteger(secretNo) || secretNo < 0)) {
    return res.status(400).json({ error: "No harus angka bulat." });
  }
  if (secretNo === null) {
    const maxSecretRow = db.prepare("SELECT COALESCE(MAX(secret_no), 0) AS m FROM ppp_secrets").get();
    secretNo = (maxSecretRow ? maxSecretRow.m : 0) + 1;
  }
  db.prepare(
    `UPDATE ppp_secrets SET
      secret_no = ?, username = ?, profile = ?, ip_address = ?, registered_date = ?, comment = ?,
      updated_at = CURRENT_TIMESTAMP
     WHERE id = ?`,
  ).run(
    secretNo,
    username,
    cleanStr(body.profile, 80),
    cleanStr(body.ip_address, 60),
    cleanStr(body.registered_date, 40),
    cleanStr(body.comment, 250),
    id,
  );
  res.json({ ok: true });
});

app.delete("/api/ppp-secrets/:id", auth, (req, res) => {
  const id = Number(req.params.id);
  if (!Number.isInteger(id) || id <= 0) {
    return res.status(400).json({ error: "ID tidak valid." });
  }
  const tx = db.transaction(() => {
    db.prepare("DELETE FROM ppp_secrets WHERE id = ?").run(id);
    renumberTable("ppp_secrets", "secret_no");
  });
  tx();
  res.json({ ok: true });
});

// ==================== XLSX EXPORT / TEMPLATE / IMPORT ====================
app.get("/api/export-xlsx/template", auth, async (req, res) => {
  try {
    const year = Number(req.query.year) || new Date().getFullYear();
    const month = Number(req.query.month) || new Date().getMonth() + 1;
    if (!validYear(year) || !validMonth(month)) {
      return res.status(400).json({ error: "Tahun atau bulan tidak valid." });
    }
    const buf = await buildWorkbookBuffer({
      year,
      month,
      customers: [],
      pppSecrets: [],
      monthlyRecords: [],
      includeFinance: false,
      isTemplate: true,
    });
    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    );
    res.setHeader("Cache-Control", "no-store");
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="MGNET_Template_Customer_${MONTHS_SHORT_ID[month - 1]}_${year}.xlsx"`,
    );
    res.send(Buffer.from(buf));
  } catch (err) {
    console.error("Template export error:", err);
    res.status(500).json({ error: "Gagal membuat template XLSX." });
  }
});

app.get("/api/export-xlsx", auth, async (req, res) => {
  try {
    const year = Number(req.query.year) || new Date().getFullYear();
    const rawMonth = req.query.month;
    const isFullYear = rawMonth === "all";
    const month = isFullYear ? "all" : Number(rawMonth) || new Date().getMonth() + 1;
    const rawScope = String(req.query.scope || "customers").toLowerCase();
    const scope = ["all", "customers", "finance"].includes(rawScope) ? rawScope : "customers";
    const includeFinance = req.query.includeFinance !== "0";
    if (!validYear(year) || (!isFullYear && !validMonth(month))) {
      return res.status(400).json({ error: "Tahun atau bulan tidak valid." });
    }

    let exportCustomers = [];
    if (scope === "all" || scope === "customers") {
      if (isFullYear) {
        const custRows = db
          .prepare("SELECT * FROM customers ORDER BY COALESCE(customer_no, 999999) ASC, sort_order ASC, id ASC")
          .all();
        const payRows = db
          .prepare("SELECT customer_id, month, value_raw, amount FROM customer_payments WHERE year = ?")
          .all(year);
        const payMap = new Map();
        for (const p of payRows) {
          if (!payMap.has(p.customer_id)) payMap.set(p.customer_id, {});
          payMap.get(p.customer_id)[p.month] = { value_raw: p.value_raw, amount: p.amount };
        }
        exportCustomers = custRows.map((c) => ({
          ...c,
          months: payMap.get(c.id) || {},
        }));
      } else {
        exportCustomers = fetchCustomersForPeriod(year, month).customers;
      }
    }

    const pppSecrets =
      scope === "all" || scope === "ppp"
        ? db
            .prepare("SELECT * FROM ppp_secrets ORDER BY COALESCE(secret_no, 999999) ASC, sort_order ASC, id ASC")
            .all()
        : [];
    const monthlyRecords =
      (scope === "all" || scope === "finance") && includeFinance
        ? db
            .prepare(
              "SELECT month, income, isp_payment, operational_expense, notes FROM monthly_records WHERE year = ? ORDER BY month",
            )
            .all(year)
        : [];

    const buf = await buildWorkbookBuffer({
      year,
      month,
      scope,
      customers: exportCustomers,
      pppSecrets,
      monthlyRecords,
      includeFinance,
      isTemplate: false,
    });
    const prefixMap = {
      all: "MGNET_Data",
      customers: "MGNET_Customer",
      ppp: "MGNET_PPP_Secrets",
      finance: "MGNET_Keuangan",
    };
    const prefix = prefixMap[scope];
    const filename =
      scope === "ppp"
        ? `${prefix}.xlsx`
        : isFullYear
          ? `${prefix}_Full_${year}.xlsx`
          : `${prefix}_${MONTHS_FULL_ID[month - 1]}_${year}.xlsx`;
    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    );
    res.setHeader("Cache-Control", "no-store");
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="${filename}"`,
    );
    res.send(Buffer.from(buf));
  } catch (err) {
    console.error("XLSX export error:", err);
    res.status(500).json({ error: "Gagal mengekspor file XLSX." });
  }
});

function handleUpload(req, res, next) {
  upload.single("file")(req, res, (err) => {
    if (err) {
      return res.status(400).json({ error: err.message || "Gagal mengunggah file." });
    }
    if (!req.file || !req.file.buffer) {
      return res.status(400).json({ error: "File XLSX belum dipilih." });
    }
    next();
  });
}

app.post("/api/import-xlsx/preview", auth, handleUpload, async (req, res) => {
  try {
    const year = Number(req.body?.year) || new Date().getFullYear();
    const month = Number(req.body?.month) || new Date().getMonth() + 1;
    const parsed = await parseWorkbookBuffer(req.file.buffer, { year, month });

    const sumPrice = parsed.customers.reduce((s, c) => s + (c.price || 0), 0);
    const sumPrev = parsed.customers.reduce(
      (s, c) => s + (c.prev_payment.amount !== null ? c.prev_payment.amount : 0),
      0,
    );
    const sumCurr = parsed.customers.reduce(
      (s, c) => s + (c.curr_payment.amount !== null ? c.curr_payment.amount : 0),
      0,
    );

    res.json({
      filename: req.file.originalname,
      sheets: parsed.sheets,
      hasInputData: parsed.hasInputData,
      hasPppSecrets: parsed.hasPppSecrets,
      detectedPrevMonth: parsed.detectedPrevMonth,
      detectedCurrMonth: parsed.detectedCurrMonth,
      detectedPrevLabel: MONTHS_SHORT_ID[parsed.detectedPrevMonth - 1],
      detectedCurrLabel: MONTHS_SHORT_ID[parsed.detectedCurrMonth - 1],
      customerCount: parsed.customers.length,
      pppCount: parsed.pppSecrets.length,
      sumPrice,
      sumPrev,
      sumCurr,
      warnings: parsed.warnings,
      sampleCustomers: parsed.customers.slice(0, 12),
      samplePpp: parsed.pppSecrets.slice(0, 8),
    });
  } catch (err) {
    console.error("XLSX preview error:", err);
    res.status(400).json({ error: "File XLSX tidak dapat dibaca. Pastikan format file valid." });
  }
});

app.post("/api/import-xlsx", auth, handleUpload, async (req, res) => {
  try {
    const body = req.body || {};
    const year = Number(body.year) || new Date().getFullYear();
    const requestedMonth = Number(body.month) || new Date().getMonth() + 1;
    if (!validYear(year) || !validMonth(requestedMonth)) {
      return res.status(400).json({ error: "Tahun atau bulan tidak valid." });
    }
    const useDetectedMonth = body.useDetectedMonth === "true";
    const mode =
      body.mode === "replace"
        ? "replace"
        : body.mode === "sync"
          ? "sync"
          : "merge";
    const importCustomers = body.importCustomers !== "false";
    const importPpp = body.importPpp !== "false";
    const syncIncome = body.syncIncome === "true";

    const parsed = await parseWorkbookBuffer(req.file.buffer, {
      year,
      month: requestedMonth,
    });

    const targetMonth =
      useDetectedMonth && parsed.hasInputData
        ? parsed.detectedCurrMonth
        : requestedMonth;
    const prevPeriod = getPrevPeriod(year, targetMonth);

    let insertedCustomers = 0;
    let updatedCustomers = 0;
    let importedPayments = 0;
    let importedPpp = 0;

    const tx = db.transaction(() => {
      if (importCustomers && parsed.hasInputData && parsed.customers.length > 0) {
        if (mode === "replace") {
          db.prepare("DELETE FROM customer_payments").run();
          db.prepare("DELETE FROM customers").run();
        }

        const findByNoAndName = db.prepare(
          "SELECT id, customer_no FROM customers WHERE customer_no = ? AND LOWER(TRIM(name)) = LOWER(TRIM(?)) LIMIT 1",
        );
        const findByNameAndAddr = db.prepare(
          "SELECT id, customer_no FROM customers WHERE LOWER(TRIM(name)) = LOWER(TRIM(?)) AND LOWER(TRIM(address)) = LOWER(TRIM(?)) LIMIT 1",
        );
        const maxNoRow = db.prepare("SELECT COALESCE(MAX(customer_no), 0) AS m FROM customers").get();
        let nextNo = Math.max(
          maxNoRow ? maxNoRow.m : 0,
          ...parsed.customers.map((x) => (x.customer_no !== null ? x.customer_no : 0)),
        );
        const insertCust = db.prepare(
          `INSERT INTO customers (customer_no, name, address, phone, activation_date, package_name, price, payment_method, notes, status, sort_order)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        );
        const updateCust = db.prepare(
          `UPDATE customers SET
             customer_no = ?, name = ?, address = ?, phone = ?, activation_date = ?,
             package_name = ?, price = ?, payment_method = ?, notes = ?, status = ?, sort_order = ?,
             updated_at = CURRENT_TIMESTAMP
           WHERE id = ?`,
        );

        const seenCustomerIds = new Set();
        parsed.customers.forEach((c, idx) => {
          let existing = null;
          if (mode === "merge" || mode === "sync") {
            existing = findByNameAndAddr.get(c.name, c.address || "");
            if (!existing && c.customer_no !== null) {
              existing = findByNoAndName.get(c.customer_no, c.name);
            }
          }
          const assignedNo =
            c.customer_no !== null
              ? c.customer_no
              : existing && existing.customer_no !== null
                ? existing.customer_no
                : ++nextNo;

          let customerId;
          if (existing) {
            updateCust.run(
              assignedNo,
              c.name,
              c.address,
              c.phone,
              c.activation_date,
              c.package_name,
              c.price,
              c.payment_method,
              c.notes,
              c.status,
              idx + 1,
              existing.id,
            );
            customerId = existing.id;
            updatedCustomers += 1;
          } else {
            const info = insertCust.run(
              assignedNo,
              c.name,
              c.address,
              c.phone,
              c.activation_date,
              c.package_name,
              c.price,
              c.payment_method,
              c.notes,
              c.status,
              idx + 1,
            );
            customerId = info.lastInsertRowid;
            insertedCustomers += 1;
          }
          seenCustomerIds.add(Number(customerId));

          const paymentsList = Array.isArray(c.payments) && c.payments.length > 0
            ? c.payments
            : [
                { month: prevPeriod.month, payment: c.prev_payment },
                { month: targetMonth, payment: c.curr_payment },
              ];

          for (const p of paymentsList) {
            if (!p || !p.month || !p.payment) continue;
            const pYear =
              paymentsList.length <= 2 && targetMonth === 1 && p.month === 12
                ? year - 1
                : year;
            if (p.payment.value_raw || p.payment.amount !== null) {
              upsertCustomerPayment(customerId, pYear, p.month, p.payment);
              importedPayments += 1;
            } else if (mode === "replace") {
              upsertCustomerPayment(customerId, pYear, p.month, {
                value_raw: "",
                amount: null,
                status: "",
              });
            }
          }
        });

        if (mode === "sync") {
          const allIds = db.prepare("SELECT id FROM customers").all();
          const delCust = db.prepare("DELETE FROM customers WHERE id = ?");
          for (const row of allIds) {
            if (!seenCustomerIds.has(Number(row.id))) {
              delCust.run(row.id);
            }
          }
        }
      }

      if (importPpp && parsed.hasPppSecrets && parsed.pppSecrets.length > 0) {
        if (mode === "replace") {
          db.prepare("DELETE FROM ppp_secrets").run();
        }
        const findPpp = db.prepare(
          "SELECT id, secret_no FROM ppp_secrets WHERE LOWER(TRIM(username)) = LOWER(TRIM(?)) LIMIT 1",
        );
        const maxSecretRow = db.prepare("SELECT COALESCE(MAX(secret_no), 0) AS m FROM ppp_secrets").get();
        let nextSecretNo = Math.max(
          maxSecretRow ? maxSecretRow.m : 0,
          ...parsed.pppSecrets.map((x) => (x.secret_no !== null ? x.secret_no : 0)),
        );
        const insertPpp = db.prepare(
          `INSERT INTO ppp_secrets (secret_no, username, profile, ip_address, registered_date, comment, sort_order)
           VALUES (?, ?, ?, ?, ?, ?, ?)`,
        );
        const updatePpp = db.prepare(
          `UPDATE ppp_secrets SET
             secret_no = ?, username = ?, profile = ?, ip_address = ?, registered_date = ?, comment = ?, sort_order = ?,
             updated_at = CURRENT_TIMESTAMP
           WHERE id = ?`,
        );

        const seenPppIds = new Set();
        parsed.pppSecrets.forEach((s, idx) => {
          const existing =
            mode === "merge" || mode === "sync" ? findPpp.get(s.username) : null;
          const assignedSecretNo =
            s.secret_no !== null
              ? s.secret_no
              : existing && existing.secret_no !== null
                ? existing.secret_no
                : ++nextSecretNo;
          if (existing) {
            updatePpp.run(
              assignedSecretNo,
              s.username,
              s.profile,
              s.ip_address,
              s.registered_date,
              s.comment,
              idx + 1,
              existing.id,
            );
            seenPppIds.add(Number(existing.id));
          } else {
            const info = insertPpp.run(
              assignedSecretNo,
              s.username,
              s.profile,
              s.ip_address,
              s.registered_date,
              s.comment,
              idx + 1,
            );
            seenPppIds.add(Number(info.lastInsertRowid));
          }
          importedPpp += 1;
        });

        if (mode === "sync") {
          const allPpp = db.prepare("SELECT id FROM ppp_secrets").all();
          const delPpp = db.prepare("DELETE FROM ppp_secrets WHERE id = ?");
          for (const row of allPpp) {
            if (!seenPppIds.has(Number(row.id))) {
              delPpp.run(row.id);
            }
          }
        }
      }

      if (syncIncome && importCustomers && parsed.hasInputData) {
        const totals = fetchCustomersForPeriod(year, targetMonth).totals;
        db.prepare(
          `INSERT INTO monthly_records (year, month, income, isp_payment, operational_expense, notes, updated_at)
           VALUES (?, ?, ?, 0, 0, '', CURRENT_TIMESTAMP)
           ON CONFLICT(year, month) DO UPDATE SET
             income = excluded.income,
             updated_at = CURRENT_TIMESTAMP`,
        ).run(year, targetMonth, totals.sumCurr);
      }
    });

    tx();
    db.exec("VACUUM");
    db.pragma("wal_checkpoint(TRUNCATE)");
    res.json({
      ok: true,
      year,
      month: targetMonth,
      prevLabel: MONTHS_SHORT_ID[prevPeriod.month - 1],
      currLabel: MONTHS_SHORT_ID[targetMonth - 1],
      mode,
      insertedCustomers,
      updatedCustomers,
      importedPayments,
      importedPpp,
      syncIncome,
      warnings: parsed.warnings,
    });
  } catch (err) {
    console.error("XLSX import error:", err);
    res.status(500).json({ error: "Gagal mengimpor file XLSX: " + err.message });
  }
});

app.use(express.static(path.join(__dirname, "public")));
app.use("/asset", express.static(path.join(__dirname, "asset")));
app.get("*", (req, res) =>
  res.sendFile(path.join(__dirname, "public", "index.html")),
);

app.listen(PORT, "127.0.0.1", () =>
  console.log(`MGNET Finance berjalan di http://127.0.0.1:${PORT}`),
);
