const $ = (id) => document.getElementById(id);

const monthNames = [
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
const monthShort = [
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

const fmt = (n) =>
  new Intl.NumberFormat("id-ID", {
    style: "currency",
    currency: "IDR",
    maximumFractionDigits: 0,
  }).format(n || 0);

const fmtNum = (n) => new Intl.NumberFormat("id-ID").format(Number(n) || 0);

const esc = (v) =>
  String(v ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");

function getPrevPeriod(year, month) {
  return month === 1 ? { year: year - 1, month: 12 } : { year, month: month - 1 };
}

// App State
let activeView = "finance";
let currentYear = new Date().getFullYear();
let filterMonth = "all";
let records = [];
let selectedMonth = new Date().getMonth() + 1;

let custYear = new Date().getFullYear();
let custMonth = new Date().getMonth() + 1;
let custData = {
  year: custYear,
  month: custMonth,
  prevYear: custYear,
  prevMonth: custMonth - 1 || 12,
  prevLabel: monthShort[(custMonth - 2 + 12) % 12],
  currLabel: monthShort[custMonth - 1],
  customers: [],
  totals: {
    count: 0,
    activeCount: 0,
    offCount: 0,
    paidCount: 0,
    unpaidCount: 0,
    freeCount: 0,
    sumPrice: 0,
    sumPrev: 0,
    sumCurr: 0,
    balance: 0,
  },
};
let quickPayTargetPrice = 0;
let selectedXlsxFile = null;

// Toast helper
let toastTimer = null;
function showToast(msg, type = "success") {
  const el = $("toast");
  el.textContent = msg;
  el.className = `toast ${type}`;
  el.hidden = false;
  if (toastTimer) clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    el.hidden = true;
  }, 3600);
}

// Finance calculation
const calc = (r) => {
  const basis = Math.max(
    0,
    Number(r.income || 0) -
      Number(r.isp_payment || 0) -
      Number(r.operational_expense || 0),
  );
  const ijan = Math.round(basis * 0.3);
  const galih = Math.round(basis * 0.1);
  const net =
    Number(r.income || 0) -
    Number(r.isp_payment || 0) -
    Number(r.operational_expense || 0) -
    ijan -
    galih;
  return { basis, ijan, galih, net };
};

async function api(url, options = {}) {
  const isFormData = options.body instanceof FormData;
  const headers = isFormData
    ? { ...(options.headers || {}) }
    : { "Content-Type": "application/json", ...(options.headers || {}) };

  const res = await fetch(url, {
    credentials: "same-origin",
    ...options,
    headers,
  });
  if (res.status === 401) {
    showLogin();
    throw new Error("Sesi berakhir. Silakan login kembali.");
  }
  if (!res.ok) {
    const data = await res.json().catch(() => ({}));
    throw new Error(data.error || "Terjadi kesalahan.");
  }
  return res;
}

function showLogin() {
  $("app").hidden = true;
  $("loginScreen").hidden = false;
}
function showApp() {
  $("loginScreen").hidden = true;
  $("app").hidden = false;
}

function populateYearSelect(el, defaultVal) {
  const now = new Date().getFullYear();
  el.innerHTML = "";
  for (let y = now - 5; y <= now + 5; y++) {
    const o = document.createElement("option");
    o.value = y;
    o.textContent = y;
    el.append(o);
  }
  el.value = defaultVal;
}

function populateMonthSelect(el, defaultVal) {
  el.innerHTML = monthNames
    .map((m, i) => `<option value="${i + 1}">${m}</option>`)
    .join("");
  el.value = defaultVal;
}

function initSelects() {
  populateYearSelect($("yearSelect"), currentYear);
  $("monthFilter").innerHTML =
    `<option value="all">Semua Bulan (Tahunan)</option>` +
    monthNames.map((m, i) => `<option value="${i + 1}">${m}</option>`).join("");
  $("monthFilter").value = filterMonth;
  populateMonthSelect($("monthInput"), selectedMonth);

  populateYearSelect($("custYearSelect"), custYear);
  populateMonthSelect($("custMonthSelect"), custMonth);

  populateYearSelect($("xlsxExpYear"), custYear);
  $("xlsxExpMonth").innerHTML =
    `<option value="all">Semua Bulan (Full Setahun)</option>` +
    monthNames.map((m, i) => `<option value="${i + 1}">${m}</option>`).join("");
  $("xlsxExpMonth").value = String(custMonth);
}

function closeMobileMenu() {
  $("sidebar").classList.remove("open");
  $("sideBackdrop").hidden = true;
}

// ==================== VIEW SWITCHING ====================
async function switchView(view) {
  closeMobileMenu();
  activeView = view;
  document.querySelectorAll(".nav-item[data-view]").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.view === view);
  });
  $("viewFinance").hidden = view !== "finance";
  $("viewCustomers").hidden = view !== "customers";
  $("viewXlsx").hidden = view !== "xlsx";

  window.scrollTo({ top: 0, behavior: "instant" });

  if (view === "finance") {
    await loadYear();
  } else if (view === "customers") {
    await loadCustomers();
  } else if (view === "xlsx") {
    $("xlsxExpYear").value = custYear;
    $("xlsxExpMonth").value = custMonth;
  }
}

// ==================== FINANCE VIEW ====================
function totalsOf(data) {
  return data.reduce(
    (t, r) => {
      const c = calc(r);
      t.income += +r.income || 0;
      t.isp += +r.isp_payment || 0;
      t.ops += +r.operational_expense || 0;
      t.ijan += c.ijan;
      t.galih += c.galih;
      t.net += c.net;
      return t;
    },
    { income: 0, isp: 0, ops: 0, ijan: 0, galih: 0, net: 0 },
  );
}

function renderFinance() {
  const isAll = filterMonth === "all";
  const visible = isAll
    ? records
    : records.filter((r) => r.month === Number(filterMonth));
  const t = totalsOf(visible);
  const periodLabel = isAll
    ? `${currentYear}`
    : `${monthNames[Number(filterMonth) - 1]} ${currentYear}`;
  document.title = `Ringkasan Keuangan ${periodLabel} - MGNET Finance`;
  $("printYear").textContent = isAll
    ? `Tahun laporan: ${currentYear}`
    : `Periode laporan: ${periodLabel}`;
  $("sumIncome").textContent = fmt(t.income);
  $("sumIsp").textContent = fmt(t.isp);
  $("sumOps").textContent = fmt(t.ops);
  $("sumIjan").textContent = fmt(t.ijan);
  $("sumGalih").textContent = fmt(t.galih);
  $("sumNet").textContent = fmt(t.net);
  $("sumIncomeSub").textContent = isAll
    ? "Akumulasi pemasukan tahunan"
    : `Pemasukan bulan ${monthNames[Number(filterMonth) - 1]}`;
  $("sumIjanSub").textContent = isAll
    ? "Total fee Ijan tahunan"
    : `Fee Ijan bulan ${monthNames[Number(filterMonth) - 1]}`;
  $("sumGalihSub").textContent = isAll
    ? "Total fee Galih tahunan"
    : `Fee Galih bulan ${monthNames[Number(filterMonth) - 1]}`;
  $("monthRows").innerHTML = visible
    .map((r) => {
      const c = calc(r);
      return `<tr><td><button class="month-link" data-month="${r.month}">${monthNames[r.month - 1]}</button></td><td>${fmt(r.income)}</td><td>${fmt(r.isp_payment)}</td><td>${fmt(r.operational_expense)}</td><td>${fmt(c.ijan)}</td><td>${fmt(c.galih)}</td><td class="net ${c.net < 0 ? "negative" : ""}">${fmt(c.net)}</td><td><button class="edit-icon" data-month="${r.month}" title="Edit data">Edit</button></td></tr>`;
    })
    .join("");
  $("tableFoot").innerHTML = `<tr class="total-row"><td>TOTAL ${periodLabel.toUpperCase()}</td><td>${fmt(t.income)}</td><td>${fmt(t.isp)}</td><td>${fmt(t.ops)}</td><td>${fmt(t.ijan)}</td><td>${fmt(t.galih)}</td><td class="net ${t.net < 0 ? "negative" : ""}">${fmt(t.net)}</td><td></td></tr>`;
  document
    .querySelectorAll("[data-month]")
    .forEach((el) =>
      el.addEventListener("click", () => loadForm(Number(el.dataset.month))),
    );
}

function loadForm(month, shouldScroll = true) {
  selectedMonth = month;
  const r = records.find((x) => x.month === month) || {
    income: 0,
    isp_payment: 0,
    operational_expense: 0,
    notes: "",
  };
  $("monthInput").value = month;
  $("incomeInput").value = r.income || 0;
  $("ispInput").value = r.isp_payment || 0;
  $("opsInput").value = r.operational_expense || 0;
  $("notesInput").value = r.notes || "";
  $("saveIndicator").textContent = `● Mengedit ${monthNames[month - 1]}`;
  if (shouldScroll) $("editor").scrollIntoView({ behavior: "smooth", block: "start" });
  preview();
}

function preview() {
  const r = {
    income: Number($("incomeInput").value) || 0,
    isp_payment: Number($("ispInput").value) || 0,
    operational_expense: Number($("opsInput").value) || 0,
  };
  const c = calc(r);
  $("previewIjan").textContent = fmt(c.ijan);
  $("previewGalih").textContent = fmt(c.galih);
  $("previewNet").textContent = fmt(c.net);
}

async function loadYear() {
  const res = await api(`/api/records/${currentYear}`);
  const data = await res.json();
  records = data.records;
  renderFinance();
  loadForm(selectedMonth, false);
}

// ==================== CUSTOMERS VIEW ====================
async function loadCustomers() {
  const res = await api(`/api/customers?year=${custYear}&month=${custMonth}`);
  custData = await res.json();
  populatePackageFilter();
  renderCustomers();
}

function populatePackageFilter() {
  const sel = $("custFilterPkg");
  const prevVal = sel.value;
  const pkgs = Array.from(
    new Set(
      custData.customers
        .map((c) => String(c.package_name || "").trim())
        .filter(Boolean),
    ),
  ).sort((a, b) => a.localeCompare(b));
  sel.innerHTML =
    `<option value="all">Semua Paket</option>` +
    pkgs.map((p) => `<option value="${esc(p)}">${esc(p)}</option>`).join("");
  if (pkgs.includes(prevVal) || prevVal === "all") sel.value = prevVal;
}

function isCustomerOff(c) {
  return (
    c.status === "OFF" ||
    String(c.curr_value_raw || "").trim().toUpperCase().startsWith("OFF")
  );
}

function formatPayCell(rawVal, amountVal) {
  if (amountVal !== null && amountVal !== undefined && rawVal !== "") {
    return `<span class="pay-num">${fmtNum(amountVal)}</span>`;
  }
  const s = String(rawVal || "").trim();
  if (!s) return `<span class="pay-empty">—</span>`;
  if (s.toUpperCase().startsWith("OFF")) {
    return `<span class="pay-badge-off">${esc(s)}</span>`;
  }
  return `<span class="pay-text">${esc(s)}</span>`;
}

function getFilteredCustomers() {
  const q = $("custSearch").value.trim().toLowerCase();
  const pkg = $("custFilterPkg").value;
  const status = $("custFilterStatus").value;
  const method = $("custFilterMethod").value;

  return custData.customers.filter((c) => {
    if (q) {
      const hay = `${c.customer_no ?? ""} ${c.name} ${c.address} ${c.phone} ${c.package_name} ${c.notes}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    if (pkg !== "all" && String(c.package_name || "").trim() !== pkg) {
      return false;
    }
    const isOff = isCustomerOff(c);
    const isFree = String(c.package_name || "").trim().toUpperCase() === "FREE";
    const isPaid =
      c.curr_amount !== null && c.curr_amount !== undefined && Number(c.curr_amount) > 0;
    if (status === "ACTIVE" && isOff) return false;
    if (status === "OFF" && !isOff) return false;
    if (status === "FREE" && !isFree) return false;
    if (status === "PAID" && !isPaid) return false;
    if (status === "UNPAID" && (isPaid || isOff || isFree)) return false;

    const m = String(c.payment_method || "").trim();
    if (method === "EMPTY" && m !== "") return false;
    if (method !== "all" && method !== "EMPTY" && m.toLowerCase() !== method.toLowerCase()) {
      return false;
    }
    return true;
  });
}

function renderCustomers() {
  const t = custData.totals;
  const prevLbl = custData.prevLabel || monthShort[(custMonth - 2 + 12) % 12];
  const currLbl = custData.currLabel || monthShort[custMonth - 1];

  $("custStatTotal").textContent = fmtNum(t.count);
  $("custStatTotalSub").textContent = `${t.activeCount} aktif · ${t.offCount} OFF · ${t.freeCount} FREE`;
  $("custStatPrice").textContent = fmt(t.sumPrice);
  $("custStatCurrTitle").textContent = `Sudah Masuk (${currLbl} ${custYear})`;
  $("custStatCurr").textContent = fmt(t.sumCurr);
  $("custStatCurrSub").textContent = `${t.paidCount} sudah bayar · ${t.unpaidCount} belum`;
  $("custStatBalance").textContent = fmt(t.balance);
  $("custStatBalanceSub").textContent = `Sisa tagihan ${currLbl}`;

  $("colCurrHeader").textContent = currLbl;

  const filtered = getFilteredCustomers();
  const fPrice = filtered.reduce((s, c) => s + Number(c.price || 0), 0);
  const fCurr = filtered.reduce(
    (s, c) => s + (c.curr_amount !== null && c.curr_amount !== undefined ? Number(c.curr_amount) : 0),
    0,
  );
  $("stripSumPrice").textContent = fmtNum(fPrice);
  $("stripSumCurr").textContent = fmtNum(fCurr);
  $("stripBalance").textContent = fmtNum(fPrice - fCurr);

  const tbody = $("customerRows");
  if (filtered.length === 0) {
    tbody.innerHTML = `<tr><td colspan="10" class="empty-row">${
      custData.customers.length === 0
        ? "Belum ada data customer. Klik \"+ Tambah Customer\" atau impor dari file XLSX di menu Export / Import XLSX."
        : "Tidak ada data customer yang cocok dengan filter."
    }</td></tr>`;
    return;
  }

  tbody.innerHTML = filtered
    .map((c, idx) => {
      const off = isCustomerOff(c);
      const isFree = String(c.package_name || "").trim().toUpperCase() === "FREE";
      const noteDot = c.notes
        ? ` <span class="note-dot" title="${esc(c.notes)}">i</span>`
        : "";
      const pkgBadge = isFree
        ? `<span class="pkg-badge free">FREE</span>`
        : `<span class="pkg-badge">${esc(c.package_name || "—")}</span>`;
      const methodBadge = c.payment_method
        ? `<span class="method-badge ${esc(c.payment_method.toLowerCase())}">${esc(c.payment_method)}</span>`
        : `<span class="pay-empty">—</span>`;

      return `<tr class="${off ? "row-off" : ""}">
        <td class="col-center sticky-col-1">${c.customer_no ?? idx + 1}</td>
        <td class="col-left sticky-col-2 name-cell">${esc(c.name)}${noteDot}</td>
        <td class="col-left">${esc(c.address)}</td>
        <td class="col-left mono-cell">${esc(c.phone)}</td>
        <td class="col-left">${esc(c.activation_date)}</td>
        <td class="col-left">${pkgBadge}</td>
        <td class="col-right num-cell">${fmtNum(c.price)}</td>
        <td class="col-right pay-cell" data-pay-id="${c.id}" data-pay-kind="curr" title="Klik buat ubah pembayaran ${esc(currLbl)}">${formatPayCell(c.curr_value_raw, c.curr_amount)}</td>
        <td class="col-left">${methodBadge}</td>
        <td class="col-center no-print action-cell">
          <button type="button" class="edit-icon" data-edit-cust="${c.id}">Edit</button>
          <button type="button" class="del-icon" data-del-cust="${c.id}" title="Hapus">✕</button>
        </td>
      </tr>`;
    })
    .join("");

  tbody.querySelectorAll("[data-edit-cust]").forEach((btn) =>
    btn.addEventListener("click", () => {
      const c = custData.customers.find((x) => x.id === Number(btn.dataset.editCust));
      if (c) openCustomerModal(c);
    }),
  );
  tbody.querySelectorAll("[data-del-cust]").forEach((btn) =>
    btn.addEventListener("click", async () => {
      const c = custData.customers.find((x) => x.id === Number(btn.dataset.delCust));
      if (!c || !confirm(`Hapus customer "${c.name}"?`)) return;
      try {
        await api(`/api/customers/${c.id}`, { method: "DELETE" });
        showToast(`Customer "${c.name}" dihapus.`);
        await loadCustomers();
      } catch (err) {
        showToast(err.message, "error");
      }
    }),
  );
  tbody.querySelectorAll("[data-pay-id]").forEach((td) =>
    td.addEventListener("click", () => {
      const c = custData.customers.find((x) => x.id === Number(td.dataset.payId));
      if (c) openQuickPayModal(c, td.dataset.payKind);
    }),
  );

  $("customerTableNote").textContent =
    `${filtered.length} dari ${t.count} customer. Klik angka di kolom ${currLbl} buat ubah pembayaran. Baris oranye = OFF.`;
}

function openCustomerModal(cust = null) {
  const currLbl = custData.currLabel || monthShort[custMonth - 1];
  $("custCurrLabel").textContent = `Pembayaran ${currLbl} ${custData.year}`;

  $("customerModalTitle").textContent = cust ? "Edit Customer" : "Tambah Customer";
  $("custIdInput").value = cust ? cust.id : "";
  $("custNoInput").value = cust && cust.customer_no !== null ? cust.customer_no : "";
  $("custNameInput").value = cust ? cust.name : "";
  $("custStatusInput").value = cust && isCustomerOff(cust) ? "OFF" : "ACTIVE";
  $("custAddressInput").value = cust ? cust.address : "";
  $("custPhoneInput").value = cust ? cust.phone : "";
  $("custActivationInput").value = cust ? cust.activation_date : "";
  $("custPackageInput").value = cust ? cust.package_name : "10mbps";
  $("custPriceInput").value = cust ? cust.price : 125000;
  $("custMethodInput").value = cust ? cust.payment_method : "";
  $("custCurrPayInput").value = cust ? cust.curr_value_raw : "";
  $("custNotesInput").value = cust ? cust.notes : "";

  $("customerModal").hidden = false;
  $("custNameInput").focus();
}

function openQuickPayModal(cust, kind) {
  const isCurr = kind === "curr";
  const targetYear = isCurr ? custYear : custData.prevYear;
  const targetMonth = isCurr ? custMonth : custData.prevMonth;
  const label = isCurr ? custData.currLabel : custData.prevLabel;

  quickPayTargetPrice = Number(cust.price || 0);
  $("quickPayTitle").textContent = cust.name;
  $("qpCustomerId").value = cust.id;
  $("qpYear").value = targetYear;
  $("qpMonth").value = targetMonth;
  $("qpIsCurrent").value = isCurr ? "1" : "0";
  $("qpPeriodLabel").textContent = `Nominal / Status (${label} ${targetYear})`;
  $("qpValueInput").value = isCurr ? cust.curr_value_raw : cust.prev_value_raw;
  $("qpMethodInput").value = cust.payment_method || "";

  $("quickPayModal").hidden = false;
  $("qpValueInput").focus();
  $("qpValueInput").select();
}

function closeModal(id) {
  $(id).hidden = true;
}

// ==================== XLSX EXPORT / IMPORT ====================
async function downloadXlsxExport(year, month, scope = "customers") {
  try {
    showToast("Menyiapkan file XLSX...");
    const url = `/api/export-xlsx?year=${year}&month=${month}&scope=${encodeURIComponent(scope)}`;
    const res = await api(url);
    const blob = await res.blob();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    const prefixMap = {
      all: "MGNET_Data",
      customers: "MGNET_Customer",
      finance: "MGNET_Keuangan",
    };
    const prefix = prefixMap[scope] || "MGNET_Data";
    a.download =
      month === "all"
        ? `${prefix}_Full_${year}.xlsx`
        : `${prefix}_${monthNames[Number(month) - 1]}_${year}.xlsx`;
    a.click();
    URL.revokeObjectURL(a.href);
    showToast("File XLSX berhasil diunduh.");
  } catch (err) {
    showToast(err.message, "error");
  }
}

async function downloadXlsxTemplate() {
  try {
    const year = Number($("xlsxExpYear").value) || custYear;
    const month = Number($("xlsxExpMonth").value) || custMonth;
    const res = await api(`/api/export-xlsx/template?year=${year}&month=${month}`);
    const blob = await res.blob();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `MGNET_Template_Customer_${monthShort[month - 1]}_${year}.xlsx`;
    a.click();
    URL.revokeObjectURL(a.href);
    showToast("Template XLSX berhasil diunduh.");
  } catch (err) {
    showToast(err.message, "error");
  }
}

function setXlsxFile(file) {
  if (!file) return;
  if (!file.name.toLowerCase().endsWith(".xlsx")) {
    showToast("Hanya file berekstensi .xlsx yang didukung.", "error");
    return;
  }
  selectedXlsxFile = file;
  $("dropzoneTitle").textContent = file.name;
  $("dropzoneSub").textContent = `${(file.size / 1024).toFixed(1)} KB — siap diimport`;
  $("xlsxDropzone").classList.add("has-file");
  $("confirmImportBtn").disabled = false;
  $("resetXlsxBtn").hidden = false;
  $("xlsxStatus").hidden = true;
}

function resetXlsxImport() {
  selectedXlsxFile = null;
  $("xlsxFileInput").value = "";
  $("dropzoneTitle").textContent = "Pilih atau tarik file .xlsx ke sini";
  $("dropzoneSub").textContent = "Maks. 10 MB";
  $("xlsxDropzone").classList.remove("has-file");
  $("confirmImportBtn").disabled = true;
  $("resetXlsxBtn").hidden = true;
  $("xlsxStatus").hidden = true;
}

// ==================== EVENT LISTENERS ====================
// Login & logout
$("loginForm").addEventListener("submit", async (e) => {
  e.preventDefault();
  $("loginError").textContent = "";
  try {
    await api("/api/login", {
      method: "POST",
      body: JSON.stringify({
        username: $("username").value,
        password: $("password").value,
      }),
    });
    $("password").value = "";
    showApp();
    await loadYear();
  } catch (err) {
    $("loginError").textContent = err.message;
  }
});

$("logoutBtn").addEventListener("click", async () => {
  await api("/api/logout", { method: "POST" });
  showLogin();
});
$("mobileLogoutBtn").addEventListener("click", async () => {
  await api("/api/logout", { method: "POST" });
  showLogin();
});
$("menuToggleBtn").addEventListener("click", () => {
  const isOpen = $("sidebar").classList.toggle("open");
  $("sideBackdrop").hidden = !isOpen;
});
$("sideBackdrop").addEventListener("click", closeMobileMenu);

// Sidebar navigation
document.querySelectorAll(".nav-item[data-view]").forEach((btn) =>
  btn.addEventListener("click", () => switchView(btn.dataset.view)),
);

// Modal close buttons & backdrop click
document.querySelectorAll("[data-close-modal]").forEach((btn) =>
  btn.addEventListener("click", () => closeModal(btn.dataset.closeModal)),
);
document.querySelectorAll(".modal-backdrop").forEach((bd) =>
  bd.addEventListener("click", (e) => {
    if (e.target === bd) bd.hidden = true;
  }),
);
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    closeMobileMenu();
    ["customerModal", "quickPayModal"].forEach((id) => {
      if (!$(id).hidden) closeModal(id);
    });
  }
});

// Finance events
$("yearSelect").addEventListener("change", async () => {
  currentYear = Number($("yearSelect").value);
  await loadYear();
  window.scrollTo({ top: 0, behavior: "smooth" });
});
$("monthFilter").addEventListener("change", () => {
  filterMonth = $("monthFilter").value;
  renderFinance();
});
$("monthInput").addEventListener("change", () =>
  loadForm(Number($("monthInput").value)),
);
["incomeInput", "ispInput", "opsInput"].forEach((id) =>
  $(id).addEventListener("input", preview),
);
$("clearForm").addEventListener("click", () => {
  loadForm(selectedMonth);
  $("incomeInput").value = 0;
  $("ispInput").value = 0;
  $("opsInput").value = 0;
  $("notesInput").value = "";
  preview();
});
$("recordForm").addEventListener("submit", async (e) => {
  e.preventDefault();
  const month = Number($("monthInput").value);
  const payload = {
    income: Number($("incomeInput").value),
    isp_payment: Number($("ispInput").value),
    operational_expense: Number($("opsInput").value),
    notes: $("notesInput").value,
  };
  if (
    Object.values(payload)
      .slice(0, 3)
      .some((v) => !Number.isSafeInteger(v) || v < 0)
  ) {
    alert("Nominal harus berupa angka bulat non-negatif.");
    return;
  }
  try {
    $("saveIndicator").textContent = "● Menyimpan...";
    await api(`/api/records/${currentYear}/${month}`, {
      method: "PUT",
      body: JSON.stringify(payload),
    });
    selectedMonth = month;
    await loadYear();
    $("saveIndicator").textContent = "● Data berhasil disimpan";
    showToast(`Data ${monthNames[month - 1]} ${currentYear} tersimpan.`);
  } catch (err) {
    $("saveIndicator").textContent = "● Gagal menyimpan";
    showToast(err.message, "error");
  }
});
$("exportBtn").addEventListener("click", async () => {
  try {
    const res = await api(`/api/export/${currentYear}`);
    const blob = await res.blob();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `MGNET_Keuangan_${currentYear}.csv`;
    a.click();
    URL.revokeObjectURL(a.href);
  } catch (err) {
    showToast(err.message, "error");
  }
});
$("financeExportXlsxBtn").addEventListener("click", () =>
  downloadXlsxExport(currentYear, selectedMonth, "finance"),
);
$("exportPdfBtn").addEventListener("click", () => window.print());

// Customer events
$("custYearSelect").addEventListener("change", async () => {
  custYear = Number($("custYearSelect").value);
  await loadCustomers();
});
$("custMonthSelect").addEventListener("change", async () => {
  custMonth = Number($("custMonthSelect").value);
  await loadCustomers();
});
$("custExportXlsxBtn").addEventListener("click", () =>
  downloadXlsxExport(custYear, custMonth, "customers"),
);
$("custGoImportBtn").addEventListener("click", () => switchView("xlsx"));
$("addCustomerBtn").addEventListener("click", () => openCustomerModal(null));
["custSearch", "custFilterPkg", "custFilterStatus", "custFilterMethod"].forEach(
  (id) => $(id).addEventListener("input", renderCustomers),
);
["custFilterPkg", "custFilterStatus", "custFilterMethod"].forEach((id) =>
  $(id).addEventListener("change", renderCustomers),
);

$("syncIncomeBtn").addEventListener("click", async () => {
  const mLabel = monthNames[custMonth - 1];
  const amount = custData.totals.sumCurr;
  if (
    !confirm(
      `Salin total pembayaran ${mLabel} ${custYear} (${fmt(amount)}) ke kolom Pemasukan di Ringkasan Keuangan?`,
    )
  ) {
    return;
  }
  try {
    await api("/api/customers/sync-income", {
      method: "POST",
      body: JSON.stringify({ year: custYear, month: custMonth }),
    });
    showToast(`Pemasukan ${mLabel} ${custYear} diperbarui menjadi ${fmt(amount)}.`);
  } catch (err) {
    showToast(err.message, "error");
  }
});

$("customerForm").addEventListener("submit", async (e) => {
  e.preventDefault();
  const id = $("custIdInput").value;
  const payload = {
    customer_no: $("custNoInput").value === "" ? null : Number($("custNoInput").value),
    name: $("custNameInput").value.trim(),
    status: $("custStatusInput").value,
    address: $("custAddressInput").value.trim(),
    phone: $("custPhoneInput").value.trim(),
    activation_date: $("custActivationInput").value.trim(),
    package_name: $("custPackageInput").value.trim(),
    price: Number($("custPriceInput").value || 0),
    payment_method: $("custMethodInput").value.trim(),
    curr_payment: $("custCurrPayInput").value.trim(),
    notes: $("custNotesInput").value.trim(),
    year: custYear,
    month: custMonth,
  };
  try {
    if (id) {
      await api(`/api/customers/${id}`, {
        method: "PUT",
        body: JSON.stringify(payload),
      });
      showToast(`Customer "${payload.name}" diperbarui.`);
    } else {
      await api("/api/customers", {
        method: "POST",
        body: JSON.stringify(payload),
      });
      showToast(`Customer "${payload.name}" ditambahkan.`);
    }
    closeModal("customerModal");
    await loadCustomers();
  } catch (err) {
    showToast(err.message, "error");
  }
});

// Quick payment modal events
$("qpFillPrice").addEventListener("click", () => {
  $("qpValueInput").value = quickPayTargetPrice > 0 ? String(quickPayTargetPrice) : "0";
});
document.querySelectorAll("[data-qp-set]").forEach((btn) =>
  btn.addEventListener("click", () => {
    $("qpValueInput").value = btn.dataset.qpSet;
  }),
);
$("quickPayForm").addEventListener("submit", async (e) => {
  e.preventDefault();
  const id = Number($("qpCustomerId").value);
  const year = Number($("qpYear").value);
  const month = Number($("qpMonth").value);
  const isCurr = $("qpIsCurrent").value === "1";
  try {
    await api(`/api/customers/${id}/payment`, {
      method: "PATCH",
      body: JSON.stringify({
        year,
        month,
        value: $("qpValueInput").value.trim(),
        payment_method: $("qpMethodInput").value.trim(),
        update_status: isCurr,
      }),
    });
    closeModal("quickPayModal");
    showToast("Pembayaran diperbarui.");
    await loadCustomers();
  } catch (err) {
    showToast(err.message, "error");
  }
});

// XLSX View events
$("runExportXlsxBtn").addEventListener("click", () => {
  const mVal = $("xlsxExpMonth").value;
  downloadXlsxExport(
    Number($("xlsxExpYear").value) || custYear,
    mVal === "all" ? "all" : Number(mVal) || custMonth,
    $("xlsxExpScope").value,
  );
});
$("downloadTemplateBtn").addEventListener("click", downloadXlsxTemplate);

$("xlsxFileInput").addEventListener("change", (e) => {
  if (e.target.files && e.target.files[0]) setXlsxFile(e.target.files[0]);
});
const dropzone = $("xlsxDropzone");
["dragenter", "dragover"].forEach((ev) =>
  dropzone.addEventListener(ev, (e) => {
    e.preventDefault();
    dropzone.classList.add("drag-over");
  }),
);
["dragleave", "drop"].forEach((ev) =>
  dropzone.addEventListener(ev, (e) => {
    e.preventDefault();
    dropzone.classList.remove("drag-over");
  }),
);
dropzone.addEventListener("drop", (e) => {
  const f = e.dataTransfer?.files?.[0];
  if (f) setXlsxFile(f);
});

$("resetXlsxBtn").addEventListener("click", resetXlsxImport);

$("confirmImportBtn").addEventListener("click", async () => {
  if (!selectedXlsxFile) return;

  const fd = new FormData();
  fd.append("file", selectedXlsxFile);
  fd.append("year", String(custYear));
  fd.append("month", String(custMonth));
  fd.append("mode", "sync");
  fd.append("useDetectedMonth", "true");
  fd.append("importCustomers", "true");
  fd.append("importPpp", "false");
  fd.append("syncIncome", "false");

  try {
    $("confirmImportBtn").disabled = true;
    $("confirmImportBtn").textContent = "Mengimpor...";
    const res = await api("/api/import-xlsx", { method: "POST", body: fd });
    const result = await res.json();

    custYear = result.year;
    custMonth = result.month;
    $("custYearSelect").value = custYear;
    $("custMonthSelect").value = custMonth;

    $("xlsxStatus").hidden = false;
    $("xlsxStatus").className = "status-banner success";
    $("xlsxStatus").innerHTML = `
      <div><strong>✓ Import selesai!</strong>
        ${result.insertedCustomers} baru, ${result.updatedCustomers} diperbarui.
      </div>
      <button type="button" class="btn btn-outline btn-sm" id="goToCustAfterImport">Lihat Data Customer →</button>
    `;
    $("goToCustAfterImport").addEventListener("click", () => switchView("customers"));
    showToast("Import XLSX berhasil!");
  } catch (err) {
    $("xlsxStatus").hidden = false;
    $("xlsxStatus").className = "status-banner error";
    $("xlsxStatus").textContent = err.message;
    showToast(err.message, "error");
  } finally {
    $("confirmImportBtn").disabled = false;
    $("confirmImportBtn").textContent = "↓ Import XLSX";
  }
});

// Boot
(async () => {
  initSelects();
  try {
    const res = await fetch("/api/session");
    const s = await res.json();
    if (s.authenticated) {
      showApp();
      await loadYear();
    } else {
      showLogin();
    }
  } catch {
    showLogin();
  }
})();
