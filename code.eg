const APP_NAME = "Ashraf Agriculture Management";

// موجودہ ڈیٹابیس کی Script Property برقرار رکھیں۔
// آپ کے پچھلے کوڈ کے مطابق key: AGRI_DATABASE_ID
const DATABASE_PROPERTY = "AGRI_DATABASE_ID";

const HEADERS = {
  Hari: ["Hari ID", "Hari Name"],
  HariAssignments: ["Assignment ID", "Hari Name", "Land Name", "Acres", "Crop Name"],
  Income: ["Income ID", "Date", "Hari Name", "Land Name", "Acres", "Crop Name", "Description", "Amount"],
  HariExpenses: ["Expense ID", "Date", "Hari Name", "Land Name", "Acres", "Crop Name", "Cultivation Details", "Cultivation Items", "Cultivation Grand Total", "Cultivation Discount", "Cultivation Net Total", "Seed", "Medicine", "Picking", "Cash", "Total"],
  HariZamindarExpenses: ["Expense ID", "Date", "Hari Name", "Land Name", "Acres", "Crop Name", "Fertilizers", "Fertilizer Items", "Spray", "Harvest", "Total"]
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle(APP_NAME)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDatabase() {
  const id = PropertiesService.getScriptProperties().getProperty(DATABASE_PROPERTY);
  if (!id) {
    throw new Error("ڈیٹابیس ID نہیں ملا۔ Script Properties میں AGRI_DATABASE_ID موجود ہونا چاہیے۔ نیا ڈیٹابیس نہ بنائیں۔");
  }
  return SpreadsheetApp.openById(id);
}

// موجودہ شیٹس اور ڈیٹا محفوظ رکھتے ہوئے صرف غائب کالم شامل کرتا ہے۔
function getSheet(name) {
  if (!HEADERS[name]) throw new Error("نامعلوم شیٹ: " + name);
  const ss = getDatabase();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);

  if (sh.getLastRow() === 0 || sh.getLastColumn() === 0) {
    sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
    return sh;
  }

  let current = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0]
    .map(v => String(v || "").trim());
  // خالی header row کی صورت میں پہلے کالموں کو مطلوبہ نام دیں۔
  if (!current.some(Boolean)) {
    sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
    return sh;
  }
  HEADERS[name].forEach(header => {
    if (current.indexOf(header) === -1) {
      const newCol = sh.getLastColumn() + 1;
      sh.getRange(1, newCol).setValue(header);
      current.push(header);
    }
  });
  return sh;
}

function setupDatabase() {
  // یہ فنکشن موجودہ database ہی استعمال کرتا ہے، نیا spreadsheet نہیں بناتا۔
  Object.keys(HEADERS).forEach(getSheet);
  return { message: "Database ready (existing database preserved)", url: getDatabase().getUrl() };
}

function makeId(prefix) {
  return prefix + "-" + Utilities.getUuid();
}

function headerMap(sh) {
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach((h, i) => { map[String(h).trim()] = i; });
  return map;
}

function rowsAsObjects(sh) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  return values.slice(1).filter(row => row.some(v => v !== "" && v !== null))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => {
        let value = row[i];
        if (value instanceof Date) value = Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
        obj[h] = value;
      });
      return obj;
    });
}

function appendObject(sheetName, obj) {
  const sh = getSheet(sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const row = headers.map(h => Object.prototype.hasOwnProperty.call(obj, h) ? obj[h] : "");
  sh.appendRow(row);
}

function cleanText(value) { return String(value == null ? "" : value).trim(); }
function cleanNumber(value, label) {
  const n = Number(value);
  if (!Number.isFinite(n) || n < 0) throw new Error(label + " درست درج کریں۔");
  return n;
}
function cleanDate(value) {
  const s = cleanText(value);
  if (!s) throw new Error("تاریخ درج کریں۔");
  return s;
}

function getInitialData() {
  const haris = rowsAsObjects(getSheet("Hari"));
  const assignments = rowsAsObjects(getSheet("HariAssignments"));
  const names = {};
  haris.forEach(r => { if (r["Hari Name"]) names[r["Hari Name"]] = true; });
  assignments.forEach(r => { if (r["Hari Name"]) names[r["Hari Name"]] = true; });
  return { haris: Object.keys(names).sort().map(name => ({"Hari Name": name})), assignments: assignments };
}

function saveHariAssignment(data) {
  if (!data) throw new Error("ہاری کی معلومات موصول نہیں ہوئیں۔");
  const hari = cleanText(data.hari);
  const land = cleanText(data.land);
  const crop = cleanText(data.crop);
  if (!hari || !land || !crop) throw new Error("ہاری، زمین اور فصل کا نام لازمی ہے۔");
  const acres = cleanNumber(data.acres, "ایکڑ");

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const existing = rowsAsObjects(getSheet("Hari"));
    if (!existing.some(r => cleanText(r["Hari Name"]).toLowerCase() === hari.toLowerCase())) {
      appendObject("Hari", {"Hari ID": makeId("HARI"), "Hari Name": hari});
    }
    appendObject("HariAssignments", {
      "Assignment ID": makeId("ASG"), "Hari Name": hari,
      "Land Name": land, "Acres": acres, "Crop Name": crop
    });
  } finally { lock.releaseLock(); }
  return "ہاری اور زمین کا ریکارڈ کامیابی سے محفوظ ہوگیا۔";
}

function saveIncome(data) {
  if (!data) throw new Error("آمدن کی معلومات موصول نہیں ہوئیں۔");
  const amount = cleanNumber(data.amount, "آمدن رقم");
  const obj = {
    "Income ID": makeId("INC"), "Date": cleanDate(data.date),
    "Hari Name": cleanText(data.hari), "Land Name": cleanText(data.land),
    "Acres": cleanNumber(data.acres, "ایکڑ"), "Crop Name": cleanText(data.crop),
    "Description": cleanText(data.description), "Amount": amount
  };
  if (!obj["Hari Name"] || !obj["Land Name"] || !obj["Crop Name"]) throw new Error("ہاری، زمین اور فصل منتخب کریں۔");
  appendObject("Income", obj);
  return "آمدن کامیابی سے محفوظ ہوگئی۔";
}

function saveExpense(type, data) {
  if (!data) throw new Error("خرچ کی معلومات موصول نہیں ہوئیں۔");
  const common = {
    "Date": cleanDate(data.date), "Hari Name": cleanText(data.hari),
    "Land Name": cleanText(data.land), "Acres": cleanNumber(data.acres, "ایکڑ"),
    "Crop Name": cleanText(data.crop)
  };
  if (!common["Hari Name"] || !common["Land Name"] || !common["Crop Name"]) throw new Error("ہاری، زمین اور فصل منتخب کریں۔");

  if (type === "hari") {
    const items = Array.isArray(data.cultivationItems) ? data.cultivationItems : [];
    const normalized = items.map(x => {
      const clock = cleanNumber(x.clock || 0, "Clock");
      const ratePerClock = cleanNumber(x.ratePerClock || 0, "Rate per Clock");
      return {
        description: cleanText(x.description), clock, ratePerClock,
        amount: clock * ratePerClock
      };
    }).filter(x => x.description || x.clock || x.ratePerClock);
    const grand = normalized.reduce((s, x) => s + x.amount, 0);
    const discount = cleanNumber(data.cultivationDiscount || 0, "Discount");
    if (discount > grand) throw new Error("Discount، Cultivation Grand Total سے زیادہ نہیں ہو سکتا۔");
    const seed = cleanNumber(data.seed || 0, "بیج");
    const medicine = cleanNumber(data.medicine || 0, "دوائی");
    const picking = cleanNumber(data.picking || 0, "چونڈائی");
    const cash = cleanNumber(data.cash || 0, "نقد");
    const net = grand - discount;
    appendObject("HariExpenses", Object.assign({
      "Expense ID": makeId("HEXP"),
      "Cultivation Details": normalized.map(x => x.description ? x.description + ": " + x.clock + " Clock × " + x.ratePerClock + " = " + x.amount : "").filter(Boolean).join("، "),
      "Cultivation Items": JSON.stringify(normalized),
      "Cultivation Grand Total": grand, "Cultivation Discount": discount,
      "Cultivation Net Total": net, "Seed": seed, "Medicine": medicine,
      "Picking": picking, "Cash": cash, "Total": net + seed + medicine + picking + cash
    }, common));
    return "ہاری خرچ کامیابی سے محفوظ ہوگیا۔";
  }

  if (type === "zamindar") {
    const items = Array.isArray(data.fertilizerItems) ? data.fertilizerItems : [];
    const normalized = items.map(x => {
      const quantity = cleanNumber(x.quantity || 0, "کھاد کی مقدار");
      const rate = cleanNumber(x.rate || 0, "کھاد کا ریٹ");
      const amount = quantity * rate;
      const kiraya = cleanNumber(x.kiraya || 0, "کھاد کا کرایہ");
      return { name: cleanText(x.name), quantity, rate, amount, kiraya, total: (amount + kiraya) * 1.20 };
    }).filter(x => x.name || x.quantity || x.rate || x.kiraya);
    const fertilizers = normalized.reduce((sum, x) => sum + x.total, 0);
    const spray = cleanNumber(data.spray || 0, "اسپرے");
    const harvest = cleanNumber(data.harvest || 0, "کٹائی");
    appendObject("HariZamindarExpenses", Object.assign({
      "Expense ID": makeId("ZEXP"), "Fertilizers": fertilizers,
      "Fertilizer Items": JSON.stringify(normalized),
      "Spray": spray, "Harvest": harvest, "Total": fertilizers + spray + harvest
    }, common));
    return "ہاری زمیندار خرچ کامیابی سے محفوظ ہوگیا۔";
  }
  throw new Error("خرچ کی قسم درست نہیں۔");
}

function getHistory() {
  return {
    assignments: rowsAsObjects(getSheet("HariAssignments")),
    income: rowsAsObjects(getSheet("Income")),
    hariExpenses: rowsAsObjects(getSheet("HariExpenses")),
    zamindarExpenses: rowsAsObjects(getSheet("HariZamindarExpenses"))
  };
}

function sumField(rows, field) {
  return rows.reduce((sum, r) => sum + (Number(r[field]) || 0), 0);
}

function getSummary() {
  const income = rowsAsObjects(getSheet("Income"));
  const hari = rowsAsObjects(getSheet("HariExpenses"));
  const zam = rowsAsObjects(getSheet("HariZamindarExpenses"));
  const totalIncome = sumField(income, "Amount");
  const zamExpense = sumField(zam, "Total");
  const profit = totalIncome - zamExpense;
  const hariShare = profit / 2;
  const hariExpense = sumField(hari, "Total");
  return {
    income: totalIncome, zamindarExpense: zamExpense, profit: profit,
    zamindarProfit: profit / 2, hariShare: hariShare,
    hariExpense: hariExpense, netHariProfit: hariShare - hariExpense
  };
}

function getCropSummary() {
  const income = rowsAsObjects(getSheet("Income"));
  const hari = rowsAsObjects(getSheet("HariExpenses"));
  const zam = rowsAsObjects(getSheet("HariZamindarExpenses"));
  const map = {};
  function bucket(name) {
    const key = cleanText(name) || "فصل نامعلوم";
    if (!map[key]) map[key] = {
      crop: key, income: 0, cultivationGrand: 0, cultivationDiscount: 0,
      cultivationNet: 0, seed: 0, medicine: 0, picking: 0, cash: 0,
      hariExpense: 0, zamindarExpense: 0, totalExpense: 0, profit: 0,
      zamindarShare: 0, hariShare: 0, netHariProfit: 0
    };
    return map[key];
  }
  income.forEach(r => { bucket(r["Crop Name"]).income += Number(r.Amount) || 0; });
  hari.forEach(r => {
    const b = bucket(r["Crop Name"]);
    b.cultivationGrand += Number(r["Cultivation Grand Total"]) || 0;
    b.cultivationDiscount += Number(r["Cultivation Discount"]) || 0;
    b.cultivationNet += Number(r["Cultivation Net Total"]) || 0;
    b.seed += Number(r.Seed) || 0; b.medicine += Number(r.Medicine) || 0;
    b.picking += Number(r.Picking) || 0; b.cash += Number(r.Cash) || 0;
    b.hariExpense += Number(r.Total) || 0;
  });
  zam.forEach(r => { bucket(r["Crop Name"]).zamindarExpense += Number(r.Total) || 0; });
  return Object.keys(map).sort().map(key => {
    const b = map[key];
    b.totalExpense = b.hariExpense + b.zamindarExpense;
    b.profit = b.income - b.zamindarExpense;
    b.zamindarShare = b.profit / 2;
    b.hariShare = b.profit / 2;
    b.netHariProfit = b.hariShare - b.hariExpense;
    return b;
  });
}

function getHariCropDetail(hariName, cropName) {
  const hari = cleanText(hariName), crop = cleanText(cropName);
  if (!hari || !crop) throw new Error("ہاری اور فصل منتخب کریں۔");
  const same = r => cleanText(r["Hari Name"]).toLowerCase() === hari.toLowerCase() && cleanText(r["Crop Name"]).toLowerCase() === crop.toLowerCase();
  const assignments = rowsAsObjects(getSheet("HariAssignments")).filter(same);
  const income = rowsAsObjects(getSheet("Income")).filter(same);
  const hariExpenses = rowsAsObjects(getSheet("HariExpenses")).filter(same);
  const zamindarExpenses = rowsAsObjects(getSheet("HariZamindarExpenses")).filter(same);
  const sum = (rows, field) => rows.reduce((n, r) => n + (Number(r[field]) || 0), 0);
  const totals = {
    income: sum(income, "Amount"),
    cultivationGrand: sum(hariExpenses, "Cultivation Grand Total"),
    cultivationDiscount: sum(hariExpenses, "Cultivation Discount"),
    cultivationNet: sum(hariExpenses, "Cultivation Net Total"),
    seed: sum(hariExpenses, "Seed"), medicine: sum(hariExpenses, "Medicine"),
    picking: sum(hariExpenses, "Picking"), cash: sum(hariExpenses, "Cash"),
    hariExpense: sum(hariExpenses, "Total"),
    zamindarExpense: sum(zamindarExpenses, "Total")
  };
  totals.totalExpense = totals.hariExpense + totals.zamindarExpense;
  totals.profit = totals.income - totals.zamindarExpense;
  totals.zamindarShare = totals.profit / 2;
  totals.hariShare = totals.profit / 2;
  totals.netHariProfit = totals.hariShare - totals.hariExpense;
  const byDate = (a, b) => String(a.Date || "").localeCompare(String(b.Date || ""));
  income.sort(byDate); hariExpenses.sort(byDate); zamindarExpenses.sort(byDate);
  return { hari: hari, crop: crop, assignments: assignments, income: income,
    hariExpenses: hariExpenses, zamindarExpenses: zamindarExpenses, totals: totals };
}

function updateRecord(sheetName, recordId, updates) {
  const idHeaders = {
    HariAssignments: "Assignment ID", Income: "Income ID",
    HariExpenses: "Expense ID", HariZamindarExpenses: "Expense ID"
  };
  const idHeader = idHeaders[sheetName];
  if (!idHeader || recordId === null || recordId === undefined || String(recordId).trim() === "" || !updates || typeof updates !== "object" || Array.isArray(updates)) {
    throw new Error("Edit کے لیے Sheet Name، Record ID یا تبدیلیوں کی معلومات خالی ہیں۔ فہرست Refresh کر کے دوبارہ کوشش کریں۔");
  }
  const sh = getSheet(sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const idCol = headers.indexOf(idHeader);
  if (idCol < 0) throw new Error("ID کالم نہیں ملا: " + idHeader);
  const rows = sh.getDataRange().getValues();
  let rowNumber = -1;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idCol]) === String(recordId)) { rowNumber = i + 1; break; }
  }
  if (rowNumber < 0) throw new Error("یہ ریکارڈ نہیں ملا۔ Records کو Refresh کریں۔");

  const allowedFields = {
    HariAssignments: ["Hari Name", "Land Name", "Acres", "Crop Name"],
    Income: ["Date", "Hari Name", "Land Name", "Acres", "Crop Name", "Description", "Amount"],
    HariExpenses: ["Date", "Hari Name", "Land Name", "Acres", "Crop Name", "Cultivation Details", "Cultivation Items", "Cultivation Grand Total", "Cultivation Discount", "Cultivation Net Total", "Seed", "Medicine", "Picking", "Cash", "Total"],
    HariZamindarExpenses: ["Date", "Hari Name", "Land Name", "Acres", "Crop Name", "Fertilizers", "Fertilizer Items", "Spray", "Harvest", "Total"]
  };
  const permitted = new Set(allowedFields[sheetName]);
  Object.keys(updates).forEach(key => {
    if (!permitted.has(key)) throw new Error("یہ فیلڈ تبدیل نہیں کی جا سکتی: " + key);
    const col = headers.indexOf(key);
    if (col < 0) throw new Error("کالم نہیں ملا: " + key);
    sh.getRange(rowNumber, col + 1).setValue(updates[key] === null ? "" : updates[key]);
  });
  return "ریکارڈ کامیابی سے تبدیل ہوگیا۔";
}

function deleteRecord(sheetName, recordId) {
  const idHeaders = {
    HariAssignments: "Assignment ID", Income: "Income ID",
    HariExpenses: "Expense ID", HariZamindarExpenses: "Expense ID"
  };
  const idHeader = idHeaders[sheetName];
  if (!idHeader || recordId === null || recordId === undefined || String(recordId).trim() === "") {
    throw new Error("Delete کے لیے Sheet Name یا Record ID خالی ہے۔ Records کو Refresh کریں۔");
  }
  const sh = getSheet(sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const idCol = headers.indexOf(idHeader);
  if (idCol < 0) throw new Error("ID کالم نہیں ملا: " + idHeader);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idCol]) === String(recordId)) {
      sh.deleteRow(i + 1);
      return "ریکارڈ حذف ہوگیا۔";
    }
  }
  throw new Error("یہ ریکارڈ نہیں ملا۔ Records کو Refresh کریں۔");
}
