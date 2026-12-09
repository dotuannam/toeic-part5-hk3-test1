(() => {
  const STORAGE_KEY_RESULTS = "toeic_part5_hk3_test1_results_v1";
  const STORAGE_KEY_SYNC_URL = "toeic_part5_hk3_test1_apps_script_url";
  const TOTAL = window.APP_CONFIG.TOTAL_QUESTIONS;
  const Q_START = window.APP_CONFIG.QUESTION_START || 101;
  const Q_END = window.APP_CONFIG.QUESTION_END || 130;
  const SHEET_NAME = window.APP_CONFIG.SHEET_NAME || "650_Mini test Part 5_HK3 Test 1_30Qs";

  const MULTI_TAB_GAS_CODE = `// Google Apps Script Web App v4.1 — Dùng chung cho toàn bộ 4 trang Mini Test TOEIC
// Triển khai: Deploy -> Manage deployments -> Edit (biểu tượng cây bút) -> Version: New version -> Deploy

const DEFAULT_SHEET_NAME = "650_Mini test Part 7 Đơn_ 29Qs";
const CONFIG_SHEET_NAME = "_AppConfig";
const PASSCODE_SALT = "toeic-admin-v4:";
const DEFAULT_PASSCODE_SHA256 = "b82fa24a24dd2ee388a17b259f398bffb9e5c3ce62923c0512e0df2d077d4bc7";

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}

function sha256Hex(input) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input, Utilities.Charset.UTF_8);
  let hex = "";
  for (let i = 0; i < digest.length; i++) hex += ("0" + (digest[i] & 0xff).toString(16)).slice(-2);
  return hex;
}

function isValidAdminPasscode(candidate) {
  const val = String(candidate || "").trim();
  if (!val) return false;
  const customProp = PropertiesService.getScriptProperties().getProperty("ADMIN_PASSCODE");
  if (customProp) return val === String(customProp).trim();
  return sha256Hex(PASSCODE_SALT + val) === DEFAULT_PASSCODE_SHA256;
}

function getOrCreateSheet(sheetName, hasTestCol) {
  const targetName = String(sheetName || DEFAULT_SHEET_NAME).trim() || DEFAULT_SHEET_NAME;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(targetName);
  if (!sheet) sheet = ss.insertSheet(targetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(hasTestCol
      ? ["ID", "Timestamp", "Name", "Score", "Total", "Percentage", "Test"]
      : ["ID", "Timestamp", "Name", "Score", "Total", "Percentage"]);
  }
  return sheet;
}

function getConfigSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_SHEET_NAME);
    sheet.appendRow(["Key", "Value", "UpdatedAt"]);
  }
  return sheet;
}

function readConfigValue(key) {
  const rows = getConfigSheet().getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(key)) {
      try { return JSON.parse(rows[i][1]); } catch (err) { return rows[i][1]; }
    }
  }
  return null;
}

function writeConfigValue(key, value) {
  const sheet = getConfigSheet();
  const rows = sheet.getDataRange().getValues();
  const serialized = JSON.stringify(value);
  const now = new Date().toISOString();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(key)) {
      sheet.getRange(i + 1, 2, 1, 2).setValues([[serialized, now]]);
      return;
    }
  }
  sheet.appendRow([String(key), serialized, now]);
}

function sheetHasTestColumn(sheet) {
  if (sheet.getLastRow() === 0) return false;
  const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
  return headers.map(function (h) { return String(h).trim().toLowerCase(); }).indexOf("test") !== -1;
}

function normalizeTimestamp(ts) {
  return (ts instanceof Date) ? ts.toISOString() : String(ts || "");
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "";
  if (action === "getConfig") {
    const key = (e && e.parameter && e.parameter.key) ? String(e.parameter.key) : "";
    return jsonResponse({ status: "ok", multiTab: true, configSupported: true, key: key, value: readConfigValue(key) });
  }
  const providedPass = (e && e.parameter && e.parameter.passcode) ? e.parameter.passcode : "";
  if (!isValidAdminPasscode(providedPass)) {
    return jsonResponse({ status: "unauthorized", message: "Invalid passcode" });
  }
  const requestedSheet = (e && e.parameter && e.parameter.sheet) ? String(e.parameter.sheet).trim() : DEFAULT_SHEET_NAME;
  if (requestedSheet === CONFIG_SHEET_NAME) return jsonResponse({ status: "error", message: "Reserved sheet name" });
  const sheet = getOrCreateSheet(requestedSheet, false);
  const hasTest = sheetHasTestColumn(sheet);
  const rows = sheet.getDataRange().getValues();
  const results = [];
  for (let i = 1; i < rows.length; i++) {
    const [id, timestamp, name, score, total, percentage, testCol] = rows[i];
    if (!name) continue;
    const item = { id: String(id), timestamp: normalizeTimestamp(timestamp), name: String(name), score: Number(score), total: Number(total), percentage: Number(percentage), sheet: sheet.getName(), source: "Cloud" };
    if (hasTest && testCol) item.testTitle = String(testCol);
    results.push(item);
  }
  return jsonResponse({ status: "ok", multiTab: true, configSupported: true, sheet: sheet.getName(), results: results.reverse() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.action === "setConfig") {
      if (!isValidAdminPasscode(data.passcode)) return jsonResponse({ status: "unauthorized", message: "Invalid passcode" });
      writeConfigValue(data.key, data.value);
      return jsonResponse({ status: "ok", multiTab: true, configSupported: true, key: data.key, value: data.value });
    }
    const targetSheet = String(data.sheet || (e && e.parameter && e.parameter.sheet) || DEFAULT_SHEET_NAME).trim() || DEFAULT_SHEET_NAME;
    if (targetSheet === CONFIG_SHEET_NAME) return jsonResponse({ status: "error", message: "Reserved sheet name" });
    const sheet = getOrCreateSheet(targetSheet, Boolean(data.testTitle));
    const rowBase = [data.id || Utilities.getUuid(), data.timestamp || new Date().toISOString(), data.name || "Unknown", Number(data.score || 0), Number(data.total || 0), Number(data.percentage || 0)];
    if (sheetHasTestColumn(sheet)) rowBase.push(data.testTitle || "Test 1");
    sheet.appendRow(rowBase);
    return jsonResponse({ status: "ok", multiTab: true, configSupported: true, sheet: sheet.getName() });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.message });
  } finally {
    lock.releaseLock();
  }
}`;

  let studentName = "";
  let selectedAnswers = {};
  let isSubmitted = false;
  let adminUnlocked = false;
  // Held strictly in private closure memory after server verification; never stored in frontend config or Web Storage
  let adminPasscode = "";
  let cachedResults = [];

  // DOM elements
  const nameModal = document.getElementById("nameModal");
  const nameForm = document.getElementById("nameForm");
  const studentNameInput = document.getElementById("studentNameInput");
  const nameError = document.getElementById("nameError");
  const modalAdminBtn = document.getElementById("modalAdminBtn");
  const studentBadge = document.getElementById("studentBadge");
  const studentNameDisplay = document.getElementById("studentNameDisplay");

  const tabTestBtn = document.getElementById("tabTestBtn");
  const tabAdminBtn = document.getElementById("tabAdminBtn");
  const testTab = document.getElementById("testTab");
  const adminTab = document.getElementById("adminTab");

  const directionsCard = document.getElementById("directionsCard");
  const questionsContainer = document.getElementById("questionsContainer");
  const questionNavPills = document.getElementById("questionNavPills");
  const answeredCountEl = document.getElementById("answeredCount");
  const answeredCountBottomEl = document.getElementById("answeredCountBottom");
  const progressFill = document.getElementById("progressFill");
  const cloudStatusBadge = document.getElementById("cloudStatusBadge");

  const submitTestBtn = document.getElementById("submitTestBtn");
  const submitBar = document.getElementById("submitBar");
  const resultBanner = document.getElementById("resultBanner");
  const finalScoreEl = document.getElementById("finalScore");
  const finalTotalEl = document.getElementById("finalTotal");
  const finalPercentEl = document.getElementById("finalPercent");
  const resultStudentNameEl = document.getElementById("resultStudentName");
  const saveStatusTextEl = document.getElementById("saveStatusText");
  const retakeBtn = document.getElementById("retakeBtn");

  // Admin DOM
  const adminLockCard = document.getElementById("adminLockCard");
  const adminDashboard = document.getElementById("adminDashboard");
  const adminPasscodeForm = document.getElementById("adminPasscodeForm");
  const adminPasscodeInput = document.getElementById("adminPasscodeInput");
  const passcodeError = document.getElementById("passcodeError");
  const lockAdminBtn = document.getElementById("lockAdminBtn");
  const refreshResultsBtn = document.getElementById("refreshResultsBtn");
  const exportCsvBtn = document.getElementById("exportCsvBtn");
  const clearLocalBtn = document.getElementById("clearLocalBtn");
  const adminSearchInput = document.getElementById("adminSearchInput");
  const resultsTableBody = document.getElementById("resultsTableBody");
  const statTotalCount = document.getElementById("statTotalCount");
  const statAvgScore = document.getElementById("statAvgScore");
  const statMaxScore = document.getElementById("statMaxScore");
  const appsScriptUrlInput = document.getElementById("appsScriptUrlInput");
  const saveSyncUrlBtn = document.getElementById("saveSyncUrlBtn");
  const copyGasCodeBtn = document.getElementById("copyGasCodeBtn");
  const syncSaveMsg = document.getElementById("syncSaveMsg");
  const targetSheetLabel = document.getElementById("targetSheetLabel");
  const syncSheetCode = document.getElementById("syncSheetCode");
  const legacyScriptNotice = document.getElementById("legacyScriptNotice");

  if (targetSheetLabel) targetSheetLabel.textContent = SHEET_NAME;
  if (syncSheetCode) syncSheetCode.textContent = SHEET_NAME;

  function getAppsScriptUrl() {
    return localStorage.getItem(STORAGE_KEY_SYNC_URL) || window.APP_CONFIG.APPS_SCRIPT_URL || "";
  }

  function buildSheetSyncUrl(baseUrl) {
    if (!baseUrl) return "";
    const sep = baseUrl.includes("?") ? "&" : "?";
    return `${baseUrl}${sep}sheet=${encodeURIComponent(SHEET_NAME)}`;
  }

  function getLocalResults() {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEY_RESULTS) || "[]");
    } catch {
      return [];
    }
  }

  function saveLocalResult(entry) {
    const existing = getLocalResults();
    existing.unshift(entry);
    localStorage.setItem(STORAGE_KEY_RESULTS, JSON.stringify(existing));
  }

  function markLocalEntrySynced(id) {
    const list = getLocalResults();
    let changed = false;
    list.forEach((item) => {
      if (item.id === id) {
        item.source = "Cloud";
        changed = true;
      }
    });
    if (changed) localStorage.setItem(STORAGE_KEY_RESULTS, JSON.stringify(list));
  }

  function sanitizeCsvCell(val) {
    let s = String(val ?? "").replace(/"/g, '""');
    if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;
    return `"${s}"`;
  }

  // Tab switching
  function switchTab(tab) {
    const isTest = tab === "test";
    tabTestBtn.classList.toggle("active", isTest);
    tabAdminBtn.classList.toggle("active", !isTest);
    testTab.classList.toggle("hidden", !isTest);
    adminTab.classList.toggle("hidden", isTest);

    if (!isTest) {
      nameModal.classList.add("hidden");
      if (adminUnlocked) {
        loadAdminResults();
      }
    } else if (!studentName && !isSubmitted) {
      nameModal.classList.remove("hidden");
    }
  }

  tabTestBtn.addEventListener("click", () => switchTab("test"));
  tabAdminBtn.addEventListener("click", () => switchTab("admin"));
  if (modalAdminBtn) modalAdminBtn.addEventListener("click", () => switchTab("admin"));

  // Name Modal
  nameForm.addEventListener("submit", (e) => {
    e.preventDefault();
    const val = studentNameInput.value.trim();
    if (val.length < 2) {
      nameError.classList.remove("hidden");
      return;
    }
    nameError.classList.add("hidden");
    studentName = val;
    studentNameDisplay.textContent = studentName;
    studentBadge.classList.remove("hidden");
    nameModal.classList.add("hidden");
  });

  // Render Directions
  function renderDirections() {
    const meta = window.TEST_META;
    if (!meta || !directionsCard) return;

    const introHtml = (meta.readingIntro || [])
      .map((p) => `<p class="directions-intro">${escapeHtml(p)}</p>`)
      .join("");

    directionsCard.innerHTML = `
      <h2 class="directions-section-title">${escapeHtml(meta.sectionTitle || "READING TEST")}</h2>
      ${introHtml}
      <hr class="directions-divider" />
      <h3 class="directions-part-title">${escapeHtml(meta.partTitle || "PART 5")}</h3>
      <p class="directions-text">${escapeHtml(meta.directions || "")}</p>
    `;
  }

  // Render Test Questions
  function renderTest() {
    renderDirections();
    questionsContainer.innerHTML = "";
    questionNavPills.innerHTML = "";

    window.TEST_QUESTIONS.forEach((q) => {
      const pill = document.createElement("button");
      pill.type = "button";
      pill.className = "q-pill";
      pill.id = `pill-${q.number}`;
      pill.textContent = q.number;
      pill.addEventListener("click", () => {
        document.getElementById(`question-${q.number}`).scrollIntoView({ behavior: "smooth", block: "center" });
      });
      questionNavPills.appendChild(pill);

      const card = document.createElement("article");
      card.className = "question-card";
      card.id = `question-${q.number}`;

      const promptEl = document.createElement("div");
      promptEl.className = "question-prompt";
      promptEl.innerHTML = `<span class="question-num">${q.number}.</span> ${escapeHtml(q.prompt)}`;
      card.appendChild(promptEl);

      const optionsList = document.createElement("div");
      optionsList.className = "options-list";

      ["A", "B", "C", "D"].forEach((letter) => {
        const optLabel = document.createElement("label");
        optLabel.className = "option-label";
        optLabel.id = `opt-${q.number}-${letter}`;

        const radio = document.createElement("input");
        radio.type = "radio";
        radio.name = `q_${q.number}`;
        radio.value = letter;
        radio.addEventListener("change", () => {
          if (isSubmitted) return;
          selectedAnswers[q.number] = letter;
          updateProgress();
        });

        const textSpan = document.createElement("span");
        textSpan.textContent = `(${letter}) ${q.options[letter]}`;

        optLabel.appendChild(radio);
        optLabel.appendChild(textSpan);
        optionsList.appendChild(optLabel);
      });

      card.appendChild(optionsList);
      questionsContainer.appendChild(card);
    });

    updateProgress();
  }

  function updateProgress() {
    const count = Object.keys(selectedAnswers).length;
    answeredCountEl.textContent = count;
    answeredCountBottomEl.textContent = count;
    progressFill.style.width = `${Math.round((count / TOTAL) * 100)}%`;

    for (let num = Q_START; num <= Q_END; num++) {
      const pill = document.getElementById(`pill-${num}`);
      if (pill) {
        pill.classList.toggle("answered", Boolean(selectedAnswers[num]));
      }
    }
  }

  // Submit & Grade (ONLY displays total score X/30; hides per-question answer key)
  submitTestBtn.addEventListener("click", async () => {
    if (!studentName) {
      nameModal.classList.remove("hidden");
      return;
    }
    if (isSubmitted) return;

    const answered = Object.keys(selectedAnswers).length;
    if (answered < TOTAL) {
      const ok = confirm(`Bạn mới trả lời ${answered}/${TOTAL} câu. Bạn vẫn muốn nộp bài chứ?`);
      if (!ok) return;
    }

    isSubmitted = true;
    let score = 0;

    for (let num = Q_START; num <= Q_END; num++) {
      const correct = window.ANSWER_KEY[String(num)];
      const chosen = selectedAnswers[num] || null;
      if (chosen && chosen === correct) {
        score++;
      }

      document.querySelectorAll(`input[name="q_${num}"]`).forEach((inp) => {
        inp.disabled = true;
      });
      ["A", "B", "C", "D"].forEach((letter) => {
        const lbl = document.getElementById(`opt-${num}-${letter}`);
        if (lbl) lbl.classList.add("locked");
      });
    }

    const percentage = Math.round((score / TOTAL) * 100);
    const entry = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      name: studentName,
      score,
      total: TOTAL,
      percentage,
      sheet: SHEET_NAME,
      timestamp: new Date().toISOString(),
      source: "Local"
    };

    saveLocalResult(entry);

    finalScoreEl.textContent = score;
    finalTotalEl.textContent = TOTAL;
    finalPercentEl.textContent = `${percentage}%`;
    resultStudentNameEl.textContent = studentName;
    resultBanner.classList.remove("hidden");
    submitBar.classList.add("hidden");
    window.scrollTo({ top: 0, behavior: "smooth" });

    const baseUrl = getAppsScriptUrl();
    if (baseUrl) {
      saveStatusTextEl.textContent = "Đang lưu kết quả...";
      cloudStatusBadge.textContent = "Đang đồng bộ...";
      try {
        const res = await fetch(buildSheetSyncUrl(baseUrl), {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify(entry)
        });
        const respData = await res.json().catch(() => null);
        const ok = res.ok && (!respData || respData.status === "ok" || respData.result === "success");
        if (ok) {
          markLocalEntrySynced(entry.id);
          saveStatusTextEl.textContent = "Đã lưu trên trang web & đồng bộ Google Sheets.";
          cloudStatusBadge.textContent = "Đã nộp bài";
        } else {
          saveStatusTextEl.textContent = "Đã lưu cục bộ (Google Sheets phản hồi lỗi đồng bộ).";
          cloudStatusBadge.textContent = "Đã lưu cục bộ";
        }
      } catch {
        saveStatusTextEl.textContent = "Đã lưu trên trang web (lỗi kết nối Google Sheets).";
        cloudStatusBadge.textContent = "Đã lưu cục bộ";
      }
    } else {
      saveStatusTextEl.textContent = "Đã lưu trên trình duyệt này.";
      cloudStatusBadge.textContent = "Đã nộp bài";
    }
  });

  // Retake / New Attempt
  retakeBtn.addEventListener("click", () => {
    isSubmitted = false;
    selectedAnswers = {};
    studentName = "";
    studentNameInput.value = "";
    studentBadge.classList.add("hidden");
    resultBanner.classList.add("hidden");
    submitBar.classList.remove("hidden");
    cloudStatusBadge.textContent = "Sẵn sàng";
    renderTest();
    nameModal.classList.remove("hidden");
  });

  function extractTargetRows(data) {
    if (!data || data.status !== "ok" || !Array.isArray(data.results)) return null;
    if (data.multiTab) {
      if (legacyScriptNotice) legacyScriptNotice.classList.add("hidden");
      return data.results.map((r) => ({ ...r, source: "Cloud" }));
    }
    if (legacyScriptNotice) legacyScriptNotice.classList.remove("hidden");
    return data.results.filter((r) => Number(r.total) === TOTAL).map((r) => ({ ...r, source: "Cloud" }));
  }

  function buildFingerprint(item) {
    const normName = String(item.name || "").trim().toLowerCase();
    const t = new Date(item.timestamp).getTime();
    const bucket = Number.isFinite(t) ? Math.floor(t / 10000) : String(item.timestamp || "");
    return `${normName}|${Number(item.score)}|${Number(item.total || TOTAL)}|${bucket}`;
  }

  function mergeAndRenderResults(cloud) {
    const local = getLocalResults();
    const seenIds = new Set();
    const seenPrints = new Set();
    const merged = [];
    [...cloud, ...local].forEach((item) => {
      const idKey = String(item.id || "").trim();
      const fpKey = buildFingerprint(item);
      if ((idKey && seenIds.has(idKey)) || seenPrints.has(fpKey)) return;
      if (idKey) seenIds.add(idKey);
      seenPrints.add(fpKey);
      merged.push(item);
    });

    merged.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
    cachedResults = merged;
    renderAdminTable();
  }

  // Admin Passcode (verified server-side via Google Apps Script; never stored in frontend)
  adminPasscodeForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const entered = adminPasscodeInput.value.trim();
    if (!entered) return;

    const baseUrl = getAppsScriptUrl();
    if (!baseUrl) {
      passcodeError.textContent = "Chưa cấu hình URL Google Apps Script để xác thực.";
      passcodeError.classList.remove("hidden");
      return;
    }

    const submitBtn = adminPasscodeForm.querySelector('button[type="submit"]');
    const origText = submitBtn.textContent;
    submitBtn.disabled = true;
    submitBtn.textContent = "Đang xác thực...";
    passcodeError.classList.add("hidden");

    try {
      const res = await fetch(`${buildSheetSyncUrl(baseUrl)}&passcode=${encodeURIComponent(entered)}&_t=${Date.now()}`);
      const data = await res.json();
      const cloudRows = extractTargetRows(data);

      if (cloudRows !== null) {
        adminUnlocked = true;
        adminPasscode = entered;
        adminPasscodeInput.value = "";
        adminLockCard.classList.add("hidden");
        adminDashboard.classList.remove("hidden");
        appsScriptUrlInput.value = baseUrl;
        mergeAndRenderResults(cloudRows);
      } else {
        passcodeError.textContent = "Passcode không đúng. Vui lòng thử lại.";
        passcodeError.classList.remove("hidden");
      }
    } catch {
      passcodeError.textContent = "Không thể kết nối máy chủ xác thực Google Sheets. Vui lòng thử lại.";
      passcodeError.classList.remove("hidden");
    } finally {
      submitBtn.disabled = false;
      submitBtn.textContent = origText;
    }
  });

  lockAdminBtn.addEventListener("click", () => {
    adminUnlocked = false;
    adminPasscode = "";
    cachedResults = [];
    adminDashboard.classList.add("hidden");
    adminLockCard.classList.remove("hidden");
  });

  // Load Admin Results (Cloud + Local merged)
  async function loadAdminResults() {
    if (!adminUnlocked || !adminPasscode) return;
    if (!cachedResults.length) mergeAndRenderResults([]);
    let cloud = [];
    const baseUrl = getAppsScriptUrl();

    if (baseUrl) {
      try {
        const res = await fetch(`${buildSheetSyncUrl(baseUrl)}&passcode=${encodeURIComponent(adminPasscode)}&_t=${Date.now()}`);
        const data = await res.json();
        if (data && data.status === "unauthorized") {
          lockAdminBtn.click();
          return;
        }
        const rows = extractTargetRows(data);
        if (rows !== null) cloud = rows;
      } catch {
        // Fallback to local only
      }
    }

    mergeAndRenderResults(cloud);
  }

  function renderAdminTable() {
    const q = adminSearchInput.value.trim().toLowerCase();
    const filtered = cachedResults.filter((r) =>
      String(r.name || "").toLowerCase().includes(q)
    );

    statTotalCount.textContent = cachedResults.length;
    if (cachedResults.length > 0) {
      const sum = cachedResults.reduce((acc, r) => acc + Number(r.score || 0), 0);
      const max = Math.max(...cachedResults.map((r) => Number(r.score || 0)));
      statAvgScore.textContent = `${(sum / cachedResults.length).toFixed(1)} / ${TOTAL}`;
      statMaxScore.textContent = `${max} / ${TOTAL}`;
    } else {
      statAvgScore.textContent = `0 / ${TOTAL}`;
      statMaxScore.textContent = `0 / ${TOTAL}`;
    }

    if (filtered.length === 0) {
      const msg = cachedResults.length ? "Không tìm thấy học viên phù hợp." : "Chưa có dữ liệu bài làm.";
      resultsTableBody.innerHTML = `<tr><td colspan="6" class="empty-cell">${msg}</td></tr>`;
      return;
    }

    resultsTableBody.innerHTML = filtered
      .map((r, idx) => {
        const dateStr = new Date(r.timestamp).toLocaleString("vi-VN");
        const pct = r.percentage ?? Math.round((Number(r.score) / TOTAL) * 100);
        return `
          <tr>
            <td>${idx + 1}</td>
            <td><strong>${escapeHtml(r.name)}</strong></td>
            <td><strong>${r.score} / ${r.total || TOTAL}</strong></td>
            <td>${pct}%</td>
            <td>${escapeHtml(dateStr)}</td>
            <td>${escapeHtml(r.source || "Local")}</td>
          </tr>
        `;
      })
      .join("");
  }

  adminSearchInput.addEventListener("input", renderAdminTable);
  refreshResultsBtn.addEventListener("click", loadAdminResults);

  clearLocalBtn.addEventListener("click", () => {
    if (confirm("Xóa toàn bộ kết quả lưu cục bộ trên trình duyệt này?")) {
      localStorage.removeItem(STORAGE_KEY_RESULTS);
      loadAdminResults();
    }
  });

  exportCsvBtn.addEventListener("click", () => {
    const q = adminSearchInput.value.trim().toLowerCase();
    const rowsToExport = cachedResults.filter((r) => String(r.name || "").toLowerCase().includes(q));
    if (rowsToExport.length === 0) {
      alert("Chưa có dữ liệu để xuất.");
      return;
    }
    const header = ["STT", "Ho ten", "Diem", "Tong cau", "Ti le (%)", "Thoi gian", "Nguon"];
    const rows = rowsToExport.map((r, i) => [
      i + 1,
      sanitizeCsvCell(r.name || ""),
      r.score,
      r.total || TOTAL,
      r.percentage ?? Math.round((Number(r.score) / TOTAL) * 100),
      sanitizeCsvCell(new Date(r.timestamp).toLocaleString("vi-VN")),
      sanitizeCsvCell(r.source || "Local")
    ]);
    const csv = "\uFEFF" + [header.join(","), ...rows.map((r) => r.join(","))].join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `toeic-part5-hk3-test1-results-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  });

  saveSyncUrlBtn.addEventListener("click", () => {
    const val = appsScriptUrlInput.value.trim();
    if (val) {
      localStorage.setItem(STORAGE_KEY_SYNC_URL, val);
      syncSaveMsg.textContent = "Đã lưu URL Google Apps Script. Đang tải lại dữ liệu...";
    } else {
      localStorage.removeItem(STORAGE_KEY_SYNC_URL);
      syncSaveMsg.textContent = "Đã xóa URL cấu hình cục bộ (dùng mặc định từ config.js).";
    }
    loadAdminResults();
  });

  copyGasCodeBtn.addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(MULTI_TAB_GAS_CODE);
      syncSaveMsg.textContent = "✓ Đã sao chép mã Code.gs v4.1 dùng chung cho cả 4 web! Hãy dán vào Extensions → Apps Script trên Google Sheet và bấm Deploy → Manage deployments → Edit → New version.";
    } catch {
      syncSaveMsg.textContent = "Không thể sao chép tự động. Vui lòng mở file google-apps-script/Code.gs trong mã nguồn.";
    }
  });

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // Initialize
  renderTest();
})();
