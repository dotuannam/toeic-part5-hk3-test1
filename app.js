(() => {
  const STORAGE_KEY_RESULTS = "toeic_part5_hk3_test1_results_v1";
  const STORAGE_KEY_SYNC_URL = "toeic_part5_hk3_test1_apps_script_url";
  const TOTAL = window.APP_CONFIG.TOTAL_QUESTIONS;
  const Q_START = window.APP_CONFIG.QUESTION_START || 101;
  const Q_END = window.APP_CONFIG.QUESTION_END || 130;
  const SHEET_NAME = window.APP_CONFIG.SHEET_NAME || "650_Mini test Part 5_HK3 Test 1_30Qs";

  const MULTI_TAB_GAS_CODE = `// Google Apps Script Web App dùng chung cho nhiều đề Mini Test (nhiều tab trên cùng 1 Google Sheet)
// Triển khai: Deploy -> Manage deployments -> Edit (biểu tượng bút chì) -> Version: New version -> Deploy

const DEFAULT_SHEET_NAME = "650_Mini test Part 7 Đơn_ 29Qs";

function getOrCreateSheet(sheetName) {
  const targetName = String(sheetName || DEFAULT_SHEET_NAME).trim() || DEFAULT_SHEET_NAME;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(targetName);
  if (!sheet) {
    sheet = ss.insertSheet(targetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["ID", "Timestamp", "Name", "Score", "Total", "Percentage"]);
  }
  return sheet;
}

function doGet(e) {
  const requestedSheet = (e && e.parameter && e.parameter.sheet) ? e.parameter.sheet : DEFAULT_SHEET_NAME;
  const sheet = getOrCreateSheet(requestedSheet);
  const rows = sheet.getDataRange().getValues();
  const results = [];

  for (let i = 1; i < rows.length; i++) {
    const [id, timestamp, name, score, total, percentage] = rows[i];
    if (!name) continue;
    results.push({
      id: String(id),
      timestamp: String(timestamp),
      name: String(name),
      score: Number(score),
      total: Number(total),
      percentage: Number(percentage),
      sheet: sheet.getName(),
      source: "Cloud"
    });
  }

  return ContentService
    .createTextOutput(JSON.stringify({
      status: "ok",
      multiTab: true,
      sheet: sheet.getName(),
      results: results.reverse()
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const targetSheet = data.sheet || (e && e.parameter && e.parameter.sheet) || DEFAULT_SHEET_NAME;
    const sheet = getOrCreateSheet(targetSheet);
    sheet.appendRow([
      data.id || Utilities.getUuid(),
      data.timestamp || new Date().toISOString(),
      data.name || "Unknown",
      Number(data.score || 0),
      Number(data.total || 30),
      Number(data.percentage || 0)
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", multiTab: true, sheet: sheet.getName() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}`;

  let studentName = "";
  let selectedAnswers = {};
  let isSubmitted = false;
  let adminUnlocked = false;
  let cachedResults = [];

  // DOM elements
  const nameModal = document.getElementById("nameModal");
  const nameForm = document.getElementById("nameForm");
  const studentNameInput = document.getElementById("studentNameInput");
  const nameError = document.getElementById("nameError");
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

  // Tab switching
  function switchTab(tab) {
    const isTest = tab === "test";
    tabTestBtn.classList.toggle("active", isTest);
    tabAdminBtn.classList.toggle("active", !isTest);
    testTab.classList.toggle("hidden", !isTest);
    adminTab.classList.toggle("hidden", isTest);

    if (!isTest) {
      // Allow admin access even before entering a student name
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
      // Quick-jump pill
      const pill = document.createElement("button");
      pill.type = "button";
      pill.className = "q-pill";
      pill.id = `pill-${q.number}`;
      pill.textContent = q.number;
      pill.addEventListener("click", () => {
        document.getElementById(`question-${q.number}`).scrollIntoView({ behavior: "smooth", block: "center" });
      });
      questionNavPills.appendChild(pill);

      // Question card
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

      // Lock radio inputs without revealing right/wrong answers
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

    // Reveal score banner (only on submit)
    finalScoreEl.textContent = score;
    finalTotalEl.textContent = TOTAL;
    finalPercentEl.textContent = `${percentage}%`;
    resultStudentNameEl.textContent = studentName;
    resultBanner.classList.remove("hidden");
    submitBar.classList.add("hidden");
    window.scrollTo({ top: 0, behavior: "smooth" });

    // Sync to Google Sheets
    const baseUrl = getAppsScriptUrl();
    if (baseUrl) {
      saveStatusTextEl.textContent = "Đang lưu kết quả...";
      cloudStatusBadge.textContent = "Đang đồng bộ...";
      try {
        await fetch(buildSheetSyncUrl(baseUrl), {
          method: "POST",
          mode: "no-cors",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify(entry)
        });
        saveStatusTextEl.textContent = "Đã lưu trên trang web & đồng bộ Google Sheets.";
        cloudStatusBadge.textContent = "Đã nộp bài";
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

  // Admin Passcode
  adminPasscodeForm.addEventListener("submit", (e) => {
    e.preventDefault();
    if (adminPasscodeInput.value.trim() === window.APP_CONFIG.ADMIN_PASSCODE) {
      adminUnlocked = true;
      passcodeError.classList.add("hidden");
      adminPasscodeInput.value = "";
      adminLockCard.classList.add("hidden");
      adminDashboard.classList.remove("hidden");
      appsScriptUrlInput.value = getAppsScriptUrl();
      loadAdminResults();
    } else {
      passcodeError.classList.remove("hidden");
    }
  });

  lockAdminBtn.addEventListener("click", () => {
    adminUnlocked = false;
    adminDashboard.classList.add("hidden");
    adminLockCard.classList.remove("hidden");
  });

  // Load Admin Results (Cloud + Local merged)
  async function loadAdminResults() {
    const local = getLocalResults();
    let cloud = [];
    const baseUrl = getAppsScriptUrl();

    if (baseUrl) {
      try {
        const res = await fetch(buildSheetSyncUrl(baseUrl));
        const data = await res.json();
        if (data && Array.isArray(data.results)) {
          if (data.multiTab) {
            legacyScriptNotice.classList.add("hidden");
            cloud = data.results;
          } else {
            // Apps Script is still running v1 single-tab (Part 7, total=29); filter only 30-question entries & show upgrade tip
            legacyScriptNotice.classList.remove("hidden");
            cloud = data.results.filter((r) => Number(r.total) === TOTAL);
          }
        }
      } catch {
        // Fallback to local only
      }
    }

    const seen = new Set();
    const merged = [];
    [...cloud, ...local].forEach((item) => {
      const key = item.id || `${item.name}-${item.timestamp}`;
      if (!seen.has(key)) {
        seen.add(key);
        merged.push(item);
      }
    });

    merged.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
    cachedResults = merged;
    renderAdminTable();
  }

  function renderAdminTable() {
    const q = adminSearchInput.value.trim().toLowerCase();
    const filtered = cachedResults.filter((r) =>
      String(r.name || "").toLowerCase().includes(q)
    );

    statTotalCount.textContent = filtered.length;
    if (filtered.length > 0) {
      const sum = filtered.reduce((acc, r) => acc + Number(r.score || 0), 0);
      const max = Math.max(...filtered.map((r) => Number(r.score || 0)));
      statAvgScore.textContent = `${(sum / filtered.length).toFixed(1)} / ${TOTAL}`;
      statMaxScore.textContent = `${max} / ${TOTAL}`;
    } else {
      statAvgScore.textContent = `0 / ${TOTAL}`;
      statMaxScore.textContent = `0 / ${TOTAL}`;
    }

    if (filtered.length === 0) {
      resultsTableBody.innerHTML = `<tr><td colspan="6" class="empty-cell">Chưa có dữ liệu bài làm.</td></tr>`;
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
    if (cachedResults.length === 0) {
      alert("Chưa có dữ liệu để xuất.");
      return;
    }
    const header = ["STT", "Ho ten", "Diem", "Tong cau", "Ti le (%)", "Thoi gian", "Nguon"];
    const rows = cachedResults.map((r, i) => [
      i + 1,
      `"${String(r.name || "").replace(/"/g, '""')}"`,
      r.score,
      r.total || TOTAL,
      r.percentage ?? Math.round((Number(r.score) / TOTAL) * 100),
      `"${new Date(r.timestamp).toLocaleString("vi-VN")}"`,
      r.source || "Local"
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
      syncSaveMsg.textContent = "✓ Đã sao chép mã Code.gs đa tab! Hãy dán vào Extensions → Apps Script trên Google Sheet và bấm Deploy → Manage deployments → Edit → New version.";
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
