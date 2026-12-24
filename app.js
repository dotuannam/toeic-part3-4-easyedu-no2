(() => {
  const STORAGE_KEY_RESULTS = "toeic_part34_easyedu_no2_results_v1";
  const STORAGE_KEY_SYNC_URL = "toeic_part34_easyedu_no2_apps_script_url";
  const STORAGE_KEY_STUDENT_SESSION = "toeic_part34_easyedu_no2_student_session_v1";

  const CFG = window.APP_CONFIG;
  const TOTAL = CFG.TOTAL_QUESTIONS || 69;
  const Q_START = CFG.QUESTION_START || 32;
  const Q_END = CFG.QUESTION_END || 100;
  const P3_END = CFG.PART3_END || 70;
  const SHEET_NAME = CFG.SHEET_NAME || "650_EasyEdu Part 3-4_No.2_69Qs";
  const PARTS = window.TEST_PARTS || [];
  const KEY = window.ANSWER_KEY || {};
  const GRAPHIC_DIMS = window.GRAPHIC_DIMS || {};
  const EF = window.ToeicExamFeatures;
  const TIMER_KEY = "part34_easyedu_no2";

  const SHARED_GAS_V4_CODE = `// Google Apps Script Web App v4.1 — Dùng chung cho toàn bộ hệ thống Mini Test TOEIC
// Cập nhật: Deploy -> Manage deployments -> Edit (biểu tượng cây bút) -> Version: New version -> Deploy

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
  let selected = {};
  let savedSubmission = null;
  let activeFilter = "all";
  let adminUnlocked = false;
  // Held strictly in private closure memory after server verification; never persisted in config, DOM, or Web Storage
  let adminSessionPasscode = "";
  let cachedResults = [];
  let zoomModalEl = null;

  const $ = (id) => document.getElementById(id);
  const nameModal = $("nameModal");
  const studentNameInput = $("studentNameInput");
  const partsContainer = $("partsContainer");
  const pillsEl = $("questionNavPills");

  $("targetSheetLabel").textContent = SHEET_NAME;
  $("syncSheetCode").textContent = SHEET_NAME;

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function sanitizeCsvCell(val) {
    let s = String(val ?? "").replace(/"/g, '""');
    if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;
    return `"${s}"`;
  }

  function partOf(num) {
    return num <= P3_END ? "part3" : "part4";
  }

  function getAppsScriptUrl() {
    return localStorage.getItem(STORAGE_KEY_SYNC_URL) || CFG.APPS_SCRIPT_URL || "";
  }

  function buildSheetSyncUrl(baseUrl) {
    if (!baseUrl) return "";
    const sep = baseUrl.includes("?") ? "&" : "?";
    return `${baseUrl}${sep}sheet=${encodeURIComponent(SHEET_NAME)}`;
  }

  // ---------- Image Zoom Lightbox ----------
  function openImageZoom(src, alt) {
    closeImageZoom();
    zoomModalEl = document.createElement("div");
    zoomModalEl.className = "img-zoom-modal";
    const img = document.createElement("img");
    img.src = src;
    img.alt = alt || "Graphic";
    zoomModalEl.appendChild(img);
    zoomModalEl.addEventListener("click", closeImageZoom);
    document.body.appendChild(zoomModalEl);
  }

  function closeImageZoom() {
    if (zoomModalEl) {
      zoomModalEl.remove();
      zoomModalEl = null;
    }
  }

  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && zoomModalEl) closeImageZoom();
  });

  // ---------- Local Results & Auto-Save Student Session ----------
  function getLocalResults() {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEY_RESULTS) || "[]");
    } catch {
      return [];
    }
  }

  function saveLocalResults(list) {
    localStorage.setItem(STORAGE_KEY_RESULTS, JSON.stringify(list));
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
    if (changed) saveLocalResults(list);
  }

  function saveStudentSession() {
    try {
      localStorage.setItem(
        STORAGE_KEY_STUDENT_SESSION,
        JSON.stringify({
          studentName,
          savedSubmission,
          updatedAt: new Date().toISOString()
        })
      );
    } catch {
      // Ignore quota errors
    }
  }

  function loadStudentSession() {
    try {
      const raw = JSON.parse(localStorage.getItem(STORAGE_KEY_STUDENT_SESSION) || "null");
      if (!raw || typeof raw !== "object") return;
      if (typeof raw.studentName === "string" && raw.studentName.trim().length >= 2) {
        studentName = raw.studentName.trim();
        if (EF) EF.ensureStudent(studentName);
        $("studentNameDisplay").textContent = studentName;
        $("studentBadge").classList.remove("hidden");
        nameModal.classList.add("hidden");
      }
      if (raw.savedSubmission && typeof raw.savedSubmission === "object") {
        savedSubmission = raw.savedSubmission;
        selected = { ...(savedSubmission.selectedAnswers || {}) };
      }
    } catch {
      // Ignore malformed session
    }
  }

  // ---------- Tabs ----------
  function switchTab(tab) {
    const isTest = tab === "test";
    $("tabTestBtn").classList.toggle("active", isTest);
    $("tabAdminBtn").classList.toggle("active", !isTest);
    $("testTab").classList.toggle("hidden", !isTest);
    $("adminTab").classList.toggle("hidden", isTest);
    closeImageZoom();

    if (!isTest) {
      nameModal.classList.add("hidden");
      if (adminUnlocked) {
        loadAdminResults();
      } else {
        setTimeout(() => $("adminPasscodeInput").focus(), 50);
      }
    } else if (!studentName && !savedSubmission) {
      nameModal.classList.remove("hidden");
    }
  }

  $("tabTestBtn").addEventListener("click", () => switchTab("test"));
  $("tabAdminBtn").addEventListener("click", () => switchTab("admin"));
  $("modalAdminBtn").addEventListener("click", () => switchTab("admin"));

  // ---------- Name Modal ----------
  $("nameForm").addEventListener("submit", (e) => {
    e.preventDefault();
    const val = studentNameInput.value.trim();
    if (val.length < 2) {
      $("nameError").classList.remove("hidden");
      return;
    }
    $("nameError").classList.add("hidden");
    const prev = studentName;
    studentName = val;
    if (EF) EF.ensureStudent(val);
    if (prev && prev.toLowerCase() !== val.toLowerCase()) {
      selected = {};
      savedSubmission = null;
    }
    $("studentNameDisplay").textContent = val;
    $("studentBadge").classList.remove("hidden");
    nameModal.classList.add("hidden");
    saveStudentSession();
    renderTest();
  });

  $("changeStudentBtn").addEventListener("click", () => {
    studentNameInput.value = studentName;
    $("nameError").classList.add("hidden");
    nameModal.classList.remove("hidden");
    setTimeout(() => {
      studentNameInput.focus();
      studentNameInput.select();
    }, 30);
  });

  // ---------- Part Filter ----------
  function applyPartFilter(f, shouldScroll) {
    activeFilter = f;
    document.querySelectorAll(".part-filter-btn").forEach((b) => {
      b.classList.toggle("active", b.dataset.filter === f);
    });
    PARTS.forEach((p) => {
      const sec = $(`section-${p.id}`);
      if (sec) sec.classList.toggle("hidden", f !== "all" && f !== p.id);
    });
    pillsEl.querySelectorAll("[data-part]").forEach((el) => {
      el.classList.toggle("hidden", f !== "all" && el.dataset.part !== f);
    });
    if (shouldScroll) {
      const target = f === "all" ? partsContainer : $(`section-${f}`);
      if (target) target.scrollIntoView({ behavior: "smooth", block: "start" });
    }
  }

  document.querySelectorAll(".part-filter-btn").forEach((btn) => {
    btn.addEventListener("click", () => applyPartFilter(btn.dataset.filter, true));
  });

  // ---------- Render Test (Part 3: 32–70 & Part 4: 71–100) ----------
  function renderTest() {
    const isSubmitted = Boolean(savedSubmission);
    partsContainer.innerHTML = "";
    pillsEl.innerHTML = "";

    PARTS.forEach((part) => {
      const label = document.createElement("div");
      label.className = "pill-group-label";
      label.dataset.part = part.id;
      label.textContent = `${part.title} • ${part.subtitle} (${part.start}–${part.end})`;
      pillsEl.appendChild(label);

      const section = document.createElement("section");
      section.className = "part-section";
      section.id = `section-${part.id}`;
      section.innerHTML = `
        <div class="part-header">
          <div class="part-header-top">
            <h2>${escapeHtml(part.title)} • ${escapeHtml(part.subtitle)}</h2>
            <span class="part-badge">${escapeHtml(part.badge)}</span>
          </div>
          <p class="part-directions">${escapeHtml(part.directions)}</p>
        </div>
      `;

      const list = document.createElement("div");
      list.className = "groups-list";

      part.groups.forEach((group) => {
        const card = document.createElement("article");
        card.className = "group-card";
        card.innerHTML = `<div class="group-header">${escapeHtml(group.title)}</div>`;

        if (group.graphic) {
          const dims = GRAPHIC_DIMS[group.graphic];
          const dimAttrs = dims ? ` width="${dims.w}" height="${dims.h}"` : "";
          const gwrap = document.createElement("div");
          gwrap.className = "group-graphic";
          gwrap.innerHTML = `
            <div class="group-graphic-label">Graphic (Questions ${escapeHtml(group.range)}) • Bấm vào hình để phóng to</div>
            <img src="${escapeHtml(group.graphic)}" alt="Graphic for questions ${escapeHtml(group.range)}"${dimAttrs} loading="lazy" />
          `;
          const imgEl = gwrap.querySelector("img");
          if (imgEl) {
            imgEl.addEventListener("click", () => openImageZoom(group.graphic, `Questions ${group.range}`));
          }
          card.appendChild(gwrap);
        }

        const qGrid = document.createElement("div");
        qGrid.className = "group-questions";

        group.questions.forEach((q) => {
          const pill = document.createElement("button");
          pill.type = "button";
          pill.className = "q-pill";
          pill.id = `pill-${q.number}`;
          pill.dataset.part = part.id;
          pill.textContent = q.number;
          pill.addEventListener("click", () => {
            const pId = partOf(q.number);
            const sec = $(`section-${pId}`);
            if (sec && sec.classList.contains("hidden")) {
              applyPartFilter("all", false);
            }
            $(`question-${q.number}`).scrollIntoView({ behavior: "smooth", block: "center" });
          });
          pillsEl.appendChild(pill);

          const item = document.createElement("div");
          item.className = "question-item";
          item.id = `question-${q.number}`;

          const prompt = document.createElement("div");
          prompt.className = "question-prompt";
          prompt.innerHTML = `<span class="question-num">${q.number}.</span> ${escapeHtml(q.prompt)}`;
          item.appendChild(prompt);

          const opts = document.createElement("div");
          opts.className = "options-list";
          ["A", "B", "C", "D"].forEach((L) => {
            const lbl = document.createElement("label");
            lbl.className = `option-label${isSubmitted ? " locked" : ""}`;
            lbl.id = `opt-${q.number}-${L}`;

            const radio = document.createElement("input");
            radio.type = "radio";
            radio.name = `q_${q.number}`;
            radio.value = L;
            radio.checked = selected[q.number] === L;
            radio.disabled = isSubmitted;
            radio.addEventListener("change", () => {
              if (savedSubmission) return;
              selected[q.number] = L;
              updateProgress();
            });

            const span = document.createElement("span");
            span.textContent = `(${L}) ${q.options[L]}`;

            lbl.appendChild(radio);
            lbl.appendChild(span);
            opts.appendChild(lbl);
          });
          item.appendChild(opts);

          const fb = document.createElement("div");
          fb.className = "question-feedback hidden";
          fb.id = `feedback-${q.number}`;
          item.appendChild(fb);

          qGrid.appendChild(item);
        });

        card.appendChild(qGrid);
        list.appendChild(card);
      });

      section.appendChild(list);
      partsContainer.appendChild(section);
    });

    applyPartFilter(activeFilter, false);
    updateProgress();

    if (isSubmitted) {
      applyGradingReviewUI(selected);
      showSubmittedBanner(savedSubmission);
    } else {
      $("resultBanner").classList.add("hidden");
      $("submitBar").classList.remove("hidden");
      $("cloudStatusBadge").textContent = "Sẵn sàng";
    }
    refreshStartGate();
  }

  function refreshStartGate() {
    if (!EF) return;
    EF.syncStartGate({
      isActiveOrDone: Boolean(savedSubmission) || EF.isStarted(TIMER_KEY),
      badge: "EASY EDU NO. 2 • PART 3 & PART 4",
      title: "Sẵn sàng làm bài Part 3 & Part 4",
      subtitle: "Bài gồm 69 câu hỏi (Part 3: Câu 32–70 • Part 4: Câu 71–100). Nhấn Bắt đầu làm bài để mở đề và bắt đầu tính thời gian làm bài.",
      chips: [`Học viên: ${studentName || "Chưa nhập"}`, "69 câu (Part 3: 39 • Part 4: 30)"],
      buttonText: "▶ Bắt đầu làm bài",
      onStart: () => {
        EF.startTimer(TIMER_KEY);
        refreshStartGate();
        window.scrollTo({ top: 0, behavior: "smooth" });
      }
    });
  }

  function updateProgress() {
    let p3 = 0;
    let p4 = 0;
    for (let n = Q_START; n <= Q_END; n++) {
      if (selected[n]) {
        if (n <= P3_END) p3++;
        else p4++;
      }
    }
    const totalAns = p3 + p4;
    $("answeredCount").textContent = totalAns;
    $("answeredP3Count").textContent = p3;
    $("answeredP4Count").textContent = p4;
    $("answeredCountBottom").textContent = totalAns;
    $("bottomSubCounts").textContent = `Part 3: ${p3}/39 • Part 4: ${p4}/30`;
    $("progressFill").style.width = `${Math.round((totalAns / TOTAL) * 100)}%`;

    if (savedSubmission) return;
    for (let n = Q_START; n <= Q_END; n++) {
      const pill = $(`pill-${n}`);
      if (pill) pill.classList.toggle("answered", Boolean(selected[n]));
    }
  }

  function applyGradingReviewUI(chosenMap) {
    const mode = EF && EF.getGradingMode ? EF.getGradingMode("default") : "show_answers";
    for (let n = Q_START; n <= Q_END; n++) {
      const correct = KEY[String(n)];
      const chosen = chosenMap[n] || null;
      const ok = chosen === correct;

      document.querySelectorAll(`input[name="q_${n}"]`).forEach((i) => (i.disabled = true));
      ["A", "B", "C", "D"].forEach((L) => {
        const lbl = $(`opt-${n}-${L}`);
        if (lbl) {
          lbl.classList.add("locked");
          lbl.classList.remove("correct-answer", "wrong-selected", "chosen-correct", "chosen-wrong");
        }
      });

      const card = $(`question-${n}`);
      if (card) card.classList.remove("is-correct", "is-wrong");

      const pill = $(`pill-${n}`);
      if (pill) pill.classList.remove("answered", "correct", "wrong");

      const fb = $(`feedback-${n}`);
      if (mode === "score_only") {
        if (pill) pill.classList.toggle("answered", Boolean(chosen));
        if (fb) {
          fb.textContent = "";
          fb.classList.add("hidden");
        }
        continue;
      }

      if (card) card.classList.add(ok ? "is-correct" : "is-wrong");
      if (pill) pill.classList.add(ok ? "correct" : "wrong");

      if (mode === "right_wrong_only") {
        if (chosen) {
          const chosenOpt = $(`opt-${n}-${chosen}`);
          if (chosenOpt) chosenOpt.classList.add(ok ? "chosen-correct" : "chosen-wrong");
        }
        if (fb) {
          fb.classList.remove("hidden");
          fb.textContent = ok
            ? `✓ Đúng — Bạn chọn (${chosen})`
            : chosen
              ? `✗ Sai — Bạn chọn (${chosen})`
              : "✗ Sai — Chưa chọn đáp án";
        }
      } else {
        const correctOpt = $(`opt-${n}-${correct}`);
        if (correctOpt) correctOpt.classList.add("correct-answer");
        if (!ok && chosen) {
          const wrongOpt = $(`opt-${n}-${chosen}`);
          if (wrongOpt) wrongOpt.classList.add("wrong-selected");
        }
        if (fb) {
          fb.classList.remove("hidden");
          fb.textContent = ok
            ? `✓ Chính xác (${correct})`
            : chosen
              ? `✗ Bạn chọn (${chosen}) — Đáp án đúng: (${correct})`
              : `✗ Chưa chọn — Đáp án đúng: (${correct})`;
        }
      }
    }
  }

  function showSubmittedBanner(sub) {
    const wrongCount = (sub.total || TOTAL) - sub.score;
    $("finalScore").textContent = sub.score;
    $("finalTotal").textContent = sub.total || TOTAL;
    $("finalPercent").textContent = `${sub.percentage}%`;
    $("finalRightCount").textContent = sub.score;
    $("finalWrongCount").textContent = wrongCount;
    $("scorePart3").textContent = sub.scorePart3 ?? 0;
    $("scorePart4").textContent = sub.scorePart4 ?? 0;
    $("resultStudentName").textContent = sub.name || studentName;
    $("saveStatusText").textContent = sub.saveStatus || "Đã tự động lưu bài làm trên trình duyệt.";
    $("cloudStatusBadge").textContent = "Đã nộp bài";
    const noteEl = document.querySelector("#resultBanner .muted-note");
    if (noteEl) {
      const mode = EF && EF.getGradingMode ? EF.getGradingMode("default") : "show_answers";
      noteEl.textContent =
        mode === "score_only"
          ? "Chế độ hiện tại chỉ hiển thị tổng điểm bài làm."
          : mode === "right_wrong_only"
            ? "Kéo xuống để xem câu Đúng/Sai (đáp án đúng đang được ẩn)."
            : "Kéo xuống để đối chiếu đáp án chi tiết: câu đúng tô xanh, câu sai tô đỏ kèm đáp án đúng.";
    }
    $("resultBanner").classList.remove("hidden");
    $("submitBar").classList.add("hidden");
  }

  // ---------- Submit All 69 Questions ----------
  $("submitTestBtn").addEventListener("click", async () => {
    if (!studentName) {
      nameModal.classList.remove("hidden");
      return;
    }
    if (savedSubmission) return;

    const answered = Object.keys(selected).length;
    if (answered < TOTAL) {
      const ok = confirm(`Bạn mới chọn ${answered}/${TOTAL} câu. Bạn vẫn muốn nộp bài chứ?`);
      if (!ok) return;
    }

    let score = 0;
    let scorePart3 = 0;
    let scorePart4 = 0;

    for (let n = Q_START; n <= Q_END; n++) {
      const correct = KEY[String(n)];
      if (selected[n] === correct) {
        score++;
        if (n <= P3_END) scorePart3++;
        else scorePart4++;
      }
    }

    const durationSeconds = EF ? EF.getElapsedSeconds(TIMER_KEY) : 0;
    const durationFormatted = EF ? EF.formatDuration(durationSeconds) : "";
    if (EF) EF.clearTimer(TIMER_KEY);

    const allQuestions = [];
    PARTS.forEach((pt) => pt.groups.forEach((g) => g.questions.forEach((q) => allQuestions.push(q))));
    const questionDetails = EF ? EF.buildQuestionDetails(allQuestions, selected, KEY) : [];

    const percentage = Math.round((score / TOTAL) * 100);
    const entry = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      name: studentName,
      score,
      scorePart3,
      scorePart4,
      total: TOTAL,
      percentage,
      durationSeconds,
      durationFormatted,
      sheet: SHEET_NAME,
      timestamp: new Date().toISOString(),
      source: "Local"
    };

    savedSubmission = {
      ...entry,
      selectedAnswers: { ...selected },
      saveStatus: "Đã tự động lưu bài làm • Đang đồng bộ Google Sheets..."
    };

    const local = getLocalResults();
    local.unshift(entry);
    saveLocalResults(local);
    saveStudentSession();

    applyGradingReviewUI(selected);
    showSubmittedBanner(savedSubmission);
    window.scrollTo({ top: 0, behavior: "smooth" });

    const baseUrl = getAppsScriptUrl();
    if (baseUrl) {
      $("cloudStatusBadge").textContent = "Đang đồng bộ...";
      try {
        const res = await fetch(buildSheetSyncUrl(baseUrl), {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify({
            ...entry,
            part3: scorePart3,
            part4: scorePart4,
            examLabel: "TOEIC Part 3 & Part 4 • EASY EDU No. 2 (Câu 32–100)",
            questionDetails
          })
        });
        const respData = await res.json().catch(() => null);
        const ok = res.ok && (!respData || respData.status === "ok" || respData.result === "success");
        if (ok) {
          markLocalEntrySynced(entry.id);
          savedSubmission.saveStatus = "Đã tự động lưu bài làm trên trình duyệt & đồng bộ Google Sheets.";
          $("cloudStatusBadge").textContent = "Đã nộp bài";
        } else {
          savedSubmission.saveStatus = "Đã tự động lưu bài làm trên trình duyệt (Google Sheets phản hồi lỗi đồng bộ).";
          $("cloudStatusBadge").textContent = "Đã lưu cục bộ";
        }
      } catch {
        savedSubmission.saveStatus = "Đã tự động lưu bài làm trên trình duyệt (không thể kết nối Google Sheets).";
        $("cloudStatusBadge").textContent = "Đã lưu cục bộ";
      }
      saveStudentSession();
      $("saveStatusText").textContent = savedSubmission.saveStatus;
    } else {
      savedSubmission.saveStatus = "Đã tự động lưu bài làm trên trình duyệt này.";
      saveStudentSession();
      $("saveStatusText").textContent = savedSubmission.saveStatus;
    }
  });

  $("retakeBtn").addEventListener("click", () => {
    if (!confirm("Bạn muốn xóa bài làm đã lưu để làm lại đề này từ đầu chứ?")) return;
    selected = {};
    savedSubmission = null;
    activeFilter = "all";
    if (EF) EF.clearTimer(TIMER_KEY);
    saveStudentSession();
    renderTest();
    window.scrollTo({ top: 0, behavior: "smooth" });
  });

  // ---------- Admin (Server-Side Passcode Verification via Google Apps Script) ----------
  function setAdminSyncStatus(message, level) {
    const el = $("adminSyncStatus");
    el.textContent = message;
    el.className = `sync-status-line${level ? ` is-${level}` : ""}`;
  }

  function buildFingerprint(item) {
    const normName = String(item.name || "").trim().toLowerCase();
    const t = new Date(item.timestamp).getTime();
    const bucket = Number.isFinite(t) ? Math.floor(t / 10000) : String(item.timestamp || "");
    return `${normName}|${Number(item.score)}|${Number(item.total || TOTAL)}|${bucket}`;
  }

  function mergeAndCacheResults(cloudRows) {
    const local = getLocalResults();
    const seenIds = new Set();
    const seenPrints = new Set();
    const merged = [];

    [...cloudRows, ...local].forEach((it) => {
      const idKey = String(it.id || "").trim();
      const fpKey = buildFingerprint(it);
      if ((idKey && seenIds.has(idKey)) || seenPrints.has(fpKey)) return;
      if (idKey) seenIds.add(idKey);
      seenPrints.add(fpKey);
      merged.push(it);
    });

    merged.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
    cachedResults = merged;
    renderAdminTable();
  }

  async function fetchCloudAdminData(passcode) {
    const baseUrl = getAppsScriptUrl();
    if (!baseUrl) return { ok: false, reason: "no_url" };
    const endpoint = `${buildSheetSyncUrl(baseUrl)}&passcode=${encodeURIComponent(passcode)}&_t=${Date.now()}`;
    const res = await fetch(endpoint);
    const data = await res.json();
    if (data && data.status === "unauthorized") {
      return { ok: false, reason: "unauthorized" };
    }
    if (data && data.status === "ok" && Array.isArray(data.results)) {
      const isMultiTab = Boolean(data.multiTab);
      const rows = (isMultiTab ? data.results : data.results.filter((r) => Number(r.total) === TOTAL)).map((r) => ({
        ...r,
        source: "Cloud"
      }));
      return { ok: true, multiTab: isMultiTab, rawPayload: data, rows };
    }
    return { ok: false, reason: "invalid_payload" };
  }

  function applyCloudPayloadToAdmin(outcome) {
    if (outcome.multiTab) {
      $("v1UpgradeBanner").classList.add("hidden");
      setAdminSyncStatus(`✓ Đã đồng bộ Google Sheets (${outcome.rows.length} bản ghi Cloud)`, "ok");
    } else {
      $("v1UpgradeBanner").classList.remove("hidden");
      setAdminSyncStatus(`✓ Đã kết nối Cloud qua tab Results (${outcome.rows.length} bản ghi 69 câu)`, "warn");
    }
    mergeAndCacheResults(outcome.rows);
  }

  $("adminPasscodeForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const entered = $("adminPasscodeInput").value.trim();
    if (!entered) return;

    const unlockBtn = $("adminUnlockBtn");
    const errEl = $("passcodeError");
    errEl.classList.add("hidden");
    unlockBtn.disabled = true;
    const origLabel = unlockBtn.textContent;
    unlockBtn.textContent = "Đang xác thực...";

    try {
      const outcome = await fetchCloudAdminData(entered);
      if (outcome.ok) {
        adminUnlocked = true;
        adminSessionPasscode = entered;
        $("adminPasscodeInput").value = "";
        $("adminLockCard").classList.add("hidden");
        $("adminDashboard").classList.remove("hidden");
        $("appsScriptUrlInput").value = getAppsScriptUrl();
        if (EF) EF.onAdminUnlocked(entered, outcome.rawPayload);
        applyCloudPayloadToAdmin(outcome);
      } else if (outcome.reason === "unauthorized") {
        errEl.textContent = "Passcode không đúng. Vui lòng thử lại.";
        errEl.classList.remove("hidden");
      } else {
        errEl.textContent = "Máy chủ xác thực trả về dữ liệu không hợp lệ. Vui lòng thử lại.";
        errEl.classList.remove("hidden");
      }
    } catch {
      errEl.textContent = "Không thể kết nối máy chủ xác thực Google Sheets. Vui lòng kiểm tra kết nối mạng.";
      errEl.classList.remove("hidden");
    } finally {
      unlockBtn.disabled = false;
      unlockBtn.textContent = origLabel;
    }
  });

  $("lockAdminBtn").addEventListener("click", () => {
    adminUnlocked = false;
    adminSessionPasscode = "";
    cachedResults = [];
    if (EF) EF.onAdminLocked();
    $("adminDashboard").classList.add("hidden");
    $("adminLockCard").classList.remove("hidden");
  });

  async function loadAdminResults() {
    if (!adminUnlocked || !adminSessionPasscode) return;
    if (!cachedResults.length) mergeAndCacheResults([]);
    setAdminSyncStatus("Đang đồng bộ dữ liệu từ Google Sheets...", "");
    $("refreshResultsBtn").disabled = true;
    try {
      const outcome = await fetchCloudAdminData(adminSessionPasscode);
      if (outcome.ok) {
        if (EF) EF.applyCloudMetadata(outcome.rawPayload);
        applyCloudPayloadToAdmin(outcome);
      } else if (outcome.reason === "unauthorized") {
        $("lockAdminBtn").click();
      } else {
        setAdminSyncStatus("Không thể đọc dữ liệu Cloud — đang hiển thị dữ liệu cục bộ.", "err");
        mergeAndCacheResults([]);
      }
    } catch {
      setAdminSyncStatus("Lỗi kết nối Google Sheets — đang hiển thị dữ liệu cục bộ.", "err");
      mergeAndCacheResults([]);
    } finally {
      $("refreshResultsBtn").disabled = false;
    }
  }

  function filteredResults() {
    const q = $("adminSearchInput").value.trim().toLowerCase();
    return cachedResults.filter((r) => String(r.name || "").toLowerCase().includes(q));
  }

  function renderAdminTable() {
    $("statTotalCount").textContent = cachedResults.length;
    if (cachedResults.length) {
      const sum = cachedResults.reduce((a, r) => a + Number(r.score || 0), 0);
      const max = Math.max(...cachedResults.map((r) => Number(r.score || 0)));
      $("statAvgScore").textContent = `${(sum / cachedResults.length).toFixed(1)} / ${TOTAL}`;
      $("statMaxScore").textContent = `${max} / ${TOTAL}`;
    } else {
      $("statAvgScore").textContent = `0 / ${TOTAL}`;
      $("statMaxScore").textContent = `0 / ${TOTAL}`;
    }

    const rows = filteredResults();
    const body = $("resultsTableBody");
    if (!rows.length) {
      const msg = cachedResults.length ? "Không tìm thấy học viên phù hợp với từ khóa." : "Chưa có dữ liệu bài làm.";
      body.innerHTML = `<tr><td colspan="7" class="empty-cell">${msg}</td></tr>`;
      return;
    }
    body.innerHTML = rows
      .map((r, i) => {
        const tot = Number(r.total || TOTAL);
        const pct = r.percentage ?? Math.round((Number(r.score) / tot) * 100);
        const dur = r.durationFormatted || (EF && r.durationSeconds ? EF.formatDurationCompact(r.durationSeconds) : "—");
        const src = r.source === "Cloud" ? "Cloud" : "Local";
        const srcClass = src === "Cloud" ? "cloud" : "local";
        return `<tr>
          <td>${i + 1}</td>
          <td><strong>${escapeHtml(r.name)}</strong></td>
          <td><strong>${Number(r.score)} / ${tot}</strong></td>
          <td>${pct}%</td>
          <td>${escapeHtml(dur)}</td>
          <td>${escapeHtml(new Date(r.timestamp).toLocaleString("vi-VN"))}</td>
          <td><span class="source-chip ${srcClass}">${src}</span></td>
        </tr>`;
      })
      .join("");
  }

  $("adminSearchInput").addEventListener("input", renderAdminTable);
  $("refreshResultsBtn").addEventListener("click", loadAdminResults);
  $("clearLocalBtn").addEventListener("click", () => {
    if (confirm("Xóa toàn bộ kết quả lưu cục bộ trên trình duyệt này?")) {
      localStorage.removeItem(STORAGE_KEY_RESULTS);
      loadAdminResults();
    }
  });

  $("exportCsvBtn").addEventListener("click", () => {
    const rows = filteredResults();
    if (!rows.length) {
      alert("Chưa có dữ liệu để xuất.");
      return;
    }
    const header = ["STT", "Ho ten", "Diem", "Tong cau", "Ti le (%)", "Thoi luong", "Thoi gian", "Nguon"];
    const lines = rows.map((r, i) => [
      i + 1,
      sanitizeCsvCell(r.name || ""),
      Number(r.score),
      Number(r.total || TOTAL),
      r.percentage ?? Math.round((Number(r.score) / TOTAL) * 100),
      sanitizeCsvCell(r.durationFormatted || (EF && r.durationSeconds ? EF.formatDurationCompact(r.durationSeconds) : "")),
      sanitizeCsvCell(new Date(r.timestamp).toLocaleString("vi-VN")),
      sanitizeCsvCell(r.source || "Local")
    ].join(","));
    const csv = "\uFEFF" + [header.join(","), ...lines].join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `toeic-part3-4-easyedu-no2-results-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(a.href);
  });

  $("saveSyncUrlBtn").addEventListener("click", () => {
    const val = $("appsScriptUrlInput").value.trim();
    if (val) {
      localStorage.setItem(STORAGE_KEY_SYNC_URL, val);
      $("syncSaveMsg").textContent = "Đã lưu URL Google Apps Script. Đang tải lại dữ liệu...";
    } else {
      localStorage.removeItem(STORAGE_KEY_SYNC_URL);
      $("syncSaveMsg").textContent = "Đã xóa URL cấu hình cục bộ (dùng mặc định từ config.js).";
    }
    loadAdminResults();
  });

  $("copyGasCodeBtn").addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(window.TOEIC_SHARED_GAS_CODE || SHARED_GAS_V4_CODE);
      $("syncSaveMsg").textContent = "✓ Đã sao chép mã Code.gs v4.2 dùng chung! Hãy dán vào Extensions → Apps Script trên Google Sheet và bấm Deploy → Manage deployments → Edit → New version.";
    } catch {
      $("syncSaveMsg").textContent = "Không thể sao chép tự động. Vui lòng mở file google-apps-script/Code.gs trong mã nguồn.";
    }
  });

  // ---------- Initialize ----------
  if (EF && EF.onGradingModesUpdated) {
    EF.onGradingModesUpdated(() => {
      if (savedSubmission) {
        applyGradingReviewUI(savedSubmission.selectedAnswers || selected);
        showSubmittedBanner(savedSubmission);
      }
    });
  }
  loadStudentSession();
  renderTest();
})();
