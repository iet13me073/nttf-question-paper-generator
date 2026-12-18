const state = {
  files: [],
  bank: null,
  report: null,
  sets: null,
  overlap: null,
  activeBankTab: "mcqs",
  activeSetTab: "0",
  hasEnvKey: false,
};

const geminiApiKeyInput = document.getElementById("geminiApiKey");
const saveApiKeyLocal = document.getElementById("saveApiKeyLocal");
const geminiModelSelect = document.getElementById("geminiModel");
const useGeminiExtract = document.getElementById("useGeminiExtract");
const useGeminiGenerate = document.getElementById("useGeminiGenerate");
const geminiStatusPill = document.getElementById("geminiStatusPill");
const geminiEnvNote = document.getElementById("geminiEnvNote");
const geminiNotesBox = document.getElementById("geminiNotesBox");

const dropZone = document.getElementById("dropZone");
const fileInput = document.getElementById("fileInput");
const browseBtn = document.getElementById("browseBtn");
const selectedFilesEl = document.getElementById("selectedFiles");
const parseBtn = document.getElementById("parseBtn");
const sampleBtn = document.getElementById("sampleBtn");

const verificationSection = document.getElementById("verificationSection");
const bankTotalsText = document.getElementById("bankTotalsText");
const alertContainer = document.getElementById("alertContainer");
const categoryTableBody = document.getElementById("categoryTableBody");
const bankPreviewList = document.getElementById("bankPreviewList");
const includeSetLabel = document.getElementById("includeSetLabel");
const aiCrossCheckBeforeGen = document.getElementById("aiCrossCheckBeforeGen");
const aiCrossCheckBtn = document.getElementById("aiCrossCheckBtn");
const generateBtn = document.getElementById("generateBtn");

const useOfficialTemplate = document.getElementById("useOfficialTemplate");
const templateMetaFields = document.getElementById("templateMetaFields");
const metaCourse = document.getElementById("metaCourse");
const metaSubtitle = document.getElementById("metaSubtitle");
const metaExamTitle = document.getElementById("metaExamTitle");
const metaSubject = document.getElementById("metaSubject");
const metaSubjectCode = document.getElementById("metaSubjectCode");
const metaTotalMarks = document.getElementById("metaTotalMarks");
const metaTotalTime = document.getElementById("metaTotalTime");

const exportSection = document.getElementById("exportSection");
const overlapText = document.getElementById("overlapText");
const reshuffleBtn = document.getElementById("reshuffleBtn");
const downloadPaperBtn = document.getElementById("downloadPaperBtn");
const downloadKeyBtn = document.getElementById("downloadKeyBtn");
const paperPreview = document.getElementById("paperPreview");

function escapeHtml(str) {
  return String(str ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function updateSelectedFiles(fileList) {
  state.files = Array.from(fileList);
  selectedFilesEl.innerHTML = "";
  for (const f of state.files) {
    const chip = document.createElement("span");
    chip.className = "file-chip";
    chip.textContent = f.name;
    selectedFilesEl.appendChild(chip);
  }
  parseBtn.disabled = state.files.length === 0;
}

browseBtn.addEventListener("click", (e) => {
  e.stopPropagation();
  fileInput.click();
});

dropZone.addEventListener("click", () => fileInput.click());
fileInput.addEventListener("change", (e) => updateSelectedFiles(e.target.files));

dropZone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropZone.classList.add("drag-over");
});

dropZone.addEventListener("dragleave", () => {
  dropZone.classList.remove("drag-over");
});

dropZone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropZone.classList.remove("drag-over");
  if (e.dataTransfer.files.length) {
    updateSelectedFiles(e.dataTransfer.files);
  }
});

function refreshGeminiStatus() {
  const key = geminiApiKeyInput.value.trim();
  if (key) {
    geminiStatusPill.className = "badge badge-ok";
    geminiStatusPill.textContent = "API Key Ready (Browser)";
  } else if (state.hasEnvKey) {
    geminiStatusPill.className = "badge badge-ok";
    geminiStatusPill.textContent = "API Key Ready (Server Env)";
  } else {
    geminiStatusPill.className = "badge badge-warning";
    geminiStatusPill.textContent = "Offline Mode (No API Key)";
  }
}

(async function initGeminiConfig() {
  const savedKey = localStorage.getItem("qpg_gemini_api_key");
  if (savedKey) {
    geminiApiKeyInput.value = savedKey;
  }
  try {
    const res = await fetch("/api/config");
    if (res.ok) {
      const cfg = await res.json();
      state.hasEnvKey = Boolean(cfg.has_env_key);
      if (cfg.default_model && Array.from(geminiModelSelect.options).some((o) => o.value === cfg.default_model)) {
        geminiModelSelect.value = cfg.default_model;
      }
      if (state.hasEnvKey && !savedKey) {
        geminiEnvNote.textContent =
          "API Key configured in local .env! Gemini AI generation is active automatically.";
      }
    }
  } catch (_) {}
  if (!geminiApiKeyInput.value.trim() && !state.hasEnvKey) {
    useGeminiGenerate.checked = false;
  }
  refreshGeminiStatus();
})();

geminiApiKeyInput.addEventListener("input", () => {
  const val = geminiApiKeyInput.value.trim();
  if (saveApiKeyLocal.checked && val) {
    localStorage.setItem("qpg_gemini_api_key", val);
  } else if (!val) {
    localStorage.removeItem("qpg_gemini_api_key");
  }
  if (val) {
    useGeminiGenerate.checked = true;
  }
  refreshGeminiStatus();
});

saveApiKeyLocal.addEventListener("change", () => {
  if (saveApiKeyLocal.checked && geminiApiKeyInput.value.trim()) {
    localStorage.setItem("qpg_gemini_api_key", geminiApiKeyInput.value.trim());
  } else {
    localStorage.removeItem("qpg_gemini_api_key");
  }
});

parseBtn.addEventListener("click", async () => {
  if (!state.files.length) return;
  parseBtn.disabled = true;
  const usingGemini = useGeminiExtract.checked;
  parseBtn.textContent = usingGemini ? "Extracting with Gemini AI..." : "Extracting...";
  try {
    const formData = new FormData();
    for (const f of state.files) {
      formData.append("files", f);
    }
    formData.append("use_gemini", usingGemini ? "true" : "false");
    formData.append("gemini_api_key", geminiApiKeyInput.value.trim());
    formData.append("gemini_model", geminiModelSelect.value);
    const res = await fetch("/api/parse", { method: "POST", body: formData });
    if (!res.ok) throw new Error(await res.text());
    const data = await res.json();
    onBankLoaded(data.bank, data.report);
  } catch (err) {
    alert("Failed to parse files: " + err.message);
  } finally {
    parseBtn.disabled = false;
    parseBtn.textContent = "Extract & Verify Questions";
  }
});

sampleBtn.addEventListener("click", async () => {
  sampleBtn.disabled = true;
  sampleBtn.textContent = "Loading sample...";
  try {
    const res = await fetch("/api/load-sample", { method: "POST" });
    if (!res.ok) throw new Error(await res.text());
    const data = await res.json();
    onBankLoaded(data.bank, data.report);
  } catch (err) {
    alert("Failed to load sample bank: " + err.message);
  } finally {
    sampleBtn.disabled = false;
    sampleBtn.textContent = "Load Built-in Sample Bank (45 MCQs)";
  }
});

function applyBankMetadata(meta = {}) {
  if (meta.course) metaCourse.value = meta.course;
  metaSubject.value = meta.subject || "";
  metaSubjectCode.value = meta.subject_code || "";
  if (meta.semester) {
    metaExamTitle.value = `${meta.semester} SEMESTER EXAMINATION`;
  }
}

function getHeaderMeta() {
  return {
    course: metaCourse.value.trim() || "DIPLOMA IN MECHATRONICS ENGINEERING",
    subtitle: metaSubtitle.value.trim(),
    exam_title: metaExamTitle.value.trim() || "X SEMESTER EXAMINATION",
    subject: metaSubject.value.trim(),
    subject_code: metaSubjectCode.value.trim(),
    total_marks: metaTotalMarks.value.trim() || "70 Marks",
    total_time: metaTotalTime.value.trim() || "2Hr 30 Min",
  };
}

function onBankLoaded(bank, report) {
  state.bank = bank;
  state.report = report;
  state.sets = null;
  exportSection.classList.add("hidden");
  verificationSection.classList.remove("hidden");

  applyBankMetadata(bank.metadata || {});
  bankTotalsText.textContent = `Total unique questions extracted: ${report.total_available}`;
  renderAlerts(report, bank.parse_notes || []);
  renderCategoryTable(report.categories);
  renderBankInspector();
  generateBtn.disabled = !report.can_generate;
  verificationSection.scrollIntoView({ behavior: "smooth", block: "start" });
}

function renderAlerts(report, parseNotes) {
  let html = "";
  if (report.errors.length) {
    html += `<div class="alert alert-err"><strong>Cannot Generate 3 Sets Yet:</strong><ul>${report.errors
      .map((e) => `<li>${escapeHtml(e)}</li>`)
      .join("")}</ul></div>`;
  }
  if (report.warnings.length) {
    html += `<div class="alert alert-warn"><strong>Verification Warnings:</strong><ul>${report.warnings
      .map((w) => `<li>${escapeHtml(w)}</li>`)
      .join("")}</ul></div>`;
  }
  if (report.mcq_checks.length) {
    const isErr = report.mcq_checks.some((c) => c.startsWith("MCQ mismatch"));
    html += `<div class="alert ${isErr ? "alert-warn" : "alert-ok"}"><strong>MCQ Cross-Check:</strong><ul>${report.mcq_checks
      .map((c) => `<li>${escapeHtml(c)}</li>`)
      .join("")}</ul></div>`;
  }
  if (parseNotes.length) {
    html += `<div class="alert alert-warn"><strong>Parser Notes:</strong><ul>${parseNotes
      .slice(0, 8)
      .map((n) => `<li>${escapeHtml(n)}</li>`)
      .join("")}</ul></div>`;
  }
  alertContainer.innerHTML = html;
}

function renderCategoryTable(categories) {
  categoryTableBody.innerHTML = categories
    .map((c) => {
      const badgeClass =
        c.status === "ok" ? "badge-ok" : c.status === "warning" ? "badge-warning" : "badge-error";
      const badgeLabel =
        c.status === "ok"
          ? "0 Repeats Ready"
          : c.status === "warning"
          ? "Partial Reuse"
          : "Insufficient";
      return `
        <tr>
          <td><strong>${escapeHtml(c.category)}</strong></td>
          <td>${c.required_per_set}</td>
          <td>${c.required_total_unique}</td>
          <td><strong>${c.available_unique}</strong></td>
          <td>${c.duplicates_removed_from_bank}</td>
          <td><span class="badge ${badgeClass}">${badgeLabel}</span></td>
        </tr>
      `;
    })
    .join("");
}

document.getElementById("bankTabs").addEventListener("click", (e) => {
  const btn = e.target.closest("[data-bank-tab]");
  if (!btn) return;
  document.querySelectorAll("[data-bank-tab]").forEach((b) => b.classList.remove("active"));
  btn.classList.add("active");
  state.activeBankTab = btn.dataset.bankTab;
  renderBankInspector();
});

function renderBankInspector() {
  if (!state.bank) return;
  const items = state.bank[state.activeBankTab] || [];
  if (!items.length) {
    bankPreviewList.innerHTML = `<p class="muted">No questions extracted in this category.</p>`;
    return;
  }

  bankPreviewList.innerHTML = items
    .map((item, idx) => {
      const unitTag = item.topic
        ? `<span class="badge badge-ok" style="margin-right:6px; font-size:0.75rem;">${escapeHtml(item.topic)}</span>`
        : "";
      let body = "";
      if (state.activeBankTab === "mcqs") {
        body = `${unitTag}<strong>${idx + 1}.</strong> ${escapeHtml(item.question)}<br>
          <span class="muted">a) ${escapeHtml(item.options[0] || "")} &nbsp;&nbsp; b) ${escapeHtml(item.options[1] || "")} &nbsp;&nbsp; c) ${escapeHtml(item.options[2] || "")} &nbsp;&nbsp; d) ${escapeHtml(item.options[3] || "")}</span><br>
          <span><strong>Ans:</strong> ${escapeHtml(item.answer_letter ? `${item.answer_letter}) ${item.answer}` : item.answer || "—")}</span>`;
      } else if (state.activeBankTab === "match_pairs") {
        body = `${unitTag}<strong>${idx + 1}.</strong> ${escapeHtml(item.column_a)} &mdash; ${escapeHtml(item.column_b)}`;
      } else {
        body = `${unitTag}<strong>${idx + 1}.</strong> ${escapeHtml(item.question)}${
          item.answer ? `<br><span><strong>Ans:</strong> ${escapeHtml(item.answer)}</span>` : ""
        }`;
      }
      const warn =
        item.warnings && item.warnings.length
          ? `<div class="preview-warn">&#9888; ${item.warnings.map(escapeHtml).join(" ")}</div>`
          : "";
      return `<div class="preview-item">${body}${warn}</div>`;
    })
    .join("");
}

async function runGenerate(seed = null) {
  if (!state.bank) return;
  const usingGemini = useGeminiGenerate.checked;
  const doingCrossCheck = aiCrossCheckBeforeGen.checked;
  generateBtn.disabled = true;
  aiCrossCheckBtn.disabled = true;
  reshuffleBtn.disabled = true;
  const origGenText = generateBtn.textContent;
  generateBtn.textContent = doingCrossCheck
    ? "AI Cross-Checking & Generating 3 Sets..."
    : usingGemini
    ? "Generating 3 Sets via Gemini API..."
    : "Generating 3 Sets...";
  try {
    const res = await fetch("/api/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        bank: state.bank,
        seed,
        use_gemini: usingGemini,
        ai_cross_check: doingCrossCheck,
        gemini_api_key: geminiApiKeyInput.value.trim() || null,
        gemini_model: geminiModelSelect.value,
      }),
    });
    if (!res.ok) throw new Error(await res.text());
    const data = await res.json();
    if (data.verified_bank) {
      state.bank = data.verified_bank;
      renderBankInspector();
    }
    state.sets = data.sets;
    state.overlap = data.overlap_summary;
    exportSection.classList.remove("hidden");

    const totalRepeats = Object.values(state.overlap).reduce((a, b) => a + b, 0);
    const modePrefix = data.used_gemini ? "Generated by Gemini API — " : "";
    const unitCounts = Object.values(data.syllabus_coverage || {}).map((u) => u.length);
    const maxUnits = unitCounts.length ? Math.max(...unitCounts) : 0;
    const coverageNote =
      maxUnits > 1
        ? ` Each set spans up to ${maxUnits} syllabus units/chapters (freshly reshuffled).`
        : " Balanced across the entire syllabus & freshly reshuffled.";
    overlapText.textContent =
      (totalRepeats === 0
        ? `${modePrefix}Zero repetition verified: all 3 sets have 100% unique questions!`
        : `${modePrefix}Generated 3 sets with minimized repetition (${totalRepeats} slot(s) reused due to Question Bank size).`) +
      coverageNote;

    if (data.quality_notes && data.quality_notes.length) {
      geminiNotesBox.innerHTML = `<div class="alert alert-ok"><strong>AI Cross-Check &amp; Exam Setter Verification Notes:</strong><ul>${data.quality_notes
        .map((n) => `<li>${escapeHtml(n)}</li>`)
        .join("")}</ul></div>`;
    } else {
      geminiNotesBox.innerHTML = "";
    }

    renderPaperPreview();
    exportSection.scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (err) {
    alert("Generation failed: " + err.message);
  } finally {
    generateBtn.disabled = false;
    aiCrossCheckBtn.disabled = false;
    reshuffleBtn.disabled = false;
    generateBtn.textContent = origGenText;
  }
}

aiCrossCheckBtn.addEventListener("click", async () => {
  if (!state.bank) return;
  aiCrossCheckBtn.disabled = true;
  generateBtn.disabled = true;
  const orig = aiCrossCheckBtn.textContent;
  aiCrossCheckBtn.textContent = "Cross-Checking with AI...";
  try {
    const res = await fetch("/api/cross-check", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        bank: state.bank,
        gemini_api_key: geminiApiKeyInput.value.trim() || null,
        gemini_model: geminiModelSelect.value,
      }),
    });
    if (!res.ok) throw new Error(await res.text());
    const data = await res.json();
    onBankLoaded(data.bank, data.report);
  } catch (err) {
    alert("AI Cross-Check failed: " + err.message);
  } finally {
    aiCrossCheckBtn.disabled = false;
    generateBtn.disabled = false;
    aiCrossCheckBtn.textContent = orig;
  }
});

generateBtn.addEventListener("click", () => runGenerate(Math.floor(Math.random() * 1000000000)));
reshuffleBtn.addEventListener("click", () => runGenerate(Math.floor(Math.random() * 1000000000)));
includeSetLabel.addEventListener("change", () => renderPaperPreview());
useOfficialTemplate.addEventListener("change", () => {
  templateMetaFields.classList.toggle("hidden", !useOfficialTemplate.checked);
  renderPaperPreview();
});
[metaCourse, metaSubtitle, metaExamTitle, metaSubject, metaSubjectCode, metaTotalMarks, metaTotalTime].forEach(
  (el) => el.addEventListener("input", () => renderPaperPreview())
);

document.getElementById("setTabs").addEventListener("click", (e) => {
  const btn = e.target.closest("[data-set-tab]");
  if (!btn) return;
  document.querySelectorAll("[data-set-tab]").forEach((b) => b.classList.remove("active"));
  btn.classList.add("active");
  state.activeSetTab = btn.dataset.setTab;
  renderPaperPreview();
});

function renderPaperPreview() {
  if (!state.sets) return;

  if (state.activeSetTab === "key") {
    paperPreview.innerHTML = state.sets
      .map((qset) => {
        const setLabel = qset.set_name.toUpperCase().replace("SET ", "SET - ");
        return `
          <div style="margin-bottom: 28px; border-bottom: 2px dashed #cbd5e1; padding-bottom: 18px;">
            <div class="paper-center-bold">ANSWER KEY &mdash; ${escapeHtml(setLabel)}</div>
            <div class="paper-center-bold">PART-A (25 Marks)</div>
            <p class="paper-p"><strong>1.0 CHOOSE THE CORRECT ANSWER:</strong></p>
            ${qset.mcqs
              .map(
                (m, i) =>
                  `<p class="paper-p">1.${i + 1} ${escapeHtml(
                    m.answer_letter && m.answer ? `${m.answer_letter}) ${m.answer}` : m.answer || "(Not provided)"
                  )}</p>`
              )
              .join("")}
            <p class="paper-p"><strong>2.0 FILL IN THE BLANKS:</strong></p>
            ${qset.fill_blanks
              .map((f, i) => `<p class="paper-p">2.${i + 1} ${escapeHtml(f.answer || "(Not provided)")}</p>`)
              .join("")}
            <p class="paper-p"><strong>3.0 MATCH THE FOLLOWING:</strong></p>
            <table class="paper-grid">
              <tr><td>A</td><td>3.1</td><td>3.2</td><td>3.3</td><td>3.4</td><td>3.5</td></tr>
              <tr><td>B</td>${qset.match_items
                .map((m) => `<td>${escapeHtml(m.correct_letter || "-")}</td>`)
                .join("")}</tr>
            </table>
          </div>
        `;
      })
      .join("");
    return;
  }

  const qset = state.sets[Number(state.activeSetTab)];
  const showLabel = includeSetLabel.checked;
  const setLabel = qset.set_name.toUpperCase().replace("SET ", "SET - ");
  const meta = getHeaderMeta();
  const templateHeaderHtml = useOfficialTemplate.checked
    ? `
    <div style="border-bottom: 1.5px solid #000; padding-bottom: 8px; margin-bottom: 12px;">
      <div class="paper-center-bold" style="margin: 0;">NETTUR TECHNICAL TRAINING FOUNDATION</div>
      <div class="paper-center-bold" style="margin: 2px 0;">${escapeHtml(meta.course)}</div>
      ${meta.subtitle ? `<div class="paper-center-bold" style="margin: 2px 0;">${escapeHtml(meta.subtitle)}</div>` : ""}
      <div class="paper-center-bold" style="margin: 2px 0 8px;">${escapeHtml(meta.exam_title)}</div>
      <div class="paper-sec-row" style="margin: 2px 0;">
        <span>SUBJECT: ${escapeHtml(meta.subject || "—")}</span>
        <span>TOTAL MARKS: ${escapeHtml(meta.total_marks)}</span>
      </div>
      <div class="paper-sec-row" style="margin: 2px 0;">
        <span>SUBJECT CODE: ${escapeHtml(meta.subject_code || "—")}</span>
        <span>TOTAL TIME: ${escapeHtml(meta.total_time)}</span>
      </div>
    </div>`
    : "";

  paperPreview.innerHTML = `
    ${templateHeaderHtml}
    ${showLabel ? `<div class="paper-center-bold">${escapeHtml(setLabel)}</div>` : ""}
    <div class="paper-center-bold">PART-A (25 Marks - 20 Min.)</div>

    <div class="paper-sec-row">
      <span>1.0 CHOOSE THE CORRECT ANSWER:</span>
      <span>(15 X 01 =15 Marks)</span>
    </div>
    ${qset.mcqs
      .map(
        (m, i) => `
      <div class="paper-q-row">
        <span>1.${i + 1} ${escapeHtml(m.question)}</span>
        <span>(&nbsp;&nbsp;&nbsp;&nbsp;)</span>
      </div>
      <div class="paper-opt-line">a) ${escapeHtml(m.options[0] || "")}&nbsp;&nbsp;&nbsp;&nbsp;b) ${escapeHtml(
          m.options[1] || ""
        )}&nbsp;&nbsp;&nbsp;&nbsp;c) ${escapeHtml(m.options[2] || "")}&nbsp;&nbsp;&nbsp;&nbsp;d) ${escapeHtml(
          m.options[3] || ""
        )}</div>
    `
      )
      .join("")}

    <div class="paper-sec-row">
      <span>2.0 FILL IN THE BLANKS:</span>
      <span>(05 X 01 = 05 Marks)</span>
    </div>
    ${qset.fill_blanks
      .map((f, i) => `<p class="paper-p">2.${i + 1} ${escapeHtml(f.question)}</p>`)
      .join("")}

    <div class="paper-sec-row">
      <span>3.0 MATCH THE FOLLOWING:</span>
      <span>(05 X 01 = 05 Marks)</span>
    </div>
    <p class="paper-p"><strong>Column A&nbsp;&nbsp;&nbsp;&nbsp;Column B</strong></p>
    ${qset.match_items
      .map(
        (m) =>
          `<p class="paper-p">${escapeHtml(m.number)} ${escapeHtml(m.column_a)} - ${escapeHtml(
            m.display_letter
          )}. ${escapeHtml(m.display_column_b)}</p>`
      )
      .join("")}
    <table class="paper-grid">
      <tr><td>A</td><td>3.1</td><td>3.2</td><td>3.3</td><td>3.4</td><td>3.5</td></tr>
      <tr><td>B</td><td></td><td></td><td></td><td></td><td></td></tr>
    </table>

    <div class="paper-center-bold">PART-B (45 Marks &ndash; 02 Hrs. 10 Min)</div>

    <div class="paper-sec-row">
      <span>1.0 ANSWER ANY TEN OF THE FOLLOWING:</span>
      <span>(10 X 02 =20 Marks)</span>
    </div>
    ${qset.two_marks
      .map((q, i) => `<p class="paper-p">1.${i + 1} ${escapeHtml(q.question)}</p>`)
      .join("")}

    <div class="paper-sec-row">
      <span>2.0 ANSWER ANY FIVE OF THE FOLLOWING:</span>
      <span>(05 X 03 =15 Marks)</span>
    </div>
    ${qset.three_marks
      .map((q, i) => `<p class="paper-p">2.${i + 1} ${escapeHtml(q.question)}</p>`)
      .join("")}

    <div class="paper-sec-row">
      <span>3.0 ANSWER THE FOLLOWING:</span>
      <span>(02 X 05 =10 Marks)</span>
    </div>
    ${qset.five_marks
      .map((q, i) => `<p class="paper-p">3.${i + 1} ${escapeHtml(q.question)}</p>`)
      .join("")}
  `;
}

async function downloadDocx(url, payload, filename) {
  const res = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (!res.ok) {
    alert("Export failed: " + (await res.text()));
    return;
  }
  const blob = await res.blob();
  const objUrl = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = objUrl;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(objUrl);
}

downloadPaperBtn.addEventListener("click", () => {
  if (!state.sets) return;
  downloadDocx(
    "/api/export/paper",
    {
      sets: state.sets,
      include_set_label: includeSetLabel.checked,
      use_template: useOfficialTemplate.checked,
      header_meta: getHeaderMeta(),
    },
    "Question_Papers_Set_A_B_C.docx"
  );
});

downloadKeyBtn.addEventListener("click", () => {
  if (!state.sets) return;
  downloadDocx(
    "/api/export/answer-key",
    {
      sets: state.sets,
      use_template: useOfficialTemplate.checked,
      header_meta: getHeaderMeta(),
    },
    "Answer_Keys_Set_A_B_C.docx"
  );
});
