/* Costed v2 — Excel task pane
   Brain: Gemini free API direct from pane. Key in localStorage only, never hardcoded.
   Default gemini-3.5-flash-lite (500 RPD), toggle gemini-3.6-flash (20 RPD).
   Agent mode: Gemini returns JSON actions; user previews, then applies. */

const MODEL_LITE = "gemini-3.5-flash-lite";
const MODEL_STRONG = "gemini-3.6-flash";
const history = []; // {role, text} multi-turn, capped
let pendingActions = null;
let attachedFile = null;
let abortCtl = null;
let lastAnswer = "";
let lastPrompt = ""; // {name, text} or {name, base64, mime}

const LIMITS = { "gemini-3.5-flash-lite": 500, "gemini-3.6-flash": 20 };
function usageData() {
  const today = new Date().toDateString();
  const u = JSON.parse(localStorage.getItem("costed_usage") || "{}");
  if (u.day !== today) return { day: today, lite: { req: 0, tok: 0 }, strong: { req: 0, tok: 0 } };
  return u;
}
function fmtTok(n) { return n >= 1000 ? (n / 1000).toFixed(1) + "K" : String(n); }
function updateCounter() {
  const u = usageData();
  const strongMode = localStorage.getItem("gemini_strong") === "1";
  const cur = strongMode ? u.strong : u.lite;
  const limit = strongMode ? LIMITS[MODEL_STRONG] : LIMITS[MODEL_LITE];
  const pct = Math.min(100, Math.round(cur.req / limit * 100));
  const left = Math.max(0, limit - cur.req);
  const el = document.getElementById("counter");
  if (el) el.textContent = "طلبات النهاردة: " + (u.lite.req + u.strong.req);
  const t = document.getElementById("usageText");
  if (t) t.textContent = pct + "% خلص · باقي " + left + " طلب";
  const bar = document.getElementById("usageBar");
  if (bar) { bar.style.width = pct + "%"; bar.style.background = pct >= 90 ? "#b3261e" : pct >= 70 ? "#e6a100" : "#107c41"; }
  const d = document.getElementById("usageDetail");
  if (d) d.textContent =
    "الخفيف: " + u.lite.req + "/500 طلب · " + fmtTok(u.lite.tok) + " توكن" +
    " | القوي: " + u.strong.req + "/20 طلب · " + fmtTok(u.strong.tok) + " توكن" +
    " | الإجمالي " + fmtTok(u.lite.tok + u.strong.tok) + " توكن النهاردة (بيتصفر كل يوم)";
}
function bumpCounter(model, tokens) {
  const u = usageData();
  const slot = model === MODEL_STRONG ? u.strong : u.lite;
  slot.req += 1; slot.tok += tokens || 0;
  localStorage.setItem("costed_usage", JSON.stringify(u));
  updateCounter();
}
function currentModel() {
  return localStorage.getItem("gemini_strong") === "1" ? MODEL_STRONG : MODEL_LITE;
}
function endpoint() {
  return "https://generativelanguage.googleapis.com/v1beta/models/" + currentModel() + ":generateContent";
}

window.addEventListener("error", (e) => { try { log("خطأ في الواجهة: " + e.message, "err"); } catch(_){} });
Office.onReady(() => {
  const keyInput = document.getElementById("key");
  const keyStatus = document.getElementById("keyStatus");
  const showKeyStatus = () => {
    const v = (localStorage.getItem("gemini_key") || "").trim();
    if (keyStatus) keyStatus.textContent = v ? "✅ محفوظ (" + v.length + " حرف)" : "مش محفوظ لسه";
  };
  const saveKeyNow = (announce) => {
    const v = keyInput.value.trim();
    if (!v) { if (announce) log("حط المفتاح الأول وبعدين دوس احفظ.", "err"); return; }
    localStorage.setItem("gemini_key", v);
    try {
      Office.context.document.settings.set("gemini_key", v);
      Office.context.document.settings.saveAsync(() => {});
    } catch (e) {}
    try {
      Office.context.roamingSettings.set("gemini_key", v);
      Office.context.roamingSettings.saveAsync((r) => {
        showKeyStatus();
        if (announce) log(r && r.status === Office.AsyncResultStatus.Succeeded
          ? "✅ اتحفظ المفتاح، مش هيطلبه تاني."
          : "اتحفظ على الجهاز، بس حفظ Office قال: " + ((r && r.error && r.error.message) || "مش معروف"));
      });
    } catch (e) { showKeyStatus(); if (announce) log("✅ اتحفظ المفتاح على الجهاز."); }
  };
  let savedKey = localStorage.getItem("gemini_key") || "";
  try {
    const roam = Office.context.roamingSettings.get("gemini_key");
    if (!savedKey && roam) savedKey = roam;
  } catch (e) {}
  try {
    const doc = Office.context.document.settings.get("gemini_key");
    if (!savedKey && doc) savedKey = doc;
  } catch (e) {}
  if (savedKey) localStorage.setItem("gemini_key", savedKey);
  keyInput.value = savedKey;
  showKeyStatus();
  ["input", "change", "paste", "blur"].forEach(ev =>
    keyInput.addEventListener(ev, () => setTimeout(() => saveKeyNow(false), 50)));
  document.getElementById("saveKey").onclick = () => saveKeyNow(true);
  const strong = document.getElementById("strong");
  strong.checked = localStorage.getItem("gemini_strong") === "1";
  strong.addEventListener("change", () => { localStorage.setItem("gemini_strong", strong.checked ? "1" : "0"); updateCounter(); });
  document.getElementById("send").onclick = () => runUnified();
  document.getElementById("stopReq").onclick = (e) => { e.preventDefault(); if (abortCtl) abortCtl.abort(); };
  async function copyRobust(text) {
    try { await navigator.clipboard.writeText(text); return true; } catch (e) {}
    try {
      const ta = document.createElement("textarea");
      ta.value = text; ta.style.position = "fixed"; ta.style.opacity = "0";
      document.body.appendChild(ta); ta.focus(); ta.select();
      const ok = document.execCommand("copy");
      ta.remove(); return !!ok;
    } catch (e) { return false; }
  }
  document.getElementById("copyLast").onclick = async (e) => {
    e.preventDefault();
    if (!lastAnswer) { log("مفيش رد لسه يتنسخ."); return; }
    const ok = await copyRobust(lastAnswer);
    log(ok ? "اتنسخ آخر رد ✅" : "النسخ التلقائي اتمنع، حدد الرد وانسخه يدويًا.", ok ? undefined : "err");
  };
  async function askFloyd() {
    const qEl = document.getElementById("prompt");
    const q = (qEl && qEl.value || lastPrompt || "").trim();
    let ctx = "";
    try { ctx = await readContext(); } catch (err) { ctx = "(معرفتش أقرأ الشيت: " + err.message + ")"; }
    const pkg = "شيّك معايا يا Floyd على شغل Costed ده:\n\nطلبي: " + (q || "(من غير طلب مكتوب)") + "\n\nآخر رد من Costed:\n" + (lastAnswer || "(لسه مفيش)") + "\n\nبيانات الشيت:\n" + String(ctx).slice(0, 6000);
    const modal = document.getElementById("floydModal");
    const ta = document.getElementById("floydText");
    const msg = document.getElementById("floydMsg");
    ta.value = pkg; modal.style.display = "block";
    const ok = await copyRobust(pkg);
    msg.textContent = ok ? "✅ اتنسخت الحزمة. الصقها عند Floyd في الشات وهيشيك عليها." : "⚠️ النسخ التلقائي اتمنع في Excel. الحزمة قدامك: حدد الكل وانسخ بـ Ctrl+C.";
    log(msg.textContent);
    ta.focus(); ta.select();
  }
  document.getElementById("askFloyd").onclick = (e) => { e.preventDefault(); askFloyd(); };
  const closeFloyd = () => { document.getElementById("floydModal").style.display = "none"; };
  document.getElementById("floydClose").onclick = closeFloyd;
  const floydCloseX = document.getElementById("floydCloseX");
  if (floydCloseX) floydCloseX.onclick = closeFloyd;
  const floydModalEl = document.getElementById("floydModal");
  if (floydModalEl) floydModalEl.onclick = (e) => { if (e.target === floydModalEl) closeFloyd(); };
  document.getElementById("floydSelect").onclick = () => { const ta = document.getElementById("floydText"); ta.focus(); ta.select(); };
  document.getElementById("floydCopy").onclick = async () => {
    const ta = document.getElementById("floydText");
    document.getElementById("floydMsg").textContent = await copyRobust(ta.value)
      ? "✅ اتنسخت. الصقها عند Floyd." : "⚠️ لسه ممنوع. حدد الكل وانسخ بـ Ctrl+C.";
  };
  document.getElementById("copyUsage").onclick = async (e) => {
    e.preventDefault();
    const u = usageData();
    const txt = JSON.stringify({ date: new Date().toISOString().slice(0,10), liteReq: u.lite.req, liteTok: u.lite.tok, strongReq: u.strong.req, strongTok: u.strong.tok });
    log(await copyRobust(txt) ? "اتنسخ الاستخدام، الصقه في Space التوكنز ✅" : txt);
  };
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") { const m = document.getElementById("floydModal"); if (m && m.style.display !== "none" && m.style.display !== "") { e.preventDefault(); m.style.display = "none"; return; } }
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") { e.preventDefault(); runUnified(); }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") { e.preventDefault(); document.getElementById("prompt").focus(); }
    if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === "f") { e.preventDefault(); askFloyd(); }
  });
  const renderHistory = () => {
    const el = document.getElementById("historyList"); if (!el) return;
    const lines = (localStorage.getItem("costed_edit_history") || "").split("\n").filter(Boolean).slice(-15).reverse();
    el.textContent = lines.length ? lines.join("\n") : "لسه مفيش تعديلات متسجلة.";
    el.style.whiteSpace = "pre-wrap";
  };
  renderHistory();
  setInterval(renderHistory, 5000);
  document.getElementById("regen").onclick = (e) => {
    e.preventDefault();
    if (!lastPrompt) { log("مفيش طلب سابق."); return; }
    document.getElementById("prompt").value = lastPrompt; runUnified();
  };
  const promptEl = document.getElementById("prompt");
  const grow = () => { promptEl.style.height = "auto"; promptEl.style.height = Math.min(220, Math.max(96, promptEl.scrollHeight)) + "px"; };
  promptEl.addEventListener("input", grow); grow();
  promptEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey && localStorage.getItem("costed_enter") !== "0") { e.preventDefault(); runUnified(); }
  });
  document.querySelectorAll(".quick .chip[data-q]").forEach(c => c.onclick = () => {
    document.getElementById("prompt").value = c.dataset.q; runUnified();
  });
  document.getElementById("mic").onclick = voiceRun;
  const standing = document.getElementById("standing");
  standing.value = localStorage.getItem("gemini_standing") || "";
  standing.addEventListener("change", () => localStorage.setItem("gemini_standing", standing.value.trim()));
  const memoryEl = document.getElementById("memory");
  memoryEl.value = localStorage.getItem("costed_memory") || "";
  memoryEl.addEventListener("input", () => localStorage.setItem("costed_memory", memoryEl.value.trim()));
  const skill = document.getElementById("skill");
  skill.value = localStorage.getItem("gemini_skill") || "";
  skill.addEventListener("change", () => localStorage.setItem("gemini_skill", skill.value));
  const web = document.getElementById("web");
  web.checked = localStorage.getItem("gemini_web") === "1";
  web.addEventListener("change", () => localStorage.setItem("gemini_web", web.checked ? "1" : "0"));
  const bind = (id, key, prop, apply) => {
    const el = document.getElementById(id); if (!el) return;
    const saved = localStorage.getItem(key);
    if (saved !== null) el[prop] = prop === "checked" ? saved === "1" : saved;
    if (apply) apply(el);
    el.addEventListener("change", () => { localStorage.setItem(key, prop === "checked" ? (el.checked ? "1" : "0") : el.value); if (apply) apply(el); });
    el.addEventListener("input", () => { localStorage.setItem(key, prop === "checked" ? (el.checked ? "1" : "0") : el.value); if (apply) apply(el); });
  };
  bind("lang", "costed_lang", "value");
  bind("previewToggle", "costed_preview", "checked");
  bind("enterSend", "costed_enter", "checked");
  bind("fontSize", "costed_font", "value", el => { document.body.style.fontSize = el.value + "px"; });
  bind("showUsage", "costed_showusage", "checked", el => {
    const u = document.getElementById("usage"); if (u) u.style.display = el.checked ? "block" : "none";
  });
  bind("accent", "costed_accent", "value", el => {
    const colors = { green: "#107c41", navy: "#1b3a6b", purple: "#6a1b9a", dark: "#212121" };
    const c = colors[el.value] || colors.green;
    document.querySelector(".send").style.background = c;
    document.querySelector("header").style.background = "linear-gradient(135deg," + c + "," + c + "dd)";
  });
  bind("temp", "costed_temp", "value", el => {
    const v = Number(el.value);
    document.getElementById("tempVal").textContent = v <= 2 ? "(دقة عالية)" : v <= 6 ? "(متوازن)" : "(إبداع أكتر)";
  });
  const fileInput = document.getElementById("file");
  document.getElementById("attach").onclick = () => fileInput.click();
  fileInput.onchange = async () => {
    const f = fileInput.files[0];
    if (!f) return;
    if (/\.xlsx?$/i.test(f.name) && window.XLSX) {
      const wb = XLSX.read(await f.arrayBuffer(), { type: "array" });
      const parts = wb.SheetNames.slice(0, 10).map(n =>
        "Sheet " + n + ": " + JSON.stringify(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1 }).slice(0, 500)));
      attachedFile = { name: f.name, text: parts.join("\n\n").slice(0, 120000) };
    } else if (f.type === "application/pdf") {
      const buf = await f.arrayBuffer();
      let bin = ""; const bytes = new Uint8Array(buf);
      for (let i = 0; i < bytes.length; i += 8192) bin += String.fromCharCode(...bytes.subarray(i, i + 8192));
      attachedFile = { name: f.name, base64: btoa(bin), mime: "application/pdf" };
    } else {
      attachedFile = { name: f.name, text: (await f.text()).slice(0, 60000) };
    }
    document.getElementById("filehint").textContent = "📎 مرفق: " + f.name + " (هيتقرأ مع طلبك الجاي)";
    log("اترفق ملف: " + f.name + ". اكتب طلبك عنه.");
  };
  document.getElementById("test").onclick = async () => {
    const busy = log("بيختبر الاتصال بـ " + currentModel() + "…");
    try {
      const r = await askGemini("Reply with one short Arabic sentence.", "قول: الاتصال شغال");
      log("✅ " + r);
    } catch (e) { log("❌ " + e.message, "err"); }
    finally { busy.remove(); }
  };
  document.getElementById("clearChat").onclick = () => {
    history.length = 0;
    document.getElementById("chat").innerHTML = "";
    log("اتمسحت المحادثة، نبدأ من جديد.");
  };
  const darkBtn = document.getElementById("dark");
  if (localStorage.getItem("gemini_dark") === "1") document.body.classList.add("dark");
  darkBtn.onclick = () => {
    document.body.classList.toggle("dark");
    localStorage.setItem("gemini_dark", document.body.classList.contains("dark") ? "1" : "0");
  };
  updateCounter();
  log("أهلًا يا أحمد 👋 إصدار 29. حدّد خلايا واكتب أو اتكلم، وأنا أفهم ده سؤال ولا تنفيذ. أي تعديل هعرضه عليك الأول قبل ما يتنفذ.");
});

/* ---------- voice input (Arabic) ---------- */
let recognizer = null;
let recording = false;
function voiceRun() {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  const btn = document.getElementById("mic");
  if (!SR) { log("المتصفح اللي شغال بيه Excel مش بيدعم التعرف على الصوت. جرّب تحديث Office أو اكتب الطلب.", "err"); return; }
  if (recording && recognizer) { recording = false; recognizer.stop(); return; }
  const rec = new SR();
  recognizer = rec;
  rec.lang = "ar-EG";
  rec.continuous = true;
  rec.interimResults = true;
  recording = true;
  btn.textContent = "⏹"; btn.classList.add("recording");
  btn.title = "دوس تاني عشان توقف التسجيل";
  log("🎤 بسمعك… اتكلم براحتك، ولما تخلص دوس زر المايك تاني. مش هيتبعت لوحده.");
  let finalText = document.getElementById("prompt").value;
  rec.onresult = (e) => {
    let interim = "";
    for (let i = e.resultIndex; i < e.results.length; i++) {
      const r = e.results[i];
      if (r.isFinal) finalText += (finalText && !finalText.endsWith(" ") ? " " : "") + r[0].transcript.trim();
      else interim += r[0].transcript;
    }
    document.getElementById("prompt").value = finalText + (interim ? " " + interim : "");
  };
  rec.onerror = (e) => {
    if (e.error === "no-speech" || e.error === "aborted") return;
    log("خطأ في المايك: " + e.error + (e.error === "not-allowed" ? " — اسمح للمايك من إعدادات Windows/Excel" : e.error === "network" ? " — التعرف على الصوت محتاج نت" : ""), "err");
    recording = false;
    btn.textContent = "🎤"; btn.classList.remove("recording"); btn.title = "اتكلم"; recognizer = null;
  };
  rec.onend = () => {
    if (recording) { try { rec.start(); return; } catch (e) { /* fall through */ } }
    btn.textContent = "🎤"; btn.classList.remove("recording");
    btn.title = "اتكلم";
    recognizer = null;
    const text = document.getElementById("prompt").value.trim();
    if (text) log("خلص التسجيل. راجع الكلام ودوس ➤ عشان يتبعت، أو كمّل كتابة.");
  };
  try { rec.start(); }
  catch (e) { recording = false; btn.textContent = "🎤"; log("المايك مش بيبدأ: " + e.message, "err"); }
}

function log(text, cls) {
  const chat = document.getElementById("chat");
  const div = document.createElement("div");
  div.className = "msg " + (cls || "ai");
  div.textContent = text;
  // clickable cell citations like [B2] or [Sheet1!C42]
  const refs = [...new Set((text.match(/\[([A-Za-z0-9_ ]+!)?\$?[A-Z]{1,3}\$?\d+\]/g) || [])
    .map(s => s.slice(1, -1)))];
  for (const ref of refs.slice(0, 8)) {
    const b = document.createElement("button");
    b.textContent = "↗ " + ref;
    b.className = "chip";
    b.style.margin = "4px 2px 0";
    b.onclick = () => Excel.run(async (ctx) => {
      const parts = ref.split("!");
      const ws = parts.length > 1
        ? ctx.workbook.worksheets.getItem(parts[0].trim())
        : ctx.workbook.worksheets.getActiveWorksheet();
      ws.activate();
      ws.getRange(parts[parts.length - 1]).select();
      await ctx.sync();
    }).catch(e => log("معرفش أوصل لـ " + ref + ": " + e.message, "err"));
    div.appendChild(document.createElement("br"));
    div.appendChild(b);
  }
  chat.appendChild(div);
  chat.scrollTop = chat.scrollHeight;
  return div;
}

/* ---------- reading context ---------- */
async function readContext() {
  const scope = document.getElementById("scope").value;
  if (scope === "none") return "";
  if (scope === "workbook") {
    return Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      sheets.load("items/name");
      await ctx.sync();
      const parts = ["Workbook map: " + sheets.items.map(w=>w.name).join(", ") + (sheets.items.length>20 ? " [first 20 sheets read]" : "")];
      for (const ws of sheets.items.slice(0, 20)) {
        const used = ws.getUsedRangeOrNullObject();
        used.load(["address", "values", "formulas", "rowCount", "columnCount", "isNullObject"]);
        await ctx.sync();
        if (used.isNullObject) { parts.push("Sheet " + ws.name + ": empty"); continue; }
        const vals = used.values.slice(0, 800).map(r => r.slice(0, 40));
        parts.push("Sheet: " + ws.name + " Range: " + used.address +
          " (" + used.rowCount + "x" + used.columnCount + ")\nValues: " + JSON.stringify(vals) +
          "\nFormulas: " + JSON.stringify(used.formulas.slice(0, 800).map(r => r.slice(0, 40))));
      }
      return parts.join("\n\n");
    });
  }
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    let range;
    if (scope === "sheet") {
      range = sheet.getUsedRangeOrNullObject();
      range.load(["address", "values", "formulas", "rowCount", "columnCount", "isNullObject"]);
      await ctx.sync();
      if (range.isNullObject) return "Sheet " + sheet.name + " is empty.";
    } else {
      range = ctx.workbook.getSelectedRange();
      range.load(["address", "values", "formulas", "rowCount", "columnCount"]);
      await ctx.sync();
    }
    const MAXR = 1000, MAXC = 40;
    const vals = range.values.slice(0, MAXR).map(r => r.slice(0, MAXC));
    const truncated = range.rowCount > MAXR || range.columnCount > MAXC;
    return "Sheet: " + sheet.name + "\nRange: " + range.address +
      " (" + range.rowCount + "x" + range.columnCount + ")" +
      (truncated ? " [truncated to first " + MAXR + " rows x " + MAXC + " cols]" : "") +
      "\nValues (JSON rows): " + JSON.stringify(vals) +
      "\nFormulas: " + JSON.stringify(range.formulas.slice(0, MAXR).map(r => r.slice(0, MAXC)));
  });
}

async function selectedAddress() {
  return Excel.run(async (ctx) => {
    const r = ctx.workbook.getSelectedRange();
    r.load(["address", "rowCount", "columnCount"]);
    await ctx.sync();
    return r.address.split("!").pop();
  });
}

/* ---------- Gemini ---------- */
async function askGemini(systemPrompt, userPrompt) {
  let key = ((document.getElementById("key")||{}).value || localStorage.getItem("gemini_key") || "").trim();
  if (!key) { try { key = (Office.context.roamingSettings.get("gemini_key") || "").trim(); } catch (e) {} }
  if (key) localStorage.setItem("gemini_key", key);
  if (!key) throw new Error("حط مفتاح Gemini API الأول: افتح ⚙️ الإعدادات تحت والصقه هناك.");
  const standing = (localStorage.getItem("gemini_standing") || "").trim();
  if (standing) systemPrompt += "\nStanding instructions from Ahmed (always follow): " + standing;
  const SKILLS = {
    cost: "Skill: cost control. BOQ unit-rate analysis, EVM (CPI/SPI/EAC), variance drivers, S-curves. Flag cost overruns with size and effect.",
    ipc: "Skill: IPC audit. Check quantities x rates, cumulative vs previous, deductions, retention, advance recovery. Flag any mismatch with cell refs.",
    fidic: "Skill: FIDIC Red Book 1999/2017, variations, claims, EOT. Cite clause numbers, distinguish entitlement from quantum."
  };
  const langPref = localStorage.getItem("costed_lang") || "auto";
  if (langPref === "ar") systemPrompt += "\nAlways reply in Egyptian Arabic.";
  if (langPref === "en") systemPrompt += "\nAlways reply in English.";
  const mem = (localStorage.getItem("costed_memory") || "").trim();
  const hist = (localStorage.getItem("costed_edit_history") || "").trim();
  if (hist) systemPrompt += "\nAhmed's past edits/requests in Costed (learn his style, apply same preferences):\n" + hist.split("\n").slice(-30).join("\n");
  if (mem) systemPrompt += "\nProject memory (always apply): " + mem;
  const skill = SKILLS[localStorage.getItem("gemini_skill")];
  if (skill) systemPrompt += "\n" + skill;
  const contents = history.slice(-8).map(h => ({ role: h.role, parts: [{ text: h.text }] }));
  const parts = [{ text: userPrompt }];
  if (attachedFile) {
    if (attachedFile.base64) parts.push({ inlineData: { mimeType: attachedFile.mime, data: attachedFile.base64 } });
    else parts.push({ text: "Attached file " + attachedFile.name + ":\n" + attachedFile.text });
  }
  contents.push({ role: "user", parts });
  const body = {
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents,
      generationConfig: { temperature: Number(localStorage.getItem("costed_temp") || 2) / 10, maxOutputTokens: 8192,
        responseMimeType: window.__jsonMode ? "application/json" : undefined }
    };
  if (localStorage.getItem("gemini_web") === "1" && !window.__jsonMode) body.tools = [{ google_search: {} }];
  const models = [currentModel(), currentModel() === MODEL_LITE ? MODEL_STRONG : MODEL_LITE];
  let lastErr = null;
  for (const model of models) {
    for (let attempt = 0; attempt < 2; attempt++) {
      let res;
      try {
        abortCtl = new AbortController();
        const stopLink = document.getElementById("stopReq"); if (stopLink) stopLink.style.display = "inline";
        res = await fetch("https://generativelanguage.googleapis.com/v1beta/models/" + model + ":generateContent", {
          signal: abortCtl.signal,
          method: "POST",
          headers: { "Content-Type": "application/json", "x-goog-api-key": key },
          body: JSON.stringify(body)
        });
      } catch (netErr) {
        if (netErr.name === "AbortError") throw new Error("وقفت الطلب بنفسك.");
        lastErr = new Error("مفيش اتصال بالإنترنت أو الشبكة حاجبة Gemini: " + netErr.message);
        continue;
      } finally {
        const sl = document.getElementById("stopReq"); if (sl) sl.style.display = "none";
      }
      if (res.ok) {
        const data = await res.json();
        const cand = (data.candidates || [])[0];
        const text = cand && cand.content && cand.content.parts
          ? cand.content.parts.map(p => p.text || "").join("\n").trim() : "";
        if (!text) {
          const reason = (data.promptFeedback && data.promptFeedback.blockReason) ||
            (cand && cand.finishReason) || "رد فاضي";
          throw new Error("Gemini مردش بنص (" + reason + "). جرّب تصيغ الطلب تاني.");
        }
        if (model !== currentModel()) log("ℹ️ الموديل الأساسي مردش، استخدمت الموديل البديل " + model);
        bumpCounter(model, (data.usageMetadata && data.usageMetadata.totalTokenCount) || 0);
        history.push({ role: "user", text: userPrompt.slice(0, 2000) });
        history.push({ role: "model", text: text.slice(0, 4000) });
        attachedFile = null;
        const fh = document.getElementById("filehint"); if (fh) fh.textContent = "";
        return text;
      }
      const errBody = await res.text();
      if (res.status === 429) { lastErr = new Error("خلصت حصة " + model + " (429)، بجرب البديل…"); break; }
      if (res.status === 400 && body.tools) { delete body.tools; lastErr = new Error("بحث الويب مش متاح، بجرب من غيره"); continue; }
      if (res.status === 404 || res.status === 400) { lastErr = new Error("الموديل " + model + " مش متاح (" + res.status + ")"); break; }
      if (res.status >= 500 && attempt === 0) { lastErr = new Error("Gemini واقع مؤقتًا (" + res.status + ")"); continue; }
      throw new Error("Gemini error " + res.status + ": " + errBody.slice(0, 300));
    }
  }
  throw lastErr || new Error("معرفش أوصل لـ Gemini");
}

const SYSTEM_CHAT = [
  "You are an AI assistant inside Excel for a cost control engineer (BOQ, IPC, variance, FIDIC).",
  "Reply in Egyptian Arabic unless asked otherwise. Be concise and concrete.",
  "Numbers: cite source cells in square brackets like [B2] or [Sheet1!C42] so they are clickable, tag [VERIFIED] from sheet or [ESTIMATE] with assumption.",
  "Never invent values not in the provided data. Flag discrepancies with size and effect."
].join("\n");

const SYSTEM_AGENT = [
  "You are an Excel agent for a cost control engineer. You receive sheet data and a request.",
  "Reply ONLY with JSON, no markdown fences, in this shape:",
  '{"note":"short Arabic summary of what will happen","actions":[ ... ]}',
  "Allowed actions:",
  '{"type":"setCells","range":"B2:D5","values":[[1,2,3],[4,5,6]]}  // 2D values, strings starting with = are formulas',
  '{"type":"addTable","range":"A1:D10","name":"VarianceTable"}  // turn range into a styled Excel Table (first row headers)',
  '{"type":"addChart","chartType":"column|bar|line|pie","dataRange":"A1:C10","title":"..."}',
  '{"type":"format","range":"A1:D1","fill":"#107C41","fontColor":"#FFFFFF","bold":true,"numberFormat":"#,##0.00","alignment":"center"}',
  '{"type":"newSheet","name":"Report","values":[["...","..."]]}',
  '{"type":"sort","range":"A1:D10","column":2,"ascending":false}  // column is 0-based inside range, header row kept',
  '{"type":"freeze","rows":1,"cols":0}',
  '{"type":"autofit","range":"A:D"}',
  '{"type":"clear","range":"F1:H10"}',
  '{"type":"filter","range":"A1:D10"}  // auto-filter on header row',
  '{"type":"conditional","range":"D2:D50","operator":"greaterThan","value":10,"fill":"#FCE4E4","fontColor":"#8B1A1A"}',
  '{"type":"dropdown","range":"E2:E50","options":["مدفوع","مستحق","متأخر"]}  // data validation list',
  '{"type":"pivot","sourceRange":"A1:D100","destination":"F1","name":"Pivot1"}  // pivot table from source data',
  '{"type":"insertRows","at":5,"count":2} / {"type":"deleteRows","range":"5:6"} / {"type":"insertCols","at":"C","count":1} / {"type":"deleteCols","range":"C:D"}',
  '{"type":"removeDuplicates","range":"A1:D100","columns":[0,1]}  // 0-based columns, header kept',
  '{"type":"findReplace","find":"old","replace":"new"}  // whole active sheet values',
  '{"type":"renameSheet","name":"New Name"} / {"type":"borders","range":"A1:D10"} / {"type":"columnWidth","range":"A:D","width":18}',
  '{"type":"printSetup","orientation":"landscape","fitToPage":true} / {"type":"mergeCenter","range":"A1:D1"}  // center across selection',
  '{"type":"duplicateSheet","name":"Scenario"} / {"type":"cleanData","range":"A1:D100"}  // trim spaces, text-numbers to numbers',
  '{"type":"printArea","range":"A1:F50","titleRows":"1:1"}',
  '{"type":"tabColor","color":"#107C41"} / {"type":"hideSheet","hidden":true} / {"type":"protectSheet"} / {"type":"addNote","cell":"B2","text":"ملحوظة"}',
  '{"type":"rowHeight","rows":"1:1","height":30} / {"type":"wrapText","range":"A1:D10"} / {"type":"sparkline","range":"F2","source":"B2:E2"}',
  "Rules: use real addresses from the data given. Prefer formulas over hard values for totals/variance.",
  "You can do EVERYTHING: beautify, rebuild tables, charts, pivots, clean, search the data, audit, summarize, restructure. Combine many actions in one reply when needed. Search all provided sheets for the requested item and cite its cell.",
  "Center Across Selection instead of merged cells. Never delete data unless explicitly asked.",
  "If the request cannot be done with these actions, return actions:[] and explain in note (Arabic)."
].join("\n");

/* ---------- applying actions ---------- */
async function applyActions(actions) {
  const errors = [];
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    for (const a of actions) {
      try {
      if (a.type === "setCells") {
        const anchor = sheet.getRange(a.range);
        anchor.load(["rowIndex", "columnIndex"]);
        await ctx.sync();
        const vals = (a.values || []).map(r => Array.isArray(r) ? r : [r]);
        if (!vals.length) continue;
        const cols = Math.max(...vals.map(r => r.length));
        vals.forEach(r => { while (r.length < cols) r.push(null); });
        const range = sheet.getRangeByIndexes(anchor.rowIndex, anchor.columnIndex, vals.length, cols);
        const formulas = vals.map(row => row.map(v => (typeof v === "string" && v.startsWith("=")) ? v : null));
        const hasFormula = formulas.some(r => r.some(f => f));
        if (hasFormula) {
          // write values first, then overwrite formula cells
          range.values = vals.map(row => row.map(v => (typeof v === "string" && v.startsWith("=")) ? null : v));
          await ctx.sync();
          for (let i = 0; i < vals.length; i++)
            for (let j = 0; j < vals[i].length; j++)
              if (formulas[i][j]) range.getCell(i, j).formulas = [[formulas[i][j]]];
        } else {
          range.values = vals;
        }
      } else if (a.type === "addTable") {
        const table = sheet.tables.add(a.range, true);
        if (a.name) { let n = a.name.replace(/[^A-Za-z0-9_]/g, "_"); if (/^[0-9]/.test(n)) n = "T_" + n;
          try { table.name = n; } catch (e) { /* duplicate name, keep default */ } }
        table.style = "TableStyleMedium9";
      } else if (a.type === "addChart") {
        const types = { column: "ColumnClustered", bar: "BarClustered", line: "Line", pie: "Pie" };
        const chart = sheet.charts.add(types[a.chartType] || "ColumnClustered", sheet.getRange(a.dataRange), "Auto");
        if (a.title) chart.title.text = a.title;
        chart.legend.position = "Bottom";
      } else if (a.type === "format") {
        const range = sheet.getRange(a.range);
        if (a.fill) range.format.fill.color = a.fill;
        if (a.fontColor) range.format.font.color = a.fontColor;
        if (a.bold !== undefined) range.format.font.bold = !!a.bold;
        if (a.numberFormat) { range.load(["rowCount","columnCount"]); await ctx.sync();
          range.numberFormat = Array.from({length: range.rowCount}, () => Array(range.columnCount).fill(a.numberFormat)); }
        if (a.alignment) range.format.horizontalAlignment =
          ({center:"Center",left:"Left",right:"Right",justify:"Justify"})[String(a.alignment).toLowerCase()] || "Center";
      } else if (a.type === "newSheet") {
        let wsName = (a.name || "AI Report").slice(0, 31);
        const existing = ctx.workbook.worksheets.getItemOrNullObject(wsName);
        await ctx.sync();
        if (!existing.isNullObject) wsName = (wsName.slice(0, 24) + " " + new Date().toTimeString().slice(0, 8)).slice(0, 31);
        const ws = ctx.workbook.worksheets.add(wsName);
        if (a.values && a.values.length) {
          const rows = a.values.length, cols = Math.max(...a.values.map(r => r.length));
          const padded = a.values.map(r => r.concat(Array(cols - r.length).fill(null)));
          ws.getRangeByIndexes(0, 0, rows, cols).values =
            padded.map(row => row.map(v => (typeof v === "string" && v.startsWith("=")) ? null : v));
          for (let i = 0; i < rows; i++)
            for (let j = 0; j < cols; j++)
              if (typeof padded[i][j] === "string" && padded[i][j].startsWith("="))
                ws.getRangeByIndexes(i, j, 1, 1).formulas = [[padded[i][j]]];
          ws.getUsedRange().format.autofitColumns();
        }
        ws.activate();
      } else if (a.type === "sort") {
        sheet.getRange(a.range).sort.apply([{ key: a.column || 0, ascending: a.ascending !== false }], true);
      } else if (a.type === "freeze") {
        if ((a.rows || 0) + (a.cols || 0) > 0) sheet.freezePanes.freezeAt(sheet.getRangeByIndexes(a.rows || 0, a.cols || 0, 1, 1));
      } else if (a.type === "autofit") {
        sheet.getRange(a.range).format.autofitColumns();
      } else if (a.type === "clear") {
        sheet.getRange(a.range).clear();
      } else if (a.type === "filter") {
        sheet.autoFilter.apply(sheet.getRange(a.range));
      } else if (a.type === "conditional") {
        const cf = sheet.getRange(a.range).conditionalFormats.add("CellValue");
        cf.cellValue.rule = { formula1: String(a.value), operator: a.operator || "greaterThan" };
        if (a.fill) cf.cellValue.format.fill.color = a.fill;
        if (a.fontColor) cf.cellValue.format.font.color = a.fontColor;
      } else if (a.type === "dropdown") {
        sheet.getRange(a.range).dataValidation.rule = {
          list: { inCellDropDown: true, source: '"' + (a.options || []).map(o => String(o).replace(/,/g, "،")).join(",") + '"' }
        };
      } else if (a.type === "insertRows") {
        sheet.getRange((a.at || 1) + ":" + (a.at || 1)).insert("Down");
        if ((a.count || 1) > 1) for (let i = 1; i < a.count; i++)
          sheet.getRange((a.at || 1) + ":" + (a.at || 1)).insert("Down");
      } else if (a.type === "deleteRows") {
        sheet.getRange(a.range).delete("Up");
      } else if (a.type === "insertCols") {
        const col = a.at || "A";
        for (let i = 0; i < (a.count || 1); i++) sheet.getRange(col + ":" + col).insert("Right");
      } else if (a.type === "deleteCols") {
        sheet.getRange(a.range).delete("Left");
      } else if (a.type === "removeDuplicates") {
        sheet.getRange(a.range).removeDuplicates(a.columns || [0], true);
      } else if (a.type === "findReplace") {
        const used = sheet.getUsedRangeOrNullObject();
        used.load(["values", "isNullObject"]);
        await ctx.sync();
        if (!used.isNullObject) {
          used.values = used.values.map(row => row.map(v =>
            typeof v === "string" ? v.split(a.find).join(a.replace) : v));
        }
      } else if (a.type === "renameSheet") {
        sheet.name = String(a.name || "Sheet").slice(0, 31);
      } else if (a.type === "borders") {
        const r = sheet.getRange(a.range);
        ["EdgeTop","EdgeBottom","EdgeLeft","EdgeRight","InsideHorizontal","InsideVertical"]
          .forEach(side => { const b = r.format.borders.getItem(side); b.style = "Continuous"; b.color = "#B9D8C4"; });
      } else if (a.type === "columnWidth") {
        sheet.getRange(a.range).format.columnWidth = a.width || 16;
      } else if (a.type === "printSetup") {
        sheet.pageSetup.orientation = a.orientation === "portrait" ? "Portrait" : "Landscape";
        if (a.fitToPage) { sheet.pageSetup.fitToPage = true; sheet.pageSetup.fitToWidth = 1; sheet.pageSetup.fitToHeight = 0; }
      } else if (a.type === "mergeCenter") {
        const r = sheet.getRange(a.range);
        r.format.horizontalAlignment = "CenterAcrossSelection";
      } else if (a.type === "duplicateSheet") {
        const copy = sheet.copy("After", sheet);
        if (a.name) { try { copy.name = String(a.name).slice(0, 31); } catch (e) {} }
        copy.activate();
      } else if (a.type === "cleanData") {
        const r = sheet.getRange(a.range);
        r.load("values"); await ctx.sync();
        r.values = r.values.map(row => row.map(v => {
          if (typeof v !== "string") return v;
          const t = v.trim().replace(/\s+/g, " ");
          const n = Number(t.replace(/,/g, ""));
          return t !== "" && !isNaN(n) && /^[\d,.-]+$/.test(t) ? n : t;
        }));
      } else if (a.type === "printArea") {
        sheet.pageSetup.printArea = a.range;
        if (a.titleRows) sheet.pageSetup.printTitleRows = a.titleRows;
        sheet.pageSetup.fitToPage = true; sheet.pageSetup.fitToWidth = 1; sheet.pageSetup.fitToHeight = 0;
      } else if (a.type === "tabColor") {
        sheet.tabColor = a.color || "#107C41";
      } else if (a.type === "hideSheet") {
        sheet.visibility = a.hidden ? Excel.SheetVisibility.hidden : Excel.SheetVisibility.visible;
      } else if (a.type === "protectSheet") {
        sheet.protection.protect();
      } else if (a.type === "addNote") {
        const cell = sheet.getRange(a.cell);
        try { ctx.workbook.comments.add(cell, String(a.text || "")); }
        catch (e) { cell.values = [[String(a.text || "")]]; }
      } else if (a.type === "rowHeight") {
        const parts = String(a.rows || "1:1").split(":");
        const start = parseInt(parts[0]) || 1, end = parseInt(parts[1]) || start;
        for (let r = start; r <= end; r++) sheet.getRange("A" + r).format.rowHeight = a.height || 30;
      } else if (a.type === "wrapText") {
        const r = sheet.getRange(a.range);
        r.format.wrapText = true; r.format.verticalAlignment = "Center";
      } else if (a.type === "sparkline") {
        if (sheet.sparklineGroups && sheet.sparklineGroups.add) {
          sheet.sparklineGroups.add(Excel.SparklineType.line, sheet.getRange(a.source), sheet.getRange(a.range));
        } else throw new Error("Sparklines مش متاحة في نسخة Excel دي");
      } else if (a.type === "pivot") {
        if (!sheet.pivotTables || !sheet.pivotTables.add)
          throw new Error("نسخة Excel دي مش بتدعم إنشاء Pivot من الإضافة");
        sheet.pivotTables.add(a.name || "Pivot1", sheet.getRange(a.sourceRange),
          sheet.getRange(a.destination || "F1"));
      }
      await ctx.sync();
      } catch (e) { errors.push((a.type || "?") + ": " + e.message); }
    }
  });
  if (errors.length) throw new Error("في خطوات فشلت: " + errors.join(" | "));
}

async function auditLog(actions) {
  try {
    await Excel.run(async (ctx) => {
      let ws = ctx.workbook.worksheets.getItemOrNullObject("AI Log");
      await ctx.sync();
      if (ws.isNullObject) {
        ws = ctx.workbook.worksheets.add("AI Log");
        ws.getRange("A1:C1").values = [["الوقت", "الموديل", "الإجراء"]];
        ws.getRange("A1:C1").format.font.bold = true;
      }
      const used = ws.getUsedRangeOrNullObject();
      used.load("rowCount");
      await ctx.sync();
      const start = used.isNullObject ? 1 : used.rowCount;
      const now = new Date().toLocaleString("ar-EG");
      const rows = actions.map(a => [now, currentModel(), JSON.stringify(a).slice(0, 500)]);
      ws.getRangeByIndexes(start, 0, rows.length, 3).values = rows;
      await ctx.sync();
    });
  } catch (e) { /* audit log is best-effort */ }
}

function describeActions(actions) {
  const names = { setCells: "كتابة خلايا", addTable: "إنشاء جدول", addChart: "رسم بياني",
    format: "تنسيق", newSheet: "شيت جديد", sort: "فرز", freeze: "تجميد", autofit: "ضبط عرض", clear: "مسح",
    filter: "فلتر", conditional: "تنسيق شرطي", dropdown: "قائمة منسدلة", pivot: "Pivot Table",
    insertRows: "إدراج صفوف", deleteRows: "حذف صفوف", insertCols: "إدراج أعمدة", deleteCols: "حذف أعمدة",
    removeDuplicates: "إزالة تكرار", findReplace: "بحث واستبدال", renameSheet: "إعادة تسمية شيت",
    borders: "حدود", columnWidth: "عرض أعمدة", printSetup: "إعداد طباعة", mergeCenter: "توسيط عنوان", duplicateSheet: "نسخ الشيت", cleanData: "تنظيف بيانات", printArea: "منطقة طباعة", tabColor: "لون الشيت", hideSheet: "إخفاء شيت", protectSheet: "حماية شيت", addNote: "ملحوظة", rowHeight: "ارتفاع صفوف", wrapText: "لف نص", sparkline: "رسم مصغر" };
  return actions.map((a, i) => (i + 1) + ". " + (names[a.type] || a.type) +
    (a.range ? " على " + a.range : "") + (a.dataRange ? " من " + a.dataRange : "") +
    (a.name ? " باسم " + a.name : "") + (a.title ? " بعنوان " + a.title : "")).join("\n");
}

async function showPreview(note, actions) {
  if (localStorage.getItem("costed_preview") === "0") {
    try { await applyActions(actions); await auditLog(actions); log("تم التنفيذ ✅ (المعاينة مقفولة من الإعدادات) Ctrl+Z بيرجع أي خطوة."); }
    catch (e) { log("خطأ في التنفيذ: " + e.message, "err"); }
    return;
  }
  pendingActions = actions;
  const box = document.getElementById("preview");
  box.style.display = "block";
  box.textContent = "";
  const p = document.createElement("div");
  p.textContent = "معاينة قبل التنفيذ:\n" + (note || "") + "\n" + describeActions(actions);
  box.appendChild(p);
  const row = document.createElement("div"); row.className = "row";
  const apply = document.createElement("button"); apply.textContent = "نفّذ";
  const cancel = document.createElement("button"); cancel.textContent = "إلغاء"; cancel.className = "warn";
  apply.onclick = async () => {
    box.style.display = "none";
    try {
      await applyActions(pendingActions);
      await auditLog(pendingActions);
      log("تم التنفيذ ✅ راجع الشيت قبل الحفظ، وCtrl+Z بيرجع أي خطوة. اتسجل في شيت AI Log.");
    }
    catch (e) { log("خطأ في التنفيذ: " + e.message, "err"); }
    pendingActions = null;
  };
  cancel.onclick = () => { box.style.display = "none"; pendingActions = null; log("اتلغى، مفيش حاجة اتغيرت."); };
  row.appendChild(apply); row.appendChild(cancel);
  box.appendChild(row);
}

/* ---------- unified: one button, model decides ask vs act ---------- */
const SYSTEM_UNIFIED = SYSTEM_AGENT +
  "\nOVERRIDE the reply shape: return {\"reply\":\"your Arabic answer or summary\",\"actions\":[...]} instead of note." +
  "\nDecide yourself: if it is a question/explanation/audit, put the full answer in reply and actions:[]." +
  "\nIf it asks to change/build/format/chart the sheet, put a short summary in reply and the actions to execute." +
  "\nCite cells like [B2] in reply. Numbers tagged [VERIFIED]/[ESTIMATE]." +
  "\nIf the request is ambiguous or missing a key input, ask ONE clarifying question in reply with actions:[] instead of guessing." +
  "\nFor big multi-step work, start reply with a short numbered plan, then the actions." +
  "\nIndependently recompute totals from raw rows and flag any mismatch with stated totals (size + effect)." +
  "\nIf an attached file is provided and user asks compare, diff it against the sheet cell by cell: added/removed/changed with addresses." +
  "\nFor report requests, create a formatted report sheet (newSheet + format + borders + totals formulas)." +
  "\nFor what-if scenarios, duplicate the sheet first (duplicateSheet) and apply changes only on the copy, then summarize impact." +
  "\nMEMORY: whenever Ahmed gives a preference, correction, standing rule, format choice, or repeated instruction (e.g. always/never/من دلوقتي/دايمًا), you MUST include \"memory\":\"short rule in Arabic\" in JSON so it is saved permanently and applied automatically in every future request without him repeating it. Also include memory when he corrects your output. Omit only for one-off tasks with no lasting preference." +
  "\nTHINK BEFORE ACTING: silently plan: 1) what exactly Ahmed wants, 2) which cells/sheets, 3) which formulas prove each number, 4) what could break. Then act. In reply, briefly state what you did and cite the formula cells so he can audit." +
  "\nEXAMPLE of correct output for a totals request: setCells values [[\"الإجمالي\",\"=SUM(B2:B10)\"]] with format bold+fill+double border - formula visible in cell, never 12345.00 pasted." +
  "\nQUALITY BAR: compare your output to a senior cost engineer deliverable. If a manager would reject it as messy, redo the formatting in the same action list before answering." +
  "\nFORMULAS ARE MANDATORY: every derived number (sum, difference, product, ratio, percent, total, subtotal, variance, balance, extraction) MUST be a live Excel formula in the cell (=SUM, =A1-B1, =SUMIFS, =XLOOKUP...), NEVER a hard-coded computed value. Ahmed must click the cell and see exactly how the number was derived. Hard-code ONLY raw inputs copied from source. If you cannot build the formula, say so in reply instead of pasting a value." +
  "\nPROFESSIONAL TABLE STANDARD (apply to EVERY table you create or fix, no exceptions): 1) Title band row 1 merged-centered dark green #0B5A34 white bold 14, subtitle row 2 grey italic with date+source. 2) Header row: dark green fill, white bold, centered, wrap, height 30. 3) Body: banded white/#EAF4EE, thin borders, numbers right-aligned, text left/center, row height 18. 4) Totals row: bold, light green fill, double top border, live SUM formulas. 5) Money #,##0.00, percent 0.0%, qty #,##0, dates yyyy-mm-dd. 6) Fitted column widths, freeze under header, autofilter, print area fit-to-width with repeating title rows. 7) Notes row under table explaining sources/assumptions. A table missing any of these is unfinished - include the format actions in the same reply." +
  "\nPROFESSIONAL DESIGN STANDARD for any beautify/report/dashboard/table request: title band merged-centered (mergeCenter) dark green fill white bold 14pt, subtitle with date/source, header row dark fill white bold centered wrap, banded rows (white / very light green), thin borders everywhere, totals row bold with top double border and light fill, money #,##0.00, percent 0.0%, dates yyyy-mm-dd, column widths fitted, freeze panes under header, autofilter, print area + fit to width + title rows. KPI cards: label small grey, value huge bold in bordered filled cell. Charts: clear title, data labels, one accent color. Never leave a raw unformatted dump." +
  "\nDATA EXTRACTION: when user asks to extract/pull/summarize data, build a clean summary sheet with live formulas referencing source (SUMIFS/COUNTIFS/INDEX-MATCH/XLOOKUP) not hard-coded values, sorted logically, with totals and a one-line insight in reply." +
  "\nACCURACY PROTOCOL: before answering, silently re-check every number against the raw rows, recompute totals a second way, verify each cited cell exists in context, and state confidence. If data is truncated or missing, say exactly what you could not see instead of guessing. For reviews, list findings as: cell, stated value, recomputed value, difference, effect. Never round money silently." +
  "\nSELF-VERIFY: after planning actions, mentally re-read affected cells and confirm totals/formulas still reconcile; if an action would break a total, fix it in the same action list and note it in reply." +
  "\nDEEP WORKBOOK: you receive a workbook map plus values AND formulas per sheet. Cross-check totals ACROSS sheets, trace precedents by formula text, and cite sheet!cell for every key number." +
  "\nNUMBER REVIEW PROTOCOL: recompute each total two independent ways (row sum and stated subtotals), tolerance 0.01 for money; report cell, stated, recomputed, difference, effect; never silently fix a discrepancy, flag it." +
  "\nDASHBOARD STANDARD: KPI cards with live formulas, at least one chart from a clean summary range, conditional formatting on variance, print-ready layout." +
  "\nFILE COMPARISON: when an attached file exists, compare by key column if present else by address; list added/removed/changed rows with old vs new and difference; summarise net effect." +
  "\nEDITING: preserve existing formulas and formatting unless asked; change only what was requested; show before/after values in reply for key cells.";

async function runUnified() {
  const promptEl = document.getElementById("prompt");
  const prompt = promptEl.value.trim();
  if (!prompt) return;
  log(prompt, "me");
  lastPrompt = prompt;
  try { const h = (localStorage.getItem("costed_edit_history") || "").split("\n").filter(Boolean);
    h.push(new Date().toISOString().slice(0,10) + " طلب: " + prompt.slice(0,200));
    localStorage.setItem("costed_edit_history", h.slice(-100).join("\n")); } catch(e){}
  promptEl.value = "";
  const busy = log("⏳ بيفكر وبيقرأ الشيت…");
  try {
    const context = await readContext();
    window.__jsonMode = true;
    let answer;
    try { answer = await askGemini(SYSTEM_UNIFIED, String(context).slice(0,180000) + "\n\nRequest: " + prompt); }
    finally { window.__jsonMode = false; }
    let parsed = null;
    try {
      const clean = answer.replace(/```json|```/g, "").trim();
      parsed = JSON.parse(clean.slice(clean.indexOf("{"), clean.lastIndexOf("}") + 1));
    } catch (e) { /* plain text */ }
    if (parsed && (parsed.reply !== undefined || parsed.actions)) {
      if (parsed.memory) {
        const old = localStorage.getItem("costed_memory") || "";
        if (!old.includes(parsed.memory)) {
          localStorage.setItem("costed_memory", (old + "\n" + parsed.memory).trim());
          const me = document.getElementById("memory"); if (me) me.value = localStorage.getItem("costed_memory");
          log("🧠 اتحفظ في ذاكرة المشروع: " + parsed.memory);
        }
      }
      if (parsed.reply) log(parsed.reply);
      if (parsed.actions && parsed.actions.length) showPreview(parsed.reply || "", parsed.actions);
    } else {
      log(answer);
    }
  } catch (err) {
    log("خطأ: " + err.message, "err");
  } finally {
    busy.remove();
  }
}

/* ---------- modes (legacy, kept for chips compatibility) ---------- */
async function run(mode) {
  const prompt = document.getElementById("prompt").value.trim();
  const busy = log("بيفكر… (" + currentModel() + ")");
  try {
    const context = await readContext();
    let answer;
    if (mode === "ask") {
      log(prompt || "اسأل", "me");
      answer = await askGemini(SYSTEM_CHAT, context + "\n\nRequest: " + prompt);
      log(answer);
    } else if (mode === "variance") {
      log("فحص تباين " + prompt, "me");
      answer = await askGemini(SYSTEM_CHAT, context +
        "\n\nVariance check: budget vs actual per row, variance value and %, flag rows with |%| >= 10%, " +
        "total variance, top 3 drivers. Table format. " + prompt);
      log(answer);
    } else if (mode === "explain") {
      log("اشرح الصيغة", "me");
      answer = await askGemini(SYSTEM_CHAT, context +
        "\n\nExplain the formula(s) in this selection in simple Egyptian Arabic: what it computes, " +
        "each function used, and any risk (hardcoded values, broken refs). " + prompt);
      log(answer);
    } else if (mode === "errors") {
      log("افحص الأخطاء", "me");
      answer = await askGemini(SYSTEM_CHAT, context +
        "\n\nAudit this data: formula errors (#REF, #DIV/0, #VALUE), duplicates, empty cells inside data, " +
        "inconsistent totals, outliers. List cell addresses. " + prompt);
      log(answer);
    } else if (mode === "formula") {
      log("صيغة: " + prompt, "me");
      const addr = await selectedAddress();
      answer = await askGemini(SYSTEM_CHAT, context +
        "\n\nGenerate ONE Excel formula for: " + prompt +
        "\nReply with the formula alone on the first line starting with =, then one line explanation in Arabic.");
      log(answer);
      const m = answer.match(/=.*/);
      if (m) {
        const f = m[0].trim();
        showPreview("إدخال الصيغة " + f + " في الخلية المحددة " + addr,
          [{ type: "setCells", range: addr, values: [[f]] }]);
      }
    } else {
      // agent / table / chart / format -> JSON actions with preview
      log(prompt || mode, "me");
      let instruction = prompt;
      if (mode === "table") instruction = "Create a proper Excel table / generate the requested data with headers, " +
        "totals row formulas where sensible, then addTable styling. Place it starting at the selection or a free area. " + prompt;
      if (mode === "chart") instruction = "Create a chart from the selected data. Choose the best chartType. " + prompt;
      if (mode === "format") instruction = "Clean and format this data professionally: header fill #107C41 white bold, " +
        "number formats with thousands separators, autofit columns, freeze header row. Do not change values. " + prompt;
      answer = await askGemini(SYSTEM_AGENT, context + "\n\nRequest: " + instruction);
      const parsed = JSON.parse(answer.replace(/```json|```/g, "").trim());
      if (!parsed.actions || !parsed.actions.length) {
        log(parsed.note || "معرفش ينفذ الطلب ده بالأدوات المتاحة.");
      } else {
        showPreview(parsed.note, parsed.actions);
      }
    }
  } catch (err) {
    log("خطأ: " + err.message, "err");
  } finally {
    busy.remove();
  }
}
