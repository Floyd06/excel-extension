/* Ahmed AI Assistant v2 — Excel task pane
   Brain: Gemini free API direct from pane. Key in localStorage only, never hardcoded.
   Default gemini-3.5-flash-lite (500 RPD), toggle gemini-3.6-flash (20 RPD).
   Agent mode: Gemini returns JSON actions; user previews, then applies. */

const MODEL_LITE = "gemini-3.5-flash-lite";
const MODEL_STRONG = "gemini-3.6-flash";
const history = []; // {role, text} multi-turn, capped
let pendingActions = null;

function currentModel() {
  return localStorage.getItem("gemini_strong") === "1" ? MODEL_STRONG : MODEL_LITE;
}
function endpoint() {
  return "https://generativelanguage.googleapis.com/v1beta/models/" + currentModel() + ":generateContent";
}

Office.onReady(() => {
  const keyInput = document.getElementById("key");
  keyInput.value = localStorage.getItem("gemini_key") || "";
  keyInput.addEventListener("change", () => localStorage.setItem("gemini_key", keyInput.value.trim()));
  const strong = document.getElementById("strong");
  strong.checked = localStorage.getItem("gemini_strong") === "1";
  strong.addEventListener("change", () => localStorage.setItem("gemini_strong", strong.checked ? "1" : "0"));
  const bind = (id, mode) => document.getElementById(id).onclick = () => run(mode);
  bind("ask", "ask"); bind("agent", "agent"); bind("formula", "formula");
  bind("table", "table"); bind("chart", "chart"); bind("format", "format");
  bind("variance", "variance"); bind("explain", "explain"); bind("errors", "errors");
  document.querySelectorAll(".chip").forEach(c => c.onclick = () => {
    document.getElementById("prompt").value = c.dataset.q; run("ask");
  });
  log("جاهز. حدّد خلايا، اكتب طلبك، ودوس الزر المناسب. «نفّذ الطلب» بيعدّل الشيت فعلًا بعد معاينة منك.");
});

function log(text, cls) {
  const chat = document.getElementById("chat");
  const div = document.createElement("div");
  div.className = "msg " + (cls || "ai");
  div.textContent = text;
  chat.appendChild(div);
  chat.scrollTop = chat.scrollHeight;
  return div;
}

/* ---------- reading context ---------- */
async function readContext() {
  const scope = document.getElementById("scope").value;
  if (scope === "none") return "";
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    let range;
    if (scope === "sheet") range = sheet.getUsedRangeOrNullObject();
    else range = ctx.workbook.getSelectedRange();
    range.load(["address", "values", "formulas", "rowCount", "columnCount", "isNullObject"]);
    await ctx.sync();
    if (range.isNullObject) return "Sheet " + sheet.name + " is empty.";
    const MAXR = 200, MAXC = 20;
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
  const key = (localStorage.getItem("gemini_key") || "").trim();
  if (!key) throw new Error("حط مفتاح Gemini API الأول في الخانة اللي فوق.");
  const contents = history.slice(-8).map(h => ({ role: h.role, parts: [{ text: h.text }] }));
  contents.push({ role: "user", parts: [{ text: userPrompt }] });
  const res = await fetch(endpoint(), {
    method: "POST",
    headers: { "Content-Type": "application/json", "x-goog-api-key": key },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents,
      generationConfig: { temperature: 0.2 }
    })
  });
  if (!res.ok) {
    const body = await res.text();
    if (res.status === 429) throw new Error("خلصت حصة الموديل ده النهاردة (429). جرّب الموديل التاني أو استنى لبكرة.");
    throw new Error("Gemini error " + res.status + ": " + body.slice(0, 300));
  }
  const data = await res.json();
  const text = data.candidates[0].content.parts.map(p => p.text).join("\n");
  history.push({ role: "user", text: userPrompt.slice(0, 2000) });
  history.push({ role: "model", text: text.slice(0, 4000) });
  return text;
}

const SYSTEM_CHAT = [
  "You are an AI assistant inside Excel for a cost control engineer (BOQ, IPC, variance, FIDIC).",
  "Reply in Egyptian Arabic unless asked otherwise. Be concise and concrete.",
  "Numbers: cite source cells, tag [VERIFIED] from sheet or [ESTIMATE] with assumption.",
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
  "Rules: use real addresses from the data given. Prefer formulas over hard values for totals/variance.",
  "Center Across Selection instead of merged cells. Never delete data unless explicitly asked.",
  "If the request cannot be done with these actions, return actions:[] and explain in note (Arabic)."
].join("\n");

/* ---------- applying actions ---------- */
async function applyActions(actions) {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    for (const a of actions) {
      if (a.type === "setCells") {
        const range = sheet.getRange(a.range);
        range.load(["rowCount", "columnCount"]);
        await ctx.sync();
        const vals = a.values;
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
        if (a.name) table.name = a.name.replace(/[^A-Za-z0-9_]/g, "_");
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
        if (a.numberFormat) range.numberFormat = [[a.numberFormat]];
        if (a.alignment) range.format.horizontalAlignment = a.alignment;
      } else if (a.type === "newSheet") {
        const ws = ctx.workbook.worksheets.add(a.name || "AI Report");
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
        sheet.freezePanes.freezeAt(sheet.getRangeByIndexes(a.rows || 0, a.cols || 0, 1, 1));
      } else if (a.type === "autofit") {
        sheet.getRange(a.range).format.autofitColumns();
      } else if (a.type === "clear") {
        sheet.getRange(a.range).clear();
      }
      await ctx.sync();
    }
  });
}

function describeActions(actions) {
  const names = { setCells: "كتابة خلايا", addTable: "إنشاء جدول", addChart: "رسم بياني",
    format: "تنسيق", newSheet: "شيت جديد", sort: "فرز", freeze: "تجميد", autofit: "ضبط عرض", clear: "مسح" };
  return actions.map((a, i) => (i + 1) + ". " + (names[a.type] || a.type) +
    (a.range ? " على " + a.range : "") + (a.dataRange ? " من " + a.dataRange : "") +
    (a.name ? " باسم " + a.name : "") + (a.title ? " بعنوان " + a.title : "")).join("\n");
}

function showPreview(note, actions) {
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
    try { await applyActions(pendingActions); log("تم التنفيذ ✅ راجع الشيت قبل الحفظ، وCtrl+Z بيرجع أي خطوة."); }
    catch (e) { log("خطأ في التنفيذ: " + e.message, "err"); }
    pendingActions = null;
  };
  cancel.onclick = () => { box.style.display = "none"; pendingActions = null; log("اتلغى، مفيش حاجة اتغيرت."); };
  row.appendChild(apply); row.appendChild(cancel);
  box.appendChild(row);
}

/* ---------- modes ---------- */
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
