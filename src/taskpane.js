/* Ahmed AI Assistant — Excel task pane
   Brain: Gemini Flash free API, called directly from the pane.
   API key: entered once by Ahmed, stored only in localStorage on his machine.
   Never hardcode a key in this file. */

const MODEL_LITE = "gemini-3.5-flash-lite";   // default: 15 RPM, 500 RPD free tier
const MODEL_STRONG = "gemini-3.6-flash";       // strong: 5 RPM, 20 RPD free tier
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

  document.getElementById("ask").onclick = () => run("ask");
  document.getElementById("formula").onclick = () => run("formula");
  document.getElementById("edit").onclick = () => run("edit");
  document.getElementById("variance").onclick = () => run("variance");
});

function log(text, cls) {
  const chat = document.getElementById("chat");
  const div = document.createElement("div");
  div.className = "msg " + (cls || "ai");
  div.textContent = text;
  chat.appendChild(div);
  chat.scrollTop = chat.scrollHeight;
}

async function readSelection() {
  return Excel.run(async (ctx) => {
    const range = ctx.workbook.getSelectedRange();
    range.load(["address", "values", "formulas", "rowCount", "columnCount"]);
    await ctx.sync();
    return {
      address: range.address,
      values: range.values,
      formulas: range.formulas,
      rows: range.rowCount,
      cols: range.columnCount
    };
  });
}

async function writeCells(edits) {
  // edits: [{cell:"B2", value:123} or {cell:"C2", formula:"=A2-B2"}]
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    for (const e of edits) {
      const cell = sheet.getRange(e.cell);
      if (e.formula) cell.formulas = [[e.formula]];
      else cell.values = [[e.value]];
    }
    await ctx.sync();
  });
}

async function askGemini(systemPrompt, userPrompt) {
  const key = (localStorage.getItem("gemini_key") || "").trim();
  if (!key) throw new Error("حط مفتاح Gemini API الأول في الخانة اللي فوق.");
  const res = await fetch(endpoint(), {
    method: "POST",
    headers: { "Content-Type": "application/json", "x-goog-api-key": key },
    body: JSON.stringify({
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents: [{ role: "user", parts: [{ text: userPrompt }] }],
      generationConfig: { temperature: 0.2 }
    })
  });
  if (!res.ok) throw new Error("Gemini error " + res.status + ": " + (await res.text()).slice(0, 300));
  const data = await res.json();
  return data.candidates[0].content.parts.map(p => p.text).join("\n");
}

const SYSTEM = [
  "You are an AI assistant inside Excel for a cost control engineer.",
  "Reply in Egyptian Arabic unless asked otherwise.",
  "Numbers: show source cells and tag [VERIFIED] from sheet or [ESTIMATE].",
  "For edit requests, reply ONLY with JSON: {\"edits\":[{\"cell\":\"B2\",\"value\":123},{\"cell\":\"C2\",\"formula\":\"=A2-B2\"}],\"note\":\"...\"}",
  "For formula requests, give the formula first, then one line explanation.",
  "Never invent values not in the selection."
].join("\n");

async function run(mode) {
  const prompt = document.getElementById("prompt").value.trim();
  try {
    log(prompt || mode, "me");
    const sel = await readSelection();
    const context = "Selection " + sel.address + " (" + sel.rows + "x" + sel.cols + ")\nValues: " +
      JSON.stringify(sel.values) + "\nFormulas: " + JSON.stringify(sel.formulas);
    let instruction = prompt;
    if (mode === "formula") instruction = "Generate an Excel formula for: " + prompt;
    if (mode === "edit") instruction = "Edit the sheet as instructed, JSON only: " + prompt;
    if (mode === "variance") instruction = "Variance check on this selection: budget vs actual, % variance, flag rows >=10%. " + prompt;
    const answer = await askGemini(SYSTEM, context + "\n\nRequest: " + instruction);
    if (mode === "edit") {
      const parsed = JSON.parse(answer.replace(/```json|```/g, "").trim());
      await writeCells(parsed.edits);
      log("تم التعديل على " + parsed.edits.length + " خلية. " + (parsed.note || ""));
    } else {
      log(answer);
    }
  } catch (err) {
    log("خطأ: " + err.message);
  }
}
