/* ============================================================
 * GLM Excel Assistant — glm-client.js
 * عميل GLM: يبني البرومبت من سياق الشيت، يبعت الطلب،
 * ويرجّع خطة عمليات JSON — مع تبديل تلقائي بين المفاتيح عند 429.
 * ============================================================ */
(function () {
  "use strict";

  /* ---------- Prompt ثابت: النموذج مترجم نية، مش حاسب ---------- */
  const SYSTEM_PROMPT = [
    "You are a strict planner that translates Arabic Excel commands into a JSON operation plan.",
    "The spreadsheet engine (real Excel) performs all calculations - you NEVER compute values yourself.",
    "Respond with ONE JSON object only. No markdown fences, no explanation text.",
    "",
    "JSON schema:",
    "{",
    '  "reply": "short Arabic message to the user (1-2 sentences)",',
    '  "operations": [ ... ]  // ordered list, can be empty',
    "}",
    "",
    "Operation types (use exactly these):",
    '{"type":"write_cells","cells":{"B5":"=SUM(B2:B4)"},"sheet":"Sheet1"}',
    '{"type":"insert_formula_column","header":"المجموع","columnLetter":"E","headerRow":1,"firstDataRow":2,"formula":"=SUM(C{r}:D{r})","sheet":"Sheet1"}',
    '{"type":"sort_table","range":"A1:F50","columnIndex":2,"ascending":false,"headerRow":1,"sheet":"Sheet1"}',
    '{"type":"apply_autofilter","range":"A1:F50","columnIndex":1,"criteria":"<>قيد الانتظار","sheet":"Sheet1"}',
    '{"type":"format_range","range":"A1:F1","bold":true,"fillColor":"#4472C4","fontColor":"#FFFFFF","sheet":"Sheet1"}',
    '{"type":"number_format","range":"B2:B100","format":"#,##0.00","sheet":"Sheet1"}',
    '{"type":"create_chart","chartType":"ColumnClustered","sourceRange":"A1:B13","title":"مبيعات","anchor":"H2","sheet":"Sheet1"}',
    '{"type":"delete_rows","start":5,"count":3,"sheet":"Sheet1"}',
    '{"type":"insert_rows","start":5,"count":2,"sheet":"Sheet1"}',
    '{"type":"add_sheet","name":"تقرير"}',
    '{"type":"set_column_width","columnLetter":"B","width":22,"sheet":"Sheet1"}',
    "",
    "Rules:",
    "1. All formulas must be valid Excel formulas in English (SUM, IF, VLOOKUP...).",
    "2. Use 1-based column indices. sheet name is optional (default = active sheet).",
    "3. NEVER invent data. Only use columns/rows/sheets present in the provided context.",
    "4. If the request is unclear or impossible, return empty operations and explain in reply.",
    "5. reply must be in Arabic (Levantine-friendly formal).",
  ].join("\n");

  /* ---------- بناء سياق الشيت: رؤوس + عينة صفوف بس ---------- */
  function buildSheetContext(payload) {
    const s = Settings.all;
    const rows = Math.min(payload.sampleValues.length, s.maxSampleRows || 5);
    const lines = [];
    lines.push("WORKBOOK CONTEXT:");
    lines.push("Active sheet: " + payload.sheetName);
    lines.push("Used range: " + payload.rangeAddress);
    lines.push("Headers: " + JSON.stringify(payload.headers));
    lines.push("Sample rows (up to " + rows + "):");
    payload.sampleValues.slice(0, rows).forEach(function (r, i) {
      lines.push("  row" + (payload.headerRow + 1 + i) + ": " + JSON.stringify(r));
    });
    if (payload.selectedRange) {
      lines.push("User selected range: " + payload.selectedRange);
    }
    lines.push("Today: " + new Date().toISOString().slice(0, 10));
    return lines.join("\n");
  }

  /* ---------- استخراج JSON من رد النموذج (تحمل النص المحيط) ---------- */
  function parsePlan(text) {
    if (!text) throw new Error("رد فارغ من النموذج");
    let t = String(text).trim();
    // نزيل أقواس markdown لو وجدت
    t = t.replace(/^```(?:json)?/i, "").replace(/```$/g, "").trim();
    const start = t.indexOf("{");
    const end = t.lastIndexOf("}");
    if (start === -1 || end === -1 || end <= start) {
      throw new Error("ما في JSON بالرد: " + t.slice(0, 120));
    }
    const obj = JSON.parse(t.slice(start, end + 1));
    if (!obj || typeof obj !== "object") throw new Error("خطة غير صالحة");
    if (!Array.isArray(obj.operations)) obj.operations = [];
    return obj;
  }

  /* ---------- طلب واحد بمفتاح محدد ---------- */
  function callWithKey(key, model, baseUrl, userMsg) {
    return fetch(baseUrl, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "Authorization": "Bearer " + key,
      },
      body: JSON.stringify({
        model: model,
        temperature: Settings.all.temperature,
        messages: [
          { role: "system", content: SYSTEM_PROMPT },
          { role: "user", content: userMsg },
        ],
        response_format: { type: "json_object" },
      }),
    }).then(function (res) {
      if (res.status === 429) {
        const err = new Error("RATE_LIMITED");
        err.status = 429;
        throw err;
      }
      if (res.status === 401 || res.status === 403) {
        const err = new Error("KEY_REJECTED");
        err.status = res.status;
        throw err;
      }
      if (!res.ok) {
        return res.text().then(function (tx) {
          throw new Error("API error " + res.status + ": " + tx.slice(0, 200));
        });
      }
      return res.json();
    });
  }

  /* ---------- الطلب الرئيسي مع بركة المفاتيح والتبديل ---------- */
  function plan(userCommand, sheetPayload, onKeySwitch) {
    const s = Settings.all;
    const msg = buildSheetContext(sheetPayload) + "\n\nUSER COMMAND (Arabic):\n" + userCommand;

    // قائمة فهارس المفاتيح بالترتيب: الفعال أولاً ثم الباقي
    const order = [];
    if (s.keys.length === 0) {
      return Promise.reject(new Error("NO_KEYS"));
    }
    const now = Date.now();
    const available = [];
    for (let i = 0; i < s.keys.length; i++) {
      const k = s.keys[i];
      if (k.state !== "dead" && (!k.cooldownUntil || k.cooldownUntil < now)) available.push(i);
    }
    if (!available.length) return Promise.reject(new Error("ALL_KEYS_COOLING"));
    if (available.indexOf(s.activeKeyIndex) !== -1) {
      order.push(s.activeKeyIndex);
      available.forEach(function (i) { if (i !== s.activeKeyIndex) order.push(i); });
    } else {
      order.push.apply(order, available);
    }

    let attempt = 0;
    function tryNext() {
      const idx = order[attempt];
      const k = s.keys[idx];
      if (onKeySwitch) onKeySwitch(idx, k.label || ("مفتاح #" + (idx + 1)));
      return callWithKey(k.key, s.model, s.baseUrl, msg).then(function (data) {
        const content =
          data && data.choices && data.choices[0] && data.choices[0].message
            ? data.choices[0].message.content
            : null;
        const plan = parsePlan(content);
        plan._usedKeyIndex = idx;
        return plan;
      }, function (err) {
        if (err && (err.message === "RATE_LIMITED")) {
          Settings.markCooldown(idx);
          if (onKeySwitch) onKeySwitch(idx, null, "429");
          attempt++;
          if (attempt < order.length) return tryNext();
          throw new Error("كل المفاتيح اصطدمت بحدود الاستهلاك — جرّب بعد ساعة أو ضيف مفتاح جديد من الإعدادات");
        }
        if (err && err.message === "KEY_REJECTED") {
          Settings.markDead(idx);
          if (onKeySwitch) onKeySwitch(idx, null, "401");
          attempt++;
          if (attempt < order.length) return tryNext();
          throw new Error("المفاتيح المدخلة مرفوضة — تأكد منها أو ضيف مفتاح صحيح");
        }
        throw err;
      });
    }
    return tryNext();
  }

  window.GLMClient = { plan: plan, parsePlan: parsePlan, SYSTEM_PROMPT: SYSTEM_PROMPT };
})();
