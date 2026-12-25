/* ============================================================
 * GLM Excel Assistant — app.jsx
 * واجهة اللوحة: شات أوامر + عرض النطاق + إعدادات المفاتيح
 * ============================================================ */
const { useState, useRef, useEffect } = React;

function App() {
  const [view, setView] = useState("chat"); // chat | settings
  const [msgs, setMsgs] = useState([
    {
      role: "bot",
      text:
        "أهلاً! أنا مساعد GLM للإكسل. حدّد الخلايا يلي بدك تشتغل عليها (اختياري)، اكتب أمرك بالعربي، وأنا بترجمه لعمليات تنفذها على ملفك مباشرة.",
    },
  ]);
  const [input, setInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState("جاهز");
  const [selected, setSelected] = useState("");
  const [keyInfo, setKeyInfo] = useState({ count: 0, active: -1 });
  const chatEndRef = useRef(null);

  useEffect(function () {
    Office.onReady(function () {
      refreshKeyInfo();
      // تتبع الخلايا المحددة لحظياً
      if (Office.context.document) {
        try {
          Office.context.document.addHandlerAsync(
            Office.EventType.DocumentSelectionChanged,
            function () { refreshSelection(); }
          );
        } catch (e) { /* بيئات ما بدها handler */ }
      }
    });
  }, []);

  useEffect(function () {
    if (chatEndRef.current) chatEndRef.current.scrollIntoView({ behavior: "smooth" });
  }, [msgs]);

  function refreshKeyInfo() {
    const s = Settings.all;
    setKeyInfo({ count: s.keys.length, active: s.activeKeyIndex });
  }

  function refreshSelection() {
    if (!Office.context.document) return;
    Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, function (res) {
      if (res.status === "succeeded" && res.value) {
        setSelected(res.value ? String(res.value).slice(0, 30) : "");
      }
    });
  }

  function pushMsg(m) { setMsgs(function (prev) { return prev.concat([m]); }); }

  /* ---------- قراءة سياق الشيت (رؤوس + عينة) ---------- */
  function readSheetContext() {
    return Excel.run(function (ctx) {
      const sh = ctx.workbook.worksheets.getActiveWorksheet();
      const used = sh.getUsedRange();
      used.load("address,rowCount,columnCount,rowIndex,columnIndex");
      return ctx
        .sync()
        .then(function () {
          const headerRowIdx = used.rowIndex; // 0-based
          // رؤوس الأعمدة: أول صف من النطاق المستخدم
          const headerRange = used.getRow(0);
          headerRange.load("values");
          // عينة صفوف (2 إلى maxSampleRows+1) — getCell نسبة لأول خلية بالنطاق المستخدم
          const maxRows = Settings.all.maxSampleRows || 5;
          const rowsToRead = Math.min(used.rowCount - 1, maxRows);
          let sample = null;
          if (rowsToRead > 0) {
            sample = used
              .getCell(1, 0)
              .getResizedRange(rowsToRead - 1, used.columnCount - 1);
            sample.load("values");
          }
          const sel = ctx.workbook.getSelectedRange();
          sel.load("address");
          return ctx.sync().then(function () {
            return {
              sheetName: sh.name,
              rangeAddress: used.address.split("!").pop(),
              headerRow: headerRowIdx + 1,
              headers: headerRange.values[0].map(function (h) { return String(h); }),
              sampleValues: sample ? sample.values : [],
              selectedRange: sel.address,
            };
          });
        });
    });
  }

  /* ---------- إرسال أمر ---------- */
  function send() {
    const cmd = input.trim();
    if (!cmd || busy) return;
    if (!Settings.hasKeys) {
      pushMsg({ role: "error", text: "ما في مفاتيح! افتح الإعدادات (⚙) وضيف مفتاح API من z.ai أولاً." });
      setView("settings");
      return;
    }
    setInput("");
    pushMsg({ role: "user", text: cmd });
    setBusy(true);
    setStatus("جاري قراءة الشيت...");
    pushMsg({ role: "bot", text: "...", pending: true });

    readSheetContext()
      .then(function (payload) {
        setStatus("جاري التفكير (GLM)...");
        return GLMClient.plan(cmd, payload, function (idx, label, reason) {
          if (reason === "429") {
            setStatus("المفتاح " + (idx + 1) + " اصطدم بالحدود — جاري التبديل تلقائياً...");
            refreshKeyInfo();
          }
        });
      })
      .then(function (plan) {
        setMsgs(function (prev) { return prev.slice(0, -1); }); // نحذف رسالة "..."
        if (!plan.operations.length) {
          pushMsg({ role: "bot", text: plan.reply || "ما لقيت عمليات لتنفيذها." });
          setStatus("جاهز");
          setBusy(false);
          return null;
        }
        pushMsg({ role: "bot", text: plan.reply || "بنفذ الخطط الآن:", pendingOps: plan.operations.length });
        setStatus("تنفيذ " + plan.operations.length + " عملية على الملف...");
        return Executor.runPlan(plan).then(function (results) {
          const okCount = results.filter(function (r) { return r.ok; }).length;
          const lines = results.map(function (r) { return (r.ok ? "✓ " : "✗ ") + r.desc; });
          pushMsg({
            role: "bot",
            text: "تم تنفيذ " + okCount + "/" + results.length + " عملية:",
            opsList: lines,
          });
          setStatus("تم — " + okCount + " عملية ناجحة");
          setBusy(false);
        });
      })
      .catch(function (err) {
        setMsgs(function (prev) { return prev.slice(0, -1); });
        pushMsg({ role: "error", text: "خطأ: " + (err && err.message ? err.message : String(err)) });
        setStatus("خطأ");
        setBusy(false);
      });
  }

  /* ---------- عناصر UI ---------- */
  return React.createElement(
    "div",
    { className: "app-root" },
    React.createElement(Header, {
      view: view,
      onToggleView: function () { setView(view === "chat" ? "settings" : "chat"); },
      busy: busy,
      keyCount: keyInfo.count,
    }),
    view === "chat"
      ? React.createElement(ChatView, {
          msgs: msgs,
          input: input,
          busy: busy,
          selected: selected,
          chatEndRef: chatEndRef,
          onInput: setInput,
          onSend: send,
        })
      : React.createElement(SettingsView, { onBack: function () { setView("chat"); refreshKeyInfo(); } }),
    React.createElement(Footer, { status: status, keyInfo: keyInfo })
  );
}

/* ===================== Header ===================== */
function Header(props) {
  return React.createElement(
    "div",
    { className: "header" },
    React.createElement("img", { src: "assets/icon-32.png", alt: "logo" }),
    React.createElement(
      "div",
      null,
      React.createElement("div", { className: "title" }, "مساعد GLM"),
      React.createElement("div", { className: "subtitle" }, "مربوط بملفك مباشرة")
    ),
    React.createElement("div", { className: "spacer" }),
    React.createElement(
      "button",
      {
        className: "btn ghost small",
        onClick: props.onToggleView,
        title: props.view === "chat" ? "الإعدادات" : "رجوع للشات",
      },
      props.view === "chat" ? "⚙ الإعدادات" : "← رجوع"
    )
  );
}

/* ===================== Chat ===================== */
function ChatView(props) {
  return React.createElement(
    "div",
    { className: "main" },
    React.createElement(
      "div",
      { className: "range-bar" },
      React.createElement(
        "span",
        { className: "range-chip" },
        "النطاق المحدد: ",
        React.createElement("b", null, props.selected || "لا شيء")
      ),
      props.selected
        ? React.createElement("span", { className: "range-chip" }, "بيبيعت مع الأمر تلقائياً")
        : null
    ),
    React.createElement(
      "div",
      { className: "chat" },
      props.msgs.map(function (m, i) {
        return React.createElement(
          "div",
          { key: i, className: "msg " + (m.role === "user" ? "user" : m.role === "error" ? "bot error" : "bot") },
          m.pending ? React.createElement("span", null, "⏳ ") : null,
          m.text,
          m.opsList
            ? React.createElement(
                "div",
                { className: "ops-list" },
                m.opsList.map(function (line, j) {
                  return React.createElement("div", { key: j, className: "op-row" }, line);
                })
              )
            : null
        );
      }),
      React.createElement("div", { ref: props.chatEndRef })
    ),
    React.createElement(
      "div",
      null,
      React.createElement("textarea", {
        className: "command-input",
        value: props.input,
        placeholder: "مثال: أضف عمود مجموع يساوي C + D، ورتّب تنازلي حسب المجموع",
        onChange: function (e) { props.onInput(e.target.value); },
        onKeyDown: function (e) {
          if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); props.onSend(); }
        },
      }),
      React.createElement(
        "div",
        { style: { display: "flex", gap: "8px", marginTop: "8px" } },
        React.createElement(
          "button",
          { className: "btn primary", disabled: props.busy, onClick: props.onSend, style: { flex: 1 } },
          props.busy ? "جاري التنفيذ..." : "نفّذ الأمر"
        )
      )
    )
  );
}

/* ===================== Settings ===================== */
function SettingsView(props) {
  const s = Settings.all;
  const [, force] = useState(0);
  const [newKey, setNewKey] = useState("");
  const [newLabel, setNewLabel] = useState("");
  const [msg, setMsg] = useState("");

  function refresh() { force(function (x) { return x + 1; }); }

  return React.createElement(
    "div",
    { className: "main" },
    React.createElement(
      "div",
      { className: "section" },
      React.createElement("h3", null, "🔑 بركة المفاتيح ", React.createElement("span", { className: "tag" }, s.keys.length + " مفتاح")),
      s.keys.length === 0
        ? React.createElement("div", { className: "hint" }, "ما في مفاتيح بعد. سجّل حساب مجاني على z.ai، خد مفتاح API، والصقو تحت.")
        : null,
      s.keys.map(function (k, i) {
        const now = Date.now();
        const cooling = k.cooldownUntil && k.cooldownUntil > now;
        const stateTxt =
          k.state === "dead" ? "مرفوض"
          : cooling ? "تبريد حتى " + new Date(k.cooldownUntil).toLocaleTimeString("ar")
          : i === s.activeKeyIndex ? "فعّال" : "احتياط";
        return React.createElement(
          "div",
          { key: i, className: "key-row" + (i === s.activeKeyIndex ? " active" : "") },
          React.createElement("span", { className: "idx" }, i + 1 + "."),
          React.createElement("span", { className: "masked" }, k.label || k.key.slice(0, 8) + "••••" + k.key.slice(-4)),
          React.createElement(
            "span",
            { className: "state " + (k.state === "dead" ? "dead" : cooling ? "cooldown" : i === s.activeKeyIndex ? "active" : "") },
            stateTxt
          ),
          i !== s.activeKeyIndex
            ? React.createElement(
                "button",
                {
                  className: "btn small ghost",
                  onClick: function () { Settings.setActive(i); refresh(); },
                },
                "تفعيل"
              )
            : null,
          React.createElement(
            "button",
            {
              className: "btn small danger",
              onClick: function () { Settings.removeKey(i); refresh(); },
            },
            "حذف"
          )
        );
      }),
      React.createElement(
        "div",
        { className: "settings-row", style: { marginTop: "8px" } },
        React.createElement("input", {
          type: "password",
          placeholder: "مفتاح API جديد (من z.ai)",
          value: newKey,
          onChange: function (e) { setNewKey(e.target.value); },
        }),
        React.createElement("input", {
          type: "text",
          placeholder: "تسمية (اختياري) مثل: إيميل التاني",
          value: newLabel,
          onChange: function (e) { setNewLabel(e.target.value); },
        }),
        React.createElement(
          "button",
          {
            className: "btn primary small",
            onClick: function () {
              try {
                Settings.addKey(newKey, newLabel);
                setNewKey(""); setNewLabel("");
                setMsg("تم إضافة المفتاح ✓");
              } catch (e) { setMsg(e.message); }
              refresh();
            },
          },
          "إضافة"
        )
      ),
      msg ? React.createElement("div", { className: "hint" }, msg) : null,
      React.createElement(
        "div",
        { className: "hint", style: { marginTop: "6px" } },
        "عند اصطدامك بحدود الاستهلاك (429) الأداة بتنقل تلقائياً للمفتاح التالي، والمفتاح المصطدم بيقعد بتبريد ساعة. ضيف مفتاح من كل إيميل عندك — كل مفتاح مستقل بحدودو."
      )
    ),

    React.createElement(
      "div",
      { className: "section" },
      React.createElement("h3", null, "🤖 النموذج"),
      React.createElement(
        "select",
        {
          className: "model-select",
          value: s.model,
          onChange: function (e) { Settings.setModel(e.target.value); refresh(); },
        },
        React.createElement("option", { value: "glm-4.7-flash" }, "GLM-4.7-Flash — مجاني وسريع (الافتراضي)"),
        React.createElement("option", { value: "glm-4.5-flash" }, "GLM-4.5-Flash — مجاني"),
        React.createElement("option", { value: "glm-4.6" }, "GLM-4.6 — أقوى (مدفوع بال Tokens)"),
        React.createElement("option", { value: "glm-4.5-air" }, "GLM-4.5-Air — خفيف")
      ),
      React.createElement("div", {
        className: "hint",
        style: { marginTop: "6px" },
      }, "فلاش كافي لإكسل: النموذج بيرجّع خطة JSON والحساب بيصير بمحرك إكسل نفسو — مستحيل يغلط بالأرقام.")
    ),

    React.createElement(
      "div",
      { className: "section" },
      React.createElement("h3", null, "⚙ خيارات"),
      React.createElement(
        "label",
        { className: "check" },
        React.createElement("input", {
          type: "checkbox",
          checked: s.autoRotate,
          onChange: function (e) { Settings.setAutoRotate(e.target.checked); refresh(); },
        }),
        "تبديل تلقائي بين المفاتيح عند 429"
      ),
      React.createElement(
        "div",
        { className: "settings-row", style: { marginTop: "8px" } },
        React.createElement(
          "span",
          { className: "hint", style: { flex: "0 0 auto" } },
          "عدد صفوف العينة المبعوتة للنموذج:"
        ),
        React.createElement("input", {
          type: "text",
          value: s.maxSampleRows,
          onChange: function (e) {
            Settings.setMaxSampleRows(parseInt(e.target.value, 10) || 5);
            refresh();
          },
          style: { width: "60px" },
        })
      ),
      React.createElement(
        "button",
        {
          className: "btn ghost small",
          style: { marginTop: "8px" },
          onClick: function () { Settings.resetStates(); refresh(); setMsg("تم تصفير حالات كل المفاتيح"); },
        },
        "تصفير حالات التبريد"
      )
    ),

    React.createElement(
      "button",
      { className: "btn primary", onClick: props.onBack, style: { width: "100%" } },
      "رجوع للمحادثة"
    )
  );
}

/* ===================== Footer ===================== */
function Footer(props) {
  return React.createElement(
    "div",
    { className: "footer" },
    React.createElement(
      "span",
      { className: "foot-status" },
      React.createElement("b", null, "الحالة: "),
      props.status
    )
  );
}

ReactDOM.render(React.createElement(App), document.getElementById("root"));
