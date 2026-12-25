/* ============================================================
 * GLM Excel Assistant — settings.js
 * إدارة الإعدادات وبركة المفاتيح (محفوظة محلياً بجهاز المستخدم،
 * عبر localStorage — متاحة فقط داخل domain الإضافة، مش بالكود)
 * ============================================================ */
(function () {
  "use strict";

  const STORAGE_KEY = "glm_excel_settings_v1";
  const COOLDOWN_MS = 60 * 60 * 1000; // ساعة تبريد عند 429

  const DEFAULTS = {
    keys: [],            // [{ key: "xxx", label: "", state: "active", cooldownUntil: 0 }]
    activeKeyIndex: 0,
    model: "glm-4.7-flash",
    baseUrl: "https://api.z.ai/api/paas/v4/chat/completions",
    autoRotate: true,
    temperature: 0.1,
    maxSampleRows: 5,
  };

  let cache = null;

  function load() {
    if (cache) return cache;
    try {
      const raw = window.localStorage.getItem(STORAGE_KEY);
      cache = Object.assign({}, DEFAULTS, raw ? JSON.parse(raw) : {});
    } catch (e) {
      cache = Object.assign({}, DEFAULTS);
    }
    return cache;
  }

  function save() {
    if (!cache) return;
    try {
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify(cache));
    } catch (e) {
      /* لو التخزين مقفول ما منوقف الشغل */
    }
  }

  const Settings = {
    get all() { return load(); },

    /* مفتاح فعال حالياً حسب الحالة (active أولاً، أو أول مفتاح ما بلش تبريدو) */
    get activeKey() {
      const s = load();
      if (!s.keys.length) return null;
      const now = Date.now();
      // المفتاح المحدد يدوياً إذا لسا شغال
      const manual = s.keys[s.activeKeyIndex];
      if (manual && manual.state !== "dead" && (!manual.cooldownUntil || manual.cooldownUntil < now)) {
        return { value: manual.key, index: s.activeKeyIndex };
      }
      // غيره: أول مفتاح متاح
      for (let i = 0; i < s.keys.length; i++) {
        const k = s.keys[i];
        if (k.state !== "dead" && (!k.cooldownUntil || k.cooldownUntil < now)) {
          return { value: k.key, index: i };
        }
      }
      return null;
    },

    addKey(keyStr, label) {
      const s = load();
      const k = String(keyStr || "").trim();
      if (!k) throw new Error("المفتاح فارغ");
      if (s.keys.some(function (x) { return x.key === k; })) throw new Error("المفتاح موجود مسبقاً");
      s.keys.push({ key: k, label: String(label || "").trim(), state: "active", cooldownUntil: 0 });
      save();
    },

    removeKey(i) {
      const s = load();
      s.keys.splice(i, 1);
      if (s.activeKeyIndex >= s.keys.length) s.activeKeyIndex = Math.max(0, s.keys.length - 1);
      save();
    },

    markCooldown(i, ms) {
      const s = load();
      if (s.keys[i]) {
        s.keys[i].cooldownUntil = Date.now() + (ms || COOLDOWN_MS);
        s.keys[i].state = "cooldown";
        save();
      }
    },

    markDead(i) {
      const s = load();
      if (s.keys[i]) { s.keys[i].state = "dead"; save(); }
    },

    resetStates() {
      const s = load();
      s.keys.forEach(function (k) { k.state = "active"; k.cooldownUntil = 0; });
      save();
    },

    setActive(i) {
      const s = load();
      if (i >= 0 && i < s.keys.length) { s.activeKeyIndex = i; save(); }
    },

    setModel(m) { load().model = m; save(); },
    setBaseUrl(u) { const s = load(); if (u) { s.baseUrl = u; save(); } },
    setAutoRotate(v) { load().autoRotate = !!v; save(); },
    setMaxSampleRows(n) { load().maxSampleRows = n | 0; save(); },

    get hasKeys() { return load().keys.length > 0; },
    get keyCount() { return load().keys.length; },
  };

  window.Settings = Settings;
})();
