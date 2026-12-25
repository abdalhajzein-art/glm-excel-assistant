#!/usr/bin/env node
/* ============================================================
 * GLM Excel Assistant — build.js
 * بياخد src/app.jsx ويرجمه لـ dist/app.js (JavaScript عادي)
 * باستخدام Babel المحلي من مجلد vendor — بدون إنترنت.
 * ============================================================ */
const fs = require("fs");
const path = require("path");

const ROOT = path.join(__dirname, "..");
const VENDOR = path.join(ROOT, "vendor", "babel.min.js");
const SRC = path.join(ROOT, "src", "app.jsx");
const OUT_DIR = path.join(ROOT, "dist");
const OUT = path.join(OUT_DIR, "app.js");

// babel-standalone بيصدّر نفسو عبر module.exports بالبيئات CommonJS
const Babel = require(VENDOR);
if (!Babel || typeof Babel.transform !== "function") {
  console.error("FATAL: Babel ما انحمّل من vendor/babel.min.js");
  process.exit(1);
}

const code = fs.readFileSync(SRC, "utf8");
const result = Babel.transform(code, {
  presets: ["react"],
  filename: "app.jsx",
});

fs.mkdirSync(OUT_DIR, { recursive: true });
fs.writeFileSync(OUT, result.code + "\n");
console.log("OK: built dist/app.js (" + result.code.length + " chars)");
