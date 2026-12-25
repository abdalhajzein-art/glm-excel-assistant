/* ============================================================
 * GLM Excel Assistant — executor.js
 * محرك التنفيذ: بياخد خطة العمليات JSON وينفذها عالملف
 * المفتوح فعلياً عبر Office.js — الحساب كله بصيغة إكسل الحقيقية.
 * ============================================================ */
(function () {
  "use strict";

  /* ---------- أدوات مساعدة ---------- */
  function normColor(hex) {
    // نحول "#4472C4" إلى "4472C4"
    return String(hex || "").replace("#", "").toUpperCase();
  }

  /* يحول عنوان خلية متل "H2" إلى { col: 8, row: 2 } */
  function parseAddr(addr) {
    const m = String(addr).match(/^\$?([A-Z]+)\$?(\d+)$/i);
    if (!m) return null;
    let col = 0;
    m[1].toUpperCase().split("").forEach(function (ch) { col = col * 26 + ch.charCodeAt(0) - 64; });
    return { col: col, row: parseInt(m[2], 10) };
  }
  /* يحول رقم عمود (1-based) لحرف/حروف متل 8 → "H" */
  function colLetter(n) {
    let s = "";
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }
  /* يحول شرط نصي متل ">1000" أو "<>قيد الانتظار" لكائن FilterCriteria الرسمي */
  function parseFilterCriteria(critStr) {
    const OPERATORS = {
      ">=": "GreaterThanOrEqualTo",
      "<=": "LessThanOrEqualTo",
      "<>": "NotEqualTo",
      ">": "GreaterThan",
      "<": "LessThan",
      "=": "EqualTo",
    };
    const s = String(critStr || "").trim();
    const m = s.match(/^(>=|<=|<>|=|>|<)?\s*(.*)$/);
    const crit = { filterOn: "Custom", criterion1: m[2] };
    if (m[1]) crit.operator = OPERATORS[m[1]];
    return crit;
  }

  function applyFormatOps(range, op) {
    // خط عريض / ألوان / حجم
    if (op.bold !== undefined) range.format.font.bold = !!op.bold;
    if (op.italic !== undefined) range.format.font.italic = !!op.italic;
    if (op.fontSize !== undefined) range.format.font.size = op.fontSize;
    if (op.fillColor) range.format.fill.color = normColor(op.fillColor);
    if (op.fontColor) range.format.font.color = normColor(op.fontColor);
    if (op.horizontalAlignment) range.format.horizontalAlignment = op.horizontalAlignment;
  }

  /* ---------- تنفيذ عملية واحدة، بترجع وصف نصي ---------- */
  function execOne(ctx, op) {
    const sheetName = op.sheet;
    const sheet = sheetName
      ? ctx.workbook.worksheets.getItemOrNullObject(sheetName)
      : ctx.workbook.worksheets.getActiveWorksheet();
    if (sheetName) sheet.load("name");

    switch (op.type) {
      case "write_cells": {
        if (op.cells && Object.keys(op.cells).length) {
          // cells: { "B5": "قيمة أو =معادلة" }
          // نكتبها كصيغ مباشرة (formulas) حتى لو القيمة نص عادي بتتفسّر صح
          Object.keys(op.cells).forEach(function (addr) {
            const val = op.cells[addr];
            if (typeof val === "string" && val.startsWith("=")) {
              sheet.getRange(addr).formulas = [[val]];
            } else {
              sheet.getRange(addr).values = [[val]];
            }
          });
          return ctx.sync().then(function () {
            return "كتابة " + Object.keys(op.cells).length + " خلية/خلايا";
          });
        }
        if (op.range && op.values) {
          const rng = sheet.getRange(op.range);
          // لو في خلية بتبلش بـ "=" منكتبها كصيغ حتى ما تنحفظ كنص
          const anyFormula = op.values.some(function (row) {
            return row.some(function (v) { return typeof v === "string" && v.startsWith("="); });
          });
          if (anyFormula) rng.formulas = op.values;
          else rng.values = op.values;
          return ctx.sync().then(function () {
            return "كتابة نطاق " + op.range;
          });
        }
        return Promise.resolve("write_cells بدون بيانات (تم تجاهله)");
      }

      case "insert_formula_column": {
        const col = op.columnLetter;
        const hr = op.headerRow || 1;
        const fd = op.firstDataRow || hr + 1;
        // العنوان
        sheet.getRange(col + hr).values = [[op.header]];
        sheet.getRange(col + hr).format.font.bold = true;
        // عدد الصفوف: من أول صف بيانات لآخر صف مستخدم بالشيت
        const bodyRange = sheet.getUsedRange().getLastRow().load("rowIndex");
        return ctx.sync().then(function () {
          const lastRow = bodyRange.rowIndex + 1; // 1-based
          if (lastRow < fd) return "ما في صفوف بيانات لإضافة المعادلة";
          // بنبني مصفوفة معادلات كاملة ونكتبها دفعة وحدة — أسرع وبدون autoFill (يلي بده ExcelApi 1.9)
          const formulas = [];
          for (let r = fd; r <= lastRow; r++) {
            const f = String(op.formula).replace(/\{r\}/g, String(r));
            formulas.push([f.startsWith("=") ? f : "=" + f]);
          }
          sheet.getRange(col + fd + ":" + col + lastRow).formulas = formulas;
          return 'إضافة عمود "' + op.header + '" بمعادلة على ' + (lastRow - fd + 1) + " صف";
        });
      }

      case "sort_table": {
        const rng = sheet.getRange(op.range);
        rng.load("rowCount,columnCount");
        return ctx.sync().then(function () {
          // التوقيع الرسمي: apply(fields, matchCase, hasHeaders) — ExcelApi 1.2
          rng.sort.apply(
            [{ key: rng.getColumn(op.columnIndex - 1), ascending: op.ascending !== false }],
            false,
            !!op.headerRow
          );
          return "فرز " + op.range + " حسب العمود رقم " + op.columnIndex;
        });
      }

      case "apply_autofilter": {
        // AutoFilter موجود على مستوى الورقة (worksheet.autoFilter.apply) — ExcelApi 1.9
        return ctx.sync().then(function () {
          sheet.autoFilter.apply(
            op.range,                                  // نطاق نصي متل "A1:F50"
            (op.columnIndex || 1) - 1,                // zero-based
            parseFilterCriteria(op.criteria)
          );
          return "فلترة " + op.range + (op.criteria ? " بشرط " + op.criteria : "");
        });
      }

      case "format_range": {
        const rng = sheet.getRange(op.range);
        applyFormatOps(rng, op);
        return ctx.sync().then(function () {
          return "تنسيق " + op.range;
        });
      }

      case "number_format": {
        const rng = sheet.getRange(op.range);
        rng.numberFormat = [[op.format]];
        return ctx.sync().then(function () {
          return "صيغة أرقام " + op.format + " على " + op.range;
        });
      }

      case "create_chart": {
        return ctx.sync().then(function () {
          const source = sheet.getRange(op.sourceRange);
          const chart = sheet.charts.add(
            String(op.chartType || "ColumnClustered"),
            source,
            "Auto"
          );
          if (op.title) chart.title.text = op.title;
          // setPosition بياخد عنوانين نصيين (خلية أعلى-يسار وخلية أسفل-يمين)
          if (op.anchor) {
            const a = parseAddr(op.anchor);
            if (a) {
              chart.setPosition(
                colLetter(a.col) + a.row,
                colLetter(a.col + 9) + (a.row + 14)
              );
            }
          }
          return ctx.sync().then(function () {
            return "رسم بياني " + (op.title || "") + " من " + op.sourceRange;
          });
        });
      }

      case "delete_rows": {
        const start = op.start || 1;
        const count = op.count || 1;
        const delRange = sheet.getRange(
          "A" + start + ":A" + (start + count - 1)
        );
        delRange.load("address");
        return ctx.sync().then(function () {
          delRange.delete(Excel.InsertShiftDirection.up);
          return "حذف " + count + " صف/صفوف من " + start;
        });
      }

      case "insert_rows": {
        const start = op.start || 1;
        const count = op.count || 1;
        return ctx.sync().then(function () {
          sheet
            .getRange("A" + start + ":A" + (start + count - 1))
            .insert(Excel.InsertShiftDirection.down);
          return "إدراج " + count + " صف/صفوف عند " + start;
        });
      }

      case "add_sheet": {
        const sh = ctx.workbook.worksheets.add(op.name || ("شيت جديد " + Date.now()));
        sh.activate();
        return ctx.sync().then(function () {
          return "إضافة شيت \"" + (op.name || "جديد") + '"';
        });
      }

      case "set_column_width": {
        const rng = sheet.getRange((op.columnLetter || "A") + "1");
        rng.format.columnWidth = op.width || 15;
        return ctx.sync().then(function () {
          return "عرض عمود " + op.columnLetter + " = " + (op.width || 15);
        });
      }

      default:
        return Promise.resolve("عملية غير معروفة: " + op.type + " (تم تجاهلها)");
    }
  }

  /* ---------- تنفيذ الخطة كاملة ---------- */
  function runPlan(plan) {
    return Excel.run(function (ctx) {
      let chain = Promise.resolve();
      const results = [];
      plan.operations.forEach(function (op) {
        chain = chain.then(function () {
          return execOne(ctx, op)
            .then(function (desc) { results.push({ op: op, desc: desc, ok: true }); })
            .catch(function (err) {
              results.push({
                op: op,
                desc: "فشلت: " + (err && err.message ? err.message : String(err)),
                ok: false,
              });
            });
        });
      });
      // ملاحظة: ctx.sync لازم تننده كـ ctx.sync() — تمريرها كمرجع بيفقد this
      return chain
        .then(function () { return ctx.sync(); })
        .then(function () { return results; })
        .catch(function () {
          // حتى لو sync الأخير فشل، منرجع يلي اننفذ قبل الخطأ
          return ctx.sync().then(function () { return results; }).catch(function () { return results; });
        });
    });
  }

  window.Executor = { runPlan: runPlan };
})();
