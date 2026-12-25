/* ============================================================
 * GLM Excel Assistant — executor.js
 * محرك التنفيذ: بياخد خطة العمليات JSON وينفذها عالملف
 * المفتوح فعلياً عبر Office.js — الحساب كله بصيغة إكسل الحقيقية.
 * ============================================================ */
(function () {
  "use strict";

  /* ---------- أدوات مساعدة ---------- */
  function getSheet(name) {
    return name
      ? Excel.run(function (ctx) {
          return ctx.workbook.worksheets.getItemOrNullObject(name).load("name").then(function (sh) {
            if (sh.isNullObject) throw new Error('الشيت "' + name + "' مش موجود");
            return ctx.sync().then(function () { return sh; });
          });
        })
      : Promise.resolve(null);
  }

  function normColor(hex) {
    // نحول "#4472C4" إلى "4472C4"
    return String(hex || "").replace("#", "").toUpperCase();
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
        const rng = sheet.getRange(op.range);
        if (op.cells && Object.keys(op.cells).length) {
          // cells: { "B5": "قيمة أو =معادلة" }
          Object.keys(op.cells).forEach(function (addr) {
            sheet.getRange(addr).values = [[op.cells[addr]]];
          });
          return Promise.resolve("كتابة " + Object.keys(op.cells).length + " خلية/خلايا");
        }
        if (op.range && op.values) {
          rng.values = op.values;
          return Promise.resolve("كتابة نطاق " + op.range);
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
          const f = String(op.formula).replace(/\{r\}/g, String(fd));
          sheet.getRange(col + fd).formulas = [[f.startsWith("=") ? f : "=" + f]];
          if (lastRow > fd) {
            sheet
              .getRange(col + fd)
              .autoFill(
                sheet.getRange(col + fd + ":" + col + lastRow),
                Excel.AutoFillType.fillCopy
              );
          }
          return "إضافة عمود \"" + op.header + '" بمعادلة على ' + (lastRow - fd + 1) + " صف";
        });
      }

      case "sort_table": {
        const rng = sheet.getRange(op.range);
        rng.load("rowCount,columnCount");
        return ctx.sync().then(function () {
          const sort = rng.sort;
          sort.apply(
            [{ key: rng.getColumn(op.columnIndex - 1), ascending: op.ascending !== false }],
            { matchCase: false, hasHeaders: !!op.headerRow }
          );
          return "فرز " + op.range + " حسب العمود رقم " + op.columnIndex;
        });
      }

      case "apply_autofilter": {
        const rng = sheet.getRange(op.range);
        return ctx.sync().then(function () {
          rng.autoFilter.apply({
            criteria: { columnIndex: (op.columnIndex || 1) - 1, criterion: op.criteria || "" },
          });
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
            Excel.ChartSeriesBy.auto
          );
          if (op.title) chart.title.text = op.title;
          if (op.anchor) {
            const anchor = sheet.getRange(op.anchor);
            chart.setPosition(anchor, anchor.getOffsetRanges(0, 1));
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
      return chain
        .then(ctx.sync)
        .then(function () { return results; })
        .catch(function (err) {
          return ctx.sync().then(function () { return results; }).catch(function () { return results; });
        });
    });
  }

  window.Executor = { runPlan: runPlan };
})();
