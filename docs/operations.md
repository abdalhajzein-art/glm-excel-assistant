# مرجع العمليات المدعومة

هاد الملف بيوثّق كل نوع عملية بالخطة JSON يلي النموذج بيرجّعها والمحرك بينفذها. النموذج مقيّد بهالأشكال بالبرومبت — أي شي غريب بيتجاهل.

## القاعدة العامة

- `sheet` اختياري. إذا انحذف → الشيت الفعّال.
- الفهارس (`columnIndex`) دايماً 1-based.
- المعادلات بصيغة إكسل الإنجليزية (`=SUM(A1:A5)`).

## العمليات

### 1. `write_cells` — كتابة قيم/معادلات
```json
{"type":"write_cells","sheet":"Sheet1","cells":{"B5":"=SUM(B2:B4)","B6":"الإجمالي"}}
```
أو كتابة نطاق دفعة وحدة:
```json
{"type":"write_cells","sheet":"Sheet1","range":"A1:C1","values":[["اسم","كمية","سعر"]]}
```

### 2. `insert_formula_column` — عمود معادلات كامل
```json
{"type":"insert_formula_column","sheet":"Sheet1","header":"المجموع","columnLetter":"E","headerRow":1,"firstDataRow":2,"formula":"=C{r}*D{r}"}
```
`{r}` بيتعوض برقم الصف. المعادلة بتتمدد تلقائياً على طول الجدول.

### 3. `sort_table` — فرز
```json
{"type":"sort_table","sheet":"Sheet1","range":"A1:F50","columnIndex":2,"ascending":false,"headerRow":1}
```

### 4. `apply_autofilter` — فلترة
```json
{"type":"apply_autofilter","sheet":"Sheet1","range":"A1:F50","columnIndex":3,"criteria":">1000"}
```
الشرط بيتقبل: `>1000`، `<=50`، `<>قيد الانتظار`، `=دمشق`، أو نص صريح (`دمشق` = يساوي).
**متطلبات:** فلترة النطاق (AutoFilter) بدها **Excel 2019 / 365** (ExcelApi 1.9) — عإكسل 2016 باقي العمليات شغالة ما عداها.

### 5. `format_range` — تنسيق
```json
{"type":"format_range","sheet":"Sheet1","range":"A1:F1","bold":true,"fillColor":"#4472C4","fontColor":"#FFFFFF","fontSize":12}
```
خيارات إضافية: `italic`, `horizontalAlignment` (`"Center"`, `"Right"`, `"Left"`).

### 6. `number_format` — صيغة أرقام
```json
{"type":"number_format","sheet":"Sheet1","range":"C2:C100","format":"#,##0.00"}
```

### 7. `create_chart` — رسم بياني
```json
{"type":"create_chart","sheet":"Sheet1","chartType":"ColumnClustered","sourceRange":"A1:B13","title":"مبيعات شهرية","anchor":"H2"}
```
`anchor` = الخلية يلي بتبدأ منّها مساحة الرسم (بياخد ~10 أعمدة × 15 صف تلقائياً).
أنواع مدعومة: `ColumnClustered`, `BarClustered`, `Line`, `Pie`, `Doughnut`, `Area`.

### 8. `delete_rows` / `insert_rows` — صفوف
```json
{"type":"delete_rows","sheet":"Sheet1","start":5,"count":3}
{"type":"insert_rows","sheet":"Sheet1","start":2,"count":1}
```

### 9. `add_sheet` — شيت جديد
```json
{"type":"add_sheet","name":"تقرير شهري"}
```
الشيت الجديد بيتفعّل تلقائياً.

### 10. `set_column_width` — عرض عمود
```json
{"type":"set_column_width","sheet":"Sheet1","columnLetter":"B","width":22}
```

## مثال خطة كاملة

طلب المستخدم: *"أضف عمود مجموع ورتّب تنازلي حسبه ورسم بياني للنتيجة"*

```json
{
  "reply": "أضفت عمود المجموع، رتّبت الجدول تنازلي حسبه، ورسمت بياني للمبيعات.",
  "operations": [
    {"type":"insert_formula_column","header":"المجموع","columnLetter":"E","headerRow":1,"firstDataRow":2,"formula":"=SUM(C{r}:D{r})"},
    {"type":"sort_table","range":"A1:E50","columnIndex":5,"ascending":false,"headerRow":1},
    {"type":"create_chart","chartType":"ColumnClustered","sourceRange":"A1:A50","title":"حسب المجموع","anchor":"G2"}
  ]
}
```
