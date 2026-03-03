function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const action = e.parameter.action;

  // 🔹 إضافة بيانات
  if (action === "add") {
    const name = e.parameter.name;
    const phone = e.parameter.phone;
    const address = e.parameter.address;

    if (!name || !phone || !address) {
      return json({ success: false, message: "جميع الحقول مطلوبة" });
    }

    const date = new Date();
    sheet.appendRow([name, phone, address, date]);
    const rowNumber = sheet.getLastRow();

    return json({
      success: true,
      savedData: { rowNumber, name, phone, address, date },
    });
  }

  // 🔹 جلب البيانات
  if (action === "get") {
    const data = sheet.getDataRange().getValues();
    const headers = data.shift(); // رؤوس الأعمدة

    const rows = data.map((r, i) => {
      let obj = {};
      headers.forEach((h, idx) => (obj[h] = r[idx]));

      // رقم الصف الحقيقي داخل الشيت
      obj.rowNumber = i + 2;
      return obj;
    });

    return json({ success: true, rows });
  }

  // 🔹 تحديث صف
  if (action === "update") {
    const rowNumber = Number(e.parameter.rowNumber);
    const name = e.parameter.name;
    const phone = e.parameter.phone;
    const address = e.parameter.address;

    if (!rowNumber || rowNumber < 2) {
      return json({ success: false, message: "رقم الصف غير صالح" });
    }

    if (!name || !phone || !address) {
      return json({ success: false, message: "جميع الحقول مطلوبة" });
    }

    // تحديث الصف مباشرة
    sheet
      .getRange(rowNumber, 1, 1, 4)
      .setValues([[name, phone, address, new Date()]]);

    return json({
      success: true,
      updatedData: { rowNumber, name, phone, address },
    });
  }

  // 🔹 حذف صف
  if (action === "delete") {
    const rowNumber = Number(e.parameter.rowNumber);
    if (rowNumber) {
      sheet.deleteRow(rowNumber);
      return json({ success: true });
    }

    return json({ success: false, message: "رقم الصف غير صالح" });
  }

  return json({ success: false, message: "Invalid action" });
}

// helper
function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  );
}
