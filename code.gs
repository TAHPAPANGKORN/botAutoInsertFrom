function submitGreenOfficeData() {
  var formUrl = 'https://docs.google.com/forms/d/1kWgUre0es8c1ftf93KP8tIBjmxJc591JlPIVSUUjhWQ/edit';
  
  try {
    var form = FormApp.openByUrl(formUrl);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("insertData"); 
    
    var lastRow = sheet.getLastRow();
    // ดึงข้อมูลคอลัมน์ A-AA (1-27)
    var data = sheet.getRange(2, 1, lastRow - 1, 27).getValues(); 
    
    // --- กรองเอาเฉพาะ "คำถาม" จริงๆ เท่านั้น (ข้าม Page Break) ---
    var allItems = form.getItems();
    var questions = allItems.filter(function(item) {
      var type = item.getType();
      return type !== FormApp.ItemType.PAGE_BREAK && 
             type !== FormApp.ItemType.SECTION_HEADER &&
             type !== FormApp.ItemType.IMAGE &&
             type !== FormApp.ItemType.VIDEO;
    });

    console.log("พบคำถามจริงทั้งหมด " + questions.length + " ข้อ (ไม่รวมตัวแบ่งหน้า)");

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      if (!row[1]) continue; // ถ้าคอลัมน์ B ว่างให้ข้าม

      var formResponse = form.createResponse();

      // ฟังก์ชันส่งข้อมูลเข้าข้อคำถามที่ถูกกรองแล้ว
      var addResponse = function(qIdx, value) {
        if (qIdx >= questions.length || value === "" || value === null) return;
        var item = questions[qIdx];
        var type = item.getType();
        var valStr = value.toString().trim();

        try {
          if (type == FormApp.ItemType.MULTIPLE_CHOICE) {
            formResponse.withItemResponse(item.asMultipleChoiceItem().createResponse(valStr));
          } else if (type == FormApp.ItemType.CHECKBOX) {
            var choices = valStr.split(',').map(function(s) { return s.trim(); });
            formResponse.withItemResponse(item.asCheckboxItem().createResponse(choices));
          } else if (type == FormApp.ItemType.SCALE) {
            // แปลงค่าเป็นตัวเลข และตรวจสอบว่าอยู่ในช่วง 1-5 หรือไม่
            var num = parseInt(valStr);
            if (!isNaN(num)) formResponse.withItemResponse(item.asScaleItem().createResponse(num));
          } else if (type == FormApp.ItemType.PARAGRAPH_TEXT) {
            formResponse.withItemResponse(item.asParagraphTextItem().createResponse(valStr));
          } else if (type == FormApp.ItemType.LIST) {
            formResponse.withItemResponse(item.asListItem().createResponse(valStr));
          } else {
            formResponse.withItemResponse(item.asTextItem().createResponse(valStr));
          }
        } catch (e) {
          console.warn("แถว " + (i+2) + " ข้อที่ " + (qIdx+1) + " (" + item.getTitle().substring(0,10) + "...) พลาด: " + e.message);
        }
      };

      // จับคู่คอลัมน์ใน Sheet กับลำดับคำถามในฟอร์ม (ข้าม Page Break แล้ว)
      // ลำดับ 0 = ข้อแรกในฟอร์ม, row[1] = คอลัมน์ B ใน Sheet
      for (var k = 0; k < questions.length; k++) {
        addResponse(k, row[k+1]); 
      }

      formResponse.submit();
      console.log("ส่งสำเร็จ: แถวที่ " + (i+2));
      Utilities.sleep(150); 
    }
    Browser.msgBox("เสร็จสิ้น! ข้อมูลเข้าสู่ระบบเรียบร้อยครับ");
  } catch (err) {
    console.error("Error: " + err.message);
  }
}
