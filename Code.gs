function onFormSubmit(e) {
  // --- [ 1. ตั้งค่าพื้นฐาน ] ---
  const TEMPLATE_ID = '1fPteNPytvzcAxfY9E5wDUr9TGMB_akWPj2vWquHNo4A';
  const DEFAULT_FOLDER_ID = '1FiOU1U_UvFUL8IsNWoloHa_2Wu2ql644';
  const PDF_LINK_COL_NAME = 'PDF Link'; 

  // ปรับให้รองรับทั้ง Form Submit และ Manual Test
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = (e && e.range) ? e.range.getRow() : (e && e.customRow ? e.customRow : sheet.getLastRow());
  
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => h.toString().trim());
  const lastRowData = sheet.getRange(lastRow, 1, 1, sheet.getLastColumn()).getValues()[0];

  try {
    const destinationFolder = DriveApp.getFolderById(DEFAULT_FOLDER_ID);
    
    // ฟังก์ชันช่วยหาค่าจากชื่อคอลัมน์ (ใช้ Exact Match เพื่อความชัวร์)
    const getVal = (title) => {
      const idx = headers.indexOf(title.trim());
      return (idx > -1) ? lastRowData[idx].toString().trim() : "";
    };

    // --- [ 2. จัดการวันที่และชื่อไฟล์ ] ---
    const timestamp = lastRowData[0]; 
    const formattedDate = (timestamp instanceof Date) ? Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'dd/MM/yyyy') : "";

    const name = getVal('ชื่อ-นามสกุล') || 'New_Applicant';
    const pos = getVal('ตำแหน่งที่ต้องการสมัคร ลำดับที่ 1') || 'Position';
    const fileName = 'ใบสมัคร_' + name + '_' + pos;

    const copyFile = DriveApp.getFileById(TEMPLATE_ID).makeCopy(fileName, destinationFolder);
    const presentation = SlidesApp.openById(copyFile.getId());

    // --- [ 3. แทนที่ข้อความปกติทั่วไป ] ---
    headers.forEach((header, index) => {
      if (!header || header === PDF_LINK_COL_NAME || header === 'แทรกรูปภาพ') return;
      const tag = '<<' + header + '>>';
      let value = lastRowData[index];
      
      if (value instanceof Date) {
        value = Utilities.formatDate(value, Session.getScriptTimeZone(), 'dd/MM/yyyy');
      } else {
        value = (value === null || value === undefined) ? "" : value.toString();
      }

      presentation.getSlides().forEach(slide => slide.replaceAllText(tag, value));
    });

    presentation.getSlides().forEach(slide => slide.replaceAllText('<<วันที่สมัคร>>', formattedDate));

    // --- [ 4. ตรรกะติ๊กถูกแม่นยำสูง ] ---
    const checkLogic = (sourceHeader, optionsArray) => {
      const answer = getVal(sourceHeader); // ค่าใน Sheet เช่น "ได้"
      
      optionsArray.forEach(opt => {
        const shortOpt = opt.split(' / ')[0].trim(); // "ได้ / Yes" -> "ได้"
        const tagShort = '<<' + sourceHeader.trim() + '[' + shortOpt + ']>>';
        const tagFull = '<<' + sourceHeader.trim() + '[' + opt.trim() + ']>>';
        
        // ติ๊กถูกเมื่อ Answer ตรงกับคำสั้น หรือ คำเต็มเป๊ะๆ
        const mark = (answer === opt.trim() || answer === shortOpt) ? "✓" : "";
        
        presentation.getSlides().forEach(slide => {
          slide.replaceAllText(tagShort, mark);
          slide.replaceAllText(tagFull, mark);
        });
      });
      
      // เคสพิเศษ: สถานภาพทางทหารช่อง [อื่นๆ]
      if (sourceHeader === 'สถานภาพทางทหาร') {
        const isStandard = optionsArray.some(opt => answer === opt.trim() || answer === opt.split(' / ')[0].trim());
        const markOther = (answer !== "" && !isStandard) ? "✓" : "";
        presentation.getSlides().forEach(slide => slide.replaceAllText('<<สถานภาพทางทหาร[อื่นๆ]>>', markOther));
      }
    };

    // --- [ 5. ลงทะเบียนรายการ Checkbox ] ---
    // การใช้ตัวแปร qSSO, qComputer แบบที่คุณทำนั้นดีมากครับ ช่วยให้อ่านโค้ดง่าย
    const qSSO = 'เคยเป็นผู้ประกันตนหรือไม่';
    checkLogic(qSSO, ['เคยเป็นผู้ประกันตน / Yes', 'ไม่เคยเป็นผู้ประกันตน / No']);

    const qComputer = 'คอมพิวเตอร์/Computer';
    checkLogic(qComputer, ['ได้ / Yes (Computer)', 'ไม่ได้ / No (Computer)']);

    const qDriving = 'ขับรถยนต์/Driving';
    checkLogic(qDriving, ['ได้ / Yes (Driving)', 'ไม่ได้ / No (Driving)']);

    const qInterested = 'ท่านมีความสนใจที่จะไปทำงานต่างจังหวัดกับบริษัทฯ หรือบริษัทในเครือหรือไม่ / Are you interested working in other provinces with Company?';
    checkLogic(qInterested, ['สนใจ / Yes', 'ไม่สนใจ / No']);

    const qCanWork = 'ท่านสามารถเดินทางไปทำงานต่างจังหวัด ได้หรือไม่ / Can you work in the province?';
    checkLogic(qCanWork, ['ได้ / Yes', 'ไม่ได้ / No']);

    checkLogic('สถานภาพทางทหาร', ['ได้รับการยกเว้น', 'ปลดเป็นทหารกองหนุน', 'ยังไม่ได้รับการเกณฑ์']);
    checkLogic('สถานภาพสมรส', ['โสด', 'แต่งงาน', 'หย่าร้าง', 'หม้าย', 'แยกกันอยู่']);
    checkLogic('เป็นผู้กู้ยืม กองทุนให้ยืมเพื่อการศึกษา(กยศ.)', ['ใช่ ยินดีให้บริษัทหักและนำส่งตามหลักเกณฑ์ กองทุนฯ', 'ไม่ใช่']);
    
    const levels = ['ดี', 'ปานกลาง', 'พอใช้'];
    ['พูด (ภาษาไทย)', 'เขียน (ภาษาไทย)', 'อ่าน (ภาษาไทย)', 
     'พูด (ภาษาอังกฤษ)', 'เขียน (ภาษาอังกฤษ)', 'อ่าน (ภาษาอังกฤษ)',
     'พูด (อื่นๆ)', 'เขียน (อื่นๆ)', 'อ่าน (อื่นๆ)'].forEach(l => checkLogic(l, levels));

    // --- [ 6. จัดการรูปภาพ ] ---
    const photoUrl = getVal('แทรกรูปภาพ');
    if (photoUrl) {
      const match = photoUrl.toString().match(/[-\w]{25,}/);
      if (match) {
        try {
          const imgBlob = DriveApp.getFileById(match[0]).getBlob();
          presentation.getSlides().forEach(slide => {
            slide.getShapes().forEach(shape => {
              if (shape.getText().asString().includes('<<แทรกรูปภาพ>>')) {
                slide.insertImage(imgBlob, shape.getLeft(), shape.getTop(), shape.getWidth(), shape.getHeight());
                shape.remove();
              }
            });
          });
        } catch (e) { console.warn("Image error: " + e); }
      }
    }

    // --- [ 7. บันทึกและสร้าง PDF ] ---
    presentation.saveAndClose();
    Utilities.sleep(2000); 

    const pdfFile = destinationFolder.createFile(copyFile.getAs('application/pdf').setName(fileName + '.pdf'));
    copyFile.setTrashed(true); 

    // แปะ Link กลับลง Sheet ในแถวที่ถูกต้อง
    const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => h.toString().trim());
    const pdfColIdx = finalHeaders.indexOf(PDF_LINK_COL_NAME) + 1;
    if (pdfColIdx > 0) {
      sheet.getRange(lastRow, pdfColIdx).setValue(pdfFile.getUrl());
    }

    console.log('✅ สำเร็จ: ' + pdfFile.getUrl());

  } catch (err) {
    console.error('❌ ข้อผิดพลาด: ' + err.toString());
  }
}

// ฟังก์ชัน Test ที่คุณเขียนไว้ (ไม่ต้องแก้ไขอะไร)
function testAndDuplicateRow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  
  const dataToCopy = sheet.getRange(lastRow, 1, 1, lastColumn).getValues();
  sheet.appendRow(dataToCopy[0]);
  const newRow = sheet.getLastRow();
  
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const pdfColIdx = headers.indexOf('PDF Link') + 1;
  if (pdfColIdx > 0) sheet.getRange(newRow, pdfColIdx).clearContent();

  console.log("👯 ก๊อปปี้ข้อมูลจากแถว " + lastRow + " ไปยังแถวใหม่ที่ " + newRow);
  onFormSubmit({ customRow: newRow });
}

function debugHeaders() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  headers.forEach((h, i) => console.log(i, JSON.stringify(h)));
}

function debugValues() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const lastRow = sheet.getLastRow();
  const data = sheet.getRange(lastRow, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  ['คอมพิวเตอร์/Computer', 'ขับรถยนต์/Driving'].forEach(key => {
    const idx = headers.indexOf(key);
    console.log(key, '->', JSON.stringify(data[idx]));
  });
}

function debugSlideTags() {
  const TEMPLATE_ID = '1fPteNPytvzcAxfY9E5wDUr9TGMB_akWPj2vWquHNo4A';
  const presentation = SlidesApp.openById(TEMPLATE_ID);
  
  presentation.getSlides().forEach((slide, si) => {
    slide.getShapes().forEach(shape => {
      const text = shape.getText().asString();
      if (text.includes('Computer') || text.includes('Driving')) {
        console.log(`Slide ${si+1}:`, JSON.stringify(text));
      }
    });
  });
}

function debugReplace() {
  const TEMPLATE_ID = '1fPteNPytvzcAxfY9E5wDUr9TGMB_akWPj2vWquHNo4A';
  const presentation = SlidesApp.openById(TEMPLATE_ID);
  
  const testCases = [
    { tag: '<<คอมพิวเตอร์/Computer[ได้ / Yes (Computer)]>>', mark: '✓' },
    { tag: '<<คอมพิวเตอร์/Computer[ไม่ได้ / No (Computer)]>>', mark: '' },
  ];
  
  testCases.forEach(({ tag, mark }) => {
    presentation.getSlides().forEach(slide => {
      const result = slide.replaceAllText(tag, mark);
      console.log(`Replace "${tag}" -> "${mark}" : ${result} occurrences`);
    });
  });
  
  presentation.saveAndClose();
}
