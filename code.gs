/**
 * ============================================================
 * 🎓 UNIVERSITET TALABASI UCHUN TO'LIQ REJALASHTIRGICH 2026
 * ============================================================
 * TO'LIQ TUZATILGAN VERSIYA
 * - Freeze + Merge ziddiyati tuzatildi (sarlavha merge qilinmaydi)
 * - Barcha formulalar IFERROR bilan himoyalangan
 * - SUMPRODUCT xatolari N()/ISNUMBER bilan tuzatildi
 * - DATEVALUE o'rniga DATE() (lokal mustaqil)
 * - Weekend ranglash conditional formatting bilan (tezroq)
 *
 * FOYDALANISH:
 * 1. Bo'sh Google Sheet oching (sheets.new)
 * 2. Extensions > Apps Script
 * 3. Bu kodni joylashtiring, saqlang (Ctrl+S)
 * 4. Sheet-ga qayting, F5 bosing
 * 5. Menyu: 🎓 Planner > 📅 Planner yaratish
 */

var YEAR = 2026;
var MONTHS_UZ = ['Yanvar','Fevral','Mart','Aprel','May','Iyun','Iyul','Avgust','Sentyabr','Oktyabr','Noyabr','Dekabr'];
var WEEKDAYS_UZ = ['Yakshanba','Dushanba','Seshanba','Chorshanba','Payshanba','Juma','Shanba'];

// ==================== MENU ====================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎓 Planner')
    .addItem('🚀 HAMMASINI YARATISH', 'createPlanner')
    .addSeparator()
    .addItem('1️⃣ Asosiy (Ko\'rsatma, Dashboard, Maqsad, GPA)', 'buildBasics')
    .addItem('2️⃣ Oylar: Yanvar—Iyun', 'buildFirstHalf')
    .addItem('3️⃣ Oylar: Iyul—Dekabr', 'buildSecondHalf')
    .addItem('4️⃣ Akademik (Dars jadvali, Deadline, Imtihon)', 'buildAcademic')
    .addItem('5️⃣ Tracker-lar (Byudjet, Kitob, Sport, Odat...)', 'buildTrackers')
    .addItem('6️⃣ Rivojlanish (Islom, Kasb, Til, Ijtimoiy)', 'buildDevelopment')
    .addSeparator()
    .addItem('📅 Bugungi kunga o\'tish', 'goToToday')
    .addToUi();
}

// ==================== BOSQICHLI ISHGA TUSHIRISH ====================
function buildBasics() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureLocale(ss);
  createGuide(ss);
  createDashboard(ss);
  createGoals(ss);
  createGPA(ss);
  removeDefaultSheet(ss);
  SpreadsheetApp.getUi().alert('✅ 1-bosqich tayyor! Endi "2️⃣ Oylar: Yanvar—Iyun" ni bosing.');
}
function buildFirstHalf() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureLocale(ss);
  for (var m = 0; m < 6; m++) createMonth(ss, m);
  SpreadsheetApp.getUi().alert('✅ 2-bosqich tayyor! Endi "3️⃣ Oylar: Iyul—Dekabr" ni bosing.');
}
function buildSecondHalf() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureLocale(ss);
  for (var m = 6; m < 12; m++) createMonth(ss, m);
  SpreadsheetApp.getUi().alert('✅ 3-bosqich tayyor! Endi "4️⃣ Akademik" ni bosing.');
}
function buildAcademic() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureLocale(ss);
  createSchedule(ss);
  createTasks(ss);
  createExams(ss);
  SpreadsheetApp.getUi().alert('✅ 4-bosqich tayyor! Endi "5️⃣ Tracker-lar" ni bosing.');
}
function buildTrackers() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureLocale(ss);
  createBudget(ss);
  createSavings(ss);
  createBooks(ss);
  createFitness(ss);
  createHabits(ss);
  createReflection(ss);
  createContacts(ss);
  SpreadsheetApp.getUi().alert('✅ 5-bosqich tayyor! Endi "6️⃣ Rivojlanish" ni bosing.');
}
function buildDevelopment() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureLocale(ss);
  createIslam(ss);
  createCareer(ss);
  createLanguage(ss);
  createSocial(ss);
  ss.setActiveSheet(ss.getSheetByName('📖 Ko\'rsatma'));
  SpreadsheetApp.getUi().alert('🎉 TAYYOR! Barcha sheetlar yaratildi!');
}

// ==================== HAMMASINI BIRDAN ====================
function createPlanner() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureLocale(ss);
  createGuide(ss);
  createDashboard(ss);
  createGoals(ss);
  createGPA(ss);
  for (var m = 0; m < 12; m++) createMonth(ss, m);
  createSchedule(ss);
  createTasks(ss);
  createExams(ss);
  createBudget(ss);
  createSavings(ss);
  createBooks(ss);
  createFitness(ss);
  createHabits(ss);
  createReflection(ss);
  createContacts(ss);
  createIslam(ss);
  createCareer(ss);
  createLanguage(ss);
  createSocial(ss);
  removeDefaultSheet(ss);
  ss.setActiveSheet(ss.getSheetByName('📖 Ko\'rsatma'));
  SpreadsheetApp.getUi().alert('🎉 TAYYOR! Planner to\'liq yaratildi (20+ sheet).');
}

// ==================== YORDAMCHI ====================
function ensureLocale(ss) {
  // Formulalar vergul (,) bilan yozilgani uchun en_US lokal kerak.
  // Aks holda o'zbek/rus lokalida "Formula tahlil qilinmadi" xatosi chiqadi.
  try {
    if (ss.getSpreadsheetLocale() !== 'en_US') {
      ss.setSpreadsheetLocale('en_US');
      SpreadsheetApp.flush();
    }
  } catch (e) {}
}

function removeDefaultSheet(ss) {
  try {
    var s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Лист1') || ss.getSheetByName('Varaq1');
    if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  } catch (e) {}
}

function goToToday() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var t = new Date();
  var sheet = ss.getSheetByName('📅 ' + MONTHS_UZ[t.getMonth()]);
  if (sheet) {
    ss.setActiveSheet(sheet);
    sheet.setActiveRange(sheet.getRange(t.getDate() + 2, 1));
  }
}



// ==================== OYLIK SHEET ====================
function createMonth(ss, monthIndex) {
  var name = MONTHS_UZ[monthIndex];
  var sheet = ss.getSheetByName('📅 ' + name);
  if (!sheet) sheet = ss.insertSheet('📅 ' + name);
  sheet.clear();
  // Eski conditional format va validation tozalash
  sheet.clearConditionalFormatRules();

  var headers = ['Kun','Hafta kuni','Turi',
    '06:00','07:00','08:00','09:00','10:00','11:00','12:00',
    '13:00','14:00','15:00','16:00','17:00','18:00','19:00',
    '20:00','21:00','22:00','23:00',
    'Muhim vazifalar','Dars jadvali','Deadline',
    'Sport','Suv','Kayfiyat','Uyqu','Kun bahosi'];
  var nCols = headers.length; // 29

  // SARLAVHA — MERGE QILINMAYDI (freeze ziddiyatini oldini olish uchun)
  // Faqat fon rangi + matn overflow
  sheet.getRange(1, 1, 1, nCols).setBackground('#1a73e8');
  sheet.getRange('A1').setValue('📅 ' + name.toUpperCase() + ' ' + YEAR + ' — KUNLIK PLANNER')
    .setFontColor('white').setFontWeight('bold').setFontSize(12);

  // Header qatori
  sheet.getRange(2, 1, 1, nCols).setValues([headers])
    .setFontWeight('bold').setBackground('#e8eaed').setFontSize(9)
    .setHorizontalAlignment('center');

  // BATCH: barcha kunlar
  var daysInMonth = new Date(YEAR, monthIndex + 1, 0).getDate();
  var data = [];
  for (var d = 1; d <= daysInMonth; d++) {
    var dt = new Date(YEAR, monthIndex, d);
    var wd = dt.getDay();
    var row = [
      Utilities.formatDate(dt, 'GMT+5', 'dd.MM.yyyy'),
      WEEKDAYS_UZ[wd],
      (wd === 0 || wd === 6) ? '🟡 Dam olish' : '🟢 Ish kuni'
    ];
    for (var c = 0; c < nCols - 3; c++) row.push('');
    data.push(row);
  }
  sheet.getRange(3, 1, daysInMonth, nCols).setValues(data);

  var lastRow = daysInMonth + 2;

  // Sport checkbox (25-ustun = Y)
  sheet.getRange(3, 25, daysInMonth, 1).insertCheckboxes();
  // Suv (26 = Z)
  setListValidation(sheet.getRange(3, 26, daysInMonth, 1), ['1','2','3','4','5','6','7','8']);
  // Kayfiyat (27 = AA)
  setListValidation(sheet.getRange(3, 27, daysInMonth, 1), ['😊 A\'lo','🙂 Yaxshi','😐 O\'rta','😔 Yomon']);
  // Uyqu (28 = AB)
  setListValidation(sheet.getRange(3, 28, daysInMonth, 1), ['4','5','6','7','8','9','10']);
  // Kun bahosi (29 = AC)
  setListValidation(sheet.getRange(3, 29, daysInMonth, 1), ['1','2','3','4','5','6','7','8','9','10']);

  // WEEKEND RANGLASH — conditional formatting (1 ta qoida, tez)
  var weekendRange = sheet.getRange(3, 1, daysInMonth, nCols);
  var rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=OR($B3="Shanba",$B3="Yakshanba")')
    .setBackground('#fff8e1')
    .setRanges([weekendRange])
    .build();
  sheet.setConditionalFormatRules([rule]);

  // OYLIK XULOSA
  var sr = lastRow + 2;
  sheet.getRange(sr, 1).setValue('📊 OYLIK XULOSA').setFontWeight('bold').setFontSize(12);
  sheet.getRange(sr + 1, 1).setValue('Sport kunlari:');
  sheet.getRange(sr + 1, 2).setFormula('=IFERROR(COUNTIF(Y3:Y' + lastRow + ',TRUE),0)');
  sheet.getRange(sr + 2, 1).setValue('O\'rtacha uyqu (soat):');
  sheet.getRange(sr + 2, 2).setFormula('=IFERROR(ROUND(AVERAGE(AB3:AB' + lastRow + '),1),"—")');
  sheet.getRange(sr + 3, 1).setValue('O\'rtacha kun bahosi:');
  sheet.getRange(sr + 3, 2).setFormula('=IFERROR(ROUND(AVERAGE(AC3:AC' + lastRow + '),1),"—")');
  sheet.getRange(sr + 4, 1).setValue('Jami suv (stakan):');
  sheet.getRange(sr + 4, 2).setFormula('=IFERROR(SUM(Z3:Z' + lastRow + '),0)');

  // FREEZE — endi xatosiz (sarlavha merge qilinmagan)
  sheet.setFrozenRows(2);
  sheet.setFrozenColumns(3);

  // Ustun kengliklari
  sheet.setColumnWidth(1, 85);
  sheet.setColumnWidth(2, 85);
  sheet.setColumnWidth(3, 95);
  for (var k = 4; k <= 21; k++) sheet.setColumnWidth(k, 70);
  sheet.setColumnWidth(22, 160);
  sheet.setColumnWidth(23, 130);
  sheet.setColumnWidth(24, 120);
  sheet.setColumnWidth(25, 55);
  sheet.setColumnWidth(26, 45);
  sheet.setColumnWidth(27, 85);
  sheet.setColumnWidth(28, 55);
  sheet.setColumnWidth(29, 75);
}

// Yordamchi: ro'yxatli validation
function setListValidation(range, list) {
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true).build();
  range.setDataValidation(rule);
}



// ==================== DASHBOARD ====================
function createDashboard(ss) {
  var sheet = ss.getSheetByName('📊 Dashboard');
  if (!sheet) sheet = ss.insertSheet('📊 Dashboard', 0);
  sheet.clear();
  sheet.clearConditionalFormatRules();

  // Sarlavha — merge (bu sheet-da freeze columns yo'q, xavfsiz)
  sheet.getRange('A1:D1').merge().setValue('🎓 UNIVERSITET TALABASI PLANNER ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#1a73e8')
    .setFontColor('white').setHorizontalAlignment('center');

  // Asosiy ma'lumotlar (formulalar lokal-mustaqil: DATE())
  sheet.getRange('A3').setValue('📅 Bugun:');
  sheet.getRange('B3').setFormula('=TEXT(TODAY(),"dd.MM.yyyy")');
  sheet.getRange('A4').setValue('📈 Yil progressi:');
  sheet.getRange('B4').setFormula('=ROUND((TODAY()-DATE(' + YEAR + ',1,1))/(DATE(' + YEAR + ',12,31)-DATE(' + YEAR + ',1,1))*100,1)&"%"');

  // Semestr
  sheet.getRange('A6:D6').merge().setValue('📚 SEMESTR MA\'LUMOTLARI')
    .setFontWeight('bold').setBackground('#e8f0fe');
  sheet.getRange('A7:D7').setValues([['Semestr','Boshlanish','Tugash','Qolgan kun']]).setFontWeight('bold');
  sheet.getRange('A8').setValue('Bahor');
  sheet.getRange('B8').setValue('02.02.2026');
  sheet.getRange('C8').setValue('15.06.2026');
  sheet.getRange('D8').setFormula('=IF(DATE(' + YEAR + ',6,15)>TODAY(),DATE(' + YEAR + ',6,15)-TODAY(),"Tugagan")');
  sheet.getRange('A9').setValue('Kuz');
  sheet.getRange('B9').setValue('01.09.2026');
  sheet.getRange('C9').setValue('25.12.2026');
  sheet.getRange('D9').setFormula('=IF(DATE(' + YEAR + ',12,25)>TODAY(),DATE(' + YEAR + ',12,25)-TODAY(),"Tugagan")');

  // Statistika (cross-sheet, IFERROR bilan himoyalangan)
  sheet.getRange('A11:D11').merge().setValue('📊 UMUMIY STATISTIKA')
    .setFontWeight('bold').setBackground('#e8f0fe');
  sheet.getRange('A12').setValue('🎯 Umumiy GPA:');
  sheet.getRange('B12').setFormula('=IFERROR(\'🎓 GPA\'!B28,"—")');
  sheet.getRange('C12').setValue('📖 O\'qilgan kitoblar:');
  sheet.getRange('D12').setFormula('=IFERROR(COUNTA(\'📚 Kitoblar\'!B3:B32),0)');
  sheet.getRange('A13').setValue('💰 Jami tejamkorlik:');
  sheet.getRange('B13').setFormula('=IFERROR(\'💰 Byudjet\'!E15,0)');
  sheet.getRange('C13').setValue('💵 Jamg\'arma:');
  sheet.getRange('D13').setFormula('=IFERROR(\'💵 Tejamkorlik\'!B5&" / "&\'💵 Tejamkorlik\'!B4,"—")');
  sheet.getRange('A14').setValue('🕌 Namaz (bu oy):');
  sheet.getRange('B14').setFormula('=IFERROR(\'🕌 Islom amallari\'!B36,"—")');
  sheet.getRange('C14').setValue('🗣️ O\'rganilgan so\'z:');
  sheet.getRange('D14').setFormula('=IFERROR(\'🗣️ Til o\'\'rganish\'!B5,0)');

  // Ogohlantirish (yaqin deadline)
  sheet.getRange('A16:D16').merge().setValue('⏰ YAQIN DEADLINE-LAR (Vazifalar sahifasidan)')
    .setFontWeight('bold').setBackground('#fef7e0');
  sheet.getRange('A17').setValue('Bajarilmagan vazifalar:');
  sheet.getRange('B17').setFormula('=IFERROR(COUNTIF(\'⏰ Vazifalar\'!E3:E52,"⬜ Bajarilmagan"),0)');
  sheet.getRange('C17').setValue('Yaqin imtihonlar:');
  sheet.getRange('D17').setFormula('=IFERROR(COUNTA(\'📝 Imtihonlar\'!B3:B22),0)');

  // Motivatsiya
  sheet.getRange('A19:D19').merge().setValue('💡 MOTIVATSIYA')
    .setFontWeight('bold').setBackground('#fce8e6');
  sheet.getRange('A20:D20').merge().setValue('"Kelajak bugun nima qilishingizga bog\'liq." — Mahatma Gandi')
    .setFontStyle('italic');
  sheet.getRange('A21:D21').merge().setValue('"Ikki kuni teng o\'tgan kishi ziyon ko\'rguvchidir." — Hadis')
    .setFontStyle('italic');

  sheet.setColumnWidth(1, 170);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 170);
  sheet.setColumnWidth(4, 140);
  sheet.setFrozenRows(1);
}

// ==================== MAQSADLAR ====================
function createGoals(ss) {
  var sheet = ss.getSheetByName('🎯 Maqsadlar');
  if (!sheet) sheet = ss.insertSheet('🎯 Maqsadlar');
  sheet.clear();

  sheet.getRange('A1:F1').merge().setValue('🎯 ' + YEAR + '-YIL MAQSADLARI')
    .setFontSize(16).setFontWeight('bold').setBackground('#34a853')
    .setFontColor('white').setHorizontalAlignment('center');

  sheet.getRange('A3:F3').setValues([['#','Maqsad','Kategoriya','Muddat','Status','Progress %']])
    .setFontWeight('bold').setBackground('#d9ead3');

  var rows = [];
  for (var i = 1; i <= 12; i++) rows.push([i,'','','','','']);
  sheet.getRange(4, 1, 12, 6).setValues(rows);

  setListValidation(sheet.getRange('C4:C15'), ['📚 Ta\'lim','💪 Salomatlik','💰 Moliya','🧑‍💻 Karera','🧘 Shaxsiy','🎨 Ijod']);
  setListValidation(sheet.getRange('E4:E15'), ['⬜ Boshlanmagan','🔄 Jarayonda','✅ Bajarildi','❌ Bekor']);

  sheet.setColumnWidth(1, 40);
  sheet.setColumnWidth(2, 320);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 110);
  sheet.setColumnWidth(5, 140);
  sheet.setColumnWidth(6, 100);
  sheet.setFrozenRows(3);
}



// ==================== GPA TRACKER ====================
function createGPA(ss) {
  var sheet = ss.getSheetByName('🎓 GPA');
  if (!sheet) sheet = ss.insertSheet('🎓 GPA');
  sheet.clear();

  sheet.getRange('A1:G1').merge().setValue('🎓 GPA TRACKER — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#7c4dff')
    .setFontColor('white').setHorizontalAlignment('center');

  var bahoList = ['A+ (4.0)','A (3.7)','B+ (3.3)','B (3.0)','C+ (2.7)','C (2.3)','D (2.0)','F (0)'];
  var hdr = ['#','Fan nomi','O\'qituvchi','Kun/Soat','Baho','Ball','Kredit'];

  // BAHOR semestri (5-12 qatorlar)
  sheet.getRange('A3:G3').merge().setValue('📚 BAHOR SEMESTRI (Fevral — Iyun)')
    .setFontWeight('bold').setBackground('#ede7f6');
  sheet.getRange('A4:G4').setValues([hdr]).setFontWeight('bold').setBackground('#d1c4e9');
  var spring = [];
  for (var i = 1; i <= 8; i++) spring.push([i,'','','','','','']);
  sheet.getRange(5, 1, 8, 7).setValues(spring);
  setListValidation(sheet.getRange('E5:E12'), bahoList);
  // Ball formulasi (qavs ichidagi sonni ajratadi)
  var fForm = [];
  for (var r = 5; r <= 12; r++) {
    fForm.push(['=IFERROR(VALUE(MID(E' + r + ',FIND("(",E' + r + ')+1,FIND(")",E' + r + ')-FIND("(",E' + r + ')-1)),"")']);
  }
  sheet.getRange(5, 6, 8, 1).setFormulas(fForm);

  // KUZ semestri (16-23 qatorlar)
  sheet.getRange('A14:G14').merge().setValue('📚 KUZ SEMESTRI (Sentyabr — Dekabr)')
    .setFontWeight('bold').setBackground('#ede7f6');
  sheet.getRange('A15:G15').setValues([hdr]).setFontWeight('bold').setBackground('#d1c4e9');
  var fall = [];
  for (var j = 1; j <= 8; j++) fall.push([j,'','','','','','']);
  sheet.getRange(16, 1, 8, 7).setValues(fall);
  setListValidation(sheet.getRange('E16:E23'), bahoList);
  var fForm2 = [];
  for (var r2 = 16; r2 <= 23; r2++) {
    fForm2.push(['=IFERROR(VALUE(MID(E' + r2 + ',FIND("(",E' + r2 + ')+1,FIND(")",E' + r2 + ')-FIND("(",E' + r2 + ')-1)),"")']);
  }
  sheet.getRange(16, 6, 8, 1).setFormulas(fForm2);

  // NATIJALAR — SUMPRODUCT xatosiz (N() matnni 0 ga aylantiradi)
  sheet.getRange('A25').setValue('📊 NATIJALAR').setFontWeight('bold').setFontSize(12);
  sheet.getRange('A26').setValue('Bahor GPA:');
  sheet.getRange('B26').setFormula('=IFERROR(ROUND(SUMPRODUCT(N(F5:F12),N(G5:G12))/SUMPRODUCT(--ISNUMBER(F5:F12),N(G5:G12)),2),"—")');
  sheet.getRange('A27').setValue('Kuz GPA:');
  sheet.getRange('B27').setFormula('=IFERROR(ROUND(SUMPRODUCT(N(F16:F23),N(G16:G23))/SUMPRODUCT(--ISNUMBER(F16:F23),N(G16:G23)),2),"—")');
  sheet.getRange('A28').setValue('UMUMIY GPA:').setFontWeight('bold').setFontSize(13);
  sheet.getRange('B28').setFormula('=IFERROR(ROUND((SUMPRODUCT(N(F5:F12),N(G5:G12))+SUMPRODUCT(N(F16:F23),N(G16:G23)))/(SUMPRODUCT(--ISNUMBER(F5:F12),N(G5:G12))+SUMPRODUCT(--ISNUMBER(F16:F23),N(G16:G23))),2),"—")')
    .setFontWeight('bold').setFontSize(13).setFontColor('#7c4dff');

  sheet.getRange('A30').setValue('💡 Baho shkalasi: A+=4.0, A=3.7, B+=3.3, B=3.0, C+=2.7, C=2.3, D=2.0, F=0')
    .setFontStyle('italic').setFontSize(9);

  sheet.setColumnWidth(1, 40);
  sheet.setColumnWidth(2, 230);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 110);
  sheet.setColumnWidth(5, 90);
  sheet.setColumnWidth(6, 60);
  sheet.setColumnWidth(7, 60);
  sheet.setFrozenRows(1);
}



// ==================== BYUDJET ====================
function createBudget(ss) {
  var sheet = ss.getSheetByName('💰 Byudjet');
  if (!sheet) sheet = ss.insertSheet('💰 Byudjet');
  sheet.clear();

  sheet.getRange('A1:F1').merge().setValue('💰 OYLIK BYUDJET — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#188038')
    .setFontColor('white').setHorizontalAlignment('center');

  // Oylik jadval
  sheet.getRange('A2:F2').setValues([['Oy','Daromad','Stipendiya','Xarajat','Tejamkorlik','Izoh']])
    .setFontWeight('bold').setBackground('#ceead6');
  var months = [];
  for (var m = 0; m < 12; m++) months.push([MONTHS_UZ[m],'','','','','']);
  sheet.getRange(3, 1, 12, 6).setValues(months);
  // Tejamkorlik = Daromad + Stipendiya - Xarajat (bo'sh bo'lsa "")
  var eForm = [];
  for (var r = 3; r <= 14; r++) {
    eForm.push(['=IF(AND(B' + r + '="",C' + r + '="",D' + r + '=""),"",N(B' + r + ')+N(C' + r + ')-N(D' + r + '))']);
  }
  sheet.getRange(3, 5, 12, 1).setFormulas(eForm);

  // Jami
  sheet.getRange('A15').setValue('JAMI').setFontWeight('bold');
  sheet.getRange('B15').setFormula('=SUM(B3:B14)');
  sheet.getRange('C15').setFormula('=SUM(C3:C14)');
  sheet.getRange('D15').setFormula('=SUM(D3:D14)');
  sheet.getRange('E15').setFormula('=N(B15)+N(C15)-N(D15)');
  sheet.getRange('A15:F15').setBackground('#b7e1cd').setFontWeight('bold');

  // Kunlik xarajatlar
  sheet.getRange('A18:E18').merge().setValue('📝 KUNLIK XARAJATLAR')
    .setFontWeight('bold').setBackground('#ceead6');
  sheet.getRange('A19:E19').setValues([['Sana','Tavsif','Kategoriya','Summa','To\'lov']]).setFontWeight('bold');
  var exp = [];
  for (var i = 0; i < 50; i++) exp.push(['','','','','']);
  sheet.getRange(20, 1, 50, 5).setValues(exp);
  setListValidation(sheet.getRange(20, 3, 50, 1), ['🍔 Ovqat','🚌 Transport','📱 Aloqa','📚 Ta\'lim','👕 Kiyim','🎬 Ko\'ngil','🏠 Uy','💊 Tibbiyot','🎁 Boshqa']);
  setListValidation(sheet.getRange(20, 5, 50, 1), ['💵 Naqd','💳 Karta','📱 Click/Payme']);

  sheet.getRange('A71').setValue('Kunlik jami:');
  sheet.getRange('B71').setFormula('=SUM(D20:D69)').setFontWeight('bold');

  sheet.setColumnWidth(1, 100);
  sheet.setColumnWidth(2, 200);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 110);
  sheet.setColumnWidth(5, 120);
  sheet.setColumnWidth(6, 150);
  sheet.setFrozenRows(2);
}

// ==================== KITOBLAR ====================
function createBooks(ss) {
  var sheet = ss.getSheetByName('📚 Kitoblar');
  if (!sheet) sheet = ss.insertSheet('📚 Kitoblar');
  sheet.clear();

  sheet.getRange('A1:H1').merge().setValue('📚 KITOB O\'QISH TRACKER — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#5c6bc0')
    .setFontColor('white').setHorizontalAlignment('center');

  sheet.getRange('A2:H2').setValues([['#','Kitob nomi','Muallif','Sahifa','Boshlangan','Tugatilgan','Baho','Kategoriya']])
    .setFontWeight('bold').setBackground('#c5cae9');

  var books = [];
  for (var i = 1; i <= 30; i++) books.push([i,'','','','','','','']);
  sheet.getRange(3, 1, 30, 8).setValues(books);

  setListValidation(sheet.getRange(3, 7, 30, 1), ['⭐','⭐⭐','⭐⭐⭐','⭐⭐⭐⭐','⭐⭐⭐⭐⭐']);
  setListValidation(sheet.getRange(3, 8, 30, 1), ['📖 Badiiy','📘 Ilmiy','💼 Biznes','🧠 Psixologiya','💻 IT','🌍 Tarix','📕 Darslik','🎨 San\'at']);

  sheet.getRange('A35').setValue('📊 Jami o\'qilgan:');
  sheet.getRange('B35').setFormula('=COUNTA(B3:B32)').setFontWeight('bold');
  sheet.getRange('A36').setValue('📊 Jami sahifa:');
  sheet.getRange('B36').setFormula('=SUM(D3:D32)').setFontWeight('bold');

  sheet.setColumnWidth(1, 35);
  sheet.setColumnWidth(2, 230);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 60);
  sheet.setColumnWidth(5, 95);
  sheet.setColumnWidth(6, 95);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 120);
  sheet.setFrozenRows(2);
}



// ==================== FITNESS ====================
function createFitness(ss) {
  var sheet = ss.getSheetByName('🏋️ Fitness');
  if (!sheet) sheet = ss.insertSheet('🏋️ Fitness');
  sheet.clear();

  sheet.getRange('A1:F1').merge().setValue('🏋️ FITNESS TRACKER — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#d32f2f')
    .setFontColor('white').setHorizontalAlignment('center');

  // Jismoniy ko'rsatkichlar
  sheet.getRange('A2:D2').setValues([['Oy','Vazn (kg)','Bo\'y (cm)','BMI']])
    .setFontWeight('bold').setBackground('#ffcdd2');
  var body = [];
  for (var m = 0; m < 12; m++) body.push([MONTHS_UZ[m],'','','']);
  sheet.getRange(3, 1, 12, 4).setValues(body);
  // BMI = vazn / (bo'y_m)^2 — bo'sh bo'lsa ""
  var bmiForm = [];
  for (var r = 3; r <= 14; r++) {
    bmiForm.push(['=IF(OR(B' + r + '="",C' + r + '=""),"",ROUND(B' + r + '/(C' + r + '/100)^2,1))']);
  }
  sheet.getRange(3, 4, 12, 1).setFormulas(bmiForm);

  // Mashqlar
  sheet.getRange('A16:F16').merge().setValue('💪 MASHQLAR JURNALI')
    .setFontWeight('bold').setBackground('#ffcdd2');
  sheet.getRange('A17:F17').setValues([['Sana','Mashq turi','Daqiqa','Kaloriya','Yoqdi?','Izoh']]).setFontWeight('bold');
  var work = [];
  for (var i = 0; i < 50; i++) work.push(['','','','','','']);
  sheet.getRange(18, 1, 50, 6).setValues(work);
  setListValidation(sheet.getRange(18, 2, 50, 1), ['🏃 Yugurish','🏋️ Zal','🧘 Yoga','🚴 Velosiped','⚽ Futbol','🏊 Suzish','🚶 Yurish','🏸 Badminton','🥊 Boks']);
  setListValidation(sheet.getRange(18, 5, 50, 1), ['👍 Ha','👎 Yo\'q']);

  // Statistika
  sheet.getRange('A70').setValue('📊 STATISTIKA').setFontWeight('bold');
  sheet.getRange('A71').setValue('Jami mashqlar:');
  sheet.getRange('B71').setFormula('=COUNTA(A18:A67)');
  sheet.getRange('A72').setValue('Jami daqiqa:');
  sheet.getRange('B72').setFormula('=SUM(C18:C67)');
  sheet.getRange('A73').setValue('Jami kaloriya:');
  sheet.getRange('B73').setFormula('=SUM(D18:D67)');

  sheet.setColumnWidth(1, 100);
  sheet.setColumnWidth(2, 130);
  sheet.setColumnWidth(3, 70);
  sheet.setColumnWidth(4, 80);
  sheet.setColumnWidth(5, 80);
  sheet.setColumnWidth(6, 200);
  sheet.setFrozenRows(2);
}

// ==================== REFLECTION ====================
function createReflection(ss) {
  var sheet = ss.getSheetByName('🧘 Reflection');
  if (!sheet) sheet = ss.insertSheet('🧘 Reflection');
  sheet.clear();

  sheet.getRange('A1:F1').merge().setValue('🧘 REFLECTION — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#00695c')
    .setFontColor('white').setHorizontalAlignment('center');

  // Haftalik
  sheet.getRange('A3:F3').merge().setValue('📝 HAFTALIK REFLECTION (52 hafta)')
    .setFontWeight('bold').setBackground('#e0f2f1');
  sheet.getRange('A4:F4').setValues([['Hafta','Sana oralig\'i','Eng yaxshi','Eng qiyin','O\'rgandim','Keyingi hafta reja']])
    .setFontWeight('bold');
  var weeks = [];
  for (var w = 1; w <= 52; w++) weeks.push([w,'','','','','']);
  sheet.getRange(5, 1, 52, 6).setValues(weeks);

  // Oylik
  sheet.getRange('A59:F59').merge().setValue('📊 OYLIK REFLECTION')
    .setFontWeight('bold').setBackground('#e0f2f1');
  sheet.getRange('A60:F60').setValues([['Oy','Asosiy yutuq','Qiyinchilik','O\'zgartirish','Minnatdorchilik','Baho']])
    .setFontWeight('bold');
  var mon = [];
  for (var m = 0; m < 12; m++) mon.push([MONTHS_UZ[m],'','','','','']);
  sheet.getRange(61, 1, 12, 6).setValues(mon);
  setListValidation(sheet.getRange(61, 6, 12, 1), ['1','2','3','4','5','6','7','8','9','10']);

  // Yillik
  sheet.getRange('A75:F75').merge().setValue('🎯 YILLIK REFLECTION')
    .setFontWeight('bold').setBackground('#e0f2f1');
  var qs = [
    ['Bu yil eng katta yutug\'im:'],
    ['Eng ko\'p o\'sgan soham:'],
    ['Nimani boshqacha qilardim:'],
    ['Kimga minnatdorman:'],
    ['Keyingi yil uchun 3 maqsad:'],
    ['O\'zimga tilagim:']
  ];
  var rowY = 76;
  for (var q = 0; q < qs.length; q++) {
    sheet.getRange('A' + rowY).setValue(qs[q][0]).setFontWeight('bold');
    rowY += 2;
  }

  sheet.setColumnWidth(1, 100);
  sheet.setColumnWidth(2, 180);
  sheet.setColumnWidth(3, 200);
  sheet.setColumnWidth(4, 200);
  sheet.setColumnWidth(5, 200);
  sheet.setColumnWidth(6, 110);
  sheet.setFrozenRows(2);
}



// ==================== KO'RSATMA (QO'LLANMA) ====================
function createGuide(ss) {
  var sheet = ss.getSheetByName('📖 Ko\'rsatma');
  if (!sheet) sheet = ss.insertSheet('📖 Ko\'rsatma', 0);
  sheet.clear();

  sheet.getRange('A1:C1').merge().setValue('📖 PLANNER QO\'LLANMASI — ' + YEAR)
    .setFontSize(18).setFontWeight('bold').setBackground('#1a73e8')
    .setFontColor('white').setHorizontalAlignment('center');

  sheet.getRange('A2:C2').merge().setValue('Assalomu alaykum! Bu planner sizning butun yilingizni rejalashtirish uchun. Quyida har bir sahifa nima uchunligi yozilgan.')
    .setWrap(true).setFontStyle('italic');

  var rows = [
    ['📄 Sahifa', '📝 Nima uchun', '💡 Qanday foydalanish'],
    ['📊 Dashboard', 'Umumiy ko\'rinish, statistika', 'Har kuni ochib, progress va motivatsiyani ko\'ring'],
    ['🎯 Maqsadlar', 'Yillik maqsadlar', 'Yil boshida 12 ta maqsad yozing, progress belgilang'],
    ['📅 Oylar (12 ta)', 'Kunlik reja, soatlik jadval', 'Har kuni: soatlar, sport, suv, uyqu, kun bahosi'],
    ['📋 Dars jadvali', 'Haftalik doimiy darslar', 'Semestr boshida bir marta to\'ldiring'],
    ['⏰ Vazifalar', 'Topshiriqlar, deadline', 'Har bir vazifa muddati bilan; qolgan kun avtomatik'],
    ['📝 Imtihonlar', 'Imtihon jadvali', 'Imtihon sanasi, tayyorgarlik %, baho'],
    ['🎓 GPA', 'Baholar va GPA', 'Har fan bahosini tanlang, GPA avtomatik hisoblanadi'],
    ['💰 Byudjet', 'Pul kirim/chiqim', 'Oylik daromad va kunlik xarajatlarni yozing'],
    ['💵 Tejamkorlik', 'Jamg\'arma maqsadi', 'Maqsad summa qo\'ying, har oy yig\'imni belgilang'],
    ['📚 Kitoblar', 'O\'qilgan kitoblar', 'Kitob, baho, kategoriya yozing'],
    ['🏋️ Fitness', 'Sport va salomatlik', 'Vazn, mashqlar, kaloriya'],
    ['✅ Odatlar', 'Kunlik odatlar', 'Har kuni bajarilgan odatni belgilang (checkbox)'],
    ['🕌 Islom amallari', 'Namaz, Quron, zikr', '5 vaqt namoz, Quron sahifa, ro\'za, sadaqa'],
    ['💼 Kasbiy rivojlanish', 'Karera, ko\'nikmalar', 'Skills, kurslar, loyihalar, portfolio'],
    ['🗣️ Til o\'rganish', 'Chet tili', 'Lug\'at, kunlik so\'zlar, mashqlar'],
    ['📱 Ijtimoiy tarmoqlar', 'Kontent rejasi', 'Post jadvali, g\'oyalar, statistika'],
    ['🧘 Reflection', 'O\'z-o\'zini tahlil', 'Har hafta/oy: yutuq, qiyinchilik, xulosa'],
    ['📞 Kontaktlar', 'Muhim raqamlar', 'O\'qituvchi, guruhdosh, kurator telefonlari']
  ];
  sheet.getRange(4, 1, rows.length, 3).setValues(rows);
  sheet.getRange(4, 1, 1, 3).setFontWeight('bold').setBackground('#e8eaed');

  // Maslahatlar
  var tipRow = 4 + rows.length + 1;
  sheet.getRange(tipRow, 1, 1, 3).merge().setValue('💡 MASLAHATLAR')
    .setFontWeight('bold').setBackground('#fce8e6');
  var tips = [
    ['1. Har kuni ertalab 5 daqiqa planngizni ko\'ring'],
    ['2. Har kuni kechqurun "Kun bahosi" va odatlarni belgilang'],
    ['3. Har juma/yakshanba Reflection sahifasini to\'ldiring'],
    ['4. Maqsadlarni kichik qadamlarga bo\'ling'],
    ['5. Yashil = bajarildi, Sariq = jarayonda, Qizil = kechikdi'],
    ['6. "🎓 Planner" menyusidan "Bugungi kunga o\'tish" tugmasidan foydalaning']
  ];
  for (var i = 0; i < tips.length; i++) {
    sheet.getRange(tipRow + 1 + i, 1, 1, 3).merge().setValue(tips[i][0]);
  }

  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 260);
  sheet.setColumnWidth(3, 380);
  sheet.setFrozenRows(4);
}



// ==================== ISLOM AMALLARI ====================
function createIslam(ss) {
  var sheet = ss.getSheetByName('🕌 Islom amallari');
  if (!sheet) sheet = ss.insertSheet('🕌 Islom amallari');
  sheet.clear();
  sheet.clearConditionalFormatRules();

  sheet.getRange('A1:J1').merge().setValue('🕌 ISLOM AMALLARI TRACKER — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#1b5e20')
    .setFontColor('white').setHorizontalAlignment('center');

  // NAMAZ TRACKER (oylik, 31 kun)
  sheet.getRange('A2:J2').merge().setValue('🤲 KUNLIK NAMAZ TRACKER (joriy oy — har kuni belgilang)')
    .setFontWeight('bold').setBackground('#c8e6c9');
  var hdr = ['Kun','Bomdod','Peshin','Asr','Shom','Xufton','Quron (sahifa)','Zikr','Tahajjud','Izoh'];
  sheet.getRange(3, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#a5d6a7');

  // 31 kun
  var rows = [];
  for (var d = 1; d <= 31; d++) rows.push([d,'','','','','','','','','']);
  sheet.getRange(4, 1, 31, hdr.length).setValues(rows);

  // Checkboxlar: namaz (B-F), zikr (H), tahajjud (I)
  sheet.getRange(4, 2, 31, 5).insertCheckboxes(); // 5 vaqt namaz
  sheet.getRange(4, 8, 31, 1).insertCheckboxes(); // Zikr
  sheet.getRange(4, 9, 31, 1).insertCheckboxes(); // Tahajjud

  var lastRow = 34; // 4 + 31 - 1

  // XULOSA
  sheet.getRange('A35').setValue('📊 OYLIK XULOSA').setFontWeight('bold').setFontSize(12);
  sheet.getRange('A36').setValue('🤲 Namaz bajarildi (%):');
  // B36 da namaz % (Dashboard shu yerga murojaat qiladi)
  sheet.getRange('B36').setFormula('=IFERROR(ROUND(COUNTIF(B4:F' + lastRow + ',TRUE)/(31*5)*100,0)&"%","0%")').setFontWeight('bold');
  sheet.getRange('A37').setValue('📖 Jami Quron (sahifa):');
  sheet.getRange('B37').setFormula('=IFERROR(SUM(G4:G' + lastRow + '),0)');
  sheet.getRange('A38').setValue('📿 Zikr kunlari:');
  sheet.getRange('B38').setFormula('=IFERROR(COUNTIF(H4:H' + lastRow + ',TRUE),0)');
  sheet.getRange('A39').setValue('🌙 Tahajjud kunlari:');
  sheet.getRange('B39').setFormula('=IFERROR(COUNTIF(I4:I' + lastRow + ',TRUE),0)');

  // Ustun kengliklari (namaz qismi)
  sheet.setColumnWidth(1, 45);
  sheet.setColumnWidth(2, 70);
  sheet.setColumnWidth(3, 70);
  sheet.setColumnWidth(4, 60);
  sheet.setColumnWidth(5, 60);
  sheet.setColumnWidth(6, 70);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 55);
  sheet.setColumnWidth(9, 70);
  sheet.setColumnWidth(10, 200);

  sheet.setFrozenRows(3);
  islamExtraSections(sheet);
}

// Islom: qo'shimcha bo'limlar (Quron xatm, Ro'za, Sadaqa, Duolar)
function islamExtraSections(sheet) {
  // QURON XATM (L ustundan boshlab)
  sheet.getRange('L2:O2').merge().setValue('📖 QURON XATM REJASI')
    .setFontWeight('bold').setBackground('#c8e6c9');
  sheet.getRange('L3:O3').setValues([['Para (Juz)','Boshlandi','Tugatildi','Holat']]).setFontWeight('bold');
  var juz = [];
  for (var j = 1; j <= 30; j++) juz.push([j + '-para','','','']);
  sheet.getRange(4, 12, 30, 4).setValues(juz);
  setListValidation(sheet.getRange(4, 15, 30, 1), ['⬜ Boshlanmagan','🔄 O\'qilmoqda','✅ Tugatildi']);

  // RO'ZA TRACKER (Q ustun)
  sheet.getRange('Q2:S2').merge().setValue('🌙 RO\'ZA TRACKER')
    .setFontWeight('bold').setBackground('#c8e6c9');
  sheet.getRange('Q3:S3').setValues([['Tur','Soni (reja)','Tutilgan']]).setFontWeight('bold');
  var roza = [
    ['Ramazon (farz)','30',''],
    ['Dushanba-Payshanba','',''],
    ['Oq kunlar (13,14,15)','',''],
    ['Ashuro (Muharram)','',''],
    ['Arafa kuni','',''],
    ['Shavval (6 kun)','6',''],
    ['Qazo ro\'zalar','','']
  ];
  sheet.getRange(4, 17, roza.length, 3).setValues(roza);

  // SADAQA (Q ustun, pastroq)
  sheet.getRange('Q13:S13').merge().setValue('💝 SADAQA / EHSON')
    .setFontWeight('bold').setBackground('#c8e6c9');
  sheet.getRange('Q14:S14').setValues([['Sana','Kimga/Nimaga','Summa']]).setFontWeight('bold');
  var sad = [];
  for (var s = 0; s < 12; s++) sad.push(['','','']);
  sheet.getRange(15, 17, 12, 3).setValues(sad);

  // KUNDALIK DUOLAR / ZIKRLAR (L ustun, pastroq)
  sheet.getRange('L36:O36').merge().setValue('📿 KUNDALIK ZIKR / DUOLAR (eslatma)')
    .setFontWeight('bold').setBackground('#c8e6c9');
  var duo = [
    ['SubhanAlloh (33 marta)'],
    ['Alhamdulillah (33 marta)'],
    ['Allohu akbar (34 marta)'],
    ['Astag\'firullah (100 marta)'],
    ['Salavot aytish'],
    ['Ertalab va kechqurun duolari'],
    ['Oyat al-Kursi (har namozdan keyin)']
  ];
  for (var k = 0; k < duo.length; k++) {
    sheet.getRange(37 + k, 12, 1, 4).merge().setValue('• ' + duo[k][0]);
  }

  sheet.setColumnWidth(12, 150);
  sheet.setColumnWidth(13, 90);
  sheet.setColumnWidth(14, 90);
  sheet.setColumnWidth(15, 120);
  sheet.setColumnWidth(17, 170);
  sheet.setColumnWidth(18, 90);
  sheet.setColumnWidth(19, 90);
}



// ==================== KASBIY RIVOJLANISH ====================
function createCareer(ss) {
  var sheet = ss.getSheetByName('💼 Kasbiy rivojlanish');
  if (!sheet) sheet = ss.insertSheet('💼 Kasbiy rivojlanish');
  sheet.clear();

  sheet.getRange('A1:F1').merge().setValue('💼 KASBIY RIVOJLANISH — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#0d47a1')
    .setFontColor('white').setHorizontalAlignment('center');

  // KO'NIKMALAR (SKILLS)
  sheet.getRange('A3:F3').merge().setValue('🛠️ KO\'NIKMALAR (SKILLS)')
    .setFontWeight('bold').setBackground('#bbdefb');
  sheet.getRange('A4:F4').setValues([['#','Ko\'nikma','Hozirgi daraja','Maqsad daraja','Status','Izoh']]).setFontWeight('bold');
  var skills = [];
  for (var i = 1; i <= 12; i++) skills.push([i,'','','','','']);
  sheet.getRange(5, 1, 12, 6).setValues(skills);
  var levels = ['🔴 Boshlang\'ich','🟡 O\'rta','🟢 Yaxshi','🔵 Professional'];
  setListValidation(sheet.getRange('C5:C16'), levels);
  setListValidation(sheet.getRange('D5:D16'), levels);
  setListValidation(sheet.getRange('E5:E16'), ['⬜ Boshlanmagan','🔄 O\'rganmoqda','✅ Egallandi']);

  // KURSLAR
  sheet.getRange('A18:F18').merge().setValue('🎓 KURSLAR / SERTIFIKATLAR')
    .setFontWeight('bold').setBackground('#bbdefb');
  sheet.getRange('A19:F19').setValues([['#','Kurs nomi','Platforma','Progress %','Status','Sertifikat']]).setFontWeight('bold');
  var courses = [];
  for (var c = 1; c <= 10; c++) courses.push([c,'','','','','']);
  sheet.getRange(20, 1, 10, 6).setValues(courses);
  setListValidation(sheet.getRange('C20:C29'), ['Coursera','Udemy','YouTube','edX','Stepik','Khan Academy','Boshqa']);
  setListValidation(sheet.getRange('E20:E29'), ['⬜ Boshlanmagan','🔄 Davom etmoqda','✅ Tugatildi']);
  setListValidation(sheet.getRange('F20:F29'), ['✅ Bor','❌ Yo\'q']);

  // LOYIHALAR / PORTFOLIO
  sheet.getRange('A31:F31').merge().setValue('🚀 LOYIHALAR / PORTFOLIO')
    .setFontWeight('bold').setBackground('#bbdefb');
  sheet.getRange('A32:F32').setValues([['#','Loyiha nomi','Texnologiyalar','Status','Havola (link)','Izoh']]).setFontWeight('bold');
  var projects = [];
  for (var p = 1; p <= 10; p++) projects.push([p,'','','','','']);
  sheet.getRange(33, 1, 10, 6).setValues(projects);
  setListValidation(sheet.getRange('D33:D42'), ['💡 G\'oya','🔄 Ishlanmoqda','✅ Tugatildi','🌐 Nashr etildi']);

  // CV / REZYUME CHECKLIST
  sheet.getRange('A44:F44').merge().setValue('📄 CV / REZYUME CHECKLIST')
    .setFontWeight('bold').setBackground('#bbdefb');
  var cvItems = [
    'Shaxsiy ma\'lumotlar va aloqa',
    'Qisqa tavsif (About me)',
    'Ta\'lim ma\'lumotlari',
    'Ish/amaliyot tajribasi',
    'Ko\'nikmalar (Skills)',
    'Loyihalar / Portfolio havolasi',
    'Til bilish darajasi',
    'LinkedIn profili',
    'GitHub profili',
    'Sertifikatlar'
  ];
  for (var k = 0; k < cvItems.length; k++) {
    sheet.getRange(45 + k, 1).insertCheckboxes();
    sheet.getRange(45 + k, 2, 1, 4).merge().setValue(cvItems[k]);
  }

  sheet.setColumnWidth(1, 40);
  sheet.setColumnWidth(2, 250);
  sheet.setColumnWidth(3, 170);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 160);
  sheet.setColumnWidth(6, 200);
  sheet.setFrozenRows(1);
}



// ==================== TIL O'RGANISH ====================
function createLanguage(ss) {
  var sheet = ss.getSheetByName('🗣️ Til o\'rganish');
  if (!sheet) sheet = ss.insertSheet('🗣️ Til o\'rganish');
  sheet.clear();

  sheet.getRange('A1:F1').merge().setValue('🗣️ TIL O\'RGANISH — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#6a1b9a')
    .setFontColor('white').setHorizontalAlignment('center');

  // STATISTIKA
  sheet.getRange('A3:B3').merge().setValue('📊 STATISTIKA').setFontWeight('bold').setBackground('#e1bee7');
  sheet.getRange('A4').setValue('🎯 Yillik so\'z maqsadi:');
  sheet.getRange('B4').setValue(1000);
  sheet.getRange('A5').setValue('✅ O\'rganilgan so\'zlar:');
  sheet.getRange('B5').setFormula('=COUNTA(B18:B117)').setFontWeight('bold');
  sheet.getRange('A6').setValue('📈 Progress:');
  sheet.getRange('B6').setFormula('=IFERROR(ROUND(B5/B4*100,1)&"%","0%")');

  // TILLAR
  sheet.getRange('A8:F8').merge().setValue('🌍 O\'RGANILAYOTGAN TILLAR')
    .setFontWeight('bold').setBackground('#e1bee7');
  sheet.getRange('A9:F9').setValues([['Til','Hozirgi daraja','Maqsad daraja','Kunlik maqsad','Asosiy resurs','Izoh']]).setFontWeight('bold');
  var langs = [];
  for (var i = 0; i < 5; i++) langs.push(['','','','','','']);
  sheet.getRange(10, 1, 5, 6).setValues(langs);
  var cefr = ['A1','A2','B1','B2','C1','C2','Ona tili'];
  setListValidation(sheet.getRange('B10:B14'), cefr);
  setListValidation(sheet.getRange('C10:C14'), cefr);

  // LUG'AT
  sheet.getRange('A16:F16').merge().setValue('📖 LUG\'AT (yangi so\'zlar)')
    .setFontWeight('bold').setBackground('#e1bee7');
  sheet.getRange('A17:F17').setValues([['#','So\'z','Tarjima','Misol gap','Daraja','Yodlandi?']]).setFontWeight('bold');
  var vocab = [];
  for (var v = 1; v <= 100; v++) vocab.push([v,'','','','','']);
  sheet.getRange(18, 1, 100, 6).setValues(vocab);
  setListValidation(sheet.getRange(18, 5, 100, 1), ['🆕 Yangi','🔄 Takrorlash','✅ Yodlandi']);

  // KUNLIK MASHQ LOG (H ustun)
  sheet.getRange('H3:J3').merge().setValue('⏱️ KUNLIK MASHQ JURNALI')
    .setFontWeight('bold').setBackground('#e1bee7');
  sheet.getRange('H4:J4').setValues([['Sana','Faoliyat','Daqiqa']]).setFontWeight('bold');
  var prac = [];
  for (var p = 0; p < 60; p++) prac.push(['','','']);
  sheet.getRange(5, 8, 60, 3).setValues(prac);
  setListValidation(sheet.getRange(5, 9, 60, 1), ['🎧 Tinglash','🗣️ Gapirish','📖 O\'qish','✍️ Yozish','📝 Grammatika','🎬 Film/Video','💬 Suhbat']);
  sheet.getRange('H66').setValue('Jami daqiqa:');
  sheet.getRange('I66').setFormula('=SUM(J5:J64)').setFontWeight('bold');

  sheet.setColumnWidth(1, 40);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 160);
  sheet.setColumnWidth(4, 220);
  sheet.setColumnWidth(5, 110);
  sheet.setColumnWidth(6, 100);
  sheet.setColumnWidth(8, 100);
  sheet.setColumnWidth(9, 130);
  sheet.setColumnWidth(10, 70);
  sheet.setFrozenRows(1);
}



// ==================== IJTIMOIY TARMOQLAR ====================
function createSocial(ss) {
  var sheet = ss.getSheetByName('📱 Ijtimoiy tarmoqlar');
  if (!sheet) sheet = ss.insertSheet('📱 Ijtimoiy tarmoqlar');
  sheet.clear();

  sheet.getRange('A1:G1').merge().setValue('📱 IJTIMOIY TARMOQLAR — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#e91e63')
    .setFontColor('white').setHorizontalAlignment('center');

  // PLATFORMALAR STATISTIKASI
  sheet.getRange('A3:E3').merge().setValue('📊 PLATFORMALAR (obunachi statistikasi)')
    .setFontWeight('bold').setBackground('#f8bbd0');
  sheet.getRange('A4:E4').setValues([['Platforma','Hozirgi obunachi','Yillik maqsad','Progress %','Profil havolasi']]).setFontWeight('bold');
  var platforms = ['Instagram','Telegram','YouTube','LinkedIn','TikTok','X (Twitter)','Facebook'];
  var pData = [];
  for (var i = 0; i < platforms.length; i++) pData.push([platforms[i],'','','','']);
  sheet.getRange(5, 1, platforms.length, 5).setValues(pData);
  // Progress formulasi
  for (var r = 5; r < 5 + platforms.length; r++) {
    sheet.getRange('D' + r).setFormula('=IFERROR(ROUND(N(B' + r + ')/C' + r + '*100,1)&"%","")');
  }

  // KONTENT REJASI / KALENDAR
  sheet.getRange('A14:G14').merge().setValue('📅 KONTENT REJASI (post kalendari)')
    .setFontWeight('bold').setBackground('#f8bbd0');
  sheet.getRange('A15:G15').setValues([['Sana','Platforma','Kontent turi','Mavzu / G\'oya','Status','Joylandi?','Natija (like/view)']]).setFontWeight('bold');
  var content = [];
  for (var c = 0; c < 50; c++) content.push(['','','','','','','']);
  sheet.getRange(16, 1, 50, 7).setValues(content);
  setListValidation(sheet.getRange(16, 2, 50, 1), platforms);
  setListValidation(sheet.getRange(16, 3, 50, 1), ['📸 Rasm','🎬 Video','📊 Reels/Shorts','📝 Maqola','📖 Story','🎤 Podkast','💬 Post']);
  setListValidation(sheet.getRange(16, 5, 50, 1), ['💡 G\'oya','✍️ Tayyorlanmoqda','📅 Rejalashtirilgan','✅ Joylandi']);
  sheet.getRange(16, 6, 50, 1).insertCheckboxes();

  // KONTENT G'OYALAR BANKI (I ustun)
  sheet.getRange('I3:K3').merge().setValue('💡 G\'OYALAR BANKI')
    .setFontWeight('bold').setBackground('#f8bbd0');
  sheet.getRange('I4:K4').setValues([['G\'oya','Platforma','Status']]).setFontWeight('bold');
  var ideas = [];
  for (var d = 0; d < 30; d++) ideas.push(['','','']);
  sheet.getRange(5, 9, 30, 3).setValues(ideas);
  setListValidation(sheet.getRange(5, 11, 30, 1), ['🆕 Yangi','⭐ Yaxshi','✅ Ishlatildi']);

  // HAFTALIK POSTING JADVALI (I ustun, pastroq)
  sheet.getRange('I36:K36').merge().setValue('📆 HAFTALIK POSTING JADVALI')
    .setFontWeight('bold').setBackground('#f8bbd0');
  sheet.getRange('I37:K37').setValues([['Kun','Platforma','Vaqt']]).setFontWeight('bold');
  var weekdays = ['Dushanba','Seshanba','Chorshanba','Payshanba','Juma','Shanba','Yakshanba'];
  var sched = [];
  for (var w = 0; w < 7; w++) sched.push([weekdays[w],'','']);
  sheet.getRange(38, 9, 7, 3).setValues(sched);

  sheet.setColumnWidth(1, 95);
  sheet.setColumnWidth(2, 110);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 220);
  sheet.setColumnWidth(5, 140);
  sheet.setColumnWidth(6, 80);
  sheet.setColumnWidth(7, 130);
  sheet.setColumnWidth(9, 220);
  sheet.setColumnWidth(10, 110);
  sheet.setColumnWidth(11, 110);
  sheet.setFrozenRows(1);
}



// ==================== DARS JADVALI ====================
function createSchedule(ss) {
  var sheet = ss.getSheetByName('📋 Dars jadvali');
  if (!sheet) sheet = ss.insertSheet('📋 Dars jadvali');
  sheet.clear();

  // SARLAVHA — MERGE QILINMAYDI (freeze columns ziddiyatini oldini olish)
  sheet.getRange(1, 1, 1, 7).setBackground('#00838f');
  sheet.getRange('A1').setValue('📋 HAFTALIK DARS JADVALI — ' + YEAR)
    .setFontSize(14).setFontWeight('bold').setFontColor('white');
  // Ko'rsatma — merge yo'q
  sheet.getRange('A2').setValue('Semestr boshida to\'ldiring. Katakka: Fan / Xona / O\'qituvchi')
    .setFontStyle('italic');

  // Ustunlar: Soat + 6 kun (Dushanba-Shanba)
  var headers = ['Soat','Dushanba','Seshanba','Chorshanba','Payshanba','Juma','Shanba'];
  sheet.getRange(3, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#b2ebf2').setHorizontalAlignment('center');

  // Dars vaqtlari (juftliklar)
  var times = [
    '08:30 - 09:50',
    '10:00 - 11:20',
    '11:30 - 12:50',
    '13:30 - 14:50',
    '15:00 - 16:20',
    '16:30 - 17:50',
    '18:00 - 19:20'
  ];
  var data = [];
  for (var i = 0; i < times.length; i++) {
    data.push([times[i],'','','','','','']);
  }
  sheet.getRange(4, 1, times.length, 7).setValues(data);

  // Soat ustunini ajratib ko'rsatish
  sheet.getRange(4, 1, times.length, 1).setFontWeight('bold').setBackground('#e0f7fa');

  // Kataklar balandligi va matn o'rash
  sheet.getRange(4, 1, times.length, 7).setWrap(true).setVerticalAlignment('middle');
  for (var r = 4; r < 4 + times.length; r++) {
    sheet.setRowHeight(r, 50);
  }

  // Ustun kengliklari
  sheet.setColumnWidth(1, 110);
  for (var c = 2; c <= 7; c++) sheet.setColumnWidth(c, 150);

  sheet.setFrozenRows(3);
  sheet.setFrozenColumns(1);
}



// ==================== VAZIFALAR / DEADLINE ====================
function createTasks(ss) {
  var sheet = ss.getSheetByName('⏰ Vazifalar');
  if (!sheet) sheet = ss.insertSheet('⏰ Vazifalar');
  sheet.clear();
  sheet.clearConditionalFormatRules();

  sheet.getRange('A1:G1').merge().setValue('⏰ VAZIFALAR VA DEADLINE-LAR — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#c62828')
    .setFontColor('white').setHorizontalAlignment('center');

  // Sarlavhalar: A=Vazifa, B=Fan, C=Muddat, D=Qolgan kun, E=Status, F=Muhimlik, G=Izoh
  var headers = ['Vazifa','Fan / Loyiha','Muddat (sana)','Qolgan kun','Status','Muhimlik','Izoh'];
  sheet.getRange(2, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#ffcdd2');

  // 50 qator
  var rows = [];
  for (var i = 0; i < 50; i++) rows.push(['','','','','','','']);
  sheet.getRange(3, 1, 50, 7).setValues(rows);

  // Qolgan kun formulasi (D ustun): muddat - bugun
  for (var r = 3; r <= 52; r++) {
    sheet.getRange('D' + r).setFormula('=IF(C' + r + '="","",IF(ISNUMBER(C' + r + '),C' + r + '-TODAY(),""))');
  }

  // Status va Muhimlik dropdownlari
  setListValidation(sheet.getRange('E3:E52'), ['⬜ Bajarilmagan','🔄 Jarayonda','✅ Bajarildi']);
  setListValidation(sheet.getRange('F3:F52'), ['🔴 Yuqori','🟡 O\'rta','🟢 Past']);

  // CONDITIONAL FORMATTING
  var rules = [];
  // Bajarilgan -> yashil (butun qator)
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$E3="✅ Bajarildi"')
    .setBackground('#c8e6c9')
    .setRanges([sheet.getRange('A3:G52')])
    .build());
  // 3 kundan kam qolgan va bajarilmagan -> qizil (Qolgan kun ustuni)
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(ISNUMBER($D3),$D3>=0,$D3<=3,$E3<>"✅ Bajarildi")')
    .setBackground('#ef5350')
    .setFontColor('#ffffff')
    .setRanges([sheet.getRange('D3:D52')])
    .build());
  // Muddati o'tib ketgan -> to'q qizil
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(ISNUMBER($D3),$D3<0,$E3<>"✅ Bajarildi")')
    .setBackground('#b71c1c')
    .setFontColor('#ffffff')
    .setRanges([sheet.getRange('D3:D52')])
    .build());
  // 4-7 kun qolgan -> sariq
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(ISNUMBER($D3),$D3>=4,$D3<=7,$E3<>"✅ Bajarildi")')
    .setBackground('#fff59d')
    .setRanges([sheet.getRange('D3:D52')])
    .build());
  sheet.setConditionalFormatRules(rules);

  // Statistika
  sheet.getRange('I2').setValue('📊 STATISTIKA').setFontWeight('bold').setBackground('#ffcdd2');
  sheet.getRange('I3').setValue('Jami vazifalar:');
  sheet.getRange('J3').setFormula('=COUNTA(A3:A52)');
  sheet.getRange('I4').setValue('Bajarilgan:');
  sheet.getRange('J4').setFormula('=COUNTIF(E3:E52,"✅ Bajarildi")');
  sheet.getRange('I5').setValue('Bajarilmagan:');
  sheet.getRange('J5').setFormula('=COUNTIF(E3:E52,"⬜ Bajarilmagan")');
  sheet.getRange('I6').setValue('Muddati o\'tgan:');
  sheet.getRange('J6').setFormula('=COUNTIFS(D3:D52,"<0",E3:E52,"<>✅ Bajarildi")');

  sheet.getRange('I8').setValue('💡 "Muddat" ustuniga sanani 2026-12-31 ko\'rinishida kiriting. Qolgan kun avtomatik hisoblanadi.')
    .setFontStyle('italic').setFontSize(9);

  sheet.setColumnWidth(1, 230);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4, 90);
  sheet.setColumnWidth(5, 140);
  sheet.setColumnWidth(6, 100);
  sheet.setColumnWidth(7, 180);
  sheet.setColumnWidth(9, 130);
  sheet.setColumnWidth(10, 60);
  sheet.setFrozenRows(2);
}



// ==================== IMTIHONLAR ====================
function createExams(ss) {
  var sheet = ss.getSheetByName('📝 Imtihonlar');
  if (!sheet) sheet = ss.insertSheet('📝 Imtihonlar');
  sheet.clear();
  sheet.clearConditionalFormatRules();

  sheet.getRange('A1:H1').merge().setValue('📝 IMTIHONLAR JADVALI — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#4527a0')
    .setFontColor('white').setHorizontalAlignment('center');

  // A=Fan, B=Sana, C=Qolgan kun, D=Tur, E=Xona, F=Tayyorgarlik %, G=Baho, H=Izoh
  var headers = ['Fan','Imtihon sanasi','Qolgan kun','Tur','Xona','Tayyorgarlik %','Baho','Izoh'];
  sheet.getRange(2, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#d1c4e9');

  var rows = [];
  for (var i = 0; i < 20; i++) rows.push(['','','','','','','','']);
  sheet.getRange(3, 1, 20, 8).setValues(rows);

  // Qolgan kun (C ustun)
  for (var r = 3; r <= 22; r++) {
    sheet.getRange('C' + r).setFormula('=IF(B' + r + '="","",IF(ISNUMBER(B' + r + '),B' + r + '-TODAY(),""))');
  }

  // Tur dropdown
  setListValidation(sheet.getRange('D3:D22'), ['Oraliq (ON)','Yakuniy (YN)','Joriy (JN)','Test','Og\'zaki','Amaliy','Himoya']);
  // Tayyorgarlik %
  setListValidation(sheet.getRange('F3:F22'), ['0%','10%','20%','30%','40%','50%','60%','70%','80%','90%','100%']);
  // Baho
  setListValidation(sheet.getRange('G3:G22'), ['A+ (4.0)','A (3.7)','B+ (3.3)','B (3.0)','C+ (2.7)','C (2.3)','D (2.0)','F (0)','Kutilmoqda']);

  // Conditional formatting
  var rules = [];
  // 3 kundan kam qolgan -> qizil
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(ISNUMBER($C3),$C3>=0,$C3<=3)')
    .setBackground('#ef5350').setFontColor('#ffffff')
    .setRanges([sheet.getRange('C3:C22')])
    .build());
  // 4-10 kun -> sariq
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(ISNUMBER($C3),$C3>=4,$C3<=10)')
    .setBackground('#fff59d')
    .setRanges([sheet.getRange('C3:C22')])
    .build());
  // Tayyorgarlik 100% -> yashil
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('100%')
    .setBackground('#c8e6c9')
    .setRanges([sheet.getRange('F3:F22')])
    .build());
  sheet.setConditionalFormatRules(rules);

  // Statistika
  sheet.getRange('A24').setValue('📊 Jami imtihonlar:');
  sheet.getRange('B24').setFormula('=COUNTA(A3:A22)').setFontWeight('bold');
  sheet.getRange('A25').setValue('💡 "Imtihon sanasi" ga 2026-06-15 ko\'rinishida kiriting. Qolgan kun avtomatik.')
    .setFontStyle('italic').setFontSize(9);

  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 90);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 80);
  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 110);
  sheet.setColumnWidth(8, 180);
  sheet.setFrozenRows(2);
}



// ==================== ODATLAR TRACKER ====================
function createHabits(ss) {
  var sheet = ss.getSheetByName('✅ Odatlar');
  if (!sheet) sheet = ss.insertSheet('✅ Odatlar');
  sheet.clear();
  sheet.clearConditionalFormatRules();

  var nDays = 31;
  var nCols = 1 + nDays + 1; // Odat + 31 kun + Jami %

  // SARLAVHA — merge yo'q (freeze columns bor), fon + overflow
  sheet.getRange(1, 1, 1, nCols).setBackground('#e65100');
  sheet.getRange('A1').setValue('✅ ODATLAR TRACKER (joriy oy) — ' + YEAR)
    .setFontColor('white').setFontWeight('bold').setFontSize(12);

  // Header: Odat, 1..31, Jami %
  var header = ['Odat'];
  for (var d = 1; d <= nDays; d++) header.push(String(d));
  header.push('Jami %');
  sheet.getRange(2, 1, 1, nCols).setValues([header])
    .setFontWeight('bold').setBackground('#ffe0b2').setFontSize(8)
    .setHorizontalAlignment('center');

  // Odatlar ro'yxati
  var habits = [
    '💧 Suv (8 stakan)',
    '🏃 Sport / Mashq',
    '📚 Kitob o\'qish (30 daqiqa)',
    '🇬🇧 Til o\'rganish',
    '⏰ 06:00 da turish',
    '🕌 5 vaqt namaz',
    '📖 Quron o\'qish',
    '🧘 Meditatsiya / Tafakkur',
    '📝 Kunlik reja tuzish',
    '🍎 Sog\'lom ovqatlanish',
    '📵 Telefon < 2 soat',
    '😴 23:00 da uxlash'
  ];

  // Odat nomlarini yozish
  var habitNames = [];
  for (var h = 0; h < habits.length; h++) habitNames.push([habits[h]]);
  sheet.getRange(3, 1, habits.length, 1).setValues(habitNames);

  // Checkboxlar: 31 kun × odatlar soni
  sheet.getRange(3, 2, habits.length, nDays).insertCheckboxes();

  // Jami % formulasi (oxirgi ustun)
  var pctCol = nCols; // ustun raqami
  var startColLetter = columnToLetter(2);       // B
  var endColLetter = columnToLetter(nDays + 1); // AF (32-ustun)
  for (var rr = 3; rr < 3 + habits.length; rr++) {
    sheet.getRange(rr, pctCol).setFormula(
      '=IFERROR(ROUND(COUNTIF(' + startColLetter + rr + ':' + endColLetter + rr + ',TRUE)/' + nDays + '*100,0)&"%","0%")'
    );
  }

  // Kunlik jami (har bir kun bo'yicha nechta odat bajarildi)
  sheet.getRange(3 + habits.length, 1).setValue('📊 Kunlik jami');
  sheet.getRange(3 + habits.length, 1).setFontWeight('bold');
  for (var c = 2; c <= nDays + 1; c++) {
    var colL = columnToLetter(c);
    sheet.getRange(3 + habits.length, c).setFormula(
      '=COUNTIF(' + colL + '3:' + colL + (2 + habits.length) + ',TRUE)'
    );
  }

  // Ustun kengliklari
  sheet.setColumnWidth(1, 200);
  for (var k = 2; k <= nDays + 1; k++) sheet.setColumnWidth(k, 28);
  sheet.setColumnWidth(nCols, 60);

  sheet.setFrozenRows(2);
  sheet.setFrozenColumns(1);
}

// Yordamchi: ustun raqamini harfga aylantirish (1=A, 2=B, 27=AA)
function columnToLetter(column) {
  var temp, letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}



// ==================== TEJAMKORLIK MAQSADI ====================
function createSavings(ss) {
  var sheet = ss.getSheetByName('💵 Tejamkorlik');
  if (!sheet) sheet = ss.insertSheet('💵 Tejamkorlik');
  sheet.clear();
  sheet.clearConditionalFormatRules();

  sheet.getRange('A1:E1').merge().setValue('💵 TEJAMKORLIK / JAMG\'ARMA — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#00695c')
    .setFontColor('white').setHorizontalAlignment('center');

  // UMUMIY MAQSAD
  sheet.getRange('A3:B3').merge().setValue('🎯 ASOSIY MAQSAD').setFontWeight('bold').setBackground('#b2dfdb');
  sheet.getRange('A4').setValue('Maqsad summasi:');
  sheet.getRange('B4').setValue('');  // foydalanuvchi kiritadi
  sheet.getRange('A5').setValue('Yig\'ilgan (jami):');
  sheet.getRange('B5').setFormula('=IFERROR(SUM(B11:B22),0)').setFontWeight('bold');  // Dashboard murojaat qiladi
  sheet.getRange('A6').setValue('Progress:');
  sheet.getRange('B6').setFormula('=IFERROR(ROUND(B5/B4*100,1)&"%","0%")').setFontWeight('bold');
  sheet.getRange('A7').setValue('Qolgan summa:');
  sheet.getRange('B7').setFormula('=IFERROR(IF(B4-B5>0,B4-B5,0),"")');

  // OYLIK JAMG'ARMA
  sheet.getRange('A9:C9').merge().setValue('📅 OYLIK JAMG\'ARMA').setFontWeight('bold').setBackground('#b2dfdb');
  sheet.getRange(10, 1, 1, 3).setValues([['Oy','Yig\'ildi','Izoh']]).setFontWeight('bold');
  var months = [];
  for (var m = 0; m < 12; m++) months.push([MONTHS_UZ[m],'','']);
  sheet.getRange(11, 1, 12, 3).setValues(months);

  // KICHIK MAQSADLAR (D ustun)
  sheet.getRange('D3:E3').merge().setValue('🎁 KICHIK MAQSADLAR').setFontWeight('bold').setBackground('#b2dfdb');
  sheet.getRange('D4:E4').setValues([['Maqsad','Summa']]).setFontWeight('bold');
  var goals = [
    ['Yangi telefon',''],
    ['Noutbuk',''],
    ['Kurs / Sertifikat',''],
    ['Sayohat',''],
    ['Kitoblar',''],
    ['Sport anjomlar',''],
    ['Favqulodda zaxira',''],
    ['Boshqa','']
  ];
  sheet.getRange(5, 4, goals.length, 2).setValues(goals);

  // Progress bar (vizual) — D ustun pastroq
  sheet.getRange('D15').setValue('📊 PROGRESS:');
  sheet.getRange('D16').setFormula('=IFERROR(REPT("▓",ROUND(B5/B4*20,0))&REPT("░",20-ROUND(B5/B4*20,0)),REPT("░",20))')
    .setFontFamily('Courier New').setFontSize(12);

  // Conditional formatting: progress 100% -> yashil
  var rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(ISNUMBER($B$4),$B$5>=$B$4,$B$4>0)')
    .setBackground('#c8e6c9')
    .setRanges([sheet.getRange('A4:B7')])
    .build();
  sheet.setConditionalFormatRules([rule]);

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 200);
  sheet.setColumnWidth(4, 160);
  sheet.setColumnWidth(5, 130);
  sheet.setFrozenRows(1);
}



// ==================== KONTAKTLAR ====================
function createContacts(ss) {
  var sheet = ss.getSheetByName('📞 Kontaktlar');
  if (!sheet) sheet = ss.insertSheet('📞 Kontaktlar');
  sheet.clear();

  sheet.getRange('A1:E1').merge().setValue('📞 MUHIM KONTAKTLAR — ' + YEAR)
    .setFontSize(16).setFontWeight('bold').setBackground('#37474f')
    .setFontColor('white').setHorizontalAlignment('center');

  // O'QITUVCHILAR
  sheet.getRange('A3:E3').merge().setValue('👨‍🏫 O\'QITUVCHILAR / KURATOR')
    .setFontWeight('bold').setBackground('#cfd8dc');
  sheet.getRange('A4:E4').setValues([['Ism familiya','Fan / Lavozim','Telefon','Email / Telegram','Izoh']]).setFontWeight('bold');
  var teachers = [];
  for (var t = 0; t < 12; t++) teachers.push(['','','','','']);
  sheet.getRange(5, 1, 12, 5).setValues(teachers);

  // GURUHDOSHLAR
  sheet.getRange('A18:E18').merge().setValue('👥 GURUHDOSHLAR')
    .setFontWeight('bold').setBackground('#cfd8dc');
  sheet.getRange('A19:E19').setValues([['Ism familiya','Guruh','Telefon','Telegram','Izoh']]).setFontWeight('bold');
  var mates = [];
  for (var c = 0; c < 20; c++) mates.push(['','','','','']);
  sheet.getRange(20, 1, 20, 5).setValues(mates);

  // FAVQULODDA / MUHIM RAQAMLAR (G ustun)
  sheet.getRange('G3:H3').merge().setValue('🚨 FAVQULODDA RAQAMLAR')
    .setFontWeight('bold').setBackground('#ffcdd2');
  var emergency = [
    ['Yagona favqulodda', '112'],
    ['Tez yordam', '103'],
    ['Yong\'in xizmati', '101'],
    ['Politsiya', '102'],
    ['Gaz avariya', '104'],
    ['Ishonch telefoni', '1146'],
    ['Universitet rektorat', ''],
    ['Dekanat', ''],
    ['Talabalar turar joyi', ''],
    ['Kutubxona', ''],
    ['Tibbiy punkt', ''],
    ['Ota-ona', '']
  ];
  sheet.getRange(4, 7, emergency.length, 2).setValues(emergency);
  sheet.getRange(4, 7, emergency.length, 1).setFontWeight('bold');

  // MUHIM HAVOLALAR (G ustun, pastroq)
  sheet.getRange('G18:H18').merge().setValue('🔗 MUHIM HAVOLALAR')
    .setFontWeight('bold').setBackground('#cfd8dc');
  var links = [
    ['Universitet portali', ''],
    ['HEMIS tizimi', ''],
    ['Elektron kutubxona', ''],
    ['Guruh Telegram', ''],
    ['Email', ''],
    ['LinkedIn', ''],
    ['GitHub', '']
  ];
  sheet.getRange(19, 7, links.length, 2).setValues(links);
  sheet.getRange(19, 7, links.length, 1).setFontWeight('bold');

  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 160);
  sheet.setColumnWidth(5, 150);
  sheet.setColumnWidth(7, 180);
  sheet.setColumnWidth(8, 180);
  sheet.setFrozenRows(1);
}
