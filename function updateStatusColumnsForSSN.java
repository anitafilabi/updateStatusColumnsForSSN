function updateStatusColumnsForSSN() {
  const ss = SpreadsheetApp.getActive();
  const outSheet = ss.getSheetByName('Presence_Shifts_ahvaz');
  const settingSheet = ss.getSheetByName('Setting');
  const presenceUrl = settingSheet.getRange('B11').getValue();

  // دریافت حضورهای امروز
  const presSS = SpreadsheetApp.openByUrl(presenceUrl);
  const presSheet = presSS.getSheetByName('Sheet1');
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const presRows = presSheet.getRange(2, 1, presSheet.getLastRow() - 1, 16).getValues();
  const presenceBySsn = {};
  presRows.forEach(row => {
    const ssn = row[2];
    const dateVal = Utilities.formatDate(new Date(row[14]), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (ssn && dateVal === today) {
      // آرایه لاگ‌ها را ایجاد می‌کنیم
      if (!presenceBySsn[ssn]) presenceBySsn[ssn] = [];
      presenceBySsn[ssn].push({
        submission: row[3],
        time: convertSerialTimeToHHMM_(row[15]),
        coord: row[8]
      });
    }
  });

  // خواندن داده‌های شیت خروجی
  const lastRow = outSheet.getLastRow();
  const outData = outSheet.getRange(2, 1, lastRow - 1, outSheet.getLastColumn()).getValues();

  // آرایه‌هایی برای نوشتن نتایج
  const updateStatus = [];
  const updateTime   = [];
  const updateCoord  = [];

  // پیمایش هر ردیف شیت خروجی
  outData.forEach(row => {
    const ssn = row[8];        // فرض: SSN در ستون I (ایندکس 8)
    const entry = row[2];      // ساعت ورود (C)
    const exit  = row[3];      // ساعت خروج (D)
    let bestLog = null;

    if (presenceBySsn[ssn]) {
      // تمام لاگ‌های این SSN
      presenceBySsn[ssn].forEach(log => {
        const t = toMinutesSinceMidnight_(log.time);
        const start = toMinutesSinceMidnight_(entry);
        const end   = toMinutesSinceMidnight_(exit);
        // بررسی لاگ‌هایی که در بازه شیفت هستند؛ اگر نیستند، نزدیک‌ترین را انتخاب کنید
        if (t >= start && t <= end) {
          if (!bestLog || toMinutesSinceMidnight_(bestLog.time) < t) {
            bestLog = log;
          }
        }
      });
      // اگر لاگی در بازه نبود، می‌توانید نزدیک‌ترین لاگ به ساعت ورود را انتخاب کنید
      if (!bestLog) {
        const start = toMinutesSinceMidnight_(entry);
        presenceBySsn[ssn].forEach(log => {
          const t = toMinutesSinceMidnight_(log.time);
          if (!bestLog || Math.abs(t - start) < Math.abs(toMinutesSinceMidnight_(bestLog.time) - start)) {
            bestLog = log;
          }
        });
      }
    }

    // ثبت نتایج؛ اگر bestLog وجود نداشته باشد، سلول خالی می‌شود
    updateStatus.push([bestLog ? bestLog.submission : '']);
    updateTime.push([bestLog ? bestLog.time : '']);
    updateCoord.push([bestLog ? bestLog.coord : '']);
  });

  // نوشتن نتایج به صورت دسته‌ای
  outSheet.getRange(2, 13, updateStatus.length, 1).setValues(updateStatus); // ستون M
  outSheet.getRange(2, 14, updateTime.length, 1).setValues(updateTime);     // ستون N
  outSheet.getRange(2, 15, updateCoord.length, 1).setValues(updateCoord);   // ستون O

  SpreadsheetApp.getUi().alert('به‌روزرسانی با موفقیت انجام شد.');
}
