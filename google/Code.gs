// يستلم تسجيلات موقع كورس الأطفال: يكتبها بالورقة، ويرسل صورة الطالب لإيميل صاحب الملف.
const SHEET = 'تسجيل كورس الأطفال';
const FIELDS = [
  ['id', 'رقم التسجيل'], ['date', 'تاريخ التسجيل'], ['name', 'اسم الطالب'], ['age', 'المواليد أو العمر'],
  ['address', 'العنوان'], ['phone', 'هاتف ولي الأمر'], ['whatsapp', 'رقم الواتساب المرسل'],
  ['mode', 'نوع الدوام'], ['group', 'الكروب'], ['terms', 'الموافقة على الشروط'], ['photo', 'الصورة']
];

function doGet() { return reply({ ok: true, version: 2 }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const t = (v, n) => String(v == null ? '' : v).replace(/[\r\n]+/g, ' ').trim().slice(0, n || 200);
    const r = {
      id: t(d.id, 40), name: t(d.name), age: t(d.age, 60), address: t(d.address, 300),
      phone: t(d.phone, 20), whatsapp: t(d.whatsapp, 20), mode: t(d.mode, 30), group: t(d.group, 60),
      terms: d.terms === true ? 'نعم' : 'لا',
      date: Utilities.formatDate(new Date(), 'Asia/Baghdad', 'yyyy-MM-dd HH:mm')
    };
    if (!r.id || !r.name || !/^07\d{9}$/.test(r.phone) || d.terms !== true) return reply({ ok: false, error: 'missing' });

    const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET) || SpreadsheetApp.getActive().insertSheet(SHEET);
    let heads = sheet.getLastColumn() ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String) : [];
    FIELDS.forEach(f => {
      if (heads.indexOf(f[1]) < 0) { heads.push(f[1]); sheet.getRange(1, heads.length).setValue(f[1]); }
    });
    const col = k => heads.indexOf(FIELDS.find(f => f[0] === k)[1]) + 1;

    // نفس رقم التسجيل يعني ولي الأمر عدّل معلوماته: نحدّث السطر وما نكرره
    let row = 0;
    if (sheet.getLastRow() > 1) {
      const ids = sheet.getRange(2, col('id'), sheet.getLastRow() - 1, 1).getValues();
      row = ids.findIndex(x => String(x[0]) === r.id) + 2;
      if (row < 2) row = 0;
    }
    if (!row) row = sheet.getLastRow() + 1;

    r.photo = 'بدون صورة';
    const m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(d.photo || '');
    if (m && m[1].length < 3000000) {
      try {
        const file = (r.group + ' - ' + r.mode + ' - ' + r.name).replace(/[\\\/:*?"<>|]/g, ' ') + '.jpg';
        MailApp.sendEmail({
          to: Session.getEffectiveUser().getEmail(),
          subject: 'صورة طالب: ' + r.name + ' | ' + r.group + ' | ' + r.mode,
          body: 'الطالب: ' + r.name + '\nالكروب: ' + r.group + ' (' + r.mode + ')\nرقم التسجيل: ' + r.id,
          attachments: [Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', file)]
        });
        r.photo = 'انرسلت للإيميل';
      } catch (err) { r.photo = 'ما انرسلت: ' + t(err, 100); }
    }
    // الفاصلة العليا تخلي القيمة نص، حتى يبقى الصفر بأول الرقم وما تشتغل معادلات
    FIELDS.forEach(f => sheet.getRange(row, col(f[0])).setValue("'" + r[f[0]]));
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false, error: String(err).slice(0, 200) });
  } finally { lock.releaseLock(); }
}

function reply(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
