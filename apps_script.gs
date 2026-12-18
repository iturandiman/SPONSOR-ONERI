const SHEET_NAME = 'Firma Listesi';

function doGet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return jsonResponse({ ok: true, items: [] });
    const items = [];
    for (let i = data.length - 1; i >= 1; i--) {
      const r = data[i];
      if (!r[0]) continue;
      items.push({
        firma: String(r[0] || ''),
        sektor: String(r[1] || ''),
        web: String(r[2] || ''),
        faaliyet: String(r[3] || ''),
        urun: String(r[4] || ''),
        baglanti: String(r[5] || ''),
        destek: String(r[6] || ''),
        kisi: String(r[7] || ''),
        unvan: String(r[8] || ''),
        eposta: String(r[9] || ''),
        telefon: String(r[10] || ''),
        kaynak: String(r[11] || ''),
        iletisimKaynak: String(r[12] || ''),
        tarih: String(r[13] || ''),
        arastiran: String(r[14] || ''),
        durum: String(r[15] || 'İletişime Geçilmedi'),
        oncelik: String(r[16] || ''),
        notlar: String(r[17] || '')
      });
    }
    return jsonResponse({ ok: true, items });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];

    const firmaNorm = (b.firma || '').trim().toLowerCase();
    const existing = sheet.getDataRange().getValues();
    for (let i = 1; i < existing.length; i++) {
      if (String(existing[i][0] || '').trim().toLowerCase() === firmaNorm && firmaNorm !== '') {
        return jsonResponse({ ok: false, error: 'Bu firma zaten listede kayıtlı!' });
      }
    }

    const today = Utilities.formatDate(new Date(), 'Europe/Istanbul', 'dd.MM.yyyy');
    sheet.appendRow([
      (b.firma || '').trim(),
      (b.sektor || 'Genel Sanayi').trim(),
      (b.web || '').trim(),
      (b.faaliyet || '').trim(),
      (b.urun || '').trim(),
      (b.baglanti || '').trim(),
      (b.destek || '').trim(),
      (b.kisi || '').trim(),
      (b.unvan || '').trim(),
      (b.eposta || '').trim(),
      (b.telefon || '').trim(),
      (b.kaynak || '').trim(),
      (b.iletisimKaynak || '').trim(),
      today,
      (b.arastiran || '').trim(),
      'İletişime Geçilmedi',
      (b.oncelik || 'Orta').trim(),
      (b.notlar || '').trim()
    ]);
    return jsonResponse({ ok: true, message: 'Firma eklendi!' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
