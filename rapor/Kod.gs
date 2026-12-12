/**
 * ERK Saha – Ortak kayıt servisi (Google Apps Script)
 * Bu kod "ERK Saha – Ortak Kayıt ve Günlük Rapor" tablosuna bağlıdır.
 * Telefonlardaki uygulama ziyaret kayıtlarını buraya gönderir.
 * Pazar hariç her akşam 19:00'da tablonun sahibine günlük rapor e-postası gider.
 */
const TZ = 'Europe/Istanbul';

function doGet() {
  return ContentService.createTextOutput('ERK Saha rapor servisi çalışıyor ✓');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const zs = ss.getSheetByName('Ziyaretler');
    const ns = ss.getSheetByName('Noktalar');

    // Ziyaret / işlem kayıtları (aynı kayıt iki kez gelirse atlanır)
    const last = zs.getLastRow();
    const ids = new Set(last > 1 ? zs.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : []);
    const rows = [];
    (d.kayitlar || []).forEach(k => {
      if (!k.id || ids.has(String(k.id))) return;
      ids.add(String(k.id));
      const t = new Date(k.zaman);
      rows.push([
        k.id,
        Utilities.formatDate(t, TZ, 'yyyy-MM-dd HH:mm'),
        Utilities.formatDate(t, TZ, 'yyyy-MM-dd'),
        Utilities.formatDate(t, TZ, 'HH:mm'),
        k.temsilci || 'İsimsiz', k.nokta || '', k.sehir || '', k.ilce || '', k.rut || '', k.kaynak || '',
        k.islem || '', k.sonuc || '', k.not || '', k.konum || '',
        k.konum ? 'https://maps.google.com/?q=' + k.konum : '',
        k.noktaId || ''
      ]);
    });
    if (rows.length) zs.getRange(zs.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

    // Noktaların son durumu (varsa güncellenir, yoksa eklenir)
    const nl = ns.getLastRow();
    const nIds = nl > 1 ? ns.getRange(2, 1, nl - 1, 1).getValues().map(r => String(r[0])) : [];
    (d.noktalar || []).forEach(n => {
      const row = [n.id, n.ad, n.sehir, n.ilce, n.rut, n.oncelik, n.kaynak, n.asama1, n.asama2, n.aktif,
        n.sonZiyaret, n.temsilci, n.hatirlatma, n.telefon, n.konum, n.guncelleme ? Utilities.formatDate(new Date(n.guncelleme), TZ, 'yyyy-MM-dd HH:mm') : ''];
      const i = nIds.indexOf(String(n.id));
      if (i >= 0) ns.getRange(i + 2, 1, 1, row.length).setValues([row]);
      else { ns.appendRow(row); nIds.push(String(n.id)); }
    });

    gunlukTetikleyiciKur_();
    return json_({ok: true, eklenen: rows.length});
  } catch (err) {
    return json_({ok: false, hata: String(err)});
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function gunlukTetikleyiciKur_() {
  const var_ = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'gunlukRapor');
  if (!var_) ScriptApp.newTrigger('gunlukRapor').timeBased().everyDays(1).atHour(19).inTimezone(TZ).create();
}

/** Her akşam çalışır: bugünün kayıtlarını temsilci bazında özetleyip e-posta atar. */
function gunlukRapor() {
  if (Utilities.formatDate(new Date(), TZ, 'u') === '7') return; // Pazar: saha çalışması yok, rapor gönderilmez
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const zs = ss.getSheetByName('Ziyaretler');
  const bugun = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const last = zs.getLastRow();
  const data = last > 1 ? zs.getRange(2, 1, last - 1, 16).getDisplayValues() : [];
  const rows = data.filter(r => {
    const p = String(r[2]).split('.');               // gg.aa.yyyy olarak görünür
    const iso = p.length === 3 ? p[2] + '-' + p[1] + '-' + p[0] : String(r[2]);
    return iso === bugun;
  });
  const kisi = {};
  rows.forEach(r => {
    const t = r[4] || 'İsimsiz';
    kisi[t] = kisi[t] || {ziyaret: 0, sonuc: {}, satirlar: []};
    if (r[10] === 'Ziyaret' || r[10] === 'Yeni nokta') kisi[t].ziyaret++;
    if (r[10] === 'Sonuç') kisi[t].sonuc[r[11]] = (kisi[t].sonuc[r[11]] || 0) + 1;
    kisi[t].satirlar.push(r);
  });
  const gun = Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy');
  let html = '<h2>ERK Saha – Günlük Rapor ' + gun + '</h2>';
  if (!rows.length) html += '<p>Bugün kayıt yok.</p>';
  Object.keys(kisi).forEach(t => {
    const k = kisi[t];
    html += '<h3>' + t + ' – ' + k.ziyaret + ' ziyaret</h3><p>' +
      Object.keys(k.sonuc).map(s => s + ': <b>' + k.sonuc[s] + '</b>').join(' · ') + '</p>' +
      '<table border="1" cellpadding="4" style="border-collapse:collapse;font-size:13px"><tr><th>Saat</th><th>Nokta</th><th>İlçe</th><th>İşlem</th><th>Sonuç</th><th>Not</th></tr>' +
      k.satirlar.map(r => '<tr><td>' + r[3] + '</td><td>' + r[5] + '</td><td>' + r[7] + '</td><td>' + r[10] + '</td><td>' + r[11] + '</td><td>' + r[12] + '</td></tr>').join('') +
      '</table>';
  });
  html += '<p><a href="' + ss.getUrl() + '">Tabloyu aç</a></p>';
  MailApp.sendEmail({to: Session.getEffectiveUser().getEmail(), subject: 'ERK Saha – Günlük Rapor ' + gun, htmlBody: html});
}
