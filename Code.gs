const SPREADSHEET_ID = '1rW6CA9kR7a7j6CNXHf1sjm_zfwvKlSV-';
const MONTHS = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
const SHEETS = { master:'MASTER_INDIKATOR', data:'DATA_BULANAN', notes:'ANALISIS_RTL', logs:'LOG_AKTIVITAS' };

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action === 'data') {
    const payload = getAppData();
    payload.success = true;
    payload.apiVersion = '1.0';
    return jsonp_(payload, params.callback);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SPM LENSA | UPT Puskesmas Lendah I')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function jsonp_(payload, callback) {
  const safe = String(callback || '');
  const json = JSON.stringify(payload);
  if (!/^[a-zA-Z_$][0-9a-zA-Z_$\.]*$/.test(safe)) {
    return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(safe + '(' + json + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}
function db_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }
function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.getRange(1,1,1,headers.length).setValues([headers]);
  return sh;
}

/** Jalankan satu kali dari editor Apps Script. Membaca Sheet1 baris 4-15 kolom B:T. */
function setupSPM() {
  const ss = db_();
  const master = ensureSheet_(ss, SHEETS.master,
    ['kode','indikator','target','metode','urutan','summary_rule','summary_month','source_jml','percent_rule','source_persen','analisa_awal','rtl_awal']);
  const data = ensureSheet_(ss, SHEETS.data,
    ['kode','bulan_ke','bulan','realisasi','updated_at','updated_by']);
  const notes = ensureSheet_(ss, SHEETS.notes,
    ['kode','analisa','rtl','updated_at','updated_by']);
  ensureSheet_(ss, SHEETS.logs, ['waktu','pengguna','aksi','detail']);

  if (master.getLastRow() === 1) {
    const src = ss.getSheetByName('Sheet1');
    if (!src) throw new Error('Sheet sumber "Sheet1" tidak ditemukan. Pastikan spreadsheet terhubung dengan file SPM 2026.');
    const rows = src.getRange(4, 2, 12, 19).getValues();
    const formulas = src.getRange(4, 2, 12, 19).getFormulas();
    const mRows = [], dRows = [], nRows = [];
    rows.forEach((r, i) => {
      const kode = String(Math.round(Number(r[0])));
      const indikator = String(r[1] || '').trim();
      const metode = /KOHORT/i.test(indikator) ? 'KOHORT' : 'KUMULATIF';
      const jmlFormula = formulas[i][15] || '';
      let summaryRule = 'SOURCE_FIXED', summaryMonth = '';
      if (/^=SUM\(/i.test(jmlFormula)) summaryRule = 'SUM_MONTHS';
      else if (/^=K\d+$/i.test(jmlFormula)) { summaryRule = 'MONTH_VALUE'; summaryMonth = 7; }
      const percentRule = formulas[i][16] ? 'FROM_SUMMARY' : 'SOURCE_FIXED';
      const target = Number(r[2]) || 0;
      const sourceJml = r[15] === '' || r[15] == null ? null : Number(r[15]);
      const sourcePersen = r[16] === '' || r[16] == null ? null : Number(r[16]);
      mRows.push([kode, indikator, target, metode, i+1, summaryRule, summaryMonth, sourceJml, percentRule, sourcePersen, r[17] || '', r[18] || '']);
      for (let j=0; j<12; j++) {
        const value = r[3+j];
        if (value !== '' && value != null) dRows.push([kode, j+1, MONTHS[j], Number(value), new Date(), 'Migrasi Excel']);
      }
      nRows.push([kode, r[17] || '', r[18] || '', new Date(), 'Migrasi Excel']);
    });
    if (mRows.length) master.getRange(2,1,mRows.length,mRows[0].length).setValues(mRows);
    if (dRows.length) data.getRange(2,1,dRows.length,dRows[0].length).setValues(dRows);
    if (nRows.length) notes.getRange(2,1,nRows.length,nRows[0].length).setValues(nRows);
  }
  [master,data,notes].forEach(sh => {
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setBackground('#eaf5fb');
    sh.autoResizeColumns(1, sh.getLastColumn());
  });
  return 'Setup SPM selesai. Sheet sumber tidak diubah.';
}

function getAppData() {
  const ss = db_();
  const master = ss.getSheetByName(SHEETS.master);
  const data = ss.getSheetByName(SHEETS.data);
  const notes = ss.getSheetByName(SHEETS.notes);
  if (!master || !data || !notes || master.getLastRow() < 2) {
    throw new Error('Database belum disiapkan. Jalankan setupSPM() satu kali dari editor Apps Script.');
  }
  const mRows = master.getDataRange().getValues().slice(1).filter(r => r[0] !== '');
  const dRows = data.getLastRow() > 1 ? data.getDataRange().getValues().slice(1) : [];
  const nRows = notes.getLastRow() > 1 ? notes.getDataRange().getValues().slice(1) : [];
  const items = mRows.map(r => {
    const kode = String(r[0]);
    const monthly = Array(12).fill(null);
    dRows.filter(x => String(x[0]) === kode).forEach(x => {
      const idx = Number(x[1])-1;
      if (idx >= 0 && idx < 12) monthly[idx] = x[3] === '' || x[3] == null ? null : Number(x[3]);
    });
    const sum = monthly.reduce((a,v) => a + (Number(v)||0), 0);
    const rule = String(r[5] || 'SOURCE_FIXED');
    let total = sum;
    if (rule === 'SOURCE_FIXED') total = Number(r[7]) || 0;
    if (rule === 'MONTH_VALUE') total = Number(monthly[Number(r[6])-1]) || 0;
    const percent = String(r[8] || 'SOURCE_FIXED') === 'SOURCE_FIXED'
      ? Number(r[9]) || 0
      : (Number(r[2]) ? total / Number(r[2]) * 100 : 0);
    const note = nRows.find(x => String(x[0]) === kode);
    return {
      kode, indikator:String(r[1]), target:Number(r[2])||0, metode:String(r[3]),
      monthly, total, persentase:percent, analisa:note ? String(note[1]||'') : String(r[10]||''),
      rtl:note ? String(note[2]||'') : String(r[11]||'')
    };
  });
  return {months:MONTHS, items, currentMonth:new Date().getMonth()+1, updatedAt:new Date().toISOString()};
}

function saveEntry(payload) {
  if (!payload || !payload.kode || !Number.isInteger(Number(payload.bulanKe)) || Number(payload.bulanKe)<1 || Number(payload.bulanKe)>12) {
    throw new Error('Pilih indikator dan bulan yang benar.');
  }
  const value = payload.realisasi === '' || payload.realisasi == null ? null : Number(payload.realisasi);
  if (value !== null && (!Number.isFinite(value) || value < 0)) throw new Error('Realisasi harus berupa angka nol atau lebih.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = db_(), sh = ss.getSheetByName(SHEETS.data);
    const rows = sh.getLastRow()>1 ? sh.getDataRange().getValues() : [];
    const idx = rows.findIndex((r,i) => i>0 && String(r[0])===String(payload.kode) && Number(r[1])===Number(payload.bulanKe));
    const record = [String(payload.kode),Number(payload.bulanKe),MONTHS[Number(payload.bulanKe)-1],value,new Date(),user_()];
    if (idx > 0) sh.getRange(idx+1,1,1,record.length).setValues([record]);
    else sh.appendRow(record);
    saveNotes_(ss, payload.kode, payload.analisa, payload.rtl);
    log_(ss,'SIMPAN_DATA', 'Indikator '+payload.kode+', bulan '+MONTHS[Number(payload.bulanKe)-1]);
    return {success:true,message:'Data berhasil disimpan.'};
  } finally { lock.releaseLock(); }
}
function saveNotes_(ss, kode, analisa, rtl) {
  const sh=ss.getSheetByName(SHEETS.notes), rows=sh.getLastRow()>1?sh.getDataRange().getValues():[];
  const idx=rows.findIndex((r,i)=>i>0&&String(r[0])===String(kode));
  const row=[String(kode),String(analisa||''),String(rtl||''),new Date(),user_()];
  if(idx>0) sh.getRange(idx+1,1,1,row.length).setValues([row]); else sh.appendRow(row);
}
function saveAnalysis(payload) {
  if(!payload || !payload.kode) throw new Error('Indikator belum dipilih.');
  const ss=db_();
  saveNotes_(ss,payload.kode,payload.analisa,payload.rtl);
  log_(ss,'SIMPAN_ANALISA','Indikator '+payload.kode);
  return {success:true,message:'Analisis dan RTL berhasil disimpan.'};
}
function user_(){ try{return Session.getActiveUser().getEmail()||'Pengguna';}catch(e){return 'Pengguna';} }
function log_(ss,action,detail){const sh=ss.getSheetByName(SHEETS.logs);if(sh)sh.appendRow([new Date(),user_(),action,detail]);}
