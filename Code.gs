const SPREADSHEET_ID = '1rW6CA9kR7a7j6CNXHf1sjm_zfwvKlSV-';
const MONTHS = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
const SHEETS = { master:'MASTER_INDIKATOR', data:'DATA_BULANAN', notes:'ANALISIS_RTL', logs:'LOG_AKTIVITAS', audit:'RIWAYAT_PERUBAHAN', backup:'BACKUP_LOG' };

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action === 'data') {
    let payload;
    try {
      payload = getAppData(params.year);
      payload.success = true;
      payload.apiVersion = '1.2';
    } catch (err) {
      payload = {success:false, message:String(err && err.message || err), year:Number(params.year)||2026};
    }
    return jsonp_(payload, params.callback);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SPM LENSA | UPT Puskesmas Lendah I')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function doPost(e) {
  let result;
  try {
    const raw=(e && e.parameter && e.parameter.payload) || (e && e.postData && e.postData.contents) || '';
    const payload=JSON.parse(raw);
    if(payload.year && Number(payload.year)!==2026) throw new Error('Data historis hanya dapat dibaca, tidak dapat diubah.');
    if(payload.action==='saveEntry') result=saveEntry(payload);
    else if(payload.action==='deleteEntry') result=deleteEntry(payload);
    else if(payload.action==='saveAnalysis') result=saveAnalysis(payload);
    else throw new Error('Aksi penyimpanan tidak dikenal.');
  } catch(err) {
    result={success:false,message:String(err && err.message || err)};
  }
  const safe=JSON.stringify(result).replace(/</g,'\\u003c');
  return HtmlService.createHtmlOutput('<!doctype html><html><body><script>parent.postMessage({type:"SPM_LENSA_SAVE",result:'+safe+'},"*");</script></body></html>')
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

/**
 * Menyiapkan sheet pendukung fondasi tanpa mengubah atau memigrasikan data lama.
 * Jalankan satu kali dari editor Apps Script.
 */
function setupSPMFoundation() {
  const ss=db_();
  const audit=ensureSheet_(ss,SHEETS.audit,['waktu','pengguna','aksi','kode','indikator','bulan','nilai_sebelum','nilai_sesudah','detail']);
  const backup=ensureSheet_(ss,SHEETS.backup,['waktu','nama_file','file_id','url','status','detail']);
  [audit,backup].forEach(sh=>{
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setBackground('#eaf5fb');
  });
  const report=auditSPMDatabase();
  Logger.log(JSON.stringify(report,null,2));
  return 'Sheet RIWAYAT_PERUBAHAN dan BACKUP_LOG siap. Audit database ditulis pada Execution log.';
}

/** Audit baca-saja: tidak mengubah isi spreadsheet. */
function auditSPMDatabase() {
  const ss=db_(), required=[
    [SHEETS.master,['kode','indikator','target_tahun','metode','urutan']],
    [SHEETS.data,['id','kode','bulan_ke','bulan','realisasi','updated_at','updated_by']],
    [SHEETS.notes,['kode','analisa','rtl','updated_at','updated_by']],
    [SHEETS.logs,['waktu','pengguna','aksi','detail']]
  ];
  const result={checkedAt:new Date().toISOString(),spreadsheet:ss.getName(),sheets:[],issues:[],counts:{}};
  required.forEach(([name,headers])=>{
    const sh=ss.getSheetByName(name);
    if(!sh){result.issues.push('Sheet wajib tidak ditemukan: '+name);return;}
    const actual=sh.getRange(1,1,1,Math.max(headers.length,sh.getLastColumn())).getDisplayValues()[0];
    const mismatch=headers.some((h,i)=>String(actual[i]||'').trim().toLowerCase()!==h);
    result.sheets.push({name,rows:Math.max(0,sh.getLastRow()-1),headerOk:!mismatch});
    result.counts[name]=Math.max(0,sh.getLastRow()-1);
    if(mismatch)result.issues.push('Header '+name+' tidak sesuai struktur yang diharapkan.');
  });
  const master=ss.getSheetByName(SHEETS.master),data=ss.getSheetByName(SHEETS.data),notes=ss.getSheetByName(SHEETS.notes),source=ss.getSheetByName('Sheet1');
  const duplicate=(values,label)=>{
    const seen={},dupes=[];
    values.forEach(v=>{const k=String(v);if(seen[k])dupes.push(k);else seen[k]=true;});
    if(dupes.length)result.issues.push('Duplikasi '+label+': '+[...new Set(dupes)].join(', '));
  };
  if(master&&master.getLastRow()>1){
    const rows=master.getRange(2,1,master.getLastRow()-1,5).getValues().filter(r=>r[0]!==''&&r[0]!=null);
    duplicate(rows.map(r=>r[0]),'kode MASTER_INDIKATOR');
    result.counts.indikator=rows.length;
    rows.forEach(r=>{if(!String(r[1]||'').trim())result.issues.push('Nama indikator kosong untuk kode '+r[0]);if(!Number.isFinite(Number(r[2]))||Number(r[2])<0)result.issues.push('Target tidak valid untuk kode '+r[0]);});
  }
  if(data&&data.getLastRow()>1){
    const rows=data.getRange(2,1,data.getLastRow()-1,7).getValues().filter(r=>r.some(v=>v!==''&&v!=null));
    const keys=rows.map(r=>String(r[1])+'|'+String(r[2]));
    duplicate(keys,'kombinasi kode-bulan DATA_BULANAN');
    rows.forEach((r,i)=>{
      if(!String(r[1]||'').trim()||!Number.isInteger(Number(r[2]))||Number(r[2])<1||Number(r[2])>12)result.issues.push('Baris DATA_BULANAN '+(i+2)+' memiliki kode/bulan tidak valid.');
      if(r[4]!==''&&r[4]!=null&&(!Number.isFinite(Number(r[4]))||Number(r[4])<0))result.issues.push('Realisasi tidak valid pada DATA_BULANAN baris '+(i+2)+'.');
    });
  }
  if(notes&&notes.getLastRow()>1){
    const rows=notes.getRange(2,1,notes.getLastRow()-1,5).getValues().filter(r=>r[0]!==''&&r[0]!=null);
    duplicate(rows.map(r=>r[0]),'kode ANALISIS_RTL');
  }
  if(master&&source){
    const sourceCodes=source.getLastRow()>=4?source.getRange(4,2,Math.min(12,source.getLastRow()-3),1).getValues().flat().filter(v=>v!==''&&v!=null).map(v=>String(Math.round(Number(v)))):[];
    const sourceSet={};sourceCodes.forEach(k=>sourceSet[k]=true);
    (master.getLastRow()>1?master.getRange(2,1,master.getLastRow()-1,1).getValues():[]).flat().filter(v=>v!==''&&v!=null).forEach(k=>{if(!sourceSet[String(k)])result.issues.push('Kode '+k+' di MASTER_INDIKATOR tidak ditemukan di Sheet1.');});
  } else if(!source) result.issues.push('Sheet1 sumber tidak ditemukan.');
  result.ok=result.issues.length===0;
  Logger.log(JSON.stringify(result,null,2));
  return result;
}

/** Mencatat perubahan nilai lama dan baru pada sheet audit terpisah. */
function auditChange_(ss,action,kode,indikator,bulan,beforeValue,afterValue,detail) {
  const sh=ss.getSheetByName(SHEETS.audit);
  if(!sh)return;
  sh.appendRow([new Date(),user_(),action,String(kode||''),String(indikator||''),String(bulan||''),beforeValue==null?'':beforeValue,afterValue==null?'':afterValue,String(detail||'')]);
}

/** Backup penuh spreadsheet ke Google Drive. Fungsi ini juga dapat dijalankan manual. */
function backupSPMDatabase() {
  const source=DriveApp.getFileById(SPREADSHEET_ID);
  const stamp=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmmss');
  const name='BACKUP_SPM_LENSA_'+stamp;
  const parents=source.getParents();
  const copy=parents.hasNext()?source.makeCopy(name,parents.next()):source.makeCopy(name);
  const ss=db_(),log=ensureSheet_(ss,SHEETS.backup,['waktu','nama_file','file_id','url','status','detail']);
  log.appendRow([new Date(),name,copy.getId(),copy.getUrl(),'BERHASIL','Salinan penuh spreadsheet']);
  return {success:true,name,url:copy.getUrl(),fileId:copy.getId()};
}

/** Jalankan satu kali untuk mengaktifkan backup otomatis harian sekitar pukul 02.00. */
function aktifkanBackupOtomatisSPM() {
  const triggers=ScriptApp.getProjectTriggers();
  triggers.filter(t=>t.getHandlerFunction()==='backupSPMDatabase').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('backupSPMDatabase').timeBased().everyDays(1).atHour(2).create();
  return 'Backup otomatis harian sekitar pukul 02.00 berhasil diaktifkan.';
}


/** Jalankan satu kali dari editor Apps Script. Membaca Sheet1 baris 4-15 kolom B:T. */
/**
 * Menyiapkan struktur SPM tanpa menghapus atau menimpa data yang sudah ada.
 * Struktur aktif: MASTER_INDIKATOR(5 kolom), DATA_BULANAN(7 kolom),
 * ANALISIS_RTL(5 kolom). Jalankan hanya jika sheet memang belum lengkap.
 */
function setupSPM() {
  const ss = db_();
  const master = ensureSheet_(ss, SHEETS.master,
    ['kode','indikator','target_tahun','metode','urutan']);
  const data = ensureSheet_(ss, SHEETS.data,
    ['id','kode','bulan_ke','bulan','realisasi','updated_at','updated_by']);
  const notes = ensureSheet_(ss, SHEETS.notes,
    ['kode','analisa','rtl','updated_at','updated_by']);
  ensureSheet_(ss, SHEETS.logs, ['waktu','pengguna','aksi','detail']);

  const src = ss.getSheetByName('Sheet1');
  if (master.getLastRow() < 2) {
    if (!src) throw new Error('Sheet1 tidak ditemukan untuk membangun master indikator.');
    const rows = src.getRange(4,2,12,19).getValues();
    const out = rows.filter(r => r[0] !== '' && r[1]).map((r,i) => [
      String(Math.round(Number(r[0]))), String(r[1]).trim(), Number(r[2])||0,
      /KOHORT/i.test(String(r[1]))?'KOHORT':'KUMULATIF', i+1
    ]);
    if (out.length) master.getRange(2,1,out.length,5).setValues(out);
  }
  if (data.getLastRow() < 2 && src) {
    const rows = src.getRange(4,2,12,19).getValues(), out=[];
    rows.forEach(r => {
      const kode=String(Math.round(Number(r[0])));
      for(let m=0;m<12;m++){
        const v=r[3+m];
        if(v!=='' && v!=null) out.push(['2026-'+kode+'-'+String(m+1).padStart(2,'0'),kode,m+1,MONTHS[m],Number(v),new Date(),'Migrasi Sheet1']);
      }
    });
    if(out.length) data.getRange(2,1,out.length,7).setValues(out);
  }
  if (notes.getLastRow() < 2 && src) {
    const rows=src.getRange(4,2,12,19).getValues();
    const out=rows.filter(r=>r[0]!=='' ).map(r=>[String(Math.round(Number(r[0]))),r[17]||'',r[18]||'',new Date(),'Migrasi Sheet1']);
    if(out.length) notes.getRange(2,1,out.length,5).setValues(out);
  }
  [master,data,notes].forEach(sh=>{sh.setFrozenRows(1);sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setBackground('#eaf5fb');});
  return 'Struktur SPM siap. Data yang sudah ada dipertahankan.';
}

function getAppData(year) {
  const selectedYear = Number(year) || 2026;
  if (selectedYear >= 2018 && selectedYear <= 2025) return getHistoricalAppData_(selectedYear);

  const ss = db_();
  const master = ss.getSheetByName(SHEETS.master);
  const data = ss.getSheetByName(SHEETS.data);
  const notes = ss.getSheetByName(SHEETS.notes);
  const source = ss.getSheetByName('Sheet1');
  if (!master || !data || !notes || master.getLastRow()<2) {
    throw new Error('Database SPM 2026 belum lengkap. Periksa MASTER_INDIKATOR, DATA_BULANAN, dan ANALISIS_RTL.');
  }
  if (!source || source.getLastRow()<15) {
    throw new Error('Sheet1 sumber SPM 2026 diperlukan untuk membaca total/persentase sumber pada indikator dengan aturan khusus.');
  }

  // Struktur sebenarnya DATA_BULANAN: id, kode, bulan_ke, bulan, realisasi, updated_at, updated_by.
  const mRows=master.getDataRange().getValues().slice(1).filter(r=>r[0]!=='' && r[0]!=null);
  const dRows=data.getLastRow()>1?data.getDataRange().getValues().slice(1):[];
  const nRows=notes.getLastRow()>1?notes.getDataRange().getValues().slice(1):[];
  const sourceRows=source.getRange(4,2,12,19).getValues(); // B:T: nomor, indikator, target, Jan-Des, JML, %, analisa, RTL
  const sourceByCode={};
  sourceRows.forEach(r=>{if(r[0]!==''&&r[0]!=null)sourceByCode[String(Math.round(Number(r[0])))]=r;});
  const noteByCode={};
  nRows.forEach(r=>{if(r[0]!==''&&r[0]!=null)noteByCode[String(r[0])]=r;});

  // Aturan total realisasi 2026:
  // Aturan 2026 mengikuti periode rekap yang sudah digunakan pada Sheet1:
  // 1-4: akumulasi Januari-September (nilai JML sumber pada Sheet1).
  // 5-7 dan 11-12: akumulasi seluruh bulan yang memiliki realisasi.
  // 8-10: indikator posisi/cakupan kohort; gunakan nilai bulan terakhir yang tersedia.
  // Seluruh persentase: total realisasi / target x 100%.
  const totalRules={
    '1':{type:'SUM_RANGE',from:1,to:9},'2':{type:'SUM_RANGE',from:1,to:9},
    '3':{type:'SUM_RANGE',from:1,to:9},'4':{type:'SUM_RANGE',from:1,to:9},
    '5':{type:'SUM'},'6':{type:'SUM'},'7':{type:'SUM'},
    '8':{type:'LATEST'},'9':{type:'LATEST'},'10':{type:'LATEST'},
    '11':{type:'SUM'},'12':{type:'SUM'}
  };

  const items=mRows.map(r=>{
    const kode=String(r[0]);
    const src=sourceByCode[kode];
    if(!src) throw new Error('Kode indikator '+kode+' tidak ditemukan pada Sheet1 sumber.');
    // Nilai awal diambil dari Sheet1 agar data tetap tampil sebelum DATA_BULANAN dimigrasikan.
    const monthly=Array.from({length:12},(_,i)=>{
      const v=src[3+i]; return v===''||v==null?null:Number(v);
    });
    dRows.forEach(x=>{
      if(String(x[1])!==kode)return;
      const idx=Number(x[2])-1;
      if(idx>=0&&idx<12){
        const raw=(x[4]===''||x[4]==null)?null:Number(x[4]);
        const sourceMonth=src[3+idx];
        // Nol hasil migrasi pada bulan yang kosong di Sheet1 adalah placeholder, bukan capaian nol.
        const migratedBlank=String(x[6]||'').toLowerCase().indexOf('migrasi')===0 &&
          (sourceMonth===''||sourceMonth==null) && raw===0;
        monthly[idx]=migratedBlank?null:raw;
      }
    });
    const rule=totalRules[kode]||{type:'SUM'};
    let total=0;
    if(rule.type==='SUM') total=monthly.reduce((a,v)=>a+(v==null?0:Number(v)||0),0);
    else if(rule.type==='LATEST') {
      for(let i=monthly.length-1;i>=0;i--){if(monthly[i]!==null&&monthly[i]!==undefined){total=Number(monthly[i])||0;break;}}
    } else if(rule.type==='SUM_RANGE') total=monthly.slice(rule.from-1,rule.to).reduce((a,v)=>a+(v==null?0:Number(v)||0),0);
    else if(rule.type==='MONTH') total=Number(monthly[rule.month-1])||0;

    const target=Number(r[2])||0;
    const percent=target>0?(total/target)*100:0;
    const note=noteByCode[kode];
    return {
      kode,indikator:String(r[1]),target,metode:String(r[3]||''),
      monthly,total,persentase:percent,
      analisa:note?String(note[1]||''):String(src[17]||''),
      rtl:note?String(note[2]||''):String(src[18]||''),
      totalRule:rule.type,percentRule:'FROM_TOTAL'
    };
  });
  return {year:selectedYear,years:[2018,2019,2020,2021,2022,2023,2024,2025,2026],
    months:MONTHS,items,currentMonth:new Date().getMonth()+1,
    updatedAt:new Date().toISOString(),source:'Sheet1 + DATA_BULANAN'};
}

/**
 * Audit baca-saja untuk membandingkan total hitung aplikasi dengan kolom JML pada Sheet1.
 * Tidak mengubah data. Indikator LATEST tidak dibandingkan karena JML sumber dapat
 * merepresentasikan periode yang berbeda dari bulan terakhir yang tersedia.
 */
function auditSPMCalculationConsistency() {
  const ss=db_(),source=ss.getSheetByName('Sheet1'),master=ss.getSheetByName(SHEETS.master),data=ss.getSheetByName(SHEETS.data);
  if(!source||!master||!data)throw new Error('Sheet1, MASTER_INDIKATOR, dan DATA_BULANAN wajib tersedia.');
  const sourceRows=source.getRange(4,2,12,19).getValues();
  const sourceByCode={};
  sourceRows.forEach(r=>{if(r[0]!==''&&r[0]!=null)sourceByCode[String(Math.round(Number(r[0])))]=r;});
  const masters=master.getDataRange().getValues().slice(1).filter(r=>r[0]!==''&&r[0]!=null);
  const dRows=data.getLastRow()>1?data.getDataRange().getValues().slice(1):[];
  const rules={
    '1':{type:'SUM_RANGE',from:1,to:9},'2':{type:'SUM_RANGE',from:1,to:9},
    '3':{type:'SUM_RANGE',from:1,to:9},'4':{type:'SUM_RANGE',from:1,to:9},
    '5':{type:'SUM'},'6':{type:'SUM'},'7':{type:'SUM'},
    '8':{type:'LATEST'},'9':{type:'LATEST'},'10':{type:'LATEST'},
    '11':{type:'SUM'},'12':{type:'SUM'}
  };
  const results=masters.map(m=>{
    const kode=String(m[0]),src=sourceByCode[kode];
    if(!src)return {kode,indikator:String(m[1]),status:'KODE_TIDAK_ADA_DI_SHEET1'};
    const monthly=Array.from({length:12},(_,i)=>src[3+i]===''||src[3+i]==null?null:Number(src[3+i]));
    dRows.forEach(x=>{
      if(String(x[1])!==kode)return;
      const idx=Number(x[2])-1;
      if(idx<0||idx>11)return;
      const raw=x[4]===''||x[4]==null?null:Number(x[4]),sourceMonth=src[3+idx];
      const migratedBlank=String(x[6]||'').toLowerCase().indexOf('migrasi')===0&&(sourceMonth===''||sourceMonth==null)&&raw===0;
      monthly[idx]=migratedBlank?null:raw;
    });
    const rule=rules[kode]||{type:'SUM'};
    let calculated=0;
    if(rule.type==='LATEST'){
      for(let i=11;i>=0;i--){if(monthly[i]!==null){calculated=Number(monthly[i])||0;break;}}
    }else if(rule.type==='SUM_RANGE'){
      calculated=monthly.slice(rule.from-1,rule.to).reduce((a,v)=>a+(v==null?0:Number(v)||0),0);
    }else calculated=monthly.reduce((a,v)=>a+(v==null?0:Number(v)||0),0);
    const sourceTotal=src[15]===''||src[15]==null?null:Number(src[15]);
    const comparable=rule.type!=='LATEST'&&sourceTotal!==null;
    const difference=comparable?calculated-sourceTotal:null;
    return {kode,indikator:String(m[1]),aturan:rule.type,totalAplikasi:calculated,totalSheet1:sourceTotal,selisih:difference,status:!comparable?'TIDAK_DIBANDINGKAN':Math.abs(difference)<0.000001?'SESUAI':'PERLU_DICEK'};
  });
  const report={checkedAt:new Date().toISOString(),readOnly:true,results,issues:results.filter(x=>x.status==='PERLU_DICEK')};
  Logger.log(JSON.stringify(report,null,2));
  return report;
}

/** Membaca tab SPM_HISTORIS hasil impor workbook normalisasi 2018-2025. */
function getHistoricalAppData_(year) {
  const ss = db_();
  const sh = ss.getSheetByName('SPM_HISTORIS');
  if (!sh || sh.getLastRow() < 2) {
    throw new Error('Tab SPM_HISTORIS belum ada. Impor tab tersebut dari workbook SPM LENSA HISTORIS 2018-2025 ke spreadsheet database.');
  }
  const rows = sh.getDataRange().getValues();
  const items = [];
  for (let i=1; i<rows.length; i++) {
    const r=rows[i];
    if (Number(r[0]) !== year || !r[2]) continue;
    const monthly = r.slice(4,16).map(v => typeof v === 'number' && isFinite(v) ? v : null);
    const metode = /KOHORT/i.test(String(r[2])) ? 'KOHORT' : 'KUMULATIF';
    items.push({
      kode:String(r[1]), indikator:String(r[2]), target:Number(r[3])||0, metode,
      monthly, total:r[16] === '' || r[16] == null ? 0 : Number(r[16])||0,
      persentase:r[17] === '' || r[17] == null ? 0 : Number(r[17])||0,
      analisa:String(r[18]||''), rtl:String(r[19]||''),
      totalSource:String(r[20]||''), percentSource:String(r[21]||'')
    });
  }
  if (!items.length) throw new Error('Data SPM tahun '+year+' tidak ditemukan pada tab SPM_HISTORIS.');
  return {year, years:[2018,2019,2020,2021,2022,2023,2024,2025,2026],
    months:MONTHS, items, currentMonth:12, updatedAt:new Date().toISOString(), historical:true};
}

function saveEntry(payload) {
  if (!payload || !payload.kode || !Number.isInteger(Number(payload.bulanKe)) || Number(payload.bulanKe)<1 || Number(payload.bulanKe)>12) throw new Error('Pilih indikator dan bulan yang benar.');
  if(!['1','2','3','4','5','6','7','8','9','10','11','12'].includes(String(payload.kode))) throw new Error('Kode indikator tidak valid.');
  const value=payload.realisasi===''||payload.realisasi==null?null:Number(payload.realisasi);
  if(value===null||!Number.isFinite(value)||value<0)throw new Error('Realisasi harus berupa angka nol atau lebih.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const ss=db_(),sh=ss.getSheetByName(SHEETS.data);
    if(!sh)throw new Error('Sheet DATA_BULANAN tidak ditemukan.');
    const rows=sh.getLastRow()>1?sh.getDataRange().getValues():[];
    const matches=[];
    rows.forEach((r,i)=>{if(i>0&&String(r[1])===String(payload.kode)&&Number(r[2])===Number(payload.bulanKe))matches.push(i);});
    if(matches.length>1)throw new Error('Ditemukan data ganda untuk indikator dan bulan ini. Data tidak diubah; perlu audit database.');
    const monthNo=Number(payload.bulanKe),item=ss.getSheetByName(SHEETS.master).getDataRange().getValues().find(r=>String(r[0])===String(payload.kode));
    const idx=matches.length?matches[0]:-1,before=idx>=1?rows[idx][4]:null;
    const record=['2026-'+String(payload.kode)+'-'+String(monthNo).padStart(2,'0'),String(payload.kode),monthNo,MONTHS[monthNo-1],value,new Date(),user_()];
    if(idx>=1)sh.getRange(idx+1,1,1,7).setValues([record]);else sh.appendRow(record);
    saveNotes_(ss,payload.kode,payload.analisa,payload.rtl);
    auditChange_(ss,idx>=1?'EDIT_REALISASI':'INPUT_REALISASI',payload.kode,item?item[1]:'',MONTHS[monthNo-1],before,value,'Penyimpanan realisasi bulanan');
    log_(ss,idx>=1?'EDIT_DATA':'SIMPAN_DATA','Indikator '+payload.kode+', bulan '+MONTHS[monthNo-1]);
    return {success:true,message:idx>=1?'Data berhasil diperbarui.':'Data berhasil disimpan.'};
  }finally{lock.releaseLock();}
}
function deleteEntry(payload) {
  if(!payload || !payload.kode || !Number(payload.bulanKe) || Number(payload.bulanKe)<1 || Number(payload.bulanKe)>12) throw new Error('Pilih indikator dan bulan yang benar.');
  if(!['1','2','3','4','5','6','7','8','9','10','11','12'].includes(String(payload.kode))) throw new Error('Kode indikator tidak valid.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try {
    const ss=db_(),sh=ss.getSheetByName(SHEETS.data);
    if(!sh) throw new Error('Sheet DATA_BULANAN tidak ditemukan.');
    const rows=sh.getLastRow()>1?sh.getDataRange().getValues():[],matches=[];
    rows.forEach((r,i)=>{if(i>0&&String(r[1])===String(payload.kode)&&Number(r[2])===Number(payload.bulanKe))matches.push(i);});
    if(matches.length!==1)throw new Error(matches.length?'Terdapat data ganda. Penghapusan dibatalkan demi keamanan.':'Data realisasi tidak ditemukan.');
    const idx=matches[0],before=rows[idx][4],monthNo=Number(payload.bulanKe);
    if(before===''||before==null)throw new Error('Realisasi sudah kosong.');
    sh.getRange(idx+1,5).clearContent();
    sh.getRange(idx+1,6,1,2).setValues([[new Date(),user_()]]);
    const master=ss.getSheetByName(SHEETS.master),item=master?master.getDataRange().getValues().find(r=>String(r[0])===String(payload.kode)):null;
    auditChange_(ss,'HAPUS_REALISASI',payload.kode,item?item[1]:'',MONTHS[monthNo-1],before,'','Realisasi dikosongkan; baris database dipertahankan');
    log_(ss,'HAPUS_DATA','Indikator '+payload.kode+', bulan '+MONTHS[monthNo-1]);
    return {success:true,message:'Realisasi berhasil dikosongkan.'};
  } finally { lock.releaseLock(); }
}
function saveNotes_(ss, kode, analisa, rtl) {
  const sh=ss.getSheetByName(SHEETS.notes), rows=sh.getLastRow()>1?sh.getDataRange().getValues():[];
  const matches=[];rows.forEach((r,i)=>{if(i>0&&String(r[0])===String(kode))matches.push(i);});
  if(matches.length>1)throw new Error('Ditemukan data analisis ganda untuk indikator '+kode+'.');
  const idx=matches.length?matches[0]:-1,old=idx>=1?rows[idx]:null;
  const row=[String(kode),String(analisa||''),String(rtl||''),new Date(),user_()];
  if(idx>=1) sh.getRange(idx+1,1,1,row.length).setValues([row]); else sh.appendRow(row);
  const master=ss.getSheetByName(SHEETS.master),item=master?master.getDataRange().getValues().find(r=>String(r[0])===String(kode)):null;
  if(String(old?old[1]:'')!==row[1])auditChange_(ss,'UBAH_ANALISIS',kode,item?item[1]:'','',old?old[1]:'',row[1],'Analisis capaian');
  if(String(old?old[2]:'')!==row[2])auditChange_(ss,'UBAH_RTL',kode,item?item[1]:'','',old?old[2]:'',row[2],'Rencana tindak lanjut');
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
