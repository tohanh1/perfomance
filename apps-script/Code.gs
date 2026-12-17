/**
 * HANH KPI - cầu nối đồng bộ Hant <-> Google Sheet, chỉ dùng tab "MIX CHUẨN".
 * Một file dùng chung cho HANH 2026 và MINH NGUYỆT 2026 (không còn ID tab hay ID file riêng).
 * Cách dùng: Apps Script > dán toàn bộ file này (thay Code.gs cũ) > Triển khai > Ứng dụng web
 * (Chạy với tư cách: Tôi; Quyền truy cập: Bất kỳ ai).
 *
 * Bố cục MIX CHUẨN: khách hàng A9:E(dòng tổng-1), NTU F28:N; Target C4, D4, F4, G4, H4; dòng tổng đặt tên MIX_CHUAN_TONG_NTU.
 * NTU tự xếp POS tăng dần sau mỗi lần Hant ghi NTU, hoặc bấm menu HANH KPI > Sắp xếp NTU theo POS tăng dần.
 * Lệnh "thêm khách" của Hant mang mã riêng (tmp); gửi lại cùng mã thì cập nhật đúng dòng cũ, không thêm dòng mới.
 */
var CFG = {
  SHEET: 'MIX CHUẨN',
  TOKEN: '1122'
};
var NL = 'Ngoại lệ';

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function isMixChuan_(sheet) {
  return !!sheet && String(sheet.getName()).normalize('NFC').trim() === CFG.SHEET.normalize('NFC');
}

function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('HANH KPI').addItem('Sắp xếp NTU theo POS tăng dần', 'sortNtuNow').addItem('Thêm dòng nhập MIX CHUẨN', 'themDongMixChuan').addToUi();
  } catch (e) {}
}

/* Sửa tay trên Sheet: tự xếp lại khối nhập tiền thu. Hanh có thêm bước riêng qua moRongOnEditHanh_ (file DinhDang_HANH.gs). */
function onEdit(e) {
  if (!e || !e.range) return;
  if (typeof moRongOnEditHanh_ === 'function' && moRongOnEditHanh_(e) === true) return;
  const edited = e.range;
  const sheet = edited.getSheet();
  if (!isMixChuan_(sheet)) return;
  const lastRow = mixChuanLastRow_(sheet);
  if (edited.getLastRow() < 9 || edited.getRow() > lastRow || edited.getColumn() > 5) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sortMixTestWithIds_(sheet, Math.max(9, edited.getRow()), Math.min(lastRow, edited.getLastRow()), edited.getColumn(), edited.getLastColumn());
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  try {
    if (!e || !e.parameter || e.parameter.token !== CFG.TOKEN) return out_({ok: false, error: 'auth'});
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { return out_({ok: true, data: readMixTestSync_(mixTestSyncSheet_())}); }
    finally { lock.releaseLock(); }
  } catch (err) {
    return out_({ok: false, error: String(err && err.message || err)});
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.token !== CFG.TOKEN) return out_({ok: false, error: 'auth'});
    lock.waitLock(20000);
    var sh = mixTestSyncSheet_();
    if (body.generation !== mixTestGeneration_(sh)) return out_({ok:false,error:'Nguồn đồng bộ đã đổi sang MIX TEST. Tải lại dữ liệu trước khi ghi.'});
    if (body.action === 'resetMonth' && body.confirm === 'RESET_MONTH') {
      if (body.resetPolicy !== 'manual-backup') return out_({ok:false,error:'Hãy tải lại Hant để dùng chức năng bắt đầu tháng mới.'});
      resetMixTestSync_(sh);
      return out_({ok:true,reset:true,data:readMixTestSync_(sh)});
    }
    if (body.action) return out_({ok:false,error:'Thao tác không hợp lệ'});
    var res = writeMixTestSync_(sh, body.patches || []);
    SpreadsheetApp.flush();
    return out_({ok:true,map:res.map,skipped:res.skipped,data:readMixTestSync_(sh)});
  } catch (err) {
    return out_({ok: false, error: String(err && err.message || err)});
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function num_(v) {
  if (v === '' || v == null) return '';
  if (typeof v === 'number') return v;
  var s = String(v).replace(/[^\d,.\-]/g, '');
  if (!s) return '';
  if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) s = s.replace(/\./g, '').replace(',', '.');
  else if ((s.match(/\./g) || []).length > 1) s = s.replace(/\./g, '');
  var n = parseFloat(s);
  return isFinite(n) ? n : '';
}

function norm_(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }

/* MIX TEST: ngày nhập đi theo từng ô thu COF/NON khi sắp xếp. */
function sapXepTienThuMixTest_(sheet, firstEditedRow, lastEditedRow, editedAt, firstEditedColumn, lastEditedColumn) {
  const firstRow = 9;
  const range = sheet.getRange(9, 1, mixChuanLastRow_(sheet) - 8, 5);
  const values = range.getValues();
  const formulas = range.getFormulasR1C1();
  const notes = range.getNotes();
  const has = value => value !== '' && value !== null;
  const types = new Map([['Thu kỳ', 0], ['Ngoại lệ', 1], ['Thu 1.0', 2], ['Thu quá hạn', 4]]);
  const groups = Array.from({length: 6}, () => []);
  const empty = [];
  const entryDate = Utilities.formatDate(editedAt, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
  const template = formulas.find(row => row[4]);
  if (!template) throw new Error('Thiếu công thức mẫu POS quy đổi.');

  values.forEach((row, i) => {
    const rowNumber = firstRow + i;
    const name = String(row[0]).trim();
    const kind = String(row[1]).trim();
    const entry = {index: i, values: row.slice(), formulas: formulas[i].slice(), notes: notes[i].slice()};
    if (rowNumber >= firstEditedRow && rowNumber <= lastEditedRow) {
      for (let column = Math.max(3, firstEditedColumn); column <= Math.min(4, lastEditedColumn); column++) {
        const index = column - 1;
        const amount = row[index];
        const isNumber = typeof amount === 'number' && Number.isFinite(amount);
        if (!isNumber && amount !== '' && amount !== null) continue;
        const note = entry.notes[index].replace(/(?:^|\n)Ngày nhập: \d{2}\/\d{2}\/\d{4}(?=\n|$)/g, '').trim();
        entry.notes[index] = isNumber
          ? [note, 'Ngày nhập: ' + entryDate].filter(Boolean).join('\n')
          : note;
      }
    }
    const hasInput = row.slice(0, 4).some((value, col) => col !== 1 && has(value)) || formulas[i].slice(0, 4).some(Boolean);
    if (!hasInput && (!kind || kind === 'Thu kỳ') && (formulas[i][4] || !has(row[4])) && !entry.notes.some(Boolean)) {
      empty.push(entry);
      return;
    }
    const rank = types.has(kind) ? types.get(kind) : kind.startsWith('Thanh lý ') ? 5 : 3;
    groups[name && (has(row[2]) || has(row[3])) ? rank : 3].push(entry);
  });

  const gap = Math.min(3, empty.length);
  empty.forEach((entry, i) => { entry.values[1] = i < gap ? '' : 'Thu kỳ'; });
  const ordered = [...groups[0], ...groups[1], ...groups[2], ...empty.slice(0, gap), ...groups[3], ...empty.slice(gap), ...groups[4], ...groups[5]];
  const desired = ordered.map(entry => {
    const cells = entry.values.map((value, i) => entry.formulas[i] || (typeof value === 'string' && value.startsWith('=') ? "'" + value : value));
    if (!entry.formulas[4] && !has(entry.values[4]) && entry.values[1] !== 'Ngoại lệ') cells[4] = template[4];
    return cells;
  });
  if (desired.some((row, i) => row.some((value, j) => value !== (formulas[i][j] || values[i][j])))) {
    range.setValues(desired.map((row, i) => row.map((value, j) => {
      const isFormula = ordered[i].formulas[j] || (j === 4 && value === template[4]);
      return isFormula ? '' : value;
    })));
    desired.forEach((row, i) => row.forEach((value, j) => {
      if (ordered[i].formulas[j] || (j === 4 && value === template[4])) range.getCell(i + 1, j + 1).setFormulaR1C1(value);
    }));
  }
  const nextNotes = ordered.map(entry => entry.notes);
  if (nextNotes.some((row, i) => row.some((note, j) => note !== notes[i][j]))) range.setNotes(nextNotes);
  return ordered.map(entry => entry.index);
}

function sapXepTienThuMixTestNgay() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets().find(isMixChuan_);
  if (!sheet) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sortMixTestWithIds_(sheet, 0, -1, 3, 4);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/* Hant Web App: MIX TEST layout. Keep the previous sheet handlers for manual edits. */
const MIX_TEST_SYNC_NTU = {hd:6,n:7,pos:8,mind:9,tien:10,he:13};
const MIX_TEST_SYNC_SETTINGS = {tNON:'C4',tCOF:'D4',tNTU:'F4',ntuOK:'G4',dep:'H4'};
function mixTestSyncSheet_() {
  const sh = SpreadsheetApp.getActive().getSheets().find(isMixChuan_);
  if (!sh || sh.getRange('A8').getDisplayValue() !== 'Khách hàng' ||
      sh.getRange('F27').getDisplayValue() !== 'Số hợp đồng') throw new Error('Bố cục MIX CHUẨN đã đổi; dừng đồng bộ.');
  return sh;
}
function mixTestKey_(sh, suffix) { return 'HANT_MIX_TEST_' + sh.getParent().getId() + '_' + sh.getSheetId() + '_' + suffix; }
function mixTestGeneration_(sh) { return PropertiesService.getScriptProperties().getProperty(mixTestKey_(sh,'PERIOD')) || 'mix-test-1803271126'; }
function mixTestSaveIds_(sh, ids) { PropertiesService.getScriptProperties().setProperty(mixTestKey_(sh,'IDS'), JSON.stringify(ids)); }
function mixTestHasCustomer_(row, formula) { return !!norm_(row[0]) || row[2] !== '' || row[3] !== '' || (!formula && row[4] !== ''); }
function mixTestIds_(sh, rows, formulas) {
  const raw = PropertiesService.getScriptProperties().getProperty(mixTestKey_(sh,'IDS'));
  let previous;
  try { previous = JSON.parse(raw || '[]'); } catch (e) { previous = []; }
  if (!Array.isArray(previous)) previous = [];
  const ids = rows.map((row,i) => mixTestHasCustomer_(row,formulas[i][0]) ? (previous[i] || Utilities.getUuid()) : '');
  if (JSON.stringify(ids) !== raw) mixTestSaveIds_(sh,ids);
  return ids;
}
function sortMixTestWithIds_(sh, firstRow,lastRow,firstColumn,lastColumn) {
  const ids = mixTestIds_(sh,sh.getRange('A9:E'+mixChuanLastRow_(sh)).getValues(),sh.getRange('E9:E'+mixChuanLastRow_(sh)).getFormulas());
  const ordered = sapXepTienThuMixTest_(sh,firstRow,lastRow,new Date(),firstColumn,lastColumn);
  const nextIds = ordered.map(i=>ids[i]);
  if (JSON.stringify(ids)!==JSON.stringify(nextIds)) mixTestSaveIds_(sh,nextIds);
  return new Map(ordered.map((index,i)=>[index+9,i+9]));
}
function readMixTestSync_(sh) {
  const data = {generation:mixTestGeneration_(sh),month:sh.getRange('A4').getDisplayValue(),s:{},cust:[],ntu:[]};
  Object.keys(MIX_TEST_SYNC_SETTINGS).forEach(k=>{data.s[k]=num_(sh.getRange(MIX_TEST_SYNC_SETTINGS[k]).getValue());});
  const rows=sh.getRange('A9:E'+mixChuanLastRow_(sh)).getValues(), formulas=sh.getRange('E9:E'+mixChuanLastRow_(sh)).getFormulas();
  const ids=mixTestIds_(sh,rows,formulas);
  rows.forEach((row,i)=>{
    if (!ids[i]) return;
    const kind=norm_(row[1])||'Thu kỳ';
    const onlyPos=!formulas[i][0] && row[4]!=='' && row[2]==='' && row[3]==='';
    data.cust.push({row:i+9,sid:ids[i],n:String(row[0]),k:kind,cof:num_(row[2]),non:num_(row[3]),pe:kind===NL||onlyPos?num_(row[4]):'',x:onlyPos?1:''});
  });
  sh.getRange('F28:N'+mixChuanLastRow_(sh)).getValues().forEach((row,i)=>{
    if (!norm_(row[0])&&!norm_(row[1])) return;
    data.ntu.push({row:i+28,hd:norm_(row[0]),n:String(row[1]),pos:num_(row[2]),mind:num_(row[3]),tien:num_(row[4]),he:row[7]===''?0.05:num_(row[7]),posThu:num_(row[8])});
  });
  return data;
}
function setMixTestMoney_(cell,value) {
  if (value===''||value==null) cell.clearContent(); else cell.setValue(Number(value));
  const oldNote=cell.getNote().replace(/(?:^|\n)Ngày nhập: \d{2}\/\d{2}\/\d{4}(?=\n|$)/g,'').trim();
  const date=value===''||value==null?'':'Ngày nhập: '+Utilities.formatDate(new Date(),'Asia/Ho_Chi_Minh','dd/MM/yyyy');
  cell.setNote([oldNote,date].filter(Boolean).join('\n'));
}
function writeMixTestSync_(sh,patches) {
  if (!Array.isArray(patches)) throw new Error('Dữ liệu đồng bộ không hợp lệ.');
  const state=readMixTestSync_(sh), result={map:{},skipped:0}, added={};
  const template=sh.getRange('E9:E'+mixChuanLastRow_(sh)).getFormulasR1C1().find(row=>row[0]);
  if (!template) throw new Error('Thiếu công thức POS quy đổi.');
  const tmpMap=mixTestTmp_(sh);
  let touched=false;
  for (const patch of patches) {
    const f=patch.f||{};
    if (patch.t==='s') {
      const address=Object.prototype.hasOwnProperty.call(MIX_TEST_SYNC_SETTINGS,patch.k)?MIX_TEST_SYNC_SETTINGS[patch.k]:'';
      if (!address || (patch.v!=='' && patch.v!=null && !Number.isFinite(Number(patch.v)))) { result.skipped++; continue; }
      const cell=sh.getRange(address);
      if (patch.v===''||patch.v==null) cell.clearContent(); else cell.setValue(Number(patch.v));
      continue;
    }
    if (!['a','u','d'].includes(patch.t)) {result.skipped++;continue;}
    if (patch.l==='ntu') {
      const hd=norm_(patch.hd||f.hd);
      if (!hd || ['pos','mind','tien','he'].some(k=>f[k]!==undefined&&f[k]!==''&&f[k]!=null&&!Number.isFinite(Number(f[k])))) {result.skipped++;continue;}
      let entry=state.ntu.find(x=>x.hd===hd), isNew=false;
      if (!entry && patch.t==='a') {
        const used=new Set(state.ntu.map(x=>x.row));
        for (let row=28;row<=mixChuanLastRow_(sh);row++) if (!used.has(row)) {entry={row,hd};isNew=true;break;}
      }
      if (!entry) {result.skipped++;continue;}
      if (patch.t==='d') {
        sh.getRange(entry.row,6,1,8).clearContent();
        state.ntu.splice(state.ntu.indexOf(entry),1);
      } else {
        if (isNew) {sh.getRange(entry.row,6).setNumberFormat('@').setValue(hd);state.ntu.push(entry);}
        Object.keys(MIX_TEST_SYNC_NTU).forEach(k=>{
          if (k==='hd'||!Object.prototype.hasOwnProperty.call(f,k)||(!isNew&&['n','pos'].includes(k))) return;
          const cell=sh.getRange(entry.row,MIX_TEST_SYNC_NTU[k]);
          if (f[k]===''||f[k]==null) cell.clearContent(); else cell.setValue(k==='n'?String(f[k]):Number(f[k]));
        });
        if (patch.t==='a') result.map[patch.tmp]=entry.row;
      }
      continue;
    }
    if (patch.l!=='cust' || ['cof','non','pe'].some(k=>f[k]!==undefined&&f[k]!==''&&f[k]!=null&&!Number.isFinite(Number(f[k])))) {result.skipped++;continue;}
    let entry=patch.sid?state.cust.find(x=>x.sid===patch.sid):null;
    if (!entry && !patch.sid && patch.exp!==undefined) entry=state.cust.find(x=>x.row===patch.row&&norm_(x.n)===norm_(patch.exp));
    let isNewRow=false;
    if (patch.t==='a') {
      /* Mã tmp đã xử lý trước đó (gửi lại do mất phản hồi/báo lỗi): dùng lại đúng dòng cũ, không thêm dòng mới. */
      entry=patch.tmp&&tmpMap[patch.tmp]?state.cust.find(x=>x.sid===tmpMap[patch.tmp]):null;
      if (!entry) {
        const used=new Set(state.cust.map(x=>x.row));
        for (let row=9;row<=mixChuanLastRow_(sh);row++) if (!used.has(row)) {entry={row,n:'',k:'Thu kỳ'};isNewRow=true;break;}
      }
      if (!norm_(f.n)) {result.skipped++;continue;}
    }
    if (!entry || (patch.t!=='a'&&patch.exp!==undefined&&norm_(entry.n)!==norm_(patch.exp))) {result.skipped++;continue;}
    const row=entry.row;
    if (patch.t==='a') {if (isNewRow) {state.cust.push(entry);sh.getRange(row,2).setValue('Thu kỳ');}added[patch.tmp]=row;}
    if (patch.t==='d') {
      setMixTestMoney_(sh.getRange(row,3),'');setMixTestMoney_(sh.getRange(row,4),'');
      if (patch.full) {sh.getRange(row,1).clearContent();sh.getRange(row,2).setValue('Thu kỳ');state.cust.splice(state.cust.indexOf(entry),1); const ids=mixTestIds_(sh,sh.getRange('A9:E'+mixChuanLastRow_(sh)).getValues(),sh.getRange('E9:E'+mixChuanLastRow_(sh)).getFormulas());ids[row-9]='';mixTestSaveIds_(sh,ids);}
      sh.getRange(row,5).setFormulaR1C1(template[0]);
    } else {
      if (f.n!==undefined) {entry.n=String(f.n);sh.getRange(row,1).setValue(entry.n);}
      if (f.k!==undefined) {entry.k=String(f.k);sh.getRange(row,2).setValue(entry.k);}
      if (f.cof!==undefined) setMixTestMoney_(sh.getRange(row,3),f.cof);
      if (f.non!==undefined) setMixTestMoney_(sh.getRange(row,4),f.non);
      const pos=sh.getRange(row,5);
      if (entry.k===NL || f.x===1 || f.x==='1' || f.x===true) {
        if (f.pe!==undefined&&f.pe!==''&&f.pe!=null) pos.setValue(Number(f.pe));
        else if (f.pe==='') pos.setFormulaR1C1(template[0]);
      } else if (f.x!==undefined||f.k!==undefined||patch.t==='a') {
        if (!pos.getFormulaR1C1()) pos.setFormulaR1C1(template[0]);
      }
    }
    if (patch.t==='a'&&patch.tmp&&isNewRow) {
      /* Ghi nhớ ngay mã tmp -> mã hồ sơ, trước bước sắp xếp, để nếu có lỗi về sau thì lần gửi lại không tạo dòng thứ hai. */
      const nowIds=mixTestIds_(sh,sh.getRange('A9:E'+mixChuanLastRow_(sh)).getValues(),sh.getRange('E9:E'+mixChuanLastRow_(sh)).getFormulas());
      tmpMap[patch.tmp]=nowIds[row-9];mixTestTmpSave_(sh,tmpMap);
    }
    touched=true;
  }
  if (touched) {
    const positions=sortMixTestWithIds_(sh,0,-1,3,4);
    Object.keys(added).forEach(k=>{result.map[k]=positions.get(added[k])||added[k];});
  }
  if (patches.some(p=>p&&p.l==='ntu')) sortNtu_(sh);
  return result;
}
function resetMixTestSync_(sh) {
  const customers=sh.getRange('A9:E'+mixChuanLastRow_(sh));
  const formulas=customers.getFormulasR1C1();
  const template=formulas.find(row=>row[4]);
  const ntu=sh.getRange('F28:M'+mixChuanLastRow_(sh));
  const monthInputs=sh.getRangeList(['C4','D4','F4','G4']);
  if (!template || formulas.some(row=>row.slice(0,4).some(Boolean)||row[4]&&row[4]!==template[4]) ||
      ntu.getFormulas().some(row=>row.some(Boolean)) || monthInputs.getRanges().some(cell=>cell.getFormula())) throw new Error('Vị trí nhập liệu có công thức lạ; dừng reset.');
  const info=sh.getRange('A9:B'+mixChuanLastRow_(sh));
  const notes=info.getNotes();
  const preserved=info.getValues().map((row,index)=>{
    const kind=norm_(row[1])||'Thu kỳ';
    if (norm_(row[0]) && (kind==='Thu kỳ'||kind==='Thu 1.0'||kind===NL)) return [row[0],kind];
    notes[index]=['',''];
    return ['',''];
  });
  PropertiesService.getScriptProperties().setProperty(mixTestKey_(sh,'PERIOD'),Utilities.getUuid());
  sh.getRange('C9:D'+mixChuanLastRow_(sh)).clearContent().clearNote();
  sh.getRange('E9:E'+mixChuanLastRow_(sh)).setFormulasR1C1(formulas.map(()=>[template[4]])).clearNote();
  ntu.clearContent().clearNote();
  info.setValues(preserved).setNotes(notes);
  monthInputs.clearContent();
  SpreadsheetApp.flush();
}

function mixChuanLastRow_(sheet) {
  if (!isMixChuan_(sheet)) return 42;
  const book = sheet.getParent();
  const footer = book.getRangeByName("'" + sheet.getName() + "'!MIX_CHUAN_TONG_NTU") || book.getRangeByName('MIX_CHUAN_TONG_NTU');
  if (!footer || footer.getSheet().getSheetId() !== sheet.getSheetId()) throw new Error('Thiếu mốc dòng tổng MIX CHUẨN.');
  return footer.getRow() - 1;
}

function themDongMixChuan() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (!isMixChuan_(sheet)) throw new Error('Hãy mở tab MIX CHUẨN trước khi thêm dòng.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const last = mixChuanLastRow_(sheet);
    const inputs = sheet.getRange(9, 1, last - 8, 5);
    const ids = mixTestIds_(sheet, inputs.getValues(), sheet.getRange(9, 5, last - 8, 1).getFormulas());
    sheet.insertRowsBefore(last, 1);
    ids.splice(last - 9, 0, '');
    mixTestSaveIds_(sheet, ids);
    const model = sheet.getRange(28, 1, 1, 16);
    const added = sheet.getRange(last, 1, 1, 16);
    model.copyTo(added, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    model.copyTo(added, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
    sheet.setRowHeight(last, sheet.getRowHeight(28));
    const pos = sheet.getRange('E9:E'+(last+1)).getFormulasR1C1().find(row => row[0]);
    sheet.getRange(last, 5).setFormulaR1C1(pos[0]);
    sheet.getRange(last, 13).setValue(0.05);
    sheet.getRange(last,14,1,3).setFormulasR1C1(sheet.getRange('N28:P28').getFormulasR1C1());
    SpreadsheetApp.flush();
    sheet.setActiveRange(sheet.getRange(last, 1));
  } finally {
    lock.releaseLock();
  }
}

/* NTU xếp POS tăng dần từ trên xuống (hồ sơ trống xuống cuối). Dời cả giá trị F..M, ghi chú và màu nền ô Tiền thực thu (J) theo từng hồ sơ; công thức N, O, P đứng yên. */
function sortNtu_(sh) {
  const first = 28, n = mixChuanLastRow_(sh) - first + 1;
  if (n < 2) return false;
  const rng = sh.getRange(first, 6, n, 11), fm = rng.getFormulasR1C1(), vals = rng.getValues();
  if (fm.some(r => r.slice(0, 8).some(Boolean))) return false; /* có công thức trong ô nhập tay: không đụng */
  const sorted = vals.map((r, i) => ({i, used: !!(norm_(r[0]) || norm_(r[1])), pos: num_(r[2])})).sort((a, b) => {
    if (a.used !== b.used) return a.used ? -1 : 1;
    if (a.used) { const ap = a.pos === '', bp = b.pos === ''; if (ap !== bp) return ap ? 1 : -1; if (!ap && a.pos !== b.pos) return a.pos - b.pos; }
    return a.i - b.i;
  });
  if (sorted.every((x, r) => x.i === r)) return false;
  const body = sh.getRange(first, 6, n, 8), pay = sh.getRange(first, 10, n, 1), notes = body.getNotes(), colors = pay.getBackgroundObjects();
  sh.getRange(first, 6, n, 1).setNumberFormat('@'); /* số hợp đồng giữ dạng chữ */
  body.setValues(sorted.map(x => vals[x.i].slice(0, 8)));
  body.setNotes(sorted.map(x => notes[x.i]));
  pay.setBackgroundObjects(sorted.map(x => colors[x.i]));
  return true;
}
function sortNtuNow() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets().find(isMixChuan_);
  if (!sh) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { sortNtu_(sh); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
}
/* Nhớ các mã tmp đã thêm (tối đa 100 mã gần nhất) để lệnh thêm khách gửi lại không tạo dòng trùng. */
function mixTestTmp_(sh) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(mixTestKey_(sh,'TMP')) || '{}') || {}; } catch (e) { return {}; }
}
function mixTestTmpSave_(sh, map) {
  const keys = Object.keys(map);
  keys.slice(0, Math.max(0, keys.length - 100)).forEach(k => delete map[k]);
  PropertiesService.getScriptProperties().setProperty(mixTestKey_(sh,'TMP'), JSON.stringify(map));
}

/* Chạy tay trong Apps Script (chỉ đọc, không ghi) để kiểm tra bố cục trước khi triển khai. Xem kết quả ở Nhật ký thực thi. */
function kiemTraBoCuc() {
  const sh = mixTestSyncSheet_(), last = mixChuanLastRow_(sh);
  const r = sh.getRange('A9:E' + last), notes = r.getNotes().flat().filter(Boolean).length;
  const f = r.getFormulasR1C1(), mau = new Set(f.map(x => x[4]).filter(Boolean));
  console.log('Tab: ' + sh.getName() + ' | ID ' + sh.getSheetId() + ' | khách hàng A9:E' + last + ' (' + (last - 8) + ' dòng)');
  console.log('Ô có ghi chú: ' + notes + ' | công thức lạ ở A:D: ' + f.filter(x => x.slice(0, 4).some(Boolean)).length + ' | số mẫu công thức cột E: ' + mau.size);
}
