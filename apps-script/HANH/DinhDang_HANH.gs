/* DÀNH RIÊNG CHO HANH 2026: định dạng, bản sao, và bước riêng khi sửa tay. Không dán file này vào dự án của Nguyệt.
 * Phần dưới là code cũ giữ NGUYÊN VĂN từ Code.gs trước đây; chỉ thêm moRongOnEditHanh_ (nhận từ onEdit trong Code.gs). */
function moRongOnEditHanh_(e) {
  const edited = e.range;
  const sheet = edited.getSheet();
  if (sheet.getSheetId() === 1781263854) { donDataKhachTong_(edited); return true; }
  if (sheet.getSheetId() === 1803271126) {
    try {
      khoiPhucDinhDangMixTest_(edited);
    } catch (error) {
      console.error('MIX TEST: không thể chuẩn hóa định dạng vùng vừa sửa.', error);
    }
  }
  return false;
}

function khoiPhucDinhDangMixTest_(edited) {
  const target = edited.getSheet();
  if (target.getSheetId() === 1803271126 && TAM_DUNG_KHOA_DINH_DANG_HANH) return;
  const template = target.getParent().getSheetByName(target.getSheetId() === 1803271126 ? 'MIX TEST · ĐỊNH DẠNG' : 'MIX CHUẨN · ĐỊNH DẠNG');
  if (!template) return;
  if (target.getSheetId() === 1803271126) {
    phucHoiVungMixChuan_(edited, template);
    phucHoiQuyTacMauMixChuan_(target, template);
    return;
  }
  const firstRow = edited.getRow();
  const firstColumn = edited.getColumn();
  const rowCount = Math.min(edited.getLastRow(), template.getMaxRows()) - firstRow + 1;
  const columnCount = Math.min(edited.getLastColumn(), template.getMaxColumns()) - firstColumn + 1;
  if (rowCount <= 0 || columnCount <= 0) return;
  const from = template.getRange(firstRow, firstColumn, rowCount, columnCount);
  const to = target.getRange(firstRow, firstColumn, rowCount, columnCount);
  from.copyTo(to, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  from.copyTo(to, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  phucHoiQuyTacMauMixChuan_(target, template);
}

const MIX_LAYOUT_BOOKS = ['1QIbqO8jL5FLL2Zx5MuTWvKZlCCMR6vfktvoG5sPF7aM','1O2Kt73FH-CQgiVLU_IBo0OqzkpN8Hh-nD0lpmsx1Lbo','1uJPD1TjELBopZcddd8sxNJ1hyaaTFJ3MsWW3R3nzS0U'];
function taoBanSaoMixChuanMoi() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const stage=book.getSheets().find(s=>s.getSheetId()===1803271129);
  const format=book.getSheets().find(s=>s.getSheetId()===1803271127);
  if (!stage || !format || ['A9:D42','F28:M42','C4:D4','F4:H4'].some(a=>stage.getRange(a).getValues().flat().some(v=>v!==''))) throw new Error('Mẫu chưa trống.');
  for(const id of MIX_LAYOUT_BOOKS){
    try {
      const dest=SpreadsheetApp.openById(id);
      const props=PropertiesService.getScriptProperties();
      const key='MIX_REFRESH_CLONE_'+id;
      let clone=dest.getSheets().find(s=>String(s.getSheetId())===props.getProperty(key));
      if(!clone){
        const name=dest.getSheetByName('MIX CHUẨN')?'MIX CHUẨN · BẢN SAO':'MIX CHUẨN';
        if(dest.getSheetByName(name))throw new Error('Tên tab bản sao đã được dùng.');
        clone=stage.copyTo(dest).setName(name).showSheet();
        props.setProperty(key,String(clone.getSheetId()));
      }
      if(!dest.getSheetByName('MIX CHUẨN · ĐỊNH DẠNG BẢN SAO'))format.copyTo(dest).setName('MIX CHUẨN · ĐỊNH DẠNG BẢN SAO').hideSheet();
      console.log(dest.getName()+': '+clone.getSheetId());
    } catch(e) { console.error(id+': '+String(e.message||e)); }
  }
}
function batKhoaDinhDangMixChuan() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const projects=ScriptApp.getProjectTriggers();
  const add=(handler,id,event)=>{
    if(projects.some(t=>t.getHandlerFunction()===handler&&t.getTriggerSourceId()===id))return;
    const builder=ScriptApp.newTrigger(handler).forSpreadsheet(id);
    if(event==='edit')builder.onEdit().create(); else builder.onChange().create();
  };
  add('giuDinhDangMixChuan',book.getId(),'change');
  const template=book.getSheets().find(s=>s.getSheetId()===1803271127);
  const sizes=(count,get)=>{
    const runs=[];
    for(let i=1;i<=count;i++){const size=get(i),last=runs[runs.length-1];if(last&&last[2]===size)last[1]++;else runs.push([i,1,size]);}
    return runs;
  };
  const props=PropertiesService.getScriptProperties();
  props.setProperty('MIX_CHUAN_FORMAT_SIZES',JSON.stringify([sizes(130,i=>template.getRowHeight(i)),sizes(31,i=>template.getColumnWidth(i))]));
  for(const id of MIX_LAYOUT_BOOKS)if(props.getProperty('MIX_REFRESH_CLONE_'+id)){
    add('nhapLieuBanSaoMixChuan',id,'edit');
    add('giuDinhDangMixChuan',id,'change');
  }
  console.log('Đã bật trigger khôi phục định dạng và trigger nhập liệu cho các bản sao đã tạo.');
}
function nguonDinhDangMixChuan_(sheet){
  const book=sheet.getParent();
  if(sheet.getSheetId()===1803271126)return book.getSheets().find(s=>s.getSheetId()===1803271127);
  const id=PropertiesService.getScriptProperties().getProperty('MIX_REFRESH_CLONE_'+book.getId());
  return String(sheet.getSheetId())===id?book.getSheetByName('MIX CHUẨN · ĐỊNH DẠNG BẢN SAO'):null;
}
function nhapLieuBanSaoMixChuan(e){
  if(!e||!e.range)return;
  const r=e.range, sh=r.getSheet(), template=nguonDinhDangMixChuan_(sh);
  if(!template||sh.getSheetId()===1803271126)return;
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try {
    const rows=Math.min(r.getLastRow(),130)-r.getRow()+1,cols=Math.min(r.getLastColumn(),31)-r.getColumn()+1;
    if (rows > 0 && cols > 0) {
      const target = sh.getRange(r.getRow(), r.getColumn(), rows, cols);
      const source = template.getRange(r.getRow(), r.getColumn(), rows, cols);
      phucHoiDinhDangBanSao_(source, target);
      phucHoiQuyTacMauMixChuan_(sh, template);
    }
    if(r.getLastRow()>=9&&r.getRow()<=42&&r.getColumn()<=5)sapXepTienThuMixTest_(sh,Math.max(9,r.getRow()),Math.min(42,r.getLastRow()),new Date(),r.getColumn(),r.getLastColumn());
  } finally {lock.releaseLock();}
}
function giuDinhDangMixChuan(e){
  if(!e||!e.source||!['FORMAT','OTHER'].includes(e.changeType))return;
  const sh=e.source.getActiveSheet();
  if(!sh)return;
  if (sh.getSheetId() === 1803271126 && TAM_DUNG_KHOA_DINH_DANG_HANH) return;
  const template=nguonDinhDangMixChuan_(sh);
  if(!template)return;
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try {
    const target=sh.getRange('A1:AE130'), source=template.getRange('A1:AE130');
    if (sh.getSheetId() === 1803271126) {
      phucHoiVungMixChuan_(sh.getRange(1, 1, 130 + mixChuanLastRow_(sh) - 42, 31), template);
    } else {
      phucHoiDinhDangBanSao_(source, target);
    }
    phucHoiQuyTacMauMixChuan_(sh,template);
    const size=JSON.parse(PropertiesService.getScriptProperties().getProperty('MIX_CHUAN_FORMAT_SIZES')||'[[],[]]');
    const extra = sh.getSheetId() === 1803271126 ? mixChuanLastRow_(sh) - 42 : 0;
    size[0].forEach(([row, count, height]) => {
      const before = Math.max(0, Math.min(count, 42 - row));
      if (before) sh.setRowHeightsForced(row, before, height);
      if (count > before) sh.setRowHeightsForced(row + before + extra, count - before, height);
    });
    size[1].forEach(run=>sh.setColumnWidths(...run));
  } finally {lock.releaseLock();}
}
function phucHoiQuyTacMauMixChuan_(sh,template) {
  const rules=template.getConditionalFormatRules().map(rule=>rule.copy().setRanges(rule.getRanges().map(r => {
    const extra = sh.getSheetId() === 1803271126 ? mixChuanLastRow_(sh) - 42 : 0;
    const first = r.getRow() + (r.getRow() >= 42 ? extra : 0);
    const last = r.getLastRow() + (r.getLastRow() >= 42 ? extra : 0);
    return sh.getRange(first, r.getColumn(), last - first + 1, r.getNumColumns());
  })).build());
  sh.setConditionalFormatRules(rules);
}

function phucHoiVungMixChuan_(edited, template) {
  const sheet = edited.getSheet();
  const last = mixChuanLastRow_(sheet);
  const firstColumn = edited.getColumn();
  const width = Math.min(edited.getLastColumn(), template.getMaxColumns()) - firstColumn + 1;
  if (width <= 0) return;
  const first = edited.getRow();
  const end = Math.min(edited.getLastRow(), template.getMaxRows() + last - 42);
  // Giữ màu nền người dùng chọn cho Tiền thực thu NTU.
  const colorStart = Math.max(28, first);
  const colorEnd = Math.min(last, end);
  const paymentCells = firstColumn <= 10 && firstColumn + width > 10 && colorEnd >= colorStart
    ? sheet.getRange(colorStart, 10, colorEnd - colorStart + 1, 1) : null;
  const paymentColors = paymentCells ? paymentCells.getBackgroundObjects() : null;
  const paste = (fromRow, toRow, count) => {
    if (count <= 0) return;
    const source = template.getRange(fromRow, firstColumn, count, width);
    const target = sheet.getRange(toRow, firstColumn, count, width);
    source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  };
  paste(first, first, Math.min(41, end) - first + 1);
  for (let row = Math.max(42, first); row < last && row <= end; row++) paste(28, row, 1);
  const shifted = Math.max(first, last);
  paste(shifted - last + 42, shifted, end - shifted + 1);
  if (paymentCells) paymentCells.setBackgroundObjects(paymentColors);
  const top = Math.max(28, first), bottom = Math.min(last, end);
  if (bottom < top) return;
  for (const col of [8, 9, 10, 13, 14, 16]) {
    if (col >= firstColumn && col < firstColumn + width) {
      sheet.getRange(top, col, bottom - top + 1, 1).setNumberFormat(col === 13 ? '0.000%' : '#,##0" đ"');
    }
  }
}
// Bật trong lúc chủ bảng chỉnh giao diện MIX CHUẨN.
const TAM_DUNG_KHOA_DINH_DANG_HANH = true;

function phucHoiDinhDangBanSao_(source, target) {
  const firstRow = Math.max(28, target.getRow());
  const lastRow = Math.min(42, target.getLastRow());
  const touchesPayment = target.getColumn() <= 10 && target.getLastColumn() >= 10 && firstRow <= lastRow;
  const payment = touchesPayment ? target.getSheet().getRange(firstRow, 10, lastRow - firstRow + 1, 1) : null;
  const colors = payment ? payment.getBackgroundObjects() : null;
  try {
    source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  } finally {
    if (payment) payment.setBackgroundObjects(colors);
  }
}
