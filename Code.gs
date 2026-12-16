const ACCESS_CODE = 'GANTI_DENGAN_KODE_RAHASIA_BARU';
const SPREADSHEET_ID = '1q_NsLzRXaujyRWd8yFkZKZydRxnKAJAE8HvBGast6Kg';
const PHOTO_FOLDER_NAME = 'FOTO AIR LIMBAH';

function getSheet(name) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(['id', 'json']);
  return sh;
}
function readData(name) {
  const sh = getSheet(name), rows = sh.getDataRange().getValues();
  return rows.slice(1).filter(row => row[0] !== '').map(row => JSON.parse(row[1]));
}
function saveItem(name, item) {
  const sh = getSheet(name);
  const ids = sh.getLastRow() > 1 ? sh.getRange(2,1,sh.getLastRow()-1,1).getValues().flat().map(String) : [];
  const index = ids.indexOf(String(item.id)), row = [String(item.id), JSON.stringify(item)];
  if (index >= 0) sh.getRange(index+2,1,1,2).setValues([row]); else sh.appendRow(row);
}
function deleteItem(name, id) {
  const sh = getSheet(name);
  if (name === 'data') purgeRecordPhotos(String(id));
  if (sh.getLastRow() < 2) return;
  const ids = sh.getRange(2,1,sh.getLastRow()-1,1).getValues().flat().map(String);
  const index = ids.indexOf(String(id));
  if (index >= 0) sh.deleteRow(index+2);
}
function output(obj, callback) {
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$]{0,80}$/.test(callback)) {
    return ContentService.createTextOutput(callback+'('+JSON.stringify(obj)+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function getPhotoFolder() {
  const props = PropertiesService.getScriptProperties(), saved = props.getProperty('PHOTO_FOLDER_ID');
  if (saved) { try { return DriveApp.getFolderById(saved); } catch(e) {} }
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME), folder = it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
  props.setProperty('PHOTO_FOLDER_ID', folder.getId());
  return folder;
}
function findRecord(id) {
  const sh = getSheet('data');
  if (sh.getLastRow() < 2) return null;
  const ids = sh.getRange(2,1,sh.getLastRow()-1,1).getValues().flat().map(String), ix = ids.indexOf(String(id));
  return ix < 0 ? null : {sheet:sh,row:ix+2,item:JSON.parse(sh.getRange(ix+2,2).getValue())};
}
function updateRecord(id, item) {
  const found = findRecord(id);
  if (!found) throw new Error('Data utama tidak ditemukan untuk ID '+id);
  found.sheet.getRange(found.row,2).setValue(JSON.stringify(item));
}
function purgeRecordPhotos(id) {
  const found = findRecord(id);
  if (!found || !Array.isArray(found.item.photos)) return;
  found.item.photos.forEach(p => { try { DriveApp.getFileById(p.fileId).setTrashed(true); } catch(e) {} });
}
function clearRecordPhotos(id) {
  const found = findRecord(id);
  if (!found) throw new Error('Data utama tidak ditemukan');
  (found.item.photos || []).forEach(p => { try { DriveApp.getFileById(p.fileId).setTrashed(true); } catch(e) {} });
  found.item.photos = [];
  found.item.nf = 0;
  updateRecord(id, found.item);
}
function saveRecordPhoto(id, photo) {
  if (!photo || !photo.data) throw new Error('Isi foto kosong');
  const found = findRecord(id);
  if (!found) throw new Error('Simpan data utama terlebih dahulu');
  const bytes = Utilities.base64Decode(photo.data);
  const blob = Utilities.newBlob(bytes, photo.mime || 'image/jpeg', photo.name || ('foto-'+Date.now()+'.jpg'));
  const folder = getPhotoFolder(), file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const meta = {fileId:file.getId(), name:file.getName(), mime:blob.getContentType(),
    url:'https://drive.google.com/uc?export=view&id='+file.getId(),
    downloadUrl:'https://drive.google.com/uc?export=download&id='+file.getId()};
  found.item.photos = found.item.photos || [];
  found.item.photos.push(meta);
  found.item.nf = found.item.photos.length;
  updateRecord(id, found.item);
  return meta;
}
function doGet(e) {
  const params = (e && e.parameter) || {}, callback = params.callback || '';
  if (params.token !== ACCESS_CODE) return output({error:'Kode akses salah'}, callback);
  try {
    if (params.photoId) {
      const file = DriveApp.getFileById(String(params.photoId)), blob = file.getBlob();
      return output({data:Utilities.base64Encode(blob.getBytes()), mime:blob.getContentType(), name:file.getName()}, callback);
    }
    return output({data:readData('data'), stok:readData('stok')}, callback);
  } catch(err) { return output({error:err.message}, callback); }
}
function doPost(e) {
  let lock;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.token !== ACCESS_CODE) return output({ok:false,error:'Kode akses salah'});
    lock = LockService.getScriptLock(); lock.waitLock(30000);
    (body.ops || []).forEach(op => {
      if (op.t === 'put') saveItem('data', op.r);
      if (op.t === 'del') deleteItem('data', op.id);
      if (op.t === 'sput') saveItem('stok', op.r);
      if (op.t === 'sdel') deleteItem('stok', op.id);
      if (op.t === 'photoClear') clearRecordPhotos(op.id);
      if (op.t === 'photoPut') saveRecordPhoto(op.id, op.photo);
    });
    return output({ok:true});
  } catch(err) { return output({ok:false,error:err.message}); }
  finally { if (lock && lock.hasLock()) lock.releaseLock(); }
}
