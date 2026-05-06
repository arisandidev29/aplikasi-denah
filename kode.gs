/**
 * AP MAPPING BACKEND — FIXED VERSION
 * Fixes: URL Drive, date serialization, validasi field, error handling lebih baik
 */


const SPREADSHEET_ID = '';
const DRIVE_FOLDER_ID = ';
const SHEET_AP        = 'AccessPoints';
const SHEET_FLOORS    = 'Floors';

// ─── Setup ──────────────────────────────────────────────────────────────────
function setupDatabase() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!ss.getSheetByName(SHEET_AP)) {
    ss.insertSheet(SHEET_AP).appendRow([
  'id','ssid','brand_model','serial_number','floor_id','location_name',
  'pos_x','pos_y','status','ip_address','mac_address','image_url','notes','updated_at'
]);
  }
  if (!ss.getSheetByName(SHEET_FLOORS)) {
    ss.insertSheet(SHEET_FLOORS).appendRow(['id','name','image_url','created_at']);
  }
  return "Database siap!";
}

function getSheet(name) {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(name);
}

// ─── Drive Upload ────────────────────────────────────────────────────────────
// FIX: Gunakan URL format /uc?export=view yang lebih stabil dibanding lh3.googleusercontent.com
function uploadToDrive(base64Data, fileName) {
  if (!DRIVE_FOLDER_ID) throw new Error('DRIVE_FOLDER_ID belum diisi di script!');
  
  var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  var contentType = base64Data.substring(5, base64Data.indexOf(';'));
  var rawBase64 = base64Data.split(',')[1];
  
  if (!rawBase64) throw new Error('Format base64 tidak valid');
  
  var bytes = Utilities.base64Decode(rawBase64);
  var blob = Utilities.newBlob(bytes, contentType, fileName);
  
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  
  // FIX: Format URL yang lebih reliable untuk preview gambar
 return 'https://lh3.googleusercontent.com/d/' + file.getId() + '=s1600';
}

// ─── GET Handler ─────────────────────────────────────────────────────────────
function doGet(e) {
  const params = e.parameter || {};
  const action = params.action;
  const callback = params.callback;

  // // Kalau tidak ada action = tampilkan halaman HTML
  // if (!action) {
  //   return HtmlService.createHtmlOutputFromFile('index')
  //     .setTitle('AP Mapping')
  //     .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  // }

  var result;
  if (!action || action === 'get_data') {
    result = getData(); // pakai fungsi getData() yang sudah ada
  } else {
    result = { error: 'Aksi tidak dikenal: ' + action };
  }

  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + JSON.stringify(result) + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return responseJSON(result);
}

// ─── POST Handler ────────────────────────────────────────────────────────────
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return responseJSON({ success: false, error: 'Tidak ada data' });
    }

    var data;
    try {
      data = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      return responseJSON({ success: false, error: 'JSON tidak valid' });
    }

    var action = data.action;

    if (action === 'add_floor')       return responseJSON(addFloor(data));
    if (action === 'save_ap')         return responseJSON(saveAP(data.apData));
    if (action === 'delete_ap')       return responseJSON(deleteAP(data.id));
    if (action === 'upload_ap_image') return responseJSON(uploadAPImage(data));

    return responseJSON({ success: false, error: 'Aksi tidak dikenal: ' + action });

  } catch (err) {
    return responseJSON({ success: false, error: err.toString() });
  }
}

// ─── Add Floor ───────────────────────────────────────────────────────────────
function addFloor(data) {
  if (!data.name || !data.name.trim()) {
    return { success: false, error: 'Nama denah wajib diisi' };
  }
  if (!data.image) {
    return { success: false, error: 'Data gambar tidak ada' };
  }
  
  var imageUrl = uploadToDrive(data.image, data.fileName || 'denah.jpg');
  var sheet = getSheet(SHEET_FLOORS);
  var id = 'IMG' + Date.now();
  sheet.appendRow([id, data.name.trim(), imageUrl, new Date().toISOString()]);
  
  return { success: true, id: id, imageUrl: imageUrl };
}

// ─── Save AP ─────────────────────────────────────────────────────────────────
function saveAP(apData) {
  if (!apData) return { success: false, error: 'Data AP kosong' };
  if (!apData.id) return { success: false, error: 'ID AP wajib ada' };
  // FIX: Validasi field wajib
  if (!apData.ssid || !apData.ssid.trim()) {
    return { success: false, error: 'SSID wajib diisi' };
  }
  
  try {
    var sheet = getSheet(SHEET_AP);
    var values = sheet.getDataRange().getValues();
    var headers = values[0];
    var idIdx = headers.indexOf('id');
    
    // Update jika sudah ada
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][idIdx]) === String(apData.id)) {
        headers.forEach(function(h, colIdx) {
          if (h === 'updated_at') {
            sheet.getRange(i + 1, colIdx + 1).setValue(new Date().toISOString());
          } else if (apData[h] !== undefined) {
            sheet.getRange(i + 1, colIdx + 1).setValue(apData[h]);
          }
        });
        return { success: true, id: apData.id };
      }
    }
    
    // Tambah baru
    var newRow = headers.map(function(h) {
      if (h === 'updated_at') return new Date().toISOString();
      return apData[h] !== undefined ? apData[h] : '';
    });
    sheet.appendRow(newRow);
    return { success: true, id: apData.id };
    
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

// ─── Delete AP ───────────────────────────────────────────────────────────────
function deleteAP(id) {
  if (!id) return { success: false, error: 'ID tidak boleh kosong' };
  
  try {
    var sheet = getSheet(SHEET_AP);
    var values = sheet.getDataRange().getValues();
    var idIdx = values[0].indexOf('id');
    
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][idIdx]) === String(id)) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, error: 'AP dengan ID ' + id + ' tidak ditemukan' };
    
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

// new

function uploadAPImage(payload) {
  try {
    var imageUrl = uploadToDrive(payload.image, payload.fileName || 'ap-image.jpg');
    return { success: true, imageUrl: imageUrl };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

function getData() {
  var floors = sheetToObjects(getSheet(SHEET_FLOORS));
  var aps = sheetToObjects(getSheet(SHEET_AP));
  return { floors: floors, aps: aps };
}

function handlePost(payload) {
  var action = payload.action;
  if (action === 'add_floor')    return addFloor(payload);
  if (action === 'save_ap')      return saveAP(payload.apData);
  if (action === 'delete_ap')    return deleteAP(payload.id);
  if (action === 'upload_ap_image') return uploadAPImage(payload);
  return { success: false, error: 'Aksi tidak dikenal' };
}

// ─── Helpers ─────────────────────────────────────────────────────────────────
// FIX: Konversi Date object ke string agar tidak error saat JSON.stringify
function sheetToObjects(sheet) {
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  
  var headers = data[0];
  return data.slice(1).map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) {
      var val = row[i];
      // FIX: Convert Date objects ke ISO string
      if (val instanceof Date) {
        obj[h] = val.toISOString();
      } else {
        obj[h] = val;
      }
    });
    return obj;
  });
}


function responseJSON(obj) {
  var output = ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
  return output;
}