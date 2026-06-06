function doPost(e) {
  var sheetId = '1-35c0Znyfz-YfwIVEMBT2DoLsgD5cQDvAeYpjLCOgiI';
  var ss = SpreadsheetApp.openById(sheetId);
  
  try {
    var data = JSON.parse(e.postData.contents);
    
    if (data.action === 'sync') {
      // Sheet: Siswa
      var shStudents = ss.getSheetByName('Siswa') || ss.insertSheet('Siswa');
      shStudents.getRange(1,1,1,4).setValues([['ID','Nama','Kelas','Wajah Terdaftar']]);
      if (data.students && data.students.length > 0) {
        shStudents.getRange(2,1,data.students.length,4).setValues(
          data.students.map(function(s){return [s.id,s.name,s.class,s.hasFace?'Ya':'Tidak'];})
        );
      }
      
      // Sheet: Absensi
      var shAtt = ss.getSheetByName('Absensi') || ss.insertSheet('Absensi');
      shAtt.getRange(1,1,1,7).setValues([['Tanggal','ID Siswa','Jam Masuk','Jam Pulang','Lokasi Masuk','Lokasi Pulang','Status']]);
      if (data.attendance && data.attendance.length > 0) {
        shAtt.getRange(2,1,data.attendance.length,7).setValues(
          data.attendance.map(function(a){return [a.date,a.studentId,a.timeIn||'',a.timeOut||'',a.locationIn||'',a.locationOut||'',a.status];})
        );
      }
      
      // Sheet: Jadwal
      var shSch = ss.getSheetByName('Jadwal') || ss.insertSheet('Jadwal');
      shSch.getRange(1,1,1,4).setValues([['Kelas','Hari','Jam Masuk','Jam Pulang']]);
      if (data.schedules && data.schedules.length > 0) {
        shSch.getRange(2,1,data.schedules.length,4).setValues(
          data.schedules.map(function(s){return [s.class,s.day,s.timeIn,s.timeOut];})
        );
      }
      
      // Sheet: Hari Libur
      var shHol = ss.getSheetByName('Hari Libur') || ss.insertSheet('Hari Libur');
      shHol.getRange(1,1,1,2).setValues([['Tanggal','Keterangan']]);
      if (data.holidays && data.holidays.length > 0) {
        shHol.getRange(2,1,data.holidays.length,2).setValues(
          data.holidays.map(function(h){return [h.date,h.description];})
        );
      }
      
      return ContentService.createTextOutput(JSON.stringify({status:'ok'})).setMimeType(ContentService.MimeType.JSON);
    }
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({status:'error',message:err.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService.createTextOutput(JSON.stringify({status:'active'})).setMimeType(ContentService.MimeType.JSON);
}