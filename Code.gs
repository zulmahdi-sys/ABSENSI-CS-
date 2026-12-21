/**
 * Aplikasi Absensi Online Terintegrasi Google Sheets
 * Khusus UIN Ar-Raniry Banda Aceh
 * Developer: Gemini AI
 * * FITUR BARU: Penyesuaian Reset Username & Password Mandiri di Dashboard Petugas
 */

function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('E-Absensi UIN Ar-Raniry')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const request = JSON.parse(e.postData.contents);
    if (!request || typeof request.method !== 'string' || !Array.isArray(request.args)) {
      return rpcResponse_({ ok: false, status: 400, error: 'Permintaan API tidak valid.' });
    }

    if (request.method === 'authenticateUser') {
      if (request.args.length !== 2) {
        return rpcResponse_({ ok: false, status: 400, error: 'Kredensial tidak valid.' });
      }
      const result = authenticateUser.apply(null, request.args);
      if (result.success && result.user) {
        const sessionToken = Utilities.getUuid();
        CacheService.getScriptCache().put(
          'UIN_RPC_SESSION_' + sessionToken,
          JSON.stringify({ userId: result.user.userId, role: result.user.role }),
          21600
        );
        result.sessionToken = sessionToken;
      }
      return rpcResponse_({ ok: true, result: result });
    }

    if (request.method === 'logout') {
      if (request.sessionToken) {
        CacheService.getScriptCache().remove('UIN_RPC_SESSION_' + request.sessionToken);
      }
      return rpcResponse_({ ok: true, result: { success: true } });
    }

    const methods = {
      updateCredentialSelf: updateCredentialSelf,
      adminUpdateUser: adminUpdateUser,
      adminAddUser: adminAddUser,
      adminDeleteUser: adminDeleteUser,
      getUsersList: getUsersList,
      getUserMonthlyReport: getUserMonthlyReport,
      clockIn: clockIn,
      clockOut: clockOut,
      getMonthlyReport: getMonthlyReport,
      adminAddAttendance: adminAddAttendance,
      getSettings: getSettings,
      getPublicLoginBackground: getPublicLoginBackground,
      saveLoginBackground: saveLoginBackground,
      clearLoginBackground: clearLoginBackground,
      saveSettings: saveSettings,
      saveAnnouncementText: saveAnnouncementText,
      getRealtimeStats: getRealtimeStats
    };
    if (!Object.prototype.hasOwnProperty.call(methods, request.method)) {
      return rpcResponse_({ ok: false, status: 404, error: 'Metode API tidak tersedia.' });
    }
    const method = methods[request.method];
    if (request.args.length > 8) {
      return rpcResponse_({ ok: false, status: 400, error: 'Jumlah parameter tidak valid.' });
    }

    const isPublicRead = request.method === 'getRealtimeStats' ||
      request.method === 'getPublicLoginBackground';
    const session = isPublicRead ? null : getRpcSession_(request.sessionToken);
    if (!isPublicRead && !session) {
      return rpcResponse_({ ok: false, status: 401, error: 'Sesi berakhir. Silakan masuk kembali.' });
    }

    const adminMethods = [
      'adminUpdateUser', 'adminAddUser', 'adminDeleteUser', 'getUsersList',
      'getMonthlyReport', 'adminAddAttendance', 'saveSettings', 'saveAnnouncementText',
      'saveLoginBackground', 'clearLoginBackground'
    ];
    if (adminMethods.indexOf(request.method) !== -1 && session.role !== 'admin') {
      return rpcResponse_({ ok: false, status: 403, error: 'Akses hanya untuk administrator.' });
    }

    const selfMethods = ['updateCredentialSelf', 'clockIn', 'clockOut'];
    if (selfMethods.indexOf(request.method) !== -1 &&
        String(request.args[0]).trim() !== session.userId) {
      return rpcResponse_({ ok: false, status: 403, error: 'Tidak diizinkan mengakses akun petugas lain.' });
    }
    if (request.method === 'getUserMonthlyReport' &&
        session.role !== 'admin' &&
        String(request.args[0]).trim() !== session.userId) {
      return rpcResponse_({ ok: false, status: 403, error: 'Tidak diizinkan melihat laporan petugas lain.' });
    }

    return rpcResponse_({ ok: true, result: method.apply(null, request.args) });
  } catch (error) {
    Logger.log('API RPC error: ' + String(error));
    return rpcResponse_({ ok: false, status: 500, error: 'Permintaan tidak dapat diproses.' });
  }
}

function rpcResponse_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function getRpcSession_(sessionToken) {
  if (typeof sessionToken !== 'string' || !sessionToken) return null;

  const cachedSession = CacheService.getScriptCache().get('UIN_RPC_SESSION_' + sessionToken);
  if (!cachedSession) return null;

  let session;
  try {
    session = JSON.parse(cachedSession);
  } catch (error) {
    return null;
  }

  const userSheet = getDb().getSheetByName('Users');
  if (!userSheet) return null;
  const userData = userSheet.getDataRange().getValues();
  for (let i = 1; i < userData.length; i++) {
    if (String(userData[i][0]).trim() === session.userId &&
        String(userData[i][4]).trim().toLowerCase() === session.role) {
      return session;
    }
  }
  return null;
}

// Batas area kampus UIN Ar-Raniry dari OpenStreetMap way 301920661.
const CAMPUS_BOUNDARY = [
  [5.5756408, 95.3703566], [5.5752110, 95.3705761], [5.5749698, 95.3706480],
  [5.5748541, 95.3707000], [5.5749943, 95.3678904], [5.5757802, 95.3679481],
  [5.5761590, 95.3678642], [5.5761803, 95.3667914], [5.5767474, 95.3666658],
  [5.5767683, 95.3667359], [5.5772331, 95.3666261], [5.5773748, 95.3666171],
  [5.5775091, 95.3665651], [5.5772699, 95.3655781], [5.5772513, 95.3655022],
  [5.5772394, 95.3654413], [5.5772236, 95.3653793], [5.5772152, 95.3653505],
  [5.5771949, 95.3652610], [5.5770829, 95.3648089], [5.5783095, 95.3642666],
  [5.5799378, 95.3638045], [5.5799529, 95.3638581], [5.5800063, 95.3640084],
  [5.5801310, 95.3644053], [5.5804591, 95.3657517], [5.5814195, 95.3655079],
  [5.5810791, 95.3667280], [5.5808276, 95.3674952], [5.5806436, 95.3679388],
  [5.5805302, 95.3681576], [5.5804075, 95.3682901], [5.5794784, 95.3688816],
  [5.5775281, 95.3695995], [5.5756408, 95.3703566]
];

function validateCampusLocation_(location) {
  if (!location ||
      typeof location.latitude !== 'number' ||
      typeof location.longitude !== 'number' ||
      typeof location.accuracy !== 'number' ||
      !isFinite(location.latitude) ||
      !isFinite(location.longitude) ||
      !isFinite(location.accuracy) ||
      location.accuracy < 0) {
    return { valid: false, message: 'Lokasi GPS tidak valid. Aktifkan GPS lalu coba kembali.' };
  }

  if (location.accuracy > 100) {
    return { valid: false, message: 'Akurasi GPS terlalu rendah. Coba lagi di area terbuka.' };
  }

  let inside = false;
  for (let i = 0, j = CAMPUS_BOUNDARY.length - 1; i < CAMPUS_BOUNDARY.length; j = i++) {
    const latI = CAMPUS_BOUNDARY[i][0];
    const lonI = CAMPUS_BOUNDARY[i][1];
    const latJ = CAMPUS_BOUNDARY[j][0];
    const lonJ = CAMPUS_BOUNDARY[j][1];
    const crosses = ((latI > location.latitude) !== (latJ > location.latitude)) &&
      (location.longitude < (lonJ - lonI) * (location.latitude - latI) / (latJ - latI) + lonI);
    if (crosses) inside = !inside;
  }

  return inside
    ? { valid: true }
    : { valid: false, message: 'Absensi hanya dapat dilakukan di dalam area kampus UIN Ar-Raniry.' };
}

const DATABASE_SPREADSHEET_ID = '1nCWgXSgX-PhjOtmQxLPj95Op8z83OoPfqgFCzCkPtlM';
const LOGIN_BACKGROUND_FOLDER_ID = '1A3dD0bykbWsV6wCx49uIW-TodLVt0uSv';

function getDb() {
  return SpreadsheetApp.openById(DATABASE_SPREADSHEET_ID);
}

/**
 * FUNGSI INSTALASI OTOMATIS (RUN INI PERTAMA KALI)
 */
function setupDatabase() {
  const db = getDb();
  const ui = (typeof SpreadsheetApp.getUi !== 'undefined') ? SpreadsheetApp.getUi() : null;
  
  try {
    let userSheet = db.getSheetByName('Users');
    if (!userSheet) {
      userSheet = db.insertSheet('Users');
    }
    
    const existingUsers = userSheet.getDataRange().getValues();
    if (existingUsers.length <= 1) {
      userSheet.clear();
      const userHeaders = ['userId', 'username', 'password', 'fullName', 'role', 'department', 'assignedTasks'];
      userSheet.getRange(1, 1, 1, userHeaders.length)
               .setValues([userHeaders])
               .setFontWeight('bold')
               .setBackground('#005c30')
               .setFontColor('#ffffff');
               
      const defaultUsers = [
        ['ADM001', 'admin', '1122', 'Puskom Admin Rektorat', 'admin', 'Biro Kepegawaian', 'Semua Akses Kontrol Sistem'],
        ['USR001', 'dosen1', '123', 'Dr. T. M. Jamil, M.A.', 'user', 'Sains dan Teknologi', 'Kebersihan Kantor, Perawatan Taman, Membantu Administrasi'],
        ['USR002', 'dosen2', '123', 'Prof. Dr. Syamsul Rijal, M.Ag.', 'user', 'Fakultas Ushuluddin', 'Kebersihan Ruang Perkuliahan, Menyapu halaman'],
        ['USR003', 'dosen3', '123', 'Dra. Nurhayati, M.Ed.', 'user', 'Tarbiyah dan Keguruan', 'Kebersihan Toilet, Menjaga Kebersihan Lingkungan Kampus'],
        ['USR004', 'dosen4', '123', 'Teuku Khairul, S.T., M.Sc.', 'user', 'Pusat Komputer (Puskom)', 'Kebersihan Lingkungan, Perawatan Taman Kampus'],
        ['USR005', 'dosen5', '123', 'Zulfian, S.Ag., M.Hum.', 'user', 'Perpustakaan Syariah', 'Kebersihan Toilet dan Fasilitas Umum Perpustakaan']
      ];
      userSheet.getRange(2, 1, defaultUsers.length, userHeaders.length).setValues(defaultUsers);
      userSheet.getRange('C2:C').setNumberFormat('@');
    }
    
    let attSheet = db.getSheetByName('Attendance');
    if (!attSheet) {
      attSheet = db.insertSheet('Attendance');
    }
    
    const existingAtt = attSheet.getDataRange().getValues();
    if (existingAtt.length <= 1) {
      attSheet.clear();
      const attHeaders = ['id', 'userId', 'fullName', 'date', 'checkIn', 'checkOut', 'status', 'notes', 'tasksCompleted'];
      attSheet.getRange(1, 1, 1, attHeaders.length)
               .setValues([attHeaders])
               .setFontWeight('bold')
               .setBackground('#005c30')
               .setFontColor('#ffffff');
               
      const defaultAtt = [
        ['ATT001', 'USR001', 'Dr. T. M. Jamil, M.A.', '2026-07-10', '07:45:12', '16:05:00', 'Tepat Waktu', 'Hadir Pagi di Kampus', 'Kebersihan Kantor, Perawatan Taman, Membantu Administrasi']
      ];
      attSheet.getRange(2, 1, defaultAtt.length, attHeaders.length).setValues(defaultAtt);
    }

    let settingsSheet = db.getSheetByName('Settings');
    if (!settingsSheet) {
      settingsSheet = db.insertSheet('Settings');
    }
    
    const existingSettings = settingsSheet.getDataRange().getValues();
    if (existingSettings.length <= 1) {
      settingsSheet.clear();
      const settingsHeaders = ['Key', 'Value'];
      const defaultSettings = [
        ['checkInTarget', '08:00:00'],
        ['checkOutTarget', '16:00:00']
      ];
      settingsSheet.getRange(1, 1, 1, settingsHeaders.length)
                   .setValues([settingsHeaders])
                   .setFontWeight('bold')
                   .setBackground('#005c30')
                   .setFontColor('#ffffff');
      settingsSheet.getRange(2, 1, defaultSettings.length, settingsHeaders.length).setValues(defaultSettings);
    }

    const defaultSheet = db.getSheetByName('Sheet1');
    if (defaultSheet) {
      db.deleteSheet(defaultSheet);
    }

    clearRealtimeCache();

    if (ui) {
      ui.alert('Instalasi Sukses!', 'Seluruh basis data absensi berhasil dikonfigurasi.', ui.ButtonSet.OK);
    }
  } catch(e) {
    Logger.log('Setup Gagal: ' + e.toString());
  }
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🌟 Absensi UIN')
    .addItem('Setup Database Otomatis', 'setupDatabase')
    .addToUi();
}

function clearRealtimeCache() {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove('UIN_REALTIME_STATS');
    cache.remove('UIN_USER_LIST');
  } catch (e) {
    Logger.log('Gagal menghapus cache: ' + e.toString());
  }
}

/**
 * OTENTIKASI USER
 */
function authenticateUser(username, password) {
  try {
    const sheet = getDb().getSheetByName('Users');
    if (!sheet) {
      return { success: false, message: 'Kesalahan Sistem: Sheet "Users" tidak ditemukan!' };
    }
    const data = sheet.getDataRange().getValues();
    const cleanInputUsername = String(username).trim().toLowerCase();
    const cleanInputPassword = String(password).trim();
    
    for (let i = 1; i < data.length; i++) {
      const sheetUsername = String(data[i][1]).trim().toLowerCase();
      const sheetPassword = String(data[i][2]).trim(); 
      
      if (sheetUsername === cleanInputUsername && sheetPassword === cleanInputPassword) {
        return {
          success: true,
          user: {
            userId: String(data[i][0]).trim(),
            username: String(data[i][1]).trim(),
            password: String(data[i][2]).trim(),
            fullName: String(data[i][3]).trim(),
            role: String(data[i][4]).trim().toLowerCase(),
            department: String(data[i][5]).trim(),
            assignedTasks: data[i][6] ? String(data[i][6]).trim() : ''
          }
        };
      }
    }
    return { success: false, message: 'Username atau password salah!' };
  } catch (error) {
    return { success: false, message: 'Koneksi database gagal: ' + error.toString() };
  }
}

/**
 * RESET USERNAME & PASSWORD MANDIRI OLEH PETUGAS
 */
function updateCredentialSelf(userId, newUsername, newPassword) {
  try {
    const db = getDb();
    const userSheet = db.getSheetByName('Users');
    if (!userSheet) return { success: false, message: 'Tabel database Users tidak ditemukan.' };
    
    const data = userSheet.getDataRange().getValues();
    const cleanUserId = String(userId).trim();
    const cleanNewUsername = String(newUsername).trim().toLowerCase();
    const cleanNewPassword = String(newPassword).trim();
    
    if (!cleanNewUsername || !cleanNewPassword) {
      return { success: false, message: 'Username dan Password tidak boleh kosong!' };
    }

    // Periksa apakah username baru sudah dipakai orang lain
    for (let i = 1; i < data.length; i++) {
      const existingUserId = String(data[i][0]).trim();
      const existingUsername = String(data[i][1]).trim().toLowerCase();
      if (existingUsername === cleanNewUsername && existingUserId !== cleanUserId) {
        return { success: false, message: 'Gagal: Username / NIP ini sudah digunakan oleh petugas lain!' };
      }
    }

    // Update kredensial pada sheet
    for (let i = 1; i < data.length; i++) {
      const existingUserId = String(data[i][0]).trim();
      if (existingUserId === cleanUserId) {
        const row = i + 1;
        userSheet.getRange(row, 2).setValue(cleanNewUsername);
        userSheet.getRange(row, 3).setValue(cleanNewPassword);
        
        clearRealtimeCache();
        
        return { 
          success: true, 
          message: 'Kredensial berhasil diperbarui!',
          updatedUser: {
            userId: existingUserId,
            username: cleanNewUsername,
            password: cleanNewPassword,
            fullName: String(data[i][3]).trim(),
            role: String(data[i][4]).trim().toLowerCase(),
            department: String(data[i][5]).trim(),
            assignedTasks: data[i][6] ? String(data[i][6]).trim() : ''
          }
        };
      }
    }
    
    return { success: false, message: 'ID Petugas tidak ditemukan di sistem.' };
  } catch (error) {
    return { success: false, message: 'Gagal mereset kredensial: ' + error.toString() };
  }
}

/**
 * CRUD ADMIN: MEMPERBARUI PETUGAS (DENGAN TUGAS BEBAS TEXTAREA)
 */
function adminUpdateUser(userId, fullName, department, assignedTasks, username, password) {
  try {
    const db = getDb();
    const userSheet = db.getSheetByName('Users');
    if (!userSheet) return { success: false, message: 'Sheet Users tidak ditemukan.' };
    
    const data = userSheet.getDataRange().getValues();
    const cleanUserId = String(userId).trim();
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === cleanUserId) {
        const row = i + 1;
        userSheet.getRange(row, 2).setValue(String(username || data[i][1]).trim());
        userSheet.getRange(row, 3).setValue(String(password || data[i][2]).trim());
        userSheet.getRange(row, 4).setValue(String(fullName).trim());
        userSheet.getRange(row, 6).setValue(String(department).trim());
        userSheet.getRange(row, 7).setValue(String(assignedTasks || '').trim());
        
        clearRealtimeCache();
        return { success: true, message: 'Data petugas berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'Petugas tidak ditemukan.' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function adminAddUser(userId, username, password, fullName, department, assignedTasks) {
  try {
    const db = getDb();
    const userSheet = db.getSheetByName('Users');
    const data = userSheet.getDataRange().getValues();
    const cleanUsername = String(username).trim().toLowerCase();
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]).trim().toLowerCase() === cleanUsername) {
        return { success: false, message: 'Username sudah digunakan!' };
      }
    }
    
    userSheet.appendRow([
      String(userId).trim(), 
      String(username).trim(), 
      String(password).trim(), 
      String(fullName).trim(), 
      'user', 
      String(department).trim(), 
      String(assignedTasks || '').trim()
    ]);
    
    clearRealtimeCache();
    return { success: true, message: 'Petugas baru berhasil ditambahkan!' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function adminDeleteUser(userId) {
  try {
    const db = getDb();
    const userSheet = db.getSheetByName('Users');
    const data = userSheet.getDataRange().getValues();
    const cleanUserId = String(userId).trim();
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === cleanUserId) {
        userSheet.deleteRow(i + 1);
        clearRealtimeCache();
        return { success: true, message: 'Data petugas berhasil dihapus!' };
      }
    }
    return { success: false, message: 'Petugas tidak ditemukan.' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function getUsersList() {
  try {
    const sheet = getDb().getSheetByName('Users');
    const data = sheet.getDataRange().getValues();
    const users = [];
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][4]).trim().toLowerCase() === 'user') {
        users.push({
          userId: String(data[i][0]).trim(),
          username: String(data[i][1]).trim(),
          password: String(data[i][2]).trim(),
          fullName: String(data[i][3]).trim(),
          department: String(data[i][5]).trim(),
          assignedTasks: data[i][6] ? String(data[i][6]).trim() : ''
        });
      }
    }
    return { success: true, data: users };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function getUserMonthlyReport(userId, month, year) {
  try {
    const db = getDb();
    const attSheet = db.getSheetByName('Attendance');
    const attData = attSheet.getDataRange().getValues();
    const report = [];
    
    const filterPrefix = year + '-' + String(month).padStart(2, '0');
    
    for (let i = 1; i < attData.length; i++) {
      const dateStr = cleanDateValue(attData[i][3]);
      const rowUserId = String(attData[i][1]).trim();
      
      if (rowUserId === String(userId).trim() && dateStr && dateStr.startsWith(filterPrefix)) {
        report.push({
          id: String(attData[i][0]),
          userId: rowUserId,
          fullName: String(attData[i][2]),
          date: dateStr,
          checkIn: cleanTimeValue(attData[i][4]),
          checkOut: cleanTimeValue(attData[i][5]),
          status: String(attData[i][6]),
          notes: String(attData[i][7]),
          tasksCompleted: attData[i][8] ? String(attData[i][8]) : ''
        });
      }
    }
    return { success: true, data: report };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function clockIn(userId, notes, tasksCompleted, location) {
  try {
    const locationCheck = validateCampusLocation_(location);
    if (!locationCheck.valid) {
      return { success: false, message: locationCheck.message };
    }

    const db = getDb();
    const userSheet = db.getSheetByName('Users');
    const attSheet = db.getSheetByName('Attendance');
    
    const userData = userSheet.getDataRange().getValues();
    let fullName = '';
    for (let i = 1; i < userData.length; i++) {
      if (String(userData[i][0]).trim() === String(userId).trim()) {
        fullName = String(userData[i][3]).trim();
        break;
      }
    }
    
    const settings = getSettings();
    const checkInTarget = settings.checkInTarget || '08:00:00';
    
    const now = new Date();
    const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const timeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm:ss');
    
    const attData = attSheet.getDataRange().getValues();
    for (let i = 1; i < attData.length; i++) {
      const rowDate = cleanDateValue(attData[i][3]);
      if (String(attData[i][1]).trim() === String(userId).trim() && rowDate === dateStr) {
        return { success: false, message: 'Anda sudah melakukan absensi datang hari ini!' };
      }
    }
    
    const timeSecs = timeToSeconds(timeStr);
    const targetSecs = timeToSeconds(checkInTarget);
    
    // Sesuai Aturan: Di bawah / tepat pukul 08:00:00 dianggap Tepat Waktu. Pukul 08:01:00 ke atas dianggap Terlambat.
    const status = timeSecs <= 28800 ? 'Tepat Waktu' : 'Terlambat';
    
    const id = 'ATT' + now.getTime();
    attSheet.appendRow([
      String(id), 
      String(userId), 
      String(fullName), 
      String(dateStr), 
      String(timeStr), 
      '', 
      String(status), 
      String(notes || ''), 
      String(tasksCompleted || '')
    ]);
    
    clearRealtimeCache();
    return { success: true, message: 'Absensi Datang berhasil direkam!', time: timeStr, status: status };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function clockOut(userId, notes, tasksCompleted, location) {
  try {
    const locationCheck = validateCampusLocation_(location);
    if (!locationCheck.valid) {
      return { success: false, message: locationCheck.message };
    }

    const now = new Date();
    const timeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm:ss');
    
    // Perbaikan Batas Waktu Server: Diperpanjang secara konsisten dari 17 menjadi 20 (pukul 20:00 WIB)
    const hour = now.getHours();
    if (hour >= 20) {
      return { success: false, message: 'Batas waktu absen pulang telah habis (Maksimal pukul 20:00 WIB)!' };
    }
    
    const db = getDb();
    const attSheet = db.getSheetByName('Attendance');
    const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    const attData = attSheet.getDataRange().getValues();
    let rowToUpdate = -1;
    
    for (let i = 1; i < attData.length; i++) {
      const rowDate = cleanDateValue(attData[i][3]);
      if (String(attData[i][1]).trim() === String(userId).trim() && rowDate === dateStr) {
        rowToUpdate = i + 1;
        break;
      }
    }
    
    if (rowToUpdate === -1) {
      return { success: false, message: 'Anda belum melakukan Absensi Datang hari ini!' };
    }
    
    // PERBAIKAN BUG UTAMA: Mengubah offset pencarian dari "rowToUpdate - 2" (Header baris ke-0) 
    // menjadi "rowToUpdate - 1" agar tepat memeriksa baris data pegawai yang bersangkutan.
    if (String(attData[rowToUpdate - 1][5]).trim() !== '') {
      return { success: false, message: 'Anda sudah melakukan absensi pulang hari ini!' };
    }
    
    attSheet.getRange(rowToUpdate, 6).setValue(String(timeStr));
    if (notes) {
      attSheet.getRange(rowToUpdate, 8).setValue(String(notes));
    }
    if (tasksCompleted) {
      attSheet.getRange(rowToUpdate, 9).setValue(String(tasksCompleted));
    }
    
    clearRealtimeCache();
    return { success: true, message: 'Absensi Pulang berhasil direkam!', time: timeStr };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function getMonthlyReport(month, year) {
  try {
    const db = getDb();
    const attSheet = db.getSheetByName('Attendance');
    const attData = attSheet.getDataRange().getValues();
    const report = [];
    
    const filterPrefix = year + '-' + String(month).padStart(2, '0');
    
    for (let i = 1; i < attData.length; i++) {
      const dateStr = cleanDateValue(attData[i][3]);
      if (dateStr && dateStr.startsWith(filterPrefix)) {
        report.push({
          id: String(attData[i][0]),
          userId: String(attData[i][1]),
          fullName: String(attData[i][2]),
          date: dateStr,
          checkIn: cleanTimeValue(attData[i][4]),
          checkOut: cleanTimeValue(attData[i][5]),
          status: String(attData[i][6]),
          notes: String(attData[i][7]),
          tasksCompleted: attData[i][8] ? String(attData[i][8]) : ''
        });
      }
    }
    return { success: true, data: report };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function adminAddAttendance(userId, date, checkInTime, checkOutTime, status, notes, tasksCompleted) {
  try {
    const db = getDb();
    const userSheet = db.getSheetByName('Users');
    const attSheet = db.getSheetByName('Attendance');
    
    const userData = userSheet.getDataRange().getValues();
    let fullName = '';
    for (let i = 1; i < userData.length; i++) {
      if (String(userData[i][0]).trim() === String(userId).trim()) {
        fullName = String(userData[i][3]).trim();
        break;
      }
    }
    
    const id = 'ATT_ADM' + new Date().getTime();
    attSheet.appendRow([
      String(id), 
      String(userId), 
      String(fullName), 
      String(date), 
      String(checkInTime || ''), 
      String(checkOutTime || ''), 
      String(status), 
      String(notes || ''), 
      String(tasksCompleted || '')
    ]);
    
    clearRealtimeCache();
    return { success: true, message: 'Data absensi manual berhasil disimpan!' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function getSettings() {
  try {
    const db = getDb();
    const sheet = db.getSheetByName('Settings');
    if (!sheet) return { checkInTarget: '08:00:00', checkOutTarget: '16:00:00' };
    
    const data = sheet.getDataRange().getDisplayValues();
    const settings = {};
    for (let i = 1; i < data.length; i++) {
      const key = String(data[i][0]).trim();
      const val = String(data[i][1]).trim();
      settings[key] = val;
    }
    return settings;
  } catch (e) {
    return { checkInTarget: '08:00:00', checkOutTarget: '16:00:00' };
  }
}

function getPublicLoginBackground() {
  return { url: getSettings().loginBackgroundUrl || '' };
}

function saveLoginBackground(imageData, username, password) {
  let newFile = null;
  try {
    const user = authenticateUser(username, password);
    if (!user.success || !user.user || user.user.role !== 'admin') {
      return { success: false, message: 'Hanya administrator yang dapat mengubah latar login.' };
    }

    if (typeof imageData !== 'string' || imageData.length > 2 * 1024 * 1024) {
      return { success: false, message: 'Ukuran gambar terlalu besar. Gunakan JPG yang lebih kecil.' };
    }

    const match = imageData.match(/^data:image\/jpeg;base64,([A-Za-z0-9+/=]+)$/i);
    if (!match) {
      return { success: false, message: 'File harus berupa gambar JPG yang valid.' };
    }

    const imageBytes = Utilities.base64Decode(match[1]);
    if (!imageBytes.length || imageBytes.length > 1536 * 1024) {
      return { success: false, message: 'Ukuran gambar JPG maksimal 1,5 MB.' };
    }

    const folder = getLoginBackgroundFolder_();
    const oldFileId = getSettings().loginBackgroundFileId || '';
    const fileName = 'UIN-Absensi-Login-Background-' + new Date().getTime() + '.jpg';
    newFile = folder.createFile(Utilities.newBlob(imageBytes, 'image/jpeg', fileName));
    if (folder.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK) {
      newFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }

    const imageUrl = 'https://drive.google.com/uc?export=view&id=' + newFile.getId();
    setSettingValue_('loginBackgroundFileId', newFile.getId());
    setSettingValue_('loginBackgroundUrl', imageUrl);
    trashLoginBackgroundFile_(oldFileId, newFile.getId(), folder.getId());

    return { success: true, message: 'Gambar latar login berhasil diperbarui.', url: imageUrl };
  } catch (error) {
    if (newFile) {
      try {
        newFile.setTrashed(true);
      } catch (cleanupError) {
        Logger.log('Gambar unggahan gagal dibersihkan: ' + String(cleanupError));
      }
    }
    const errorMessage = String(error && error.message ? error.message : error);
    Logger.log('Gagal menyimpan latar login: ' + errorMessage);
    return { success: false, message: 'Gagal menyimpan gambar: ' + errorMessage };
  }
}

function clearLoginBackground(username, password) {
  try {
    const user = authenticateUser(username, password);
    if (!user.success || !user.user || user.user.role !== 'admin') {
      return { success: false, message: 'Hanya administrator yang dapat mengubah latar login.' };
    }

    const oldFileId = getSettings().loginBackgroundFileId || '';
    setSettingValue_('loginBackgroundUrl', '');
    setSettingValue_('loginBackgroundFileId', '');
    trashLoginBackgroundFile_(oldFileId, '', PropertiesService.getScriptProperties().getProperty('UIN_LOGIN_BACKGROUND_FOLDER_ID'));
    return { success: true, message: 'Gambar latar login dikembalikan ke tampilan bawaan.' };
  } catch (error) {
    Logger.log('Gagal menghapus latar login: ' + String(error));
    return { success: false, message: 'Gagal menghapus gambar latar login.' };
  }
}

function getLoginBackgroundFolder_() {
  const properties = PropertiesService.getScriptProperties();
  try {
    const folder = DriveApp.getFolderById(LOGIN_BACKGROUND_FOLDER_ID);
    folder.getName();
    properties.setProperty('UIN_LOGIN_BACKGROUND_FOLDER_ID', LOGIN_BACKGROUND_FOLDER_ID);
    return folder;
  } catch (error) {
    const detail = String(error && error.message ? error.message : error);
    if (/You do not have permission to call DriveApp|Anda tidak memiliki izin untuk memanggil DriveApp|authorization is required|izin yang diperlukan/i.test(detail)) {
      throw new Error(
        'Scope Google Drive belum diaktifkan atau diotorisasi. Tambahkan https://www.googleapis.com/auth/drive pada manifest, ' +
        'jalankan verifyLoginBackgroundFolderAccess() dari editor Apps Script sebagai pemilik, setujui akses Drive, ' +
        'lalu terbitkan versi deployment baru. Detail: ' + detail
      );
    }
    throw new Error(
      'Akun pemilik deployment Apps Script tidak dapat mengakses folder Drive. ' +
      'Bagikan folder kepada akun tersebut sebagai Editor. Detail: ' +
      detail
    );
  }
}

function verifyLoginBackgroundFolderAccess() {
  const folder = getLoginBackgroundFolder_();
  return {
    success: true,
    message: 'Akses folder Drive berhasil.',
    folderName: folder.getName()
  };
}

function setSettingValue_(key, value) {
  const db = getDb();
  let sheet = db.getSheetByName('Settings');
  if (!sheet) {
    sheet = db.insertSheet('Settings');
    sheet.appendRow(['Key', 'Value']);
  }

  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === key) {
      sheet.getRange(i + 1, 2).setValue(String(value));
      return;
    }
  }
  sheet.appendRow([key, String(value)]);
}

function trashLoginBackgroundFile_(fileId, keepFileId, folderId) {
  if (!fileId || fileId === keepFileId || !folderId) return;

  try {
    const file = DriveApp.getFileById(fileId);
    const parents = file.getParents();
    while (parents.hasNext()) {
      if (parents.next().getId() === folderId) {
        file.setTrashed(true);
        return;
      }
    }
  } catch (error) {
    Logger.log('Gambar latar lama tidak dapat dibersihkan: ' + String(error));
  }
}

function saveSettings(checkInTarget, checkOutTarget) {
  try {
    const db = getDb();
    const sheet = db.getSheetByName('Settings');
    if (!sheet) return { success: false, message: 'Sheet Settings tidak ditemukan.' };

    setSettingValue_('checkInTarget', String(checkInTarget).trim());
    setSettingValue_('checkOutTarget', String(checkOutTarget).trim());
    
    clearRealtimeCache();
    return { success: true, message: 'Konfigurasi Jam Kerja berhasil diperbarui!' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * MENYIMPAN PENGUMUMAN DARI DASHBOARD ADMIN KE DATABASE SETTINGS
 */
function saveAnnouncementText(announcementText) {
  try {
    const db = getDb();
    let sheet = db.getSheetByName('Settings');
    if (!sheet) {
      sheet = db.insertSheet('Settings');
      sheet.appendRow(['Key', 'Value']);
    }
    
    const data = sheet.getDataRange().getValues();
    let rowToUpdate = -1;
    
    // Cari apakah kunci announcementText sudah ada
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === 'announcementText') {
        rowToUpdate = i + 1;
        break;
      }
    }
    
    if (rowToUpdate !== -1) {
      // Perbarui jika sudah ada
      sheet.getRange(rowToUpdate, 2).setValue(String(announcementText).trim());
    } else {
      // Tambahkan baris baru jika belum ada
      sheet.appendRow(['announcementText', String(announcementText).trim()]);
    }
    
    clearRealtimeCache();
    return { success: true, message: 'Pengumuman resmi berhasil diperbarui!' };
  } catch (error) {
    return { success: false, message: 'Gagal menyimpan pengumuman: ' + error.toString() };
  }
}

function getRealtimeStats() {
  const cache = CacheService.getScriptCache();
  const cachedStats = cache.get('UIN_REALTIME_STATS');
  if (cachedStats != null) {
    try {
      return JSON.parse(cachedStats);
    } catch (e) {}
  }

  try {
    const db = getDb();
    let usersData;
    const cachedUsers = cache.get('UIN_USER_LIST');
    if (cachedUsers != null) {
      try {
        usersData = JSON.parse(cachedUsers);
      } catch(e) {}
    }

    if (!usersData) {
      const userSheet = db.getSheetByName('Users');
      usersData = userSheet.getDataRange().getValues();
      try {
        cache.put('UIN_USER_LIST', JSON.stringify(usersData), 600);
      } catch(e) {}
    }
    
    const attSheet = db.getSheetByName('Attendance');
    const atts = attSheet.getDataRange().getValues();
    
    const totalPegawai = usersData.filter(row => String(row[4]).trim().toLowerCase() === 'user').length;
    const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    let hadirTepatWaktu = 0;
    let terlambat = 0;
    let belumHadir = 0;
    let pulangCepat = 0;
    let hadirList = [];
    let loggedUserIds = [];
    
    for (let i = 1; i < atts.length; i++) {
      const rowDate = cleanDateValue(atts[i][3]);
      if (rowDate === todayStr) {
        const uid = String(atts[i][1]).trim();
        loggedUserIds.push(uid);
        
        hadirList.push({
          userId: uid,
          fullName: String(atts[i][2]),
          checkIn: cleanTimeValue(atts[i][4]),
          checkOut: cleanTimeValue(atts[i][5]),
          status: String(atts[i][6]),
          notes: String(atts[i][7]),
          tasksCompleted: atts[i][8] ? String(atts[i][8]) : ''
        });
        
        if (String(atts[i][6]).trim() === 'Tepat Waktu') {
          hadirTepatWaktu++;
        } else {
          terlambat++;
        }
        
        if (String(atts[i][5]).trim() !== '') {
          pulangCepat++;
        }
      }
    }
    
    const belumHadirList = [];
    for (let i = 1; i < usersData.length; i++) {
      const uRole = String(usersData[i][4]).trim().toLowerCase();
      const uId = String(usersData[i][0]).trim();
      if (uRole === 'user' && !loggedUserIds.includes(uId)) {
        belumHadirList.push({
          userId: uId,
          fullName: String(usersData[i][3]),
          department: String(usersData[i][5])
        });
      }
    }
    
    belumHadir = totalPegawai - hadirList.length;
    
    const result = {
      success: true,
      stats: {
        totalPegawai: totalPegawai,
        hadir: hadirList.length,
        belumHadir: belumHadir,
        tepatWaktu: hadirTepatWaktu,
        terlambat: terlambat,
        pulang: pulangCepat
      },
      hadirList: hadirList,
      belumHadirList: belumHadirList
    };
    
    try {
      cache.put('UIN_REALTIME_STATS', JSON.stringify(result), 3);
    } catch (e) {}
    
    return result;
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function cleanDateValue(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    return y + '-' + m + '-' + d;
  }
  const str = String(val).trim();
  if (str.indexOf(' ') !== -1) {
    return str.split(' ')[0];
  }
  return str;
}

function cleanTimeValue(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const h = String(val.getHours()).padStart(2, '0');
    const m = String(val.getMinutes()).padStart(2, '0');
    const s = String(val.getSeconds()).padStart(2, '0');
    return h + ':' + m + ':' + s;
  }
  return String(val).trim();
}

/**
 * Helper untuk mengubah string jam (HH:mm:ss / HH:mm) menjadi total detik dari tengah malam
 */
function timeToSeconds(timeStr) {
  if (!timeStr) return 0;
  const cleanStr = String(timeStr).replace(/\./g, ':').trim();
  const parts = cleanStr.split(':');
  const hrs = parseInt(parts[0], 10) || 0;
  const mins = parseInt(parts[1], 10) || 0;
  const secs = parseInt(parts[2], 10) || 0;
  return (hrs * 3600) + (mins * 60) + secs;
}