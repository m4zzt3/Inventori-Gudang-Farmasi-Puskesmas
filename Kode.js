// GUDANG FARMASI PUSKESMAS SEKAR - GOOGLE APPS SCRIPT BACKEND

// 1. Inisialisasi Aplikasi (doGet)
function doGet(e) {
    return HtmlService.createTemplateFromFile('Index')
        .evaluate()
        .setTitle('Gudang Farmasi PKM Sekar')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Untuk import file html lain (seperti css / javascript jika dipisah)
function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// 2. Setup Database (Spreadsheet)
function setupDatabase() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const sheets = ['Inventori Obat', 'Permintaan Obat', 'Stok Masuk', 'Stok Keluar', 'Informasi', 'Settings', 'CustomMenus', 'Users'];
    const headers = [
        ['ID', 'Nama Obat', 'Satuan', 'Stok APBD', 'Stok JKN', 'Total Stok', 'Keterangan Obat'],
        ['ID Permintaan', 'Tanggal', 'Unit/Jejaring', 'Detail Obat (JSON)', 'Status', 'Catatan'],
        ['ID Masuk', 'Tanggal', 'Nama Obat', 'Jumlah', 'Sumber Dana', 'Keterangan'],
        ['ID Keluar', 'Tanggal', 'Nama Obat', 'Jumlah', 'Sumber Dana', 'Unit/Tujuan'],
        ['ID Info', 'Tanggal', 'Judul', 'Isi'],
        ['Kunci', 'Nilai'],
        ['ID Menu', 'Nama', 'Icon', 'Link Eksternal'],
        ['ID Menu', 'Nama', 'Icon', 'Link Eksternal'],
        ['Username', 'Password', 'Nama Lengkap', 'Role', 'Akses Menu']
    ];

    sheets.forEach((sheetName, index) => {
        let sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            sheet = ss.insertSheet(sheetName);
            sheet.appendRow(headers[index]);
            sheet.getRange(1, 1, 1, headers[index].length).setFontWeight("bold").setBackground("#f3f4f6");

            // Seed default admin user
            if (sheetName === 'Users') {
                // Default admin access is empty string or all, here we just put 'ALL'
                sheet.appendRow(['admin', 'admin123', 'Administrator Default', 'admin', '']);
            }
        }
    });
    return "Setup Berhasil!";
}

function getSheetData(sheetName) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!sheet) return [];
    const data = sheet.getDataRange().getDisplayValues();
    if (data.length <= 1) return [];

    const headers = data[0];
    const rows = data.slice(1);
    return rows.map(row => {
        let obj = {};
        headers.forEach((header, i) => {
            obj[header] = row[i];
        });
        return obj;
    });
}

// 3. API: Inventori Obat (Public & Admin)
function getAllData(isAdmin) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Helper untuk mengambil data range dengan cepat tanpa memanggil getActiveSpreadsheet() berulang kali
    function fetchSheetData(sheetName) {
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) return [];
        const data = sheet.getDataRange().getDisplayValues();
        if (data.length <= 1) return [];

        const headers = data[0];
        const rows = data.slice(1);
        return rows.map(row => {
            let obj = {};
            headers.forEach((header, i) => {
                obj[header] = row[i];
            });
            return obj;
        });
    }

    const result = {
        obatList: fetchSheetData('Inventori Obat'),
        customMenus: fetchSheetData('CustomMenus'),
        informasiList: fetchSheetData('Informasi')
    };

    if (isAdmin) {
        result.permintaanList = fetchSheetData('Permintaan Obat').map(item => {
            try {
                item['Detail Obat (JSON)'] = JSON.parse(item['Detail Obat (JSON)']);
            } catch (e) {
                item['Detail Obat (JSON)'] = [];
            }
            return item;
        });
        result.stokMasukList = fetchSheetData('Stok Masuk');
        result.stokKeluarList = fetchSheetData('Stok Keluar');

        // Hapus password field for frontend safety list
        result.usersList = fetchSheetData('Users').map(u => ({
            username: u['Username'],
            nama: u['Nama Lengkap'],
            role: u['Role'],
            // no password returned to standard admin list
        }));
    }

    return result;
}
function getObatList() {
    return getSheetData('Inventori Obat');
}

function saveObat(data) {
    // data: { id, nama, satuan, stokAPBD, stokJKN, keterangan }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Inventori Obat');

    const stokAPBD = parseInt(data.stokAPBD) || 0;
    const stokJKN = parseInt(data.stokJKN) || 0;
    const totalStok = stokAPBD + stokJKN;
    const namaObat = (data.nama || '').trim().toUpperCase();
    const satuanObat = (data.satuan || '').trim().toUpperCase();

    if (data.id) {
        // Edit
        const rows = sheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
            if (rows[i][0] == data.id) {
                sheet.getRange(i + 1, 2, 1, 6).setValues([[namaObat, satuanObat, stokAPBD, stokJKN, totalStok, data.keterangan]]);
                return { success: true, message: 'Obat berhasil diupdate!' };
            }
        }
    } else {
        // Tambah Baru
        const newId = 'OBT-' + new Date().getTime();
        sheet.appendRow([newId, namaObat, satuanObat, stokAPBD, stokJKN, totalStok, data.keterangan || '']);
        return { success: true, message: 'Obat berhasil ditambahkan!' };
    }
}

function deleteObat(id) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Inventori Obat');
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] == id) {
            sheet.deleteRow(i + 1);
            return { success: true, message: 'Obat berhasil dihapus!' };
        }
    }
    return { success: false, message: 'Obat tidak ditemukan!' };
}

// 4. API: Stok Masuk (Admin)
function getStokMasukList() {
    return getSheetData('Stok Masuk');
}

function saveStokMasuk(paramData) {
    // paramData: array of { idObat, namaObat, jumlah, sumberDana, keterangan, tanggal }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetMasuk = ss.getSheetByName('Stok Masuk');
    const sheetInventori = ss.getSheetByName('Inventori Obat');

    const dataList = Array.isArray(paramData) ? paramData : [paramData];
    const rowsInventori = sheetInventori.getDataRange().getValues();

    dataList.forEach(data => {
        const newId = 'IN-' + new Date().getTime() + Math.floor(Math.random() * 1000);
        const dateStr = data.tanggal || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");

        // Simpan riwayat masuk
        sheetMasuk.appendRow([newId, dateStr, data.namaObat, data.jumlah, data.sumberDana, data.keterangan]);

        // Update stok di inventori
        for (let i = 1; i < rowsInventori.length; i++) {
            if (String(rowsInventori[i][0]).trim() === String(data.idObat).trim()) {
                const isAPBD = data.sumberDana === 'APBD';
                const colIndex = isAPBD ? 4 : 5; // Column D (4) for APBD, E (5) for JKN

                const currentStokSource = parseInt(rowsInventori[i][colIndex - 1]) || 0;
                const newStokSource = currentStokSource + parseInt(data.jumlah);
                sheetInventori.getRange(i + 1, colIndex).setValue(newStokSource);
                rowsInventori[i][colIndex - 1] = newStokSource;

                // Update Total (Column F = 6)
                const stokAPBD = parseInt(rowsInventori[i][3]) || 0;
                const stokJKN = parseInt(rowsInventori[i][4]) || 0;
                sheetInventori.getRange(i + 1, 6).setValue(stokAPBD + stokJKN);

                break;
            }
        }
    });

    SpreadsheetApp.flush();
    return { success: true, message: 'Stok masuk berhasil dicatat!' };
}

function deleteStokMasuk(id) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Stok Masuk');
    const rows = sheet.getDataRange().getValues();
    const targetIds = Array.isArray(id) ? id : [id];
    let deletedCount = 0;

    // Loop backwards to prevent index shifting issues during deletion
    for (let i = rows.length - 1; i >= 1; i--) {
        if (targetIds.includes(rows[i][0])) {
            sheet.deleteRow(i + 1);
            deletedCount++;
        }
    }
    return { success: deletedCount > 0, message: deletedCount > 0 ? deletedCount + ' riwayat dihapus!' : 'Data tidak ditemukan!' };
}

// 4.5 API: Stok Keluar (Admin)
function getStokKeluarList() {
    return getSheetData('Stok Keluar');
}

function deleteStokKeluar(id) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Stok Keluar');
    const rows = sheet.getDataRange().getValues();
    const targetIds = Array.isArray(id) ? id : [id];
    let deletedCount = 0;

    for (let i = rows.length - 1; i >= 1; i--) {
        if (targetIds.includes(rows[i][0])) {
            sheet.deleteRow(i + 1);
            deletedCount++;
        }
    }
    return { success: deletedCount > 0, message: deletedCount > 0 ? deletedCount + ' riwayat dihapus!' : 'Data tidak ditemukan!' };
}

function saveStokKeluar(paramData) {
    // paramData: array of { idObat, namaObat, jumlah, sumberDana, unitTujuan }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetKeluar = ss.getSheetByName('Stok Keluar');
    const sheetInventori = ss.getSheetByName('Inventori Obat');

    const dataList = Array.isArray(paramData) ? paramData : [paramData];
    const rowsInventori = sheetInventori.getDataRange().getValues();

    dataList.forEach(data => {
        const jumlahKeluar = parseInt(data.jumlah) || 0;
        if (jumlahKeluar <= 0 || !data.idObat) return;

        const newId = 'OUT-' + new Date().getTime() + Math.floor(Math.random() * 1000);
        const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");

        // Catat ke riwayat keluar
        sheetKeluar.appendRow([newId, dateStr, data.namaObat, jumlahKeluar, data.sumberDana, data.unitTujuan]);

        // Potong stok di inventori
        for (let i = 1; i < rowsInventori.length; i++) {
            if (String(rowsInventori[i][0]).trim() === String(data.idObat).trim()) {
                const isAPBD = data.sumberDana === 'APBD';
                const colIndex = isAPBD ? 4 : 5;

                const currentStok = parseInt(rowsInventori[i][colIndex - 1]) || 0;
                const resultStok = Math.max(0, currentStok - jumlahKeluar);
                sheetInventori.getRange(i + 1, colIndex).setValue(resultStok);
                rowsInventori[i][colIndex - 1] = resultStok;

                // Update Total (Column F = 6)
                const stokAPBD = parseInt(rowsInventori[i][3]) || 0;
                const stokJKN = parseInt(rowsInventori[i][4]) || 0;
                sheetInventori.getRange(i + 1, 6).setValue(stokAPBD + stokJKN);

                break;
            }
        }
    });

    SpreadsheetApp.flush();
    return { success: true, message: 'Stok keluar berhasil dicatat!' };
}

function updateStokKeluar(payloadObj) {
    // payloadObj: { oldIds: [], oldItems: [], newPayload: [] }
    const { oldIds, oldItems, newPayload } = payloadObj;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetKeluar = ss.getSheetByName('Stok Keluar');
    const sheetInventori = ss.getSheetByName('Inventori Obat');

    // 1. Hapus data lama dari riwayat
    const rowsKeluar = sheetKeluar.getDataRange().getValues();
    const targetIds = Array.isArray(oldIds) ? oldIds : [oldIds];
    for (let i = rowsKeluar.length - 1; i >= 1; i--) {
        if (targetIds.includes(rowsKeluar[i][0])) {
            sheetKeluar.deleteRow(i + 1);
        }
    }

    // 2. Kembalikan stok lama ke inventori
    const rowsInventori = sheetInventori.getDataRange().getValues();
    oldItems.forEach(oldItem => {
        const jumlahRefund = parseInt(oldItem.jumlah) || 0;
        if (jumlahRefund <= 0 || !oldItem.namaObat) return;

        for (let i = 1; i < rowsInventori.length; i++) {
            if (String(rowsInventori[i][1]).trim() === String(oldItem.namaObat).trim()) { // Kolom indeks 1 = 'Nama Obat'
                const isAPBD = oldItem.sumberDana === 'APBD';
                const colIndex = isAPBD ? 4 : 5; // D=4, E=5

                const currentStok = parseInt(rowsInventori[i][colIndex - 1]) || 0;
                const resultStok = currentStok + jumlahRefund;
                sheetInventori.getRange(i + 1, colIndex).setValue(resultStok);
                rowsInventori[i][colIndex - 1] = resultStok;

                const stokAPBD = parseInt(rowsInventori[i][3]) || 0;
                const stokJKN = parseInt(rowsInventori[i][4]) || 0;
                sheetInventori.getRange(i + 1, 6).setValue(stokAPBD + stokJKN);
                break;
            }
        }
    });

    SpreadsheetApp.flush();

    // 3. Simpan data baru dengan memanggil saveStokKeluar lagi
    return saveStokKeluar(newPayload);
}

// 5. API: Permintaan Obat (Public)
function submitPermintaan(unitName, obatList) {
    // obatList = [{ namaObat, jumlah }] -> simpan sebagai JSON string
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Permintaan Obat');
    const newId = 'REQ-' + new Date().getTime();
    const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");

    sheet.appendRow([newId, dateStr, unitName, JSON.stringify(obatList), 'Menunggu', '']);
    return { success: true, message: 'Permintaan berhasil dikirim!' };
}

// 5. API: Data Permintaan (Admin)
function getPermintaanList() {
    return getSheetData('Permintaan Obat').map(item => {
        try {
            item['Detail Obat (JSON)'] = JSON.parse(item['Detail Obat (JSON)']);
        } catch (e) {
            item['Detail Obat (JSON)'] = [];
        }
        return item;
    });
}

function getDashboardStats() {
    const permintaan = getSheetData('Permintaan Obat');
    let pending = 0;
    let selesai = 0;

    permintaan.forEach(p => {
        if (p['Status'] === 'Selesai' || p['Status'] === 'Divalidasi') selesai++;
        else pending++;
    });

    return {
        pending: pending,
        selesai: selesai,
        total: pending + selesai
    };
}

function validasiPermintaan(id, validatedItemsObj, unitTujuan) {
    // validatedItemsObj = [{ idObat, namaObat, satuan, jumlah, pemberian, sumberDana }]
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetPermintaan = ss.getSheetByName('Permintaan Obat');
    const sheetInventori = ss.getSheetByName('Inventori Obat');
    const sheetKeluar = ss.getSheetByName('Stok Keluar');

    const reqRows = sheetPermintaan.getDataRange().getValues();
    const invRows = sheetInventori.getDataRange().getValues();
    const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");

    // 1. Potong Stok Inventori & Catat Stok Keluar
    validatedItemsObj.forEach(item => {
        const jumlahDiberikan = parseInt(item.pemberian) || 0;
        if (jumlahDiberikan > 0 && item.idObat) {

            // Catat ke Sheet Stok Keluar
            const newIdKeluar = 'OUT-' + new Date().getTime() + Math.floor(Math.random() * 1000);
            sheetKeluar.appendRow([newIdKeluar, dateStr, item.namaObat, jumlahDiberikan, item.sumberDana, unitTujuan]);

            // Potong Stok
            for (let i = 1; i < invRows.length; i++) {
                if (invRows[i][0] == item.idObat) {
                    const isAPBD = item.sumberDana === 'APBD';
                    const colIndex = isAPBD ? 4 : 5; // Column D (4) for APBD, E (5) for JKN

                    const currentStokSource = parseInt(invRows[i][colIndex - 1]) || 0;
                    const resultStok = Math.max(0, currentStokSource - jumlahDiberikan);

                    sheetInventori.getRange(i + 1, colIndex).setValue(resultStok);
                    invRows[i][colIndex - 1] = resultStok;

                    // Update Total Column (F = 6)
                    const stokAPBD = parseInt(invRows[i][3]) || 0;
                    const stokJKN = parseInt(invRows[i][4]) || 0;
                    sheetInventori.getRange(i + 1, 6).setValue(stokAPBD + stokJKN);

                    break;
                }
            }
        }
    });

    // 2. Update Status Permintaan
    for (let i = 1; i < reqRows.length; i++) {
        if (reqRows[i][0] == id) {
            sheetPermintaan.getRange(i + 1, 4).setValue(JSON.stringify(validatedItemsObj));
            sheetPermintaan.getRange(i + 1, 5).setValue('Selesai');
            return { success: true, message: 'Permintaan divaildasi, stok dipotong!' };
        }
    }
    return { success: false, message: 'ID Permintaan tidak ditemukan.' };
}

function selesaikanPermintaan(id) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Permintaan Obat');
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] == id) {
            sheet.getRange(i + 1, 5).setValue('Selesai');
            return { success: true, message: 'Status permintaan diubah menjadi Selesai!' };
        }
    }
}

// 7. API: Authentikasi & User Management
function doLogin(username, password) {
    const users = getSheetData('Users');

    // Check if sheet Users is empty/missing, fallback to hardcode if needed
    if (users.length === 0 && username === 'admin' && password === 'admin123') {
        return { success: true, message: 'Login berhasil (fallback)', token: 'ADMIN_TOKEN_999', role: 'admin', nama: 'Administrator' };
    }

    for (let i = 0; i < users.length; i++) {
        const u = users[i];
        if (String(u['Username']).trim() === String(username).trim() && String(u['Password']) === String(password)) {
            // Kita gunakan username sebagai token sederhana sementara
            const userToken = Utilities.base64Encode(u['Username'] + '|' + new Date().getTime());
            return {
                success: true,
                message: 'Login berhasil',
                token: userToken,
                username: u['Username'],
                role: u['Role'] || 'user',
                nama: u['Nama Lengkap'] || username,
                aksesMenu: u['Akses Menu'] || '' // JSON string atau CSV dari ID Menu
            };
        }
    }
    return { success: false, message: 'Username atau password salah!' };
}

function saveUser(currentUser, userData) {
    // userData format: { username, password, nama, role, isNew, oldUsername }
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
    const rows = sheet.getDataRange().getValues();

    // Check duplicate username if new or if username changed
    if (userData.isNew || (userData.oldUsername && userData.username !== userData.oldUsername)) {
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0]).toLowerCase().trim() === String(userData.username).toLowerCase().trim()) {
                return { success: false, message: 'Username sudah digunakan!' };
            }
        }
    }

    if (userData.isNew) {
        if (!userData.password) return { success: false, message: 'Password harus diisi untuk user baru' };
        sheet.appendRow([userData.username.trim(), userData.password, userData.nama, userData.role || 'user', userData.aksesMenu || '']);
        return { success: true, message: 'User berhasil ditambahkan' };
    } else {
        // Edit User
        for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][0]).trim() === String(userData.oldUsername || userData.username).trim()) {
                // If password provided, update it. If empty, keep old.
                const newPass = userData.password ? userData.password : rows[i][1];

                sheet.getRange(i + 1, 1, 1, 5).setValues([[
                    userData.username.trim(),
                    newPass,
                    userData.nama,
                    userData.role || rows[i][3], // If current user changes own pass, don't change role silently
                    userData.aksesMenu || '' // Save menu permissions
                ]]);
                return { success: true, message: 'Data user berhasil diupdate' };
            }
        }
    }
    return { success: false, message: 'User tidak ditemukan' };
}

function changeOwnPassword(username, oldPassword, newPassword) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
    const rows = sheet.getDataRange().getValues();

    for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === String(username).trim()) {
            if (String(rows[i][1]) !== String(oldPassword)) {
                return { success: false, message: 'Password lama tidak cocok!' };
            }
            sheet.getRange(i + 1, 2).setValue(newPassword);
            return { success: true, message: 'Password Anda berhasil diubah' };
        }
    }
    return { success: false, message: 'User tidak valid' };
}

function deleteUser(usernameToDelete, currentOnlineUsername) {
    if (String(usernameToDelete).trim() === String(currentOnlineUsername).trim()) {
        return { success: false, message: 'Anda tidak dapat menghapus akun yang sedang Anda gunakan saat ini.' };
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === String(usernameToDelete).trim()) {
            sheet.deleteRow(i + 1);
            return { success: true, message: 'User berhasil dihapus' };
        }
    }
    return { success: false, message: 'User tidak ditemukan.' };
}

// 8. API: Custom Menu Sidebar
function getCustomMenus() {
    return getSheetData('CustomMenus');
}

function saveMenu(data) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('CustomMenus');
    if (data.id) {
        const rows = sheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
            if (rows[i][0] == data.id) {
                sheet.getRange(i + 1, 2, 1, 3).setValues([[data.nama, data.icon, data.link]]);
                return { success: true };
            }
        }
    } else {
        const newId = 'MENU-' + new Date().getTime();
        sheet.appendRow([newId, data.nama, data.icon, data.link]);
        return { success: true };
    }
}

function deleteMenu(id) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('CustomMenus');
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] == id) {
            sheet.deleteRow(i + 1);
            return { success: true };
        }
    }
}

// 9. API: Informasi Dashboard
function getInformasiList() {
    return getSheetData('Informasi');
}

function saveInformasi(data) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Informasi');
    const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd MMM yyyy");
    if (data.id) {
        const rows = sheet.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) {
            if (rows[i][0] == data.id) {
                // Keep old date or update? Let's keep data.tanggal if we want to freeze it, or update it. In the UI we'll just pass data.tanggal or leave it.
                sheet.getRange(i + 1, 2, 1, 3).setValues([[data.tanggal || dateStr, data.judul, data.isi]]);
                return { success: true };
            }
        }
    } else {
        const newId = 'INFO-' + new Date().getTime();
        sheet.appendRow([newId, dateStr, data.judul, data.isi]);
        return { success: true };
    }
}

function deleteInformasi(id) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Informasi');
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] == id) {
            sheet.deleteRow(i + 1);
            return { success: true };
        }
    }
}
