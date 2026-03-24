// ==================== KONFIGURASI ====================
const SPREADSHEET_ID = 'wajib di ganti';// <<< GANTI DENGAN ID SPREADSHEET ANDA
const DRIVE_FOLDER_ID = 'wajib di ganti'; // <<< GANTI DENGAN ID FOLDER GOOGLE DRIVE ANDA



function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// ==================== INITIALIZE SHEETS ====================
/**
 * Fungsi untuk membuat sheet dan mengisi data sampel
 * Jalankan fungsi ini HANYA SEKALI saat pertama kali setup
 */
function initializeSheets() {
  const ss = getSpreadsheet();
  
  // ========== SHEET USERS ==========
  let usersSheet = ss.getSheetByName('Users');
  if (usersSheet) {
    ss.deleteSheet(usersSheet);
  }
  usersSheet = ss.insertSheet('Users');
  
  // Header
  usersSheet.getRange('A1:D1').setValues([['email', 'password', 'role', 'nama']]);
  usersSheet.getRange('A1:D1').setFontWeight('bold').setBackground('#1e40af').setFontColor('#ffffff');
  
  // Data sampel
  const usersData = [
    ['admin@perpus.com', 'admin123', 'Admin', 'Administrator Perpustakaan'],
    ['guru@sekolah.com', 'guru123', 'Admin', 'Ibu Siti Rahayu'],
    ['siswa1@sekolah.com', 'siswa123', 'Siswa', 'Ahmad Rizki Maulana'],
    ['siswa2@sekolah.com', 'siswa123', 'Siswa', 'Siti Nurhaliza'],
    ['siswa3@sekolah.com', 'siswa123', 'Siswa', 'Budi Santoso'],
    ['siswa4@sekolah.com', 'siswa123', 'Siswa', 'Dewi Lestari'],
    ['siswa5@sekolah.com', 'siswa123', 'Siswa', 'Rian Pratama']
  ];
  usersSheet.getRange(2, 1, usersData.length, 4).setValues(usersData);
  usersSheet.setFrozenRows(1);
  usersSheet.autoResizeColumns(1, 4);
  
  // ========== SHEET BOOKS ==========
  let booksSheet = ss.getSheetByName('Books');
  if (booksSheet) {
    ss.deleteSheet(booksSheet);
  }
  booksSheet = ss.insertSheet('Books');
  
  // Header
  booksSheet.getRange('A1:E1').setValues([['id', 'judul', 'penulis', 'stok', 'coverURL']]);
  booksSheet.getRange('A1:E1').setFontWeight('bold').setBackground('#1e40af').setFontColor('#ffffff');
  
  // Data sampel
  const booksData = [
    ['BK001', 'Laskar Pelangi', 'Andrea Hirata', 8, 'https://images.tokopedia.net/img/cache/500-square/VqbcmM/2021/5/28/d7e6c0e5-c6e7-4e7e-8e0d-0e5c7f4d6e7d.jpg'],
    ['BK002', 'Bumi Manusia', 'Pramoedya Ananta Toer', 5, 'https://cdn.gramedia.com/uploads/items/9789799731234.jpg'],
    ['BK003', 'Sang Pemimpi', 'Andrea Hirata', 6, 'https://cdn.gramedia.com/uploads/items/Sang_Pemimpi.jpg'],
    ['BK004', 'Negeri 5 Menara', 'Ahmad Fuadi', 7, 'https://cdn.gramedia.com/uploads/items/9786020331188_Negeri-5-Menara.jpg'],
    ['BK005', 'Perahu Kertas', 'Dee Lestari', 4, 'https://cdn.gramedia.com/uploads/items/9786024246945_Perahu-Kertas.jpg'],
    ['BK006', 'Ronggeng Dukuh Paruk', 'Ahmad Tohari', 5, 'https://cdn.gramedia.com/uploads/items/9789799101488.jpg'],
    ['BK007', 'Ayat-Ayat Cinta', 'Habiburrahman El Shirazy', 10, 'https://cdn.gramedia.com/uploads/items/9789793062792.jpg'],
    ['BK008', 'Saman', 'Ayu Utami', 3, 'https://cdn.gramedia.com/uploads/items/9786024803520.jpg'],
    ['BK009', 'Pulang', 'Leila S. Chudori', 6, 'https://cdn.gramedia.com/uploads/items/9786024246037.jpg'],
    ['BK010', 'Cantik Itu Luka', 'Eka Kurniawan', 4, 'https://cdn.gramedia.com/uploads/items/9786024246105.jpg'],
    ['BK011', 'The Da Vinci Code', 'Dan Brown', 5, 'https://cdn.gramedia.com/uploads/items/9780307474278.jpg'],
    ['BK012', 'Harry Potter and the Philosopher Stone', 'J.K. Rowling', 8, 'https://cdn.gramedia.com/uploads/items/9781408855652.jpg'],
    ['BK013', 'The Alchemist', 'Paulo Coelho', 7, 'https://cdn.gramedia.com/uploads/items/9780062315007.jpg'],
    ['BK014', '1984', 'George Orwell', 6, 'https://cdn.gramedia.com/uploads/items/9780451524935.jpg'],
    ['BK015', 'To Kill a Mockingbird', 'Harper Lee', 5, 'https://cdn.gramedia.com/uploads/items/9780061120084.jpg']
  ];
  booksSheet.getRange(2, 1, booksData.length, 5).setValues(booksData);
  booksSheet.setFrozenRows(1);
  booksSheet.autoResizeColumns(1, 5);
  
  // ========== SHEET BORROW ==========
  let borrowSheet = ss.getSheetByName('Borrow');
  if (borrowSheet) {
    ss.deleteSheet(borrowSheet);
  }
  borrowSheet = ss.insertSheet('Borrow');
  
  // Header
  borrowSheet.getRange('A1:G1').setValues([['id', 'siswa', 'bukuId', 'judulBuku', 'tanggalPinjam', 'tanggalKembali', 'status']]);
  borrowSheet.getRange('A1:G1').setFontWeight('bold').setBackground('#1e40af').setFontColor('#ffffff');
  
  // Data sampel peminjaman
  const today = new Date();
  const yesterday = new Date(today);
  yesterday.setDate(yesterday.getDate() - 1);
  const twoDaysAgo = new Date(today);
  twoDaysAgo.setDate(twoDaysAgo.getDate() - 2);
  const threeDaysAgo = new Date(today);
  threeDaysAgo.setDate(threeDaysAgo.getDate() - 3);
  const weekAgo = new Date(today);
  weekAgo.setDate(weekAgo.getDate() - 7);
  
  const borrowData = [
    ['BR001', 'siswa1@sekolah.com', 'BK001', 'Laskar Pelangi', Utilities.formatDate(threeDaysAgo, Session.getScriptTimeZone(), 'dd/MM/yyyy'), '', 'Pending'],
    ['BR002', 'siswa2@sekolah.com', 'BK002', 'Bumi Manusia', Utilities.formatDate(twoDaysAgo, Session.getScriptTimeZone(), 'dd/MM/yyyy'), '', 'Approved'],
    ['BR003', 'siswa3@sekolah.com', 'BK003', 'Sang Pemimpi', Utilities.formatDate(yesterday, Session.getScriptTimeZone(), 'dd/MM/yyyy'), '', 'Pending'],
    ['BR004', 'siswa1@sekolah.com', 'BK004', 'Negeri 5 Menara', Utilities.formatDate(weekAgo, Session.getScriptTimeZone(), 'dd/MM/yyyy'), Utilities.formatDate(yesterday, Session.getScriptTimeZone(), 'dd/MM/yyyy'), 'Returned'],
    ['BR005', 'siswa4@sekolah.com', 'BK005', 'Perahu Kertas', Utilities.formatDate(twoDaysAgo, Session.getScriptTimeZone(), 'dd/MM/yyyy'), '', 'Approved'],
    ['BR006', 'siswa5@sekolah.com', 'BK007', 'Ayat-Ayat Cinta', Utilities.formatDate(today, Session.getScriptTimeZone(), 'dd/MM/yyyy'), '', 'Pending']
  ];
  borrowSheet.getRange(2, 1, borrowData.length, 7).setValues(borrowData);
  borrowSheet.setFrozenRows(1);
  borrowSheet.autoResizeColumns(1, 7);
  
  // Pindahkan sheet ke urutan yang benar
  ss.setActiveSheet(usersSheet);
  ss.moveActiveSheet(1);
  ss.setActiveSheet(booksSheet);
  ss.moveActiveSheet(2);
  ss.setActiveSheet(borrowSheet);
  ss.moveActiveSheet(3);
  
  // Hapus sheet default jika ada
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 3) {
    ss.deleteSheet(defaultSheet);
  }
  
  Logger.log('✅ INISIALISASI BERHASIL!');
  Logger.log('Sheet Users, Books, dan Borrow telah dibuat dengan data sampel.');
  Logger.log('');
  Logger.log('Login Admin:');
  Logger.log('• Email: admin@perpus.com');
  Logger.log('• Password: admin123');
  Logger.log('');
  Logger.log('Login Siswa:');
  Logger.log('• Email: siswa1@sekolah.com');
  Logger.log('• Password: siswa123');
  Logger.log('');
  Logger.log('Silakan deploy aplikasi sebagai Web App!');
  
  return 'Inisialisasi berhasil! Lihat log untuk detail.';
}

// ==================== RENDER HTML ====================
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Perpustakaan Digital')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0")
    .setFaviconUrl('https://w7.pngwing.com/pngs/184/833/png-transparent-exam-test-checklist-online-learning-education-online-document-online-learning-icon.png');
}

// ==================== AUTENTIKASI ====================
function login(email, password) {
  const ss = getSpreadsheet();
  const usersSheet = ss.getSheetByName('Users');
  const data = usersSheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email && data[i][1] === password) {
      return {
        success: true,
        user: {
          email: data[i][0],
          role: data[i][2],
          nama: data[i][3]
        }
      };
    }
  }
  
  return { success: false, message: 'Email atau password salah' };
}

// ==================== FUNGSI BUKU ====================
function getBooks() {
  const ss = getSpreadsheet();
  const booksSheet = ss.getSheetByName('Books');
  const data = booksSheet.getDataRange().getValues();
  const books = [];
  
  for (let i = 1; i < data.length; i++) {
    books.push({
      id: data[i][0],
      judul: data[i][1],
      penulis: data[i][2],
      stok: data[i][3],
      coverURL: data[i][4]
    });
  }
  
  return books;
}

// --- FUNGSI BANTUAN UNTUK UPLOAD KE DRIVE ---
function processFileUpload(fileData) {
  try {
    let folder;
    if (DRIVE_FOLDER_ID) {
      try {
        folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
      } catch (e) {
        folder = DriveApp.getRootFolder();
      }
    } else {
      folder = DriveApp.getRootFolder();
    }

    const contentType = fileData.mimeType;
    const check = contentType.split('/');
    if (check[0] !== 'image') {
      throw new Error('File harus berupa gambar');
    }

    // Decode base64 string ke blob
    const decoded = Utilities.base64Decode(fileData.data);
    const blob = Utilities.newBlob(decoded, contentType, fileData.fileName);
    
    // Simpan file ke Drive
    const file = folder.createFile(blob);
    
    // PENTING: Set permission agar gambar bisa dilihat di tag <img> HTML
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // Mengembalikan URL yang bisa di-render oleh tag <img>
    return "https://lh3.googleusercontent.com/d/" + file.getId();
    
  } catch (error) {
    throw new Error('Gagal upload gambar: ' + error.toString());
  }
}

// --- MODIFIKASI FUNGSI ADD BOOK ---
function addBook(judul, penulis, stok, coverURL, fileData) {
  const ss = getSpreadsheet();
  const booksSheet = ss.getSheetByName('Books');
  
  // Jika ada file yang diupload, proses upload dulu
  let finalCoverURL = coverURL;
  if (fileData && fileData.data) {
    finalCoverURL = processFileUpload(fileData);
  } else if (!finalCoverURL) {
    // Default image jika tidak ada URL dan tidak ada upload
    finalCoverURL = 'https://via.placeholder.com/200x300/667eea/ffffff?text=No+Cover'; 
  }

  const lastRow = booksSheet.getLastRow();
  // Generate ID unik yang lebih aman
  const newId = 'BK' + (lastRow + Math.floor(Math.random() * 1000)).toString().padStart(3, '0');
  
  booksSheet.appendRow([newId, judul, penulis, stok, finalCoverURL]);
  return { success: true, message: 'Buku berhasil ditambahkan' };
}

// --- MODIFIKASI FUNGSI UPDATE BOOK ---
function updateBook(id, judul, penulis, stok, coverURL, fileData) {
  const ss = getSpreadsheet();
  const booksSheet = ss.getSheetByName('Books');
  const data = booksSheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      
      // Logika URL Gambar:
      // 1. Jika ada upload baru (fileData), pakai itu.
      // 2. Jika tidak ada upload, tapi ada coverURL (dari input hidden/text), pakai itu (url lama).
      let finalCoverURL = coverURL;
      
      if (fileData && fileData.data) {
        finalCoverURL = processFileUpload(fileData);
      }
      
      booksSheet.getRange(i + 1, 2, 1, 4).setValues([[judul, penulis, stok, finalCoverURL]]);
      return { success: true, message: 'Buku berhasil diupdate' };
    }
  }
  
  return { success: false, message: 'Buku tidak ditemukan' };
}
function deleteBook(id) {
  const ss = getSpreadsheet();
  const booksSheet = ss.getSheetByName('Books');
  const data = booksSheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      booksSheet.deleteRow(i + 1);
      return { success: true, message: 'Buku berhasil dihapus' };
    }
  }
  
  return { success: false, message: 'Buku tidak ditemukan' };
}

// ==================== FUNGSI SISWA ====================
function getStudents() {
  const ss = getSpreadsheet();
  const usersSheet = ss.getSheetByName('Users');
  const data = usersSheet.getDataRange().getValues();
  const students = [];
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][2] === 'Siswa') {
      students.push({
        email: data[i][0],
        nama: data[i][3]
      });
    }
  }
  
  return students;
}

function addStudent(email, password, nama) {
  const ss = getSpreadsheet();
  const usersSheet = ss.getSheetByName('Users');
  
  usersSheet.appendRow([email, "'" + password, 'Siswa', nama]);
  return { success: true, message: 'Siswa berhasil ditambahkan' };
}

function updateStudent(oldEmail, newEmail, password, nama) {
  const ss = getSpreadsheet();
  const usersSheet = ss.getSheetByName('Users');
  const data = usersSheet.getDataRange().getValues();
  let studentFound = false;

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === oldEmail && data[i][2] === 'Siswa') {
      // Update nama dan password jika ada
      if (password) {
        usersSheet.getRange(i + 1, 2).setValue("'" + password);
      }
      usersSheet.getRange(i + 1, 4).setValue(nama);
      
      // Jika email juga diubah, panggil fungsi terpisah
      if (oldEmail !== newEmail) {
        updateStudentEmail(oldEmail, newEmail);
      }
      
      studentFound = true;
      return { success: true, message: 'Data siswa berhasil diupdate' };
    }
  }
  
  if (!studentFound) {
    return { success: false, message: 'Siswa tidak ditemukan' };
  }
}

function updateStudentEmail(oldEmail, newEmail) {
  const ss = getSpreadsheet();
  const usersSheet = ss.getSheetByName('Users');
  const borrowSheet = ss.getSheetByName('Borrow');

  // 1. Update di Sheet Users
  const usersData = usersSheet.getDataRange().getValues();
  for (let i = 1; i < usersData.length; i++) {
    if (usersData[i][0] === oldEmail && usersData[i][2] === 'Siswa') {
      usersSheet.getRange(i + 1, 1).setValue(newEmail);
      break;
    }
  }

  // 2. Update di Sheet Borrow
  const borrowData = borrowSheet.getDataRange().getValues();
  for (let i = 1; i < borrowData.length; i++) {
    if (borrowData[i][1] === oldEmail) {
      borrowSheet.getRange(i + 1, 2).setValue(newEmail);
    }
  }
}

function deleteStudent(email) {
  const ss = getSpreadsheet();
  const usersSheet = ss.getSheetByName('Users');
  const data = usersSheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === email && data[i][2] === 'Siswa') {
      usersSheet.deleteRow(i + 1);
      return { success: true, message: 'Siswa berhasil dihapus' };
    }
  }
  
  return { success: false, message: 'Siswa tidak ditemukan' };
}

// ==================== FUNGSI PEMINJAMAN ====================
function borrowBook(siswa, bukuId) {
  const ss = getSpreadsheet();
  const borrowSheet = ss.getSheetByName('Borrow');
  const booksSheet = ss.getSheetByName('Books');
  
  // Cek stok buku
  const booksData = booksSheet.getDataRange().getValues();
  let bookFound = false;
  let bookTitle = '';
  
  for (let i = 1; i < booksData.length; i++) {
    if (booksData[i][0] === bukuId) {
      bookFound = true;
      bookTitle = booksData[i][1];
      if (booksData[i][3] <= 0) {
        return { success: false, message: 'Stok buku tidak tersedia' };
      }
      break;
    }
  }
  
  if (!bookFound) {
    return { success: false, message: 'Buku tidak ditemukan' };
  }
  
  const lastRow = borrowSheet.getLastRow();
  const newId = 'BR' + (lastRow).toString().padStart(3, '0');
  const today = new Date();
  
  borrowSheet.appendRow([
    newId,
    siswa,
    bukuId,
    bookTitle,
    Utilities.formatDate(today, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
    '',
    'Pending'
  ]);
  
  return { success: true, message: 'Pengajuan peminjaman berhasil diajukan' };
}

function getBorrowHistory(email, role) {
  const ss = getSpreadsheet();
  const borrowSheet = ss.getSheetByName('Borrow');
  const data = borrowSheet.getDataRange().getDisplayValues();
  const history = [];
  
  for (let i = 1; i < data.length; i++) {
    if (role === 'Siswa' && data[i][1] !== email) continue;
    
    history.push({
      id: data[i][0],
      siswa: data[i][1],
      bukuId: data[i][2],
      judulBuku: data[i][3],
      tanggalPinjam: data[i][4],
      tanggalKembali: data[i][5],
      status: data[i][6]
    });
  }
  
  return history;
}

function approveBorrow(borrowId) {
  const ss = getSpreadsheet();
  const borrowSheet = ss.getSheetByName('Borrow');
  const booksSheet = ss.getSheetByName('Books');
  const data = borrowSheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === borrowId) {
      const bukuId = data[i][2];
      
      // Kurangi stok buku
      const booksData = booksSheet.getDataRange().getValues();
      for (let j = 1; j < booksData.length; j++) {
        if (booksData[j][0] === bukuId) {
          const currentStok = booksData[j][3];
          booksSheet.getRange(j + 1, 4).setValue(currentStok - 1);
          break;
        }
      }
      
      borrowSheet.getRange(i + 1, 7).setValue('Approved');
      return { success: true, message: 'Peminjaman disetujui' };
    }
  }
  
  return { success: false, message: 'Data peminjaman tidak ditemukan' };
}

function rejectBorrow(borrowId) {
  const ss = getSpreadsheet();
  const borrowSheet = ss.getSheetByName('Borrow');
  const data = borrowSheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === borrowId) {
      borrowSheet.getRange(i + 1, 7).setValue('Rejected');
      return { success: true, message: 'Peminjaman ditolak' };
    }
  }
  
  return { success: false, message: 'Data peminjaman tidak ditemukan' };
}

function returnBook(borrowId) {
  const ss = getSpreadsheet();
  const borrowSheet = ss.getSheetByName('Borrow');
  const booksSheet = ss.getSheetByName('Books');
  const data = borrowSheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === borrowId) {
      const bukuId = data[i][2];
      const today = new Date();
      
      // Tambah stok buku
      const booksData = booksSheet.getDataRange().getValues();
      for (let j = 1; j < booksData.length; j++) {
        if (booksData[j][0] === bukuId) {
          const currentStok = booksData[j][3];
          booksSheet.getRange(j + 1, 4).setValue(currentStok + 1);
          break;
        }
      }
      
      borrowSheet.getRange(i + 1, 6).setValue(Utilities.formatDate(today, Session.getScriptTimeZone(), 'dd/MM/yyyy'));
      borrowSheet.getRange(i + 1, 7).setValue('Returned');
      return { success: true, message: 'Buku berhasil dikembalikan' };
    }
  }
  
  return { success: false, message: 'Data peminjaman tidak ditemukan' };
}

// ==================== STATISTIK ====================
function getStatistics() {
  const ss = getSpreadsheet();
  const booksSheet = ss.getSheetByName('Books');
  const borrowSheet = ss.getSheetByName('Borrow');
  const usersSheet = ss.getSheetByName('Users');
  
  const booksData = booksSheet.getDataRange().getValues();
  const borrowData = borrowSheet.getDataRange().getDisplayValues();
  const usersData = usersSheet.getDataRange().getValues();

  let totalBooks = booksData.length - 1;
  let totalStok = 0;
  for (let i = 1; i < booksData.length; i++) {
    totalStok += booksData[i][3];
  }

  let totalStudents = 0;
  for (let i = 1; i < usersData.length; i++) {
    if (usersData[i][2] === 'Siswa') {
      totalStudents++;
    }
  }
  
  let pending = 0;
  let waitingReturn = 0;
  let returned = 0;
  let rejected = 0;
  
  for (let i = 1; i < borrowData.length; i++) {
    const status = borrowData[i][6];
    if (status === 'Approved') {
      waitingReturn++;
    } else if (status === 'Pending') {
      pending++;
    } else if (status === 'Returned') {
      returned++;
    } else if (status === 'Rejected') {
      rejected++;
    }
  }
  
  return {
    totalBooks: totalBooks,
    totalStok: totalStok,
    totalStudents: totalStudents,
    pending: pending,
    waitingReturn: waitingReturn,
    returned: returned,
    rejected: rejected
  };
}

// ==================== FUNGSI OTORISASI ====================
/**
 * Jalankan fungsi ini sekali dari editor Apps Script untuk memberikan izin akses ke Google Drive.
 */
function authorizeDrive() {
  try {
    DriveApp.getRootFolder();
    Logger.log('✅ Otorisasi Google Drive berhasil!');
  } catch (e) {
    Logger.log('🛑 Gagal memberikan otorisasi: ' + e.toString());
    Logger.log('Silakan jalankan fungsi ini lagi dan pastikan Anda menyetujui semua izin yang diminta.');
  }
}
