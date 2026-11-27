// ============================================================================
// APLIKASI MONITORING DAN EVALUASI (MONEV) TERPADU JENJANG SMP
// Backend Google Apps Script (Kode.gs) - Integrasi Database Google Sheets
// ============================================================================

const SHEET_REKAP = "Database_Monev_Rekap";
const SHEET_DETAIL = "Database_Monev_Detail_JSON";

// Menjalankan aplikasi web saat URL Web App diakses langsung
function doGet(e) {
  ensureSheetsExist();
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Instrumen Monev Terpadu SMP — Kemendikdasmen")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

// Menerima pengiriman data (POST) dari halaman GitHub Pages
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body && body.action === "save" && body.payload) {
      const result = saveMonevToDatabase(body.payload);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: "Format request tidak valid."
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: "Error doPost: " + err.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// Memastikan sheet database dan header kolom sudah tersedia secara otomatis
function ensureSheetsExist() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Sheet Rekapitulasi Utama
  let sheetRekap = ss.getSheetByName(SHEET_REKAP);
  if (!sheetRekap) {
    sheetRekap = ss.insertSheet(SHEET_REKAP);
    const headersRekap = [
      "ID_Monev",
      "Waktu_Simpan",
      "Jenis_Instrumen",
      "Nama_Sekolah",
      "NPSN",
      "Kecamatan",
      "Nama_Kepala_Sekolah",
      "NIP_Kepala_Sekolah",
      "Jumlah_Kelas_VII",
      "Jumlah_Kelas_VIII",
      "Jumlah_Kelas_IX",
      "Total_Peserta_Didik",
      "Tanggal_Monev",
      "Titi_Mangsa",
      "Nama_Pengawas",
      "NIP_Pengawas",
      "Skor_Dimensi_1",
      "Skor_Dimensi_2",
      "Skor_Dimensi_3",
      "Skor_Dimensi_4",
      "Skor_Dimensi_5",
      "Total_Skor_Diperoleh",
      "Total_Skor_Maksimal",
      "Persentase_Akhir",
      "Kategori_Predikat"
    ];
    sheetRekap.getRange(1, 1, 1, headersRekap.length).setValues([headersRekap]);
    sheetRekap.getRange(1, 1, 1, headersRekap.length)
      .setBackground("#1e3a8a")
      .setFontColor("#ffffff")
      .setFontWeight("bold");
    sheetRekap.setFrozenRows(1);
  }

  // 2. Sheet Detail JSON
  let sheetDetail = ss.getSheetByName(SHEET_DETAIL);
  if (!sheetDetail) {
    sheetDetail = ss.insertSheet(SHEET_DETAIL);
    const headersDetail = [
      "ID_Monev",
      "Waktu_Simpan",
      "Jenis_Instrumen",
      "Nama_Sekolah",
      "Nama_Pengawas",
      "Tanggal_Monev",
      "Persentase_Akhir",
      "Payload_JSON"
    ];
    sheetDetail.getRange(1, 1, 1, headersDetail.length).setValues([headersDetail]);
    sheetDetail.getRange(1, 1, 1, headersDetail.length)
      .setBackground("#0f172a")
      .setFontColor("#ffffff")
      .setFontWeight("bold");
    sheetDetail.setFrozenRows(1);
  }
}

// Menyimpan atau memperbarui data Monev ke Google Sheets
function saveMonevToDatabase(payload) {
  try {
    ensureSheetsExist();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetRekap = ss.getSheetByName(SHEET_REKAP);
    const sheetDetail = ss.getSheetByName(SHEET_DETAIL);

    const now = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
    const idMonev = payload.idMonev && payload.idMonev.trim() !== ""
      ? payload.idMonev.trim()
      : "MNV-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMdd-HHmmss");

    payload.idMonev = idMonev;
    const meta = payload.meta || {};
    const recap = payload.recap || {};

    const rowRekap = [
      idMonev,
      now,
      meta.jenisInstrumen || "",
      meta.namaSekolah || "",
      meta.npsn || "",
      meta.kecamatan || "",
      meta.namaKepsek || "",
      meta.nipKepsek || "",
      Number(meta.jmlVII) || 0,
      Number(meta.jmlVIII) || 0,
      Number(meta.jmlIX) || 0,
      Number(meta.totalSiswa) || 0,
      meta.tanggalMonev || "",
      meta.titiMangsa || "",
      meta.namaPengawas || "",
      meta.nipPengawas || "",
      recap.d1 || "0/0 (0%)",
      recap.d2 || "0/0 (0%)",
      recap.d3 || "0/0 (0%)",
      recap.d4 || "0/0 (0%)",
      recap.d5 || "0/0 (0%)",
      Number(recap.totalObt) || 0,
      Number(recap.totalMax) || 0,
      recap.totalPct || "0,0%",
      recap.predikat || ""
    ];

    const rowDetail = [
      idMonev,
      now,
      meta.jenisInstrumen || "",
      meta.namaSekolah || "",
      meta.namaPengawas || "",
      meta.tanggalMonev || "",
      recap.totalPct || "0,0%",
      JSON.stringify(payload)
    ];

    const existingRekapRow = findRowById(sheetRekap, idMonev);
    if (existingRekapRow > 1) {
      sheetRekap.getRange(existingRekapRow, 1, 1, rowRekap.length).setValues([rowRekap]);
    } else {
      sheetRekap.appendRow(rowRekap);
    }

    const existingDetailRow = findRowById(sheetDetail, idMonev);
    if (existingDetailRow > 1) {
      sheetDetail.getRange(existingDetailRow, 1, 1, rowDetail.length).setValues([rowDetail]);
    } else {
      sheetDetail.appendRow(rowDetail);
    }

    return {
      success: true,
      idMonev: idMonev,
      timestamp: now,
      message: "Data Monev berhasil tersimpan ke Google Sheets!"
    };
  } catch (err) {
    return {
      success: false,
      message: "Gagal menyimpan ke database: " + err.message
    };
  }
}

// Mengambil daftar riwayat Monev dari database
function getHistoryList() {
  try {
    ensureSheetsExist();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetDetail = ss.getSheetByName(SHEET_DETAIL);
    const lastRow = sheetDetail.getLastRow();
    if (lastRow < 2) return [];

    const data = sheetDetail.getRange(2, 1, lastRow - 1, 7).getValues();
    return data.reverse().map(row => ({
      idMonev: row[0],
      waktuSimpan: String(row[1]),
      jenisInstrumen: row[2],
      namaSekolah: row[3] || "(Belum diisi)",
      namaPengawas: row[4] || "-",
      tanggalMonev: row[5] || "-",
      persentaseAkhir: row[6] || "0,0%"
    }));
  } catch (err) {
    throw new Error("Gagal memuat daftar riwayat: " + err.message);
  }
}

// Memuat detail lengkap satu sesi Monev berdasarkan ID_Monev
function loadMonevById(idMonev) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetDetail = ss.getSheetByName(SHEET_DETAIL);
    const rowIdx = findRowById(sheetDetail, idMonev);
    if (rowIdx < 2) {
      return { success: false, message: "Data dengan ID tersebut tidak ditemukan." };
    }
    const jsonString = sheetDetail.getRange(rowIdx, 8).getValue();
    return {
      success: true,
      payload: JSON.parse(jsonString)
    };
  } catch (err) {
    return { success: false, message: "Gagal memuat detail data: " + err.message };
  }
}

// Menghapus record berdasarkan ID_Monev
function deleteMonevById(idMonev) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetRekap = ss.getSheetByName(SHEET_REKAP);
    const sheetDetail = ss.getSheetByName(SHEET_DETAIL);

    const r1 = findRowById(sheetRekap, idMonev);
    if (r1 > 1) sheetRekap.deleteRow(r1);

    const r2 = findRowById(sheetDetail, idMonev);
    if (r2 > 1) sheetDetail.deleteRow(r2);

    return { success: true, message: "Riwayat berhasil dihapus dari database." };
  } catch (err) {
    return { success: false, message: "Gagal menghapus data: " + err.message };
  }
}

// Helper mencari nomor baris berdasarkan kolom A (ID_Monev)
function findRowById(sheet, idValue) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(idValue).trim()) {
      return i + 2;
    }
  }
  return -1;
}
