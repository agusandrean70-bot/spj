/**
 * BACKEND SISTEM SPJ KEGIATAN DANA BOSP
 * Standar Format Disdikpora Provinsi Bali - SMA Negeri 1 Banjar
 */

const FOLDER_NAME = "ARSIP_FOTO_SPJ_BOSP";

// Jalankan fungsi ini SEKALI saat pertama kali setup untuk membuat struktur Sheet & Folder Drive
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Sheet Pengaturan Sekolah & Pejabat (Diedit manual oleh Admin/Bendahara di Sheet)
  let sheetSet = ss.getSheetByName("Pengaturan");
  if (!sheetSet) {
    sheetSet = ss.insertSheet("Pengaturan");
    sheetSet.appendRow(["Parameter", "Nilai", "Keterangan"]);
    sheetSet.appendRow(["NAMA_PEMDA", "PEMERINTAH PROVINSI BALI", "Kop Baris 1"]);
    sheetSet.appendRow(["NAMA_DINAS", "DINAS PENDIDIKAN KEPEMUDAAN DAN OLAHRAGA", "Kop Baris 2"]);
    sheetSet.appendRow(["NAMA_SEKOLAH", "SMA NEGERI 1 BANJAR", "Kop Baris 3"]);
    sheetSet.appendRow(["ALAMAT_SEKOLAH", "Jl. Raya Banjar, Kec. Banjar, Kab. Buleleng, Bali 81152", "Alamat & Kontak Kop"]);
    sheetSet.appendRow(["TAHUN_ANGGARAN", "2026", "Tahun Anggaran BOSP"]);
    sheetSet.appendRow(["NAMA_KEPSEK", "Nama Kepala Sekolah, S.Pd., M.Pd.", "Diisi manual di sini"]);
    sheetSet.appendRow(["NIP_KEPSEK", "19700101 199512 1 001", "Diisi manual di sini"]);
    sheetSet.appendRow(["NAMA_BENDAHARA", "Nama Bendahara BOSP, S.E.", "Diisi manual di sini"]);
    sheetSet.appendRow(["NIP_BENDAHARA", "19850505 201001 2 002", "Diisi manual di sini"]);
    sheetSet.appendRow(["NAMA_PENGURUS_BARANG", "Nama Pengurus Barang", "Untuk BAST Pengadaan Barang"]);
    sheetSet.appendRow(["NIP_PENGURUS_BARANG", "19880808 201503 1 003", "NIP Pengurus Barang"]);
    sheetSet.getRange("A1:C1").setFontWeight("bold").setBackground("#e2e8f0");
    sheetSet.setColumnWidths(1, 3, 250);
  }

  // 2. Sheet Data_SPJ (Header Kegiatan)
  let sheetSpj = ss.getSheetByName("Data_SPJ");
  if (!sheetSpj) {
    sheetSpj = ss.insertSheet("Data_SPJ");
    sheetSpj.appendRow([
      "ID_SPJ", "Timestamp", "Sumber_Dana", "Kode_Rekening", "Nama_Kegiatan",
      "Nomor_SK", "Tanggal_SK", "Tanggal_Mulai", "Tanggal_Selesai", "Tempat_Kegiatan",
      "Nama_PPTK", "NIP_PPTK", "Jabatan_PPTK", "Nama_Penyedia", "Alamat_Penyedia",
      "Latar_Belakang", "Hasil_Kegiatan", "Total_Bruto", "Total_Pajak", "Total_Netto",
      "Foto_Nota_JSON", "Foto_Dokumentasi_JSON"
    ]);
    sheetSpj.getRange("A1:V1").setFontWeight("bold").setBackground("#dbeafe");
  }

  // 3. Sheet Rincian_Belanja
  let sheetBelanja = ss.getSheetByName("Rincian_Belanja");
  if (!sheetBelanja) {
    sheetBelanja = ss.insertSheet("Rincian_Belanja");
    sheetBelanja.appendRow([
      "ID_SPJ", "No", "Kategori", "Uraian_Item", "Volume", "Satuan",
      "Harga_Satuan", "Jumlah_Bruto", "Jenis_Pajak", "Tarif_Pajak", "Nilai_Pajak", "Jumlah_Netto"
    ]);
    sheetBelanja.getRange("A1:L1").setFontWeight("bold").setBackground("#dcfce7");
  }

  // 4. Sheet Daftar_Penerima (Honor / Uang Saku / Daftar Hadir)
  let sheetPenerima = ss.getSheetByName("Daftar_Penerima");
  if (!sheetPenerima) {
    sheetPenerima = ss.insertSheet("Daftar_Penerima");
    sheetPenerima.appendRow([
      "ID_SPJ", "No", "Nama_Penerima", "NIP_NIK", "Golongan_Status",
      "Jabatan_Peran", "Jumlah_Bruto", "Tarif_PPh21", "Potongan_PPh21", "Jumlah_Diterima"
    ]);
    sheetPenerima.getRange("A1:J1").setFontWeight("bold").setBackground("#fef9c3");
  }

  // Hapus Sheet1 default jika masih kosong
  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  // Buat Folder Google Drive untuk Arsip Foto
  getOrCreateFolder_(FOLDER_NAME);
  Logger.log("Setup Database SPJ BOSP Selesai!");
}

function getOrCreateFolder_(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(folderName);
}

// Endpoint GET: Mengambil Pengaturan & Daftar Riwayat SPJ
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "init";
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "init") {
      const settings = getSettings_(ss);
      const listSpj = getAllSpj_(ss);
      return jsonResponse_({ status: "success", settings: settings, list: listSpj });
    }

    if (action === "detail" && e.parameter.id) {
      const detail = getSpjDetail_(ss, e.parameter.id);
      return jsonResponse_({ status: "success", data: detail });
    }

    return jsonResponse_({ status: "error", message: "Action tidak dikenali" });
  } catch (err) {
    return jsonResponse_({ status: "error", message: err.toString() });
  }
}

// Endpoint POST: Menyimpan / Update / Hapus SPJ & Upload Foto ke Drive
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action || "save";
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "delete" && payload.id) {
      deleteSpjById_(ss, payload.id);
      return jsonResponse_({ status: "success", message: "Data SPJ berhasil dihapus" });
    }

    if (action === "save") {
      const data = payload.data;
      const isEdit = Boolean(data.id_spj);
      const spjId = isEdit ? data.id_spj : "SPJ-" + Utilities.formatDate(new Date(), "Asia/Makassar", "yyyyMMdd-HHmmss");

      if (isEdit) {
        deleteSpjById_(ss, spjId);
      }

      // Proses Upload Foto Base64 ke Google Drive jika ada foto baru
      const folder = getOrCreateFolder_(FOLDER_NAME);
      const savedNota = processPhotos_(data.foto_nota || [], folder, spjId + "_NOTA");
      const savedDok = processPhotos_(data.foto_dokumentasi || [], folder, spjId + "_DOK");

      // 1. Simpan ke Data_SPJ
      const sheetSpj = ss.getSheetByName("Data_SPJ");
      sheetSpj.appendRow([
        spjId,
        new Date(),
        data.sumber_dana || "BOSP Reguler",
        data.kode_rekening || "",
        data.nama_kegiatan || "",
        data.nomor_sk || "",
        data.tanggal_sk || "",
        data.tanggal_mulai || "",
        data.tanggal_selesai || "",
        data.tempat_kegiatan || "",
        data.nama_pptk || "",
        data.nip_pptk || "",
        data.jabatan_pptk || "",
        data.nama_penyedia || "",
        data.alamat_penyedia || "",
        data.latar_belakang || "",
        data.hasil_kegiatan || "",
        Number(data.total_bruto || 0),
        Number(data.total_pajak || 0),
        Number(data.total_netto || 0),
        JSON.stringify(savedNota),
        JSON.stringify(savedDok)
      ]);

      // 2. Simpan ke Rincian_Belanja
      const sheetBelanja = ss.getSheetByName("Rincian_Belanja");
      (data.rincian_belanja || []).forEach((item, idx) => {
        sheetBelanja.appendRow([
          spjId,
          idx + 1,
          item.kategori || "",
          item.uraian || "",
          Number(item.volume || 0),
          item.satuan || "",
          Number(item.harga_satuan || 0),
          Number(item.jumlah_bruto || 0),
          item.jenis_pajak || "Bebas Pajak",
          Number(item.tarif_pajak || 0),
          Number(item.nilai_pajak || 0),
          Number(item.jumlah_netto || 0)
        ]);
      });

      // 3. Simpan ke Daftar_Penerima
      const sheetPenerima = ss.getSheetByName("Daftar_Penerima");
      (data.daftar_penerima || []).forEach((p, idx) => {
        sheetPenerima.appendRow([
          spjId,
          idx + 1,
          p.nama || "",
          p.nip_nik || "",
          p.golongan || "",
          p.jabatan || "",
          Number(p.bruto || 0),
          Number(p.tarif_pph21 || 0),
          Number(p.potongan_pph21 || 0),
          Number(p.diterima || 0)
        ]);
      });

      return jsonResponse_({
        status: "success",
        id_spj: spjId,
        foto_nota: savedNota,
        foto_dokumentasi: savedDok,
        message: "SPJ berhasil disimpan ke Google Sheets & Drive!"
      });
    }

    return jsonResponse_({ status: "error", message: "Action POST tidak valid" });
  } catch (err) {
    return jsonResponse_({ status: "error", message: err.toString() });
  }
}

function processPhotos_(photoList, folder, prefix) {
  return photoList.map((item, idx) => {
    // Jika sudah berupa URL Drive (saat edit), pertahankan
    if (item.url && item.url.startsWith("http")) {
      return { url: item.url, caption: item.caption || "" };
    }
    // Jika masih base64, simpan ke Drive dan buat link thumbnail publik
    if (item.base64 && item.base64.includes(",")) {
      const parts = item.base64.split(",");
      const mimeMatch = parts[0].match(/:(.*?);/);
      const mimeType = mimeMatch ? mimeMatch[1] : "image/jpeg";
      const blob = Utilities.newBlob(Utilities.base64Decode(parts[1]), mimeType, `${prefix}_${idx + 1}.jpg`);
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const fileId = file.getId();
      return {
        url: `https://lh3.googleusercontent.com/d/${fileId}`,
        caption: item.caption || ""
      };
    }
    return null;
  }).filter(Boolean);
}

function getSettings_(ss) {
  const sheet = ss.getSheetByName("Pengaturan");
  const rows = sheet.getDataRange().getValues();
  const obj = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) obj[rows[i][0]] = String(rows[i][1] || "");
  }
  return obj;
}

function getAllSpj_(ss) {
  const sheet = ss.getSheetByName("Data_SPJ");
  const rows = sheet.getDataRange().getValues();
  const list = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    list.push({
      id_spj: rows[i][0],
      timestamp: rows[i][1],
      sumber_dana: rows[i][2],
      kode_rekening: rows[i][3],
      nama_kegiatan: rows[i][4],
      tanggal_mulai: rows[i][7],
      nama_pptk: rows[i][10],
      total_bruto: Number(rows[i][17] || 0),
      total_pajak: Number(rows[i][18] || 0),
      total_netto: Number(rows[i][19] || 0)
    });
  }
  return list;
}

function getSpjDetail_(ss, idSpj) {
  const sheetSpj = ss.getSheetByName("Data_SPJ");
  const rowsSpj = sheetSpj.getDataRange().getValues();
  let header = null;
  for (let i = 1; i < rowsSpj.length; i++) {
    if (rowsSpj[i][0] === idSpj) {
      const r = rowsSpj[i];
      header = {
        id_spj: r[0],
        sumber_dana: r[2],
        kode_rekening: r[3],
        nama_kegiatan: r[4],
        nomor_sk: r[5],
        tanggal_sk: formatDateInput_(r[6]),
        tanggal_mulai: formatDateInput_(r[7]),
        tanggal_selesai: formatDateInput_(r[8]),
        tempat_kegiatan: r[9],
        nama_pptk: r[10],
        nip_pptk: r[11],
        jabatan_pptk: r[12],
        nama_penyedia: r[13],
        alamat_penyedia: r[14],
        latar_belakang: r[15],
        hasil_kegiatan: r[16],
        total_bruto: Number(r[17] || 0),
        total_pajak: Number(r[18] || 0),
        total_netto: Number(r[19] || 0),
        foto_nota: safeJsonParse_(r[20]),
        foto_dokumentasi: safeJsonParse_(r[21])
      };
      break;
    }
  }
  if (!header) return null;

  // Rincian Belanja
  const sheetBelanja = ss.getSheetByName("Rincian_Belanja");
  const rowsBelanja = sheetBelanja.getDataRange().getValues();
  header.rincian_belanja = [];
  for (let i = 1; i < rowsBelanja.length; i++) {
    if (rowsBelanja[i][0] === idSpj) {
      const b = rowsBelanja[i];
      header.rincian_belanja.push({
        kategori: b[2],
        uraian: b[3],
        volume: Number(b[4]),
        satuan: b[5],
        harga_satuan: Number(b[6]),
        jumlah_bruto: Number(b[7]),
        jenis_pajak: b[8],
        tarif_pajak: Number(b[9]),
        nilai_pajak: Number(b[10]),
        jumlah_netto: Number(b[11])
      });
    }
  }

  // Daftar Penerima
  const sheetPenerima = ss.getSheetByName("Daftar_Penerima");
  const rowsPenerima = sheetPenerima.getDataRange().getValues();
  header.daftar_penerima = [];
  for (let i = 1; i < rowsPenerima.length; i++) {
    if (rowsPenerima[i][0] === idSpj) {
      const p = rowsPenerima[i];
      header.daftar_penerima.push({
        nama: p[2],
        nip_nik: p[3],
        golongan: p[4],
        jabatan: p[5],
        bruto: Number(p[6]),
        tarif_pph21: Number(p[7]),
        potongan_pph21: Number(p[8]),
        diterima: Number(p[9])
      });
    }
  }

  return header;
}

function deleteSpjById_(ss, idSpj) {
  ["Data_SPJ", "Rincian_Belanja", "Daftar_Penerima"].forEach(name => {
    const sheet = ss.getSheetByName(name);
    const rows = sheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (rows[i][0] === idSpj) {
        sheet.deleteRow(i + 1);
      }
    }
  });
}

function formatDateInput_(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Makassar", "yyyy-MM-dd");
  }
  return String(val);
}

function safeJsonParse_(str) {
  try {
    return str ? JSON.parse(str) : [];
  } catch (e) {
    return [];
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
