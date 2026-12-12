/**
 * BACKEND SISTEM SPJ KEGIATAN DANA BOSP
 * - Folder Arsip otomatis diletakkan sejajar dengan file Spreadsheet ini (bukan di Home)
 * - Foto yang sudah dihapus di Drive otomatis terdeteksi & bisa diunggah ulang
 */

const FOLDER_NAME = "ARSIP_FOTO_SPJ_BOSP";
const FIXED_ROOT_FOLDER_ID = ""; // Opsional: isi ID folder arsip jika ingin dikunci manual

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheetSet = ss.getSheetByName("Pengaturan");
  if (!sheetSet) {
    sheetSet = ss.insertSheet("Pengaturan");
    sheetSet.appendRow(["Parameter", "Nilai", "Keterangan"]);
    sheetSet.appendRow(["NAMA_PEMDA", "PEMERINTAH PROVINSI BALI", "Kop Baris 1"]);
    sheetSet.appendRow(["NAMA_DINAS", "DINAS PENDIDIKAN KEPEMUDAAN DAN OLAHRAGA", "Kop Baris 2"]);
    sheetSet.appendRow(["NAMA_SEKOLAH", "SMA NEGERI 1 BANJAR", "Kop Baris 3"]);
    sheetSet.appendRow(["ALAMAT_SEKOLAH", "Alamat : Desa Banyuatis, Kec. Banjar, Kab. Buleleng, Bali 81152", "Alamat & Kontak Kop"]);
    sheetSet.appendRow(["TAHUN_ANGGARAN", "2026", "Tahun Anggaran BOSP"]);
    sheetSet.appendRow(["NAMA_KEPSEK", "Nama Kepala Sekolah, S.Pd., M.Pd.", "Diisi manual di sini"]);
    sheetSet.appendRow(["NIP_KEPSEK", "19700101 199512 1 001", "Diisi manual di sini"]);
    sheetSet.appendRow(["NAMA_BENDAHARA", "Nama Bendahara BOSP, S.E.", "Diisi manual di sini"]);
    sheetSet.appendRow(["NIP_BENDAHARA", "19850505 201001 2 002", "Diisi manual di sini"]);
    sheetSet.appendRow(["NAMA_PENGURUS_BARANG", "Nama Pengurus Barang", "Untuk BAST Pengadaan Barang"]);
    sheetSet.appendRow(["NIP_PENGURUS_BARANG", "19880808 201503 1 003", "NIP Pengurus Barang"]);
    sheetSet.getRange("A1:C1").setFontWeight("bold").setBackground("#e2e8f0");
    sheetSet.setColumnWidths(1, 3, 260);
  }

  const rootFolder = getSingleRootArchiveFolder_(ss);
  Logger.log("Folder Arsip aktif di dalam folder Spreadsheet: " + rootFolder.getName() + " (" + rootFolder.getId() + ")");

  let sheetRek = ss.getSheetByName("Master_Rekening");
  if (!sheetRek) {
    sheetRek = ss.insertSheet("Master_Rekening");
    sheetRek.appendRow(["Kode_Rekening", "Nama_Rekening", "Jenis_Belanja"]);
    const defaultRekening = [
      ["5.1.02.01.01.0052", "Belanja Makanan dan Minuman Rapat", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0053", "Belanja Makanan dan Minuman Jamuan Tamu", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0055", "Belanja Makanan dan Minuman pada Fasilitas Pelayanan Urusan Pendidikan (Konsumsi Kegiatan/Siswa)", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0024", "Belanja Alat/Bahan untuk Kegiatan Kantor - Alat Tulis Kantor (ATK)", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0025", "Belanja Alat/Bahan untuk Kegiatan Kantor - Kertas dan Cover", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0026", "Belanja Alat/Bahan untuk Kegiatan Kantor - Bahan Cetak / Spanduk / Baliho", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0027", "Belanja Alat/Bahan untuk Kegiatan Kantor - Benda Pos / Materai", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0029", "Belanja Alat/Bahan untuk Kegiatan Kantor - Bahan Komputer (Tinta/Toner)", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0030", "Belanja Alat/Bahan untuk Kegiatan Kantor - Perabot Kantor / Alat Kebersihan", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0036", "Belanja Alat/Bahan untuk Kegiatan Kantor - Alat/Bahan untuk Kegiatan Kantor Lainnya", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0037", "Belanja Obat-Obatan - Obat-Obatan (UKS / P3K)", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0001", "Belanja Bahan - Bahan Bangunan dan Konstruksi (Pemeliharaan Ringan)", "Belanja Barang dan Jasa"],
      ["5.1.02.01.01.0012", "Belanja Bahan - Bahan Lainnya (Bahan Praktikum / Ekstrakurikuler)", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0003", "Honorarium Narasumber atau Pembahas, Moderator, Pembawa Acara, dan Panitia", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0004", "Honorarium Tim Pelaksana Kegiatan dan Sekretariat Tim Pelaksana Kegiatan", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0013", "Belanja Jasa Tenaga Pendidikan / Guru Tidak Tetap (GTT) / Pelatih Ekstrakurikuler", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0016", "Belanja Jasa Tenaga Penanganan Prasarana dan Sarana Umum / Kebersihan / Keamanan", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0026", "Belanja Jasa Tenaga Administrasi / Operator Sekolah (PTT)", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0029", "Belanja Jasa Tenaga Ahli / Juri Lomba", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0055", "Belanja Jasa Iklan/Reklame, Film, dan Pemotretan / Dokumentasi", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0061", "Belanja Tagihan Listrik", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0062", "Belanja Langganan Jurnal/Surat Kabar/Majalah", "Belanja Barang dan Jasa"],
      ["5.1.02.02.01.0063", "Belanja Kawat/Faksimili/Internet/TV Berlangganan", "Belanja Barang dan Jasa"],
      ["5.1.02.02.04.0117", "Belanja Sewa Alat Kantor Lainnya / Sound System / Tenda / Perlengkapan Kegiatan", "Belanja Barang dan Jasa"],
      ["5.1.02.02.04.0036", "Belanja Sewa Kendaraan Bermotor Penumpang (Transport Kegiatan)", "Belanja Barang dan Jasa"],
      ["5.1.02.02.05.0009", "Belanja Sewa Bangunan Gedung Tempat Pertemuan / Aula / Lapangan", "Belanja Barang dan Jasa"],
      ["5.1.02.03.02.0117", "Belanja Pemeliharaan Alat Kantor dan Rumah Tangga - Alat Kantor Lainnya", "Belanja Barang dan Jasa"],
      ["5.1.02.03.02.0405", "Belanja Pemeliharaan Komputer - Komputer Unit / Laptop / Jaringan", "Belanja Barang dan Jasa"],
      ["5.1.02.03.03.0001", "Belanja Pemeliharaan Bangunan Gedung - Bangunan Gedung Tempat Kerja / Ruang Kelas", "Belanja Barang dan Jasa"],
      ["5.1.02.04.01.0001", "Belanja Perjalanan Dinas Biasa (Luar Daerah / Provinsi)", "Belanja Barang dan Jasa"],
      ["5.1.02.04.01.0003", "Belanja Perjalanan Dinas Dalam Kota / Dalam Kabupaten", "Belanja Barang dan Jasa"],
      ["5.1.02.05.01.0001", "Belanja Hadiah yang Bersifat Perlombaan (Piala / Piagam / Uang Pembinaan)", "Belanja Barang dan Jasa"],
      ["5.2.02.05.01.0005", "Belanja Modal Alat Kantor Lainnya (LCD Proyektor / Mesin Fotokopi)", "Belanja Modal Peralatan dan Mesin"],
      ["5.2.02.05.02.0001", "Belanja Modal Mebel (Meja / Kursi Siswa / Lemari)", "Belanja Modal Peralatan dan Mesin"],
      ["5.2.02.06.01.0002", "Belanja Modal Peralatan Studio Audio (Speaker / Sound System / Mic)", "Belanja Modal Peralatan dan Mesin"],
      ["5.2.02.10.01.0002", "Belanja Modal Personal Computer / Laptop / PC", "Belanja Modal Peralatan dan Mesin"],
      ["5.2.02.10.02.0003", "Belanja Modal Peralatan Personal Computer (Printer / Scanner)", "Belanja Modal Peralatan dan Mesin"],
      ["5.2.05.01.01.0001", "Belanja Modal Buku Umum / Buku Teks Pelajaran / Perpustakaan", "Belanja Modal Aset Tetap Lainnya (Buku/Koleksi)"]
    ];
    sheetRek.getRange(2, 1, defaultRekening.length, 3).setValues(defaultRekening);
    sheetRek.getRange("A1:C1").setFontWeight("bold").setBackground("#ede9fe");
    sheetRek.setColumnWidth(1, 180);
    sheetRek.setColumnWidth(2, 480);
    sheetRek.setColumnWidth(3, 280);
  }

  let sheetSpj = ss.getSheetByName("Data_SPJ");
  if (!sheetSpj) {
    sheetSpj = ss.insertSheet("Data_SPJ");
    sheetSpj.appendRow([
      "ID_SPJ", "Timestamp", "Sumber_Dana", "Kode_Rekening", "Nama_Kegiatan",
      "Nomor_SK", "Tanggal_SK", "Tanggal_Mulai", "Tanggal_Selesai", "Tempat_Kegiatan",
      "Nama_PPTK", "NIP_PPTK", "Jabatan_PPTK", "Nama_Penyedia", "Alamat_Penyedia",
      "Latar_Belakang", "Hasil_Kegiatan", "Total_Bruto", "Total_Pajak", "Total_Netto",
      "Foto_Nota_JSON", "Foto_Dokumentasi_JSON", "Jenis_Belanja"
    ]);
    sheetSpj.getRange("A1:W1").setFontWeight("bold").setBackground("#dbeafe");
  } else if (sheetSpj.getLastColumn() < 23) {
    sheetSpj.getRange(1, 23).setValue("Jenis_Belanja").setFontWeight("bold").setBackground("#dbeafe");
  }

  let sheetBelanja = ss.getSheetByName("Rincian_Belanja");
  if (!sheetBelanja) {
    sheetBelanja = ss.insertSheet("Rincian_Belanja");
    sheetBelanja.appendRow([
      "ID_SPJ", "No", "Kategori", "Uraian_Item", "Volume", "Satuan",
      "Harga_Satuan", "Jumlah_Bruto", "Jenis_Pajak", "Tarif_Pajak", "Nilai_Pajak", "Jumlah_Netto"
    ]);
    sheetBelanja.getRange("A1:L1").setFontWeight("bold").setBackground("#dcfce7");
  }

  let sheetPenerima = ss.getSheetByName("Daftar_Penerima");
  if (!sheetPenerima) {
    sheetPenerima = ss.insertSheet("Daftar_Penerima");
    sheetPenerima.appendRow([
      "ID_SPJ", "No", "Nama_Penerima", "NIP_NIK", "Golongan_Status",
      "Jabatan_Peran", "Jumlah_Bruto", "Tarif_PPh21", "Potongan_PPh21", "Jumlah_Diterima"
    ]);
    sheetPenerima.getRange("A1:J1").setFontWeight("bold").setBackground("#fef9c3");
  }

  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }
}

/**
 * Mengambil SATU folder induk ARSIP_FOTO_SPJ_BOSP yang berada di folder yang SAMA
 * dengan file Spreadsheet ini (bukan di Home Drive).
 */
function getSingleRootArchiveFolder_(ss) {
  if (FIXED_ROOT_FOLDER_ID) {
    try {
      const f = DriveApp.getFolderById(FIXED_ROOT_FOLDER_ID);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }

  // Tentukan folder tempat file Spreadsheet SPJ ini berada sekarang
  const ssFile = DriveApp.getFileById(ss.getId());
  const parents = ssFile.getParents();
  const ssParentDir = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

  // Cek apakah ID folder tersimpan di tab Pengaturan
  const sheetSet = ss.getSheetByName("Pengaturan");
  let savedId = "";
  let idRowIndex = -1;

  if (sheetSet) {
    const rows = sheetSet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === "FOLDER_ARSIP_ID") {
        savedId = String(rows[i][1] || "").trim();
        idRowIndex = i + 1;
        break;
      }
    }
  }

  // Jika folder dengan ID tersimpan masih aktif dan tidak di-trash, pakai langsung
  if (savedId) {
    try {
      const existingFolder = DriveApp.getFolderById(savedId);
      if (!existingFolder.isTrashed()) {
        return existingFolder;
      }
    } catch (e) {}
  }

  // Cari folder ARSIP_FOTO_SPJ_BOSP khusus di dalam folder tempat Spreadsheet berada
  let targetFolder = null;
  const localSearch = ssParentDir.getFoldersByName(FOLDER_NAME);
  while (localSearch.hasNext()) {
    const candidate = localSearch.next();
    if (!candidate.isTrashed()) {
      targetFolder = candidate;
      break;
    }
  }

  // Jika belum ada di folder Spreadsheet, buat 1 kali di dalam folder Spreadsheet (bukan di Home)
  if (!targetFolder) {
    targetFolder = ssParentDir.createFolder(FOLDER_NAME);
  }

  // Simpan/perbarui ID folder tersebut di tab Pengaturan
  if (sheetSet) {
    if (idRowIndex > 0) {
      sheetSet.getRange(idRowIndex, 2).setValue(targetFolder.getId());
    } else {
      sheetSet.appendRow(["FOLDER_ARSIP_ID", targetFolder.getId(), "ID Folder Induk Arsip Foto (Otomatis Terkunci)"]);
    }
  }

  return targetFolder;
}

function getOrCreateSubfolder_(parentFolder, subFolderName) {
  const iter = parentFolder.getFoldersByName(subFolderName);
  while (iter.hasNext()) {
    const f = iter.next();
    if (!f.isTrashed()) return f;
  }
  return parentFolder.createFolder(subFolderName);
}

/**
 * Memfilter daftar foto yang diambil dari Sheets:
 * Jika file di Google Drive sudah dihapus/di-trash oleh user, otomatis disingkirkan
 * agar tidak muncul gambar rusak dan user bisa mengunggah foto penggantinya.
 */
function filterValidDrivePhotos_(photoList) {
  if (!Array.isArray(photoList)) return [];
  return photoList.filter(item => {
    if (!item || !item.url) return false;
    const match = String(item.url).match(/\/d\/([a-zA-Z0-9_-]+)/);
    if (match && match[1]) {
      try {
        const file = DriveApp.getFileById(match[1]);
        if (file.isTrashed()) return false;
      } catch (e) {
        return false; // File sudah dihapus permanen
      }
    }
    return true;
  });
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "init";
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "init") {
      const settings = getSettings_(ss);
      const rekening = getMasterRekening_(ss);
      const listSpj = getAllSpj_(ss);
      return jsonResponse_({
        status: "success",
        settings: settings,
        rekening: rekening,
        list: listSpj
      });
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

      const rootArsipFolder = getSingleRootArchiveFolder_(ss);
      const tglFolder = (data.tanggal_mulai || Utilities.formatDate(new Date(), "Asia/Makassar", "yyyy-MM-dd")).trim();
      const safeNamaKegiatan = (data.nama_kegiatan || "Kegiatan_Tanpa_Nama")
        .replace(/[\\/:*?"<>|]/g, "")
        .trim()
        .substring(0, 60);
      const activityFolderName = `${tglFolder} - ${safeNamaKegiatan}`;
      const activityFolder = getOrCreateSubfolder_(rootArsipFolder, activityFolderName);

      const savedNota = processPhotos_(data.foto_nota || [], activityFolder, "NOTA");
      const savedDok = processPhotos_(data.foto_dokumentasi || [], activityFolder, "DOKUMENTASI");

      const sheetSpj = ss.getSheetByName("Data_SPJ");
      if (sheetSpj.getLastColumn() < 23) {
        sheetSpj.getRange(1, 23).setValue("Jenis_Belanja").setFontWeight("bold").setBackground("#dbeafe");
      }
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
        JSON.stringify(savedDok),
        data.jenis_belanja || "Belanja Barang dan Jasa"
      ]);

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
        folder_name: activityFolderName,
        foto_nota: savedNota,
        foto_dokumentasi: savedDok,
        message: "SPJ & dokumentasi berhasil disimpan ke folder: " + activityFolderName
      });
    }

    return jsonResponse_({ status: "error", message: "Action POST tidak valid" });
  } catch (err) {
    return jsonResponse_({ status: "error", message: err.toString() });
  }
}

function processPhotos_(photoList, folder, prefix) {
  return photoList.map((item, idx) => {
    // Jika masih berupa URL Drive, pastikan filenya masih ada; jika sudah terhapus, abaikan
    if (item.url && item.url.startsWith("http")) {
      const match = String(item.url).match(/\/d\/([a-zA-Z0-9_-]+)/);
      if (match && match[1]) {
        try {
          const f = DriveApp.getFileById(match[1]);
          if (f.isTrashed()) return null;
        } catch (e) {
          return null;
        }
      }
      return { url: item.url, caption: item.caption || "" };
    }
    // Foto baru (base64) -> simpan ke folder kegiatan di Drive
    if (item.base64 && item.base64.includes(",")) {
      const parts = item.base64.split(",");
      const mimeMatch = parts[0].match(/:(.*?);/);
      const mimeType = mimeMatch ? mimeMatch[1] : "image/jpeg";
      const safeCaption = (item.caption || `${prefix}_${idx + 1}`).replace(/[\\/:*?"<>|]/g, "").trim().substring(0, 40);
      const blob = Utilities.newBlob(Utilities.base64Decode(parts[1]), mimeType, `${prefix}_${idx + 1}_${safeCaption}.jpg`);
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
  if (!sheet) return {};
  const rows = sheet.getDataRange().getValues();
  const obj = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) obj[rows[i][0]] = String(rows[i][1] || "");
  }
  return obj;
}

function getMasterRekening_(ss) {
  const sheet = ss.getSheetByName("Master_Rekening");
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const code = String(rows[i][0] || "").trim();
    const name = String(rows[i][1] || "").trim();
    const jenis = String(rows[i][2] || "Belanja Barang dan Jasa").trim();
    if (code || name) {
      list.push({ code: code, name: name, jenis: jenis });
    }
  }
  return list;
}

function getAllSpj_(ss) {
  const sheet = ss.getSheetByName("Data_SPJ");
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  const list = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    list.push({
      id_spj: rows[i][0],
      timestamp: rows[i][1],
      sumber_dana: rows[i][2],
      kode_rekening: rows[i][3],
      nama_kegiatan: rows[i][4],
      tanggal_mulai: formatDateInput_(rows[i][7]),
      nama_pptk: rows[i][10],
      total_bruto: Number(rows[i][17] || 0),
      total_pajak: Number(rows[i][18] || 0),
      total_netto: Number(rows[i][19] || 0),
      jenis_belanja: rows[i][22] || "Belanja Barang dan Jasa"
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
        // Otomatis menyaring foto yang sudah dihapus di Drive
        foto_nota: filterValidDrivePhotos_(safeJsonParse_(r[20])),
        foto_dokumentasi: filterValidDrivePhotos_(safeJsonParse_(r[21])),
        jenis_belanja: r[22] || "Belanja Barang dan Jasa"
      };
      break;
    }
  }
  if (!header) return null;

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
    if (!sheet) return;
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
