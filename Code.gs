// ============================================================================
// GOOGLE APPS SCRIPT BACKEND UNTUK SIPMA (TERHUBUNG KE 4 SHEET LOG & REKAP)
// ============================================================================

const SPREADSHEET_ID = "1kubHG4FDHMA80ffo6qg9cOkMbRL1ifpifg6i0eMunPg";

function getSS() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function ensureSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length > 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

// Cari sheet master siswa di Spreadsheet
function findSiswaSheet(ss) {
  const names = ["Siswa", "Data_Siswa", "DataSiswa", "Master_Siswa", "Taruna"];
  for (let i = 0; i < names.length; i++) {
    const sh = ss.getSheetByName(names[i]);
    if (sh && sh.getLastRow() > 1) return sh;
  }
  const allSheets = ss.getSheets();
  for (let i = 0; i < allSheets.length; i++) {
    const nm = allSheets[i].getName();
    if (!["Dashboard", "Kenaikan_Kelas", "Hapus_Massal", "Hapus_Personal", "Log_Pelanggaran", "Log_Kehadiran", "Rekap_Kehadiran", "Rekap_Pelanggaran", "Absensi", "Jadwal", "Riwayat"].includes(nm) && allSheets[i].getLastRow() > 1) {
      return allSheets[i];
    }
  }
  return ensureSheet(ss, "Siswa", ["NIS", "Nama", "Kelas", "Jurusan"]);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Fungsi bantu untuk sinkronisasi otomatis ke Rekap_Kehadiran & Rekap_Pelanggaran
function sinkronkanSemuaRekap(ss) {
  const sheetSiswa = findSiswaSheet(ss);
  const sheetLogHadir = ensureSheet(ss, "Log_Kehadiran", ["ID_KEHADIRAN", "TANGGAL", "NIS", "NAMA_SISWA", "KELAS", "STATUS_KEHADIRAN"]);
  const sheetLogLanggar = ensureSheet(ss, "Log_Pelanggaran", ["ID_PELANGGARAN", "NIS", "TANGGAL", "JAM", "NAMA_SISWA", "KELAS", "POIN", "KETERANGAN_PELANGGARAN"]);
  const sheetRekapHadir = ensureSheet(ss, "Rekap_Kehadiran", ["NIS", "NAMA_SISWA", "KELAS", "TOTAL_SAKIT", "TOTAL_IZIN", "TOTAL_ALPA", "TOTAL_BOLOS", "SKOR_KEHADIRAN"]);
  const sheetRekapLanggar = ensureSheet(ss, "Rekap_Pelanggaran", ["NIS", "NAMA_SISWA", "KELAS", "JURUSAN", "JUMLAH_KASUS", "TOTAL_POIN", "STATUS_PERINGATAN"]);

  // 1. Ambil Master Siswa
  const dataSiswa = sheetSiswa.getDataRange().getValues();
  const siswaMap = {};
  const siswaUrut = [];
  for (let i = 1; i < dataSiswa.length; i++) {
    const nis = String(dataSiswa[i][0] || "").trim();
    const nama = String(dataSiswa[i][1] || "").trim();
    const kelas = String(dataSiswa[i][2] || "-").trim();
    const jurusan = String(dataSiswa[i][3] || (kelas.split(" ")[1] || "-")).trim();
    if (nis && nama) {
      siswaMap[nis] = {
        nis, nama, kelas, jurusan,
        sakit: 0, izin: 0, alpa: 0, bolos: 0,
        kasus: 0, poin: 0
      };
      siswaUrut.push(nis);
    }
  }

  // 2. Hitung dari Log_Kehadiran
  const dataHadir = sheetLogHadir.getDataRange().getValues();
  for (let i = 1; i < dataHadir.length; i++) {
    const nis = String(dataHadir[i][2] || "").trim();
    const status = String(dataHadir[i][5] || "").trim().toLowerCase();
    if (siswaMap[nis]) {
      if (status === "sakit") siswaMap[nis].sakit++;
      else if (status === "izin") siswaMap[nis].izin++;
      else if (status === "alpa") siswaMap[nis].alpa++;
      else if (status === "bolos") siswaMap[nis].bolos++;
    }
  }

  // 3. Hitung dari Log_Pelanggaran
  const dataLanggar = sheetLogLanggar.getDataRange().getValues();
  for (let i = 1; i < dataLanggar.length; i++) {
    const nis = String(dataLanggar[i][1] || "").trim();
    const poin = Number(dataLanggar[i][6]) || 0;
    if (siswaMap[nis]) {
      siswaMap[nis].kasus++;
      siswaMap[nis].poin += poin;
    }
  }

  // 4. Tulis ulang ke Rekap_Kehadiran
  if (sheetRekapHadir.getLastRow() > 1) {
    sheetRekapHadir.getRange(2, 1, sheetRekapHadir.getLastRow() - 1, 8).clearContent();
  }
  const rowsRekapHadir = siswaUrut.map(nis => {
    const s = siswaMap[nis];
    const pengurang = (s.sakit * 1) + (s.izin * 2) + (s.alpa * 5) + (s.bolos * 5);
    const skor = Math.max(0, 100 - pengurang);
    return [s.nis, s.nama, s.kelas, s.sakit, s.izin, s.alpa, s.bolos, skor];
  });
  if (rowsRekapHadir.length > 0) {
    sheetRekapHadir.getRange(2, 1, rowsRekapHadir.length, 8).setValues(rowsRekapHadir);
  }

  // 5. Tulis ulang ke Rekap_Pelanggaran
  if (sheetRekapLanggar.getLastRow() > 1) {
    sheetRekapLanggar.getRange(2, 1, sheetRekapLanggar.getLastRow() - 1, 7).clearContent();
  }
  const rowsRekapLanggar = siswaUrut.map(nis => {
    const s = siswaMap[nis];
    let statusPeringatan = "Aman";
    if (s.poin >= 75) statusPeringatan = "SP 3 / Panggilan Orang Tua";
    else if (s.poin >= 50) statusPeringatan = "SP 2";
    else if (s.poin >= 25) statusPeringatan = "SP 1";
    else if (s.poin > 0) statusPeringatan = "Pembinaan";
    return [s.nis, s.nama, s.kelas, s.jurusan, s.kasus, s.poin, statusPeringatan];
  });
  if (rowsRekapLanggar.length > 0) {
    sheetRekapLanggar.getRange(2, 1, rowsRekapLanggar.length, 7).setValues(rowsRekapLanggar);
  }
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || "bootstrap";
    const ss = getSS();

    if (action === "bootstrap") {
      const tanggal = params.tanggal || Utilities.formatDate(new Date(), "Asia/Makassar", "yyyy-MM-dd");
      const sheetSiswa = findSiswaSheet(ss);
      const sheetLog = ensureSheet(ss, "Absensi", ["Tanggal", "NIS", "Nama", "Kelas", "Status", "JamGerbang", "Keterangan", "SanksiSelesai", "JamSanksi"]);
      const sheetJadwal = ensureSheet(ss, "Jadwal", ["Key", "Value"]);

      const dataSiswa = sheetSiswa.getDataRange().getValues();
      const siswaList = [];
      for (let i = 1; i < dataSiswa.length; i++) {
        const nis = String(dataSiswa[i][0] || "").trim();
        const nama = String(dataSiswa[i][1] || "").trim();
        const kelas = String(dataSiswa[i][2] || "-").trim();
        if (nis && nama) siswaList.push({ nis, nama, kelas });
      }

      const dataLog = sheetLog.getDataRange().getValues();
      const logMap = {};
      for (let i = 1; i < dataLog.length; i++) {
        let rowTgl = dataLog[i][0];
        if (rowTgl instanceof Date) {
          rowTgl = Utilities.formatDate(rowTgl, "Asia/Makassar", "yyyy-MM-dd");
        } else {
          rowTgl = String(rowTgl).trim();
        }
        if (rowTgl === tanggal) {
          const nis = String(dataLog[i][1] || "").trim();
          if (nis) {
            logMap[nis] = {
              status: String(dataLog[i][4] || "Belum Dicek"),
              jamGerbang: String(dataLog[i][5] || "-"),
              keterangan: String(dataLog[i][6] || ""),
              sanksiSelesai: dataLog[i][7] === true || String(dataLog[i][7]).toUpperCase() === "TRUE",
              jamSanksi: String(dataLog[i][8] || "-")
            };
          }
        }
      }

      const dataJadwal = sheetJadwal.getDataRange().getValues();
      const jadwalObj = {};
      for (let i = 1; i < dataJadwal.length; i++) {
        const k = String(dataJadwal[i][0] || "").trim();
        const v = String(dataJadwal[i][1] || "").trim();
        if (k) jadwalObj[k] = v;
      }

      return jsonResponse({
        ok: true,
        spreadsheetId: SPREADSHEET_ID,
        siswa: siswaList,
        log: logMap,
        jadwal: Object.keys(jadwalObj).length > 0 ? jadwalObj : null
      });
    }

    return jsonResponse({ ok: false, error: "Action GET tidak dikenal" });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = body.action;
    const ss = getSS();

    const sheetSiswa = findSiswaSheet(ss);
    const sheetLog = ensureSheet(ss, "Absensi", ["Tanggal", "NIS", "Nama", "Kelas", "Status", "JamGerbang", "Keterangan", "SanksiSelesai", "JamSanksi"]);
    const sheetLogHadir = ensureSheet(ss, "Log_Kehadiran", ["ID_KEHADIRAN", "TANGGAL", "NIS", "NAMA_SISWA", "KELAS", "STATUS_KEHADIRAN"]);
    const sheetLogLanggar = ensureSheet(ss, "Log_Pelanggaran", ["ID_PELANGGARAN", "NIS", "TANGGAL", "JAM", "NAMA_SISWA", "KELAS", "POIN", "KETERANGAN_PELANGGARAN"]);
    const sheetJadwal = ensureSheet(ss, "Jadwal", ["Key", "Value"]);

    function cariSiswa(nis) {
      const rows = sheetSiswa.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === String(nis).trim()) {
          return { nama: String(rows[i][1]).trim(), kelas: String(rows[i][2] || "-").trim() };
        }
      }
      return { nama: body.nama || "-", kelas: body.kelas || "-" };
    }

    function upsertAbsensiInternal(tanggal, nis, updater) {
      const rows = sheetLog.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < rows.length; i++) {
        let rowTgl = rows[i][0] instanceof Date ? Utilities.formatDate(rows[i][0], "Asia/Makassar", "yyyy-MM-dd") : String(rows[i][0]).trim();
        if (rowTgl === tanggal && String(rows[i][1]).trim() === String(nis).trim()) {
          foundRow = i + 1;
          break;
        }
      }
      const info = cariSiswa(nis);
      if (foundRow > 0) {
        const current = sheetLog.getRange(foundRow, 1, 1, 9).getValues()[0];
        const updated = updater({
          status: current[4], jamGerbang: current[5], keterangan: current[6],
          sanksiSelesai: current[7], jamSanksi: current[8]
        });
        sheetLog.getRange(foundRow, 1, 1, 9).setValues([[
          tanggal, nis, info.nama, info.kelas,
          updated.status, updated.jamGerbang, updated.keterangan,
          updated.sanksiSelesai, updated.jamSanksi
        ]]);
      } else {
        const created = updater({ status: "Belum Dicek", jamGerbang: "-", keterangan: "", sanksiSelesai: false, jamSanksi: "-" });
        sheetLog.appendRow([
          tanggal, nis, info.nama, info.kelas,
          created.status, created.jamGerbang, created.keterangan,
          created.sanksiSelesai, created.jamSanksi
        ]);
      }
      return info;
    }

    // 1. SCAN PIKET GERBANG -> Masuk ke Log_Pelanggaran + Rekap_Pelanggaran
    if (action === "scan_gerbang") {
      const info = upsertAbsensiInternal(body.tanggal, body.nis, (cur) => ({
        status: "Terlambat",
        jamGerbang: body.jam || cur.jamGerbang || "-",
        keterangan: body.keterangan || "Terlambat Gerbang",
        sanksiSelesai: Boolean(cur.sanksiSelesai),
        jamSanksi: cur.jamSanksi || "-"
      }));

      const idPelanggaran = "PLG-" + Date.now();
      const poin = Number(body.poin) || 5; // Default 5 poin untuk keterlambatan
      sheetLogLanggar.appendRow([
        idPelanggaran,
        body.nis,
        body.tanggal,
        body.jam || "-",
        info.nama,
        info.kelas,
        poin,
        body.keterangan || "Terlambat Gerbang"
      ]);

      sinkronkanSemuaRekap(ss);
      return jsonResponse({ ok: true });
    }

    // 2. ABSENSI KELAS -> Masuk ke Log_Kehadiran + Rekap_Kehadiran
    if (action === "set_status") {
      const info = upsertAbsensiInternal(body.tanggal, body.nis, (cur) => ({
        status: body.status,
        jamGerbang: body.status === "Hadir" ? (cur.jamGerbang || "-") : "-",
        keterangan: body.keterangan || "",
        sanksiSelesai: false,
        jamSanksi: "-"
      }));

      // Cek apakah siswa sudah punya Log_Kehadiran di tanggal yang sama (update jika ada, tambah jika belum)
      const rowsHadir = sheetLogHadir.getDataRange().getValues();
      let rowHadirIdx = -1;
      for (let i = 1; i < rowsHadir.length; i++) {
        let rTgl = rowsHadir[i][1] instanceof Date ? Utilities.formatDate(rowsHadir[i][1], "Asia/Makassar", "yyyy-MM-dd") : String(rowsHadir[i][1]).trim();
        if (rTgl === body.tanggal && String(rowsHadir[i][2]).trim() === String(body.nis).trim()) {
          rowHadirIdx = i + 1;
          break;
        }
      }

      if (rowHadirIdx > 0) {
        sheetLogHadir.getRange(rowHadirIdx, 6).setValue(body.status);
      } else {
        const idKehadiran = "HDR-" + Date.now();
        sheetLogHadir.appendRow([
          idKehadiran,
          body.tanggal,
          body.nis,
          info.nama,
          info.kelas,
          body.status
        ]);
      }

      sinkronkanSemuaRekap(ss);
      return jsonResponse({ ok: true });
    }

    if (action === "sanksi") {
      upsertAbsensiInternal(body.tanggal, body.nis, (cur) => ({
        status: cur.status || "Terlambat",
        jamGerbang: cur.jamGerbang || "-",
        keterangan: cur.keterangan || "Terlambat Gerbang",
        sanksiSelesai: Boolean(body.selesai),
        jamSanksi: body.selesai ? (body.jam || "-") : "-"
      }));
      return jsonResponse({ ok: true });
    }

    if (action === "jadwal_set") {
      const j = body.jadwal || {};
      sheetJadwal.clear();
      sheetJadwal.getRange(1, 1, 1, 2).setValues([["Key", "Value"]]).setFontWeight("bold");
      const entries = Object.keys(j).map((k) => [k, j[k]]);
      if (entries.length > 0) {
        sheetJadwal.getRange(2, 1, entries.length, 2).setValues(entries);
      }
      return jsonResponse({ ok: true });
    }

    if (action === "reset") {
      sinkronkanSemuaRekap(ss);
      return jsonResponse({ ok: true });
    }

    return jsonResponse({ ok: false, error: "Action POST tidak dikenal" });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
