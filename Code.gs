// ============================================================================
// GOOGLE APPS SCRIPT BACKEND UNTUK SIPMA
// Terhubung ke Spreadsheet ID: 1kubHG4FDHMA80ffo6qg9cOkMbRL1ifpifg6i0eMunPg
// Terhubung ke Aplikasi Admin: https://fajzl.github.io/AppAbsensi_Guru/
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

// Cari sheet siswa yang digunakan oleh Aplikasi Admin atau SIPMA
function findSiswaSheet(ss) {
  const names = ["Siswa", "Data_Siswa", "DataSiswa", "Master_Siswa", "Taruna"];
  for (let i = 0; i < names.length; i++) {
    const sh = ss.getSheetByName(names[i]);
    if (sh && sh.getLastRow() > 1) return sh;
  }
  // Jika belum ada, cek sheet pertama
  const allSheets = ss.getSheets();
  if (allSheets.length > 0 && allSheets[0].getLastRow() > 1) {
    return allSheets[0];
  }
  return ensureSheet(ss, "Siswa", ["NIS", "Nama", "Kelas"]);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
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
      let idxNis = 0, idxNama = 1, idxKelas = 2, startRow = 1;

      if (dataSiswa.length > 0) {
        const header = dataSiswa[0].map(h => String(h).trim().toLowerCase());
        const fNis = header.findIndex(h => ["nis", "nisn", "id", "kode", "no_induk"].includes(h));
        const fNama = header.findIndex(h => ["nama", "nama_siswa", "nama_lengkap", "siswa", "taruna"].includes(h));
        const fKelas = header.findIndex(h => ["kelas", "rombel", "tingkat", "jurusan"].includes(h));
        if (fNis !== -1) idxNis = fNis;
        if (fNama !== -1) idxNama = fNama;
        if (fKelas !== -1) idxKelas = fKelas;
        if (fNis === -1 && fNama === -1 && !isNaN(Number(dataSiswa[0][0]))) {
          startRow = 0;
        }
      }

      for (let i = startRow; i < dataSiswa.length; i++) {
        const nis = String(dataSiswa[i][idxNis] || "").trim();
        const nama = String(dataSiswa[i][idxNama] || "").trim();
        const kelas = String(dataSiswa[i][idxKelas] || "-").trim();
        if (nis && nama) {
          siswaList.push({ nis, nama, kelas });
        }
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
              sanksiSelesai: dataLog[i][7] === true || String(dataLog[i][7]).toUpperCase() === "TRUE" || String(dataLog[i][7]) === "Sudah Dihukum",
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
    const sheetJadwal = ensureSheet(ss, "Jadwal", ["Key", "Value"]);
    const sheetRiwayat = ensureSheet(ss, "Riwayat", ["Waktu", "Judul", "Deskripsi", "Tipe"]);

    if (body.riwayat) {
      sheetRiwayat.appendRow([
        body.riwayat.waktu || new Date().toISOString(),
        body.riwayat.judul || "",
        body.riwayat.deskripsi || "",
        body.riwayat.tipe || "info"
      ]);
    }

    function cariSiswa(nis) {
      const rows = sheetSiswa.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === String(nis).trim()) {
          return { nama: String(rows[i][1]).trim(), kelas: String(rows[i][2] || "-").trim() };
        }
      }
      return { nama: body.nama || "-", kelas: body.kelas || "-" };
    }

    function upsertAbsensi(tanggal, nis, updater) {
      const rows = sheetLog.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < rows.length; i++) {
        let rowTgl = rows[i][0];
        if (rowTgl instanceof Date) {
          rowTgl = Utilities.formatDate(rowTgl, "Asia/Makassar", "yyyy-MM-dd");
        } else {
          rowTgl = String(rowTgl).trim();
        }
        if (rowTgl === tanggal && String(rows[i][1]).trim() === String(nis).trim()) {
          foundRow = i + 1;
          break;
        }
      }

      const info = cariSiswa(nis);
      if (foundRow > 0) {
        const current = sheetLog.getRange(foundRow, 1, 1, 9).getValues()[0];
        const updated = updater({
          status: current[4],
          jamGerbang: current[5],
          keterangan: current[6],
          sanksiSelesai: current[7],
          jamSanksi: current[8]
        });
        sheetLog.getRange(foundRow, 1, 1, 9).setValues([[
          tanggal,
          nis,
          info.nama !== "-" ? info.nama : current[2],
          info.kelas !== "-" ? info.kelas : current[3],
          updated.status,
          updated.jamGerbang,
          updated.keterangan,
          updated.sanksiSelesai,
          updated.jamSanksi
        ]]);
      } else {
        const created = updater({
          status: "Belum Dicek",
          jamGerbang: "-",
          keterangan: "",
          sanksiSelesai: false,
          jamSanksi: "-"
        });
        sheetLog.appendRow([
          tanggal,
          nis,
          info.nama,
          info.kelas,
          created.status,
          created.jamGerbang,
          created.keterangan,
          created.sanksiSelesai,
          created.jamSanksi
        ]);
      }
    }

    if (action === "scan_gerbang") {
      upsertAbsensi(body.tanggal, body.nis, (cur) => ({
        status: "Terlambat",
        jamGerbang: body.jam || cur.jamGerbang || "-",
        keterangan: body.keterangan || "Terlambat Gerbang",
        sanksiSelesai: Boolean(cur.sanksiSelesai),
        jamSanksi: cur.jamSanksi || "-"
      }));
      return jsonResponse({ ok: true });
    }

    if (action === "set_status") {
      upsertAbsensi(body.tanggal, body.nis, (cur) => ({
        status: body.status,
        jamGerbang: body.status === "Hadir" ? (cur.jamGerbang || "-") : "-",
        keterangan: body.keterangan || "",
        sanksiSelesai: false,
        jamSanksi: "-"
      }));
      return jsonResponse({ ok: true });
    }

    if (action === "sanksi") {
      upsertAbsensi(body.tanggal, body.nis, (cur) => ({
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
      const tanggal = body.tanggal;
      const rows = sheetLog.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        let rowTgl = rows[i][0];
        if (rowTgl instanceof Date) {
          rowTgl = Utilities.formatDate(rowTgl, "Asia/Makassar", "yyyy-MM-dd");
        } else {
          rowTgl = String(rowTgl).trim();
        }
        if (rowTgl === tanggal) {
          sheetLog.deleteRow(i + 1);
        }
      }
      return jsonResponse({ ok: true });
    }

    return jsonResponse({ ok: false, error: "Action POST tidak dikenal" });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
