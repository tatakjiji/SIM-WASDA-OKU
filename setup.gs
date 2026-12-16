/* SIM-WASDA PRO v2 - setup.gs
 * Jalankan setupAll() SEKALI dari editor Apps Script (script terikat ke Google Sheets).
 * Aman dijalankan ulang: tidak pernah menghapus data, hanya menambah sheet/kolom yang belum ada.
 */
var SCHEMA = {
  Users: ['ID_User','Username','Password_Hash','Role','Ref_ID','Nama_Lengkap','Jenjang_Akses','Status_Aktif','Created_At','Wajib_Ganti'],
  Pengaturan_Instansi: ['ID_Config','Kop_Pemda','Kop_Dinas','Kop_Alamat','Folder_Drive_Nama','Gemini_API_Key','Updated_At'],
  Profil_Pengawas: ['ID_Pengawas','Nama_Lengkap','NIP','Pangkat_Golongan','Jabatan','Wilayah_Binaan','Jenjang_Binaan','Updated_At','Foto_Pengawas'],
  Sekolah_Binaan: ['ID_Sekolah','NPSN','ID_Pengawas','Nama_Pengawas','Nama_Sekolah','Jenjang','Kecamatan_Gugus','Nama_Kepsek','Jumlah_Guru','Terakhir_Dikunjungi','Status_Aktif','Created_At','Latitude','Longitude'],
  Jadwal_Pendampingan: ['ID_Jadwal','ID_Pengawas','Nama_Pengawas','ID_Sekolah','Nama_Sekolah','Jenjang','Tanggal_Kunjungan','Jenis_Pengawasan','Metode_Pendampingan','Agenda_Utama','Status_Jadwal','Created_At','CheckIn_Lat','CheckIn_Lng','Jarak_Meter','Foto_CheckIn','Waktu_CheckIn'],
  Supervisi_Log: ['ID_Supervisi','ID_Pengawas','Nama_Pengawas','ID_Sekolah','Nama_Sekolah','Jenjang','Tanggal_Supervisi','Jenis_Supervisi','Nama_Sasaran','Jabatan_Atau_Mapel','Skor_Aspek1','Skor_Aspek2','Skor_Aspek3','Skor_Aspek4','Nilai_Akhir','Predikat','Catatan_Temuan','Rekomendasi_Utama','Link_Foto_Drive','Link_TTD_Pengawas','Link_TTD_Sasaran','Created_At'],
  Rapor_Mutu: ['ID_Rapor','Tahun_Periode','ID_Sekolah','Nama_Sekolah','Jenjang','Skor_Literasi','Skor_Numerasi','Skor_Karakter','Skor_Kualitas_Belajar','Skor_Iklim_Keamanan','Skor_Iklim_Kebinekaan','Skor_Rata2','Predikat_Mutu','Catatan_Mutu','Updated_At'],
  Rekomendasi_RKAS: ['ID_RekRKAS','ID_Pengawas','Nama_Pengawas','Tahun_Anggaran','ID_Sekolah','Nama_Sekolah','Jenjang','Ringkasan_Analisis_Rapor','Indikator_Prioritas','Akar_Masalah','Program_Benahi_PBD','Rekomendasi_Kegiatan_RKAS','Sumber_Dana_Saran','Catatan_Pengawas','Status_Adopsi_Sekolah','Status_Kirim','Tgl_Kirim','Created_At','Updated_At'],
  Tindak_Lanjut: ['ID_TindakLanjut','ID_Pengawas','ID_Sekolah','Nama_Sekolah','Uraian_Rekomendasi','Target_Selesai','Status_Progres','Catatan_Sekolah','Link_Bukti_Sekolah','Catatan_Verifikasi','Updated_At'],
  Kegiatan_Bimlat: ['ID_Bimlat','ID_Pengawas','Nama_Pengawas','Tanggal_Kegiatan','Forum_Komunitas','Jenjang','Topik_Materi','Jumlah_Peserta','Ringkasan_Hasil','Link_Dokumentasi','Created_At'],
  Rapor_Unggahan: ['ID_Unggahan','ID_Pengawas','ID_Sekolah','Nama_Sekolah','Jenjang','Tahun','Link_File_Drive','Link_Data_JSON','Status','Created_At']
};

function setupAll() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  Object.keys(SCHEMA).forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    var want = SCHEMA[n], lc = sh.getLastColumn();
    var have = lc ? sh.getRange(1, 1, 1, lc).getValues()[0].map(String) : [];
    if (!have.length) { sh.getRange(1, 1, 1, want.length).setValues([want]); have = want.slice(); }
    else want.forEach(function (h) { if (have.indexOf(h) < 0) { sh.getRange(1, have.length + 1).setValue(h); have.push(h); } });
    sh.getRange(1, 1, 1, have.length).setFontWeight('bold').setBackground('#0b0f19').setFontColor('#00ffaa');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), have.length).setNumberFormat('@'); // teks: NIP/NPSN/koordinat/tanggal aman
  });
  var d = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1');
  if (d && d.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(d);
  seed_(ss);
  Logger.log('Setup selesai. Login awal: admin / admin123 (wajib ganti PIN). Pengawas: NIP / NIP. Sekolah: NPSN / NPSN.');
}

function ins_(ss, name, objs) {
  var sh = ss.getSheetByName(name), head = SCHEMA[name];
  var have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var rows = objs.map(function (o) { return have.map(function (h) { return o[h] === undefined ? '' : String(o[h]); }); });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, have.length).setValues(rows);
}

function seed_(ss) {
  var ts = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
  var empty = function (n) { return ss.getSheetByName(n).getLastRow() <= 1; };
  var P = [
    { ID_Pengawas: 'PWS-0001', Nama_Lengkap: 'Drs. Ahmad Fauzi, M.Pd.', NIP: '196801011994031001', Pangkat_Golongan: 'Pembina Tk.I / IV.b', Jabatan: 'Pengawas Madya', Wilayah_Binaan: 'Baturaja Timur', Jenjang_Binaan: 'SD' },
    { ID_Pengawas: 'PWS-0002', Nama_Lengkap: 'Siti Rahmawati, M.Pd.', NIP: '197005052000122002', Pangkat_Golongan: 'Pembina / IV.a', Jabatan: 'Pengawas Madya', Wilayah_Binaan: 'Baturaja Barat', Jenjang_Binaan: 'SMP' },
    { ID_Pengawas: 'PWS-0003', Nama_Lengkap: 'Budi Santoso, S.Pd., M.M.', NIP: '197203102001121003', Pangkat_Golongan: 'Pembina / IV.a', Jabatan: 'Pengawas Madya', Wilayah_Binaan: 'Lubuk Raja', Jenjang_Binaan: 'SD dan SMP' },
    { ID_Pengawas: 'PWS-0004', Nama_Lengkap: 'Dra. Lestari Wulandari, M.Si.', NIP: '196912121995122001', Pangkat_Golongan: 'Pembina Tk.I / IV.b', Jabatan: 'Pengawas Utama', Wilayah_Binaan: 'Kota Baturaja', Jenjang_Binaan: 'SMA' }
  ];
  var S = [
    ['SKL-0001', '10600001', 'PWS-0001', 'SD Negeri 1 Baturaja', 'SD', 'Gugus 1 Baturaja Timur', -4.1262, 104.1721],
    ['SKL-0002', '10600002', 'PWS-0001', 'SD Negeri 5 Baturaja', 'SD', 'Gugus 2 Baturaja Timur', -4.1189, 104.1802],
    ['SKL-0003', '10600003', 'PWS-0002', 'SMP Negeri 1 Baturaja', 'SMP', 'Baturaja Barat', -4.1345, 104.1655],
    ['SKL-0004', '10600004', 'PWS-0003', 'SD Negeri 12 Lubuk Raja', 'SD', 'Gugus 3 Lubuk Raja', -4.1050, 104.2010],
    ['SKL-0005', '10600005', 'PWS-0003', 'SMP Negeri 4 Lubuk Raja', 'SMP', 'Lubuk Raja', -4.1002, 104.1950],
    ['SKL-0006', '10600006', 'PWS-0004', 'SMA Negeri 1 Baturaja', 'SMA', 'Baturaja Timur', -4.1301, 104.1700],
    ['SKL-0007', '10600007', '', 'SMP Negeri 7 Baturaja (belum terpetakan)', 'SMP', 'Baturaja Barat', '', '']
  ];
  if (empty('Pengaturan_Instansi')) ins_(ss, 'Pengaturan_Instansi', [{ ID_Config: 'CFG-0001', Kop_Pemda: 'PEMERINTAH KABUPATEN OGAN KOMERING ULU', Kop_Dinas: 'DINAS PENDIDIKAN DAN KEBUDAYAAN', Kop_Alamat: 'Jl. Jenderal Sudirman, Baturaja, Sumatera Selatan', Folder_Drive_Nama: 'SIM-WASDA PRO', Gemini_API_Key: '', Updated_At: ts }]);
  if (empty('Profil_Pengawas')) ins_(ss, 'Profil_Pengawas', P.map(function (p) { p.Updated_At = ts; return p; }));
  if (empty('Sekolah_Binaan')) ins_(ss, 'Sekolah_Binaan', S.map(function (s) {
    var pw = P.filter(function (p) { return p.ID_Pengawas === s[2]; })[0];
    return { ID_Sekolah: s[0], NPSN: s[1], ID_Pengawas: s[2], Nama_Pengawas: pw ? pw.Nama_Lengkap : '', Nama_Sekolah: s[3], Jenjang: s[4], Kecamatan_Gugus: s[5], Nama_Kepsek: 'Kepala ' + s[3], Jumlah_Guru: 20, Terakhir_Dikunjungi: '', Status_Aktif: 'Aktif', Created_At: ts, Latitude: s[6], Longitude: s[7] };
  }));
  if (empty('Users')) {
    var U = [{ ID_User: 'USR-0001', Username: 'admin', Password_Hash: mkPw_('admin123'), Role: 'Admin', Ref_ID: '', Nama_Lengkap: 'Administrator', Jenjang_Akses: 'Semua Jenjang', Status_Aktif: 'Aktif', Created_At: ts, Wajib_Ganti: 'Ya' }];
    P.forEach(function (p, i) { U.push({ ID_User: 'USR-' + ('0000' + (U.length + 1)).slice(-4), Username: p.NIP, Password_Hash: mkPw_(p.NIP), Role: 'Pengawas', Ref_ID: p.ID_Pengawas, Nama_Lengkap: p.Nama_Lengkap, Jenjang_Akses: p.Jenjang_Binaan, Status_Aktif: 'Aktif', Created_At: ts, Wajib_Ganti: 'Ya' }); });
    S.forEach(function (s) { if (s[2]) U.push({ ID_User: 'USR-' + ('0000' + (U.length + 1)).slice(-4), Username: s[1], Password_Hash: mkPw_(s[1]), Role: 'Sekolah', Ref_ID: s[0], Nama_Lengkap: s[3], Jenjang_Akses: s[4], Status_Aktif: 'Aktif', Created_At: ts, Wajib_Ganti: 'Ya' }); });
    ins_(ss, 'Users', U);
  }
  if (empty('Rapor_Mutu')) {
    var R = [['SKL-0001', 'SD', [62, 48, 74, 66, 80, 72]], ['SKL-0002', 'SD', [45, 40, 60, 52, 68, 58]], ['SKL-0003', 'SMP', [70, 55, 78, 72, 82, 76]], ['SKL-0004', 'SD', [38, 35, 55, 44, 60, 50]], ['SKL-0005', 'SMP', [58, 49, 66, 60, 71, 64]], ['SKL-0006', 'SMA', [76, 68, 82, 78, 85, 80]]];
    ins_(ss, 'Rapor_Mutu', R.map(function (r, i) {
      var avg = Math.round(r[2].reduce(function (a, b) { return a + b; }, 0) / 6 * 10) / 10;
      var sk = S.filter(function (s) { return s[0] === r[0]; })[0];
      return { ID_Rapor: 'RPK-' + ('0000' + (i + 1)).slice(-4), Tahun_Periode: '2025', ID_Sekolah: r[0], Nama_Sekolah: sk[3], Jenjang: r[1], Skor_Literasi: r[2][0], Skor_Numerasi: r[2][1], Skor_Karakter: r[2][2], Skor_Kualitas_Belajar: r[2][3], Skor_Iklim_Keamanan: r[2][4], Skor_Iklim_Kebinekaan: r[2][5], Skor_Rata2: avg, Predikat_Mutu: avg > 70 ? 'Baik' : avg >= 50 ? 'Sedang' : 'Kurang', Catatan_Mutu: 'Data contoh', Updated_At: ts };
    }));
  }
}

/* Hash PIN: salt$sha256(salt+pin). Dipakai juga oleh code.gs */
function hash_(pin, salt) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pin, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join('');
}
function mkPw_(pin) { var salt = Utilities.getUuid().slice(0, 8); return salt + '$' + hash_(pin, salt); }
function chkPw_(pin, st) { var p = String(st).split('$'); return p.length === 2 && hash_(pin, p[0]) === p[1]; }
