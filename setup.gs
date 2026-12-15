// SIM-WASDA PRO - setup.gs (Safe Migrate, non-destruktif)
var TZ = 'Asia/Jakarta';
var SCHEMA = {
  Users: 'ID_User,Username,Password_Hash,Nama_Lengkap,Role,Ref_ID,Jenjang_Akses,Status_Aktif,Created_At',
  Pengaturan_Instansi: 'ID_Config,Kop_Pemda,Kop_Dinas,Kop_Alamat,Folder_Drive_Nama,Gemini_API_Key,Updated_At',
  Profil_Pengawas: 'ID_Pengawas,Nama_Lengkap,NIP,Pangkat_Golongan,Jenjang_Jabatan,Wilayah_Binaan,Jenjang_Binaan,Updated_At,Foto_Pengawas',
  Sekolah_Binaan: 'ID_Sekolah,ID_Pengawas,Nama_Pengawas,NPSN,Nama_Sekolah,Jenjang,Kecamatan_Gugus,Nama_Kepsek,Jumlah_Guru,Prioritas_PBD,Strategi_Pendampingan,Terakhir_Dikunjungi,Status_Aktif,Created_At',
  Jadwal_Pendampingan: 'ID_Jadwal,ID_Pengawas,Nama_Pengawas,Tanggal_Kunjungan,ID_Sekolah,Nama_Sekolah,Jenjang,Jenis_Pengawasan,Metode_Pendampingan,Agenda_Utama,Status_Jadwal,Created_At',
  Supervisi_Log: 'ID_Supervisi,ID_Pengawas,Nama_Pengawas,Tanggal_Supervisi,ID_Sekolah,Nama_Sekolah,Jenjang,Jenis_Supervisi,Nama_Sasaran,Jabatan_Atau_Mapel,Skor_Aspek1,Skor_Aspek2,Skor_Aspek3,Skor_Aspek4,Nilai_Akhir,Predikat,Catatan_Temuan,Rekomendasi_Utama,Link_Foto_Drive,Link_TTD_Pengawas,Link_TTD_Sasaran,Created_At',
  Rapor_PKKS: 'ID_RaporPKKS,ID_Pengawas,Tahun_Periode,ID_Sekolah,Nama_Sekolah,Jenjang,Skor_Literasi,Skor_Numerasi,Skor_Karakter,Skor_Kualitas_Belajar,Skor_Iklim_Keamanan,Skor_Iklim_Kebinekaan,Skor_PKKS,Predikat_PKKS,Catatan_Mutu,Updated_At',
  Rekomendasi_RKAS: 'ID_RekRKAS,ID_Pengawas,Nama_Pengawas,ID_Sekolah,Nama_Sekolah,Jenjang,Tahun_Anggaran,Ringkasan_Analisis_Rapor,Indikator_Prioritas,Akar_Masalah,Program_Benahi_PBD,Rekomendasi_Kegiatan_RKAS,Sumber_Dana_Saran,Catatan_Pengawas,Status_Adopsi_Sekolah,Created_At,Status_Kirim,Tgl_Kirim',
  Tindak_Lanjut: 'ID_TindakLanjut,ID_Supervisi,ID_Pengawas,ID_Sekolah,Nama_Sekolah,Jenjang,Uraian_Rekomendasi,Target_Selesai,Status_Progres,Catatan_Sekolah,Link_Bukti_Sekolah,Catatan_Verifikasi,Updated_At',
  Kegiatan_Bimlat: 'ID_Bimlat,ID_Pengawas,Nama_Pengawas,Tanggal_Kegiatan,Forum_Komunitas,Jenjang,Topik_Materi,Jumlah_Peserta,Ringkasan_Hasil,Link_Dokumentasi,Created_At',
  Rapor_Unggahan: 'ID_Unggahan,ID_Sekolah,Nama_Sekolah,Jenjang,ID_Pengawas,Tahun,Link_File_Drive,Data_JSON,Status,Created_At'
};

function now() { return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm:ss'); }
function dAgo(n) { return Utilities.formatDate(new Date(Date.now() - n * 864e5), TZ, 'dd/MM/yyyy'); }
function dAhead(n) { return dAgo(-n); }

// ID sekuensial, counter reset otomatis setiap hari (Asia/Jakarta)
function nextId(prefix) {
  var p = PropertiesService.getScriptProperties();
  var day = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd'), k = 'SEQ_' + prefix;
  var v = (p.getProperty(k) || '').split('|');
  var n = (v[0] === day ? parseInt(v[1], 10) : 0) + 1;
  p.setProperty(k, day + '|' + n);
  return prefix + '-' + ('000' + n).slice(-4);
}

function setupDatabase() {
  var ss = SpreadsheetApp.getActive(), seed = buildSeed(), log = [];
  Object.keys(SCHEMA).forEach(function (name) {
    var h = SCHEMA[name].split(','), sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.getRange(1, 1, Math.max(sh.getMaxRows(), 2), h.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#00ffaa');
    sh.setFrozenRows(1);
    if (sh.getLastRow() <= 1 && seed[name] && seed[name].length) { // hanya jika masih kosong
      sh.getRange(2, 1, seed[name].length, h.length).setValues(seed[name]);
      log.push(name + ': +' + seed[name].length + ' dummy');
    }
  });
  var d = ss.getSheetByName('Sheet1');
  if (d && d.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(d);
  SpreadsheetApp.flush();
  return log.join('\n') || 'Database sudah ada, header diperiksa (data tidak disentuh).';
}

function buildSeed() {
  var H = hash('123456'), N = now(), s = {};
  s.Users = [
    [nextId('USR'), 'admin', H, 'Admin Dinas Pendidikan', 'Admin', '', 'SD,SMP', 'Aktif', N],
    [nextId('USR'), '196801012000121001', H, 'Drs. Budi Santoso, M.Pd', 'Pengawas', 'PWS-0001', 'SD', 'Aktif', N],
    [nextId('USR'), '197005052001122002', H, 'Dra. Siti Rahayu, M.Pd', 'Pengawas', 'PWS-0002', 'SMP', 'Aktif', N],
    [nextId('USR'), '20301001', H, 'Operator SDN 1 Mekarsari', 'Sekolah', 'SKL-0001', 'SD', 'Aktif', N],
    [nextId('USR'), '20302001', H, 'Operator SMPN 1 Sukamaju', 'Sekolah', 'SKL-0003', 'SMP', 'Aktif', N]
  ];
  s.Pengaturan_Instansi = [['CFG-0001', 'PEMERINTAH KABUPATEN CONTOH', 'DINAS PENDIDIKAN DAN KEBUDAYAAN', 'Jl. Pendidikan No. 1, Kabupaten Contoh', 'SIWASDA_Bukti_Supervisi', '', N]];
  s.Profil_Pengawas = [
    ['PWS-0001', 'Drs. Budi Santoso, M.Pd', '196801012000121001', 'Pembina Tk.I / IV.b', 'Ahli Madya', 'Kecamatan Mekarsari', 'SD', N, ''],
    ['PWS-0002', 'Dra. Siti Rahayu, M.Pd', '197005052001122002', 'Pembina / IV.a', 'Ahli Muda', 'Kecamatan Sukamaju', 'SMP', N, '']];
  s.Sekolah_Binaan = [
    ['SKL-0001', 'PWS-0001', 'Drs. Budi Santoso, M.Pd', '20301001', 'SDN 1 Mekarsari', 'SD', 'Gugus 1 Mekarsari', 'Hj. Aminah, S.Pd', '14', 'Numerasi', 'Coaching KKG & observasi kelas', dAgo(10), 'Aktif', N],
    ['SKL-0002', 'PWS-0001', 'Drs. Budi Santoso, M.Pd', '20301002', 'SDN 2 Mekarsari', 'SD', 'Gugus 1 Mekarsari', 'Bambang, S.Pd.SD', '11', 'Literasi', 'Pendampingan literasi dasar', dAgo(45), 'Aktif', N],
    ['SKL-0003', 'PWS-0002', 'Dra. Siti Rahayu, M.Pd', '20302001', 'SMPN 1 Sukamaju', 'SMP', 'Sukamaju', 'Drs. Hasan, M.Pd', '28', 'Kualitas Pembelajaran', 'Supervisi akademik MGMP', dAgo(7), 'Aktif', N],
    ['SKL-0004', 'PWS-0002', 'Dra. Siti Rahayu, M.Pd', '20302002', 'SMPN 2 Sukamaju', 'SMP', 'Sukamaju', 'Rina, S.Pd., M.M', '25', 'Iklim Keamanan', 'Penguatan TPPK', dAgo(20), 'Aktif', N]];
  var jd = [['PWS-0001', 'Drs. Budi Santoso, M.Pd', dAhead(3), 'SKL-0001', 'SDN 1 Mekarsari', 'SD', 'Akademik', 'Luring', 'Observasi pembelajaran numerasi', 'Direncanakan'],
    ['PWS-0001', 'Drs. Budi Santoso, M.Pd', dAhead(9), 'SKL-0002', 'SDN 2 Mekarsari', 'SD', 'Manajerial', 'Daring', 'Review dokumen RKT', 'Direncanakan'],
    ['PWS-0002', 'Dra. Siti Rahayu, M.Pd', dAhead(5), 'SKL-0003', 'SMPN 1 Sukamaju', 'SMP', 'Akademik', 'Luring', 'Supervisi IPA', 'Direncanakan'],
    ['PWS-0002', 'Dra. Siti Rahayu, M.Pd', dAgo(20), 'SKL-0004', 'SMPN 2 Sukamaju', 'SMP', 'Manajerial', 'Luring', 'Evaluasi TPPK', 'Selesai']];
  s.Jadwal_Pendampingan = jd.map(function (r) { return [nextId('JDW'), r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], N]; });
  var sp = [['PWS-0001', 'Drs. Budi Santoso, M.Pd', dAgo(10), 'SKL-0001', 'SDN 1 Mekarsari', 'SD', 'Akademik', 'Ibu Dewi, S.Pd', 'Guru Kelas', 3, 3, 2, 3, 'Perlu penguatan asesmen diagnostik', 'Terapkan asesmen diagnostik numerasi'],
    ['PWS-0001', 'Drs. Budi Santoso, M.Pd', dAgo(45), 'SKL-0002', 'SDN 2 Mekarsari', 'SD', 'Manajerial', 'Bambang, S.Pd.SD', 'Kepala Sekolah', 3, 2, 3, 3, 'RKT belum berbasis rapor pendidikan', 'Revisi RKT berbasis data'],
    ['PWS-0002', 'Dra. Siti Rahayu, M.Pd', dAgo(7), 'SKL-0003', 'SMPN 1 Sukamaju', 'SMP', 'Akademik', 'Pak Andi, S.Pd', 'IPA', 4, 3, 3, 4, 'Pembelajaran baik, refleksi perlu ditingkatkan', 'Lakukan refleksi bersama MGMP'],
    ['PWS-0002', 'Dra. Siti Rahayu, M.Pd', dAgo(20), 'SKL-0004', 'SMPN 2 Sukamaju', 'SMP', 'Manajerial', 'Rina, S.Pd., M.M', 'Kepala Sekolah', 2, 3, 2, 2, 'TPPK belum aktif', 'Bentuk dan SK-kan TPPK']];
  s.Supervisi_Log = sp.map(function (r) {
    var n = Math.round((r[9] + r[10] + r[11] + r[12]) / 16 * 1000) / 10;
    return [nextId('SUP'), r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], String(n), predikat(n), r[13], r[14], '', '', '', N];
  });
  var rp = [['PWS-0001', 'SKL-0001', 'SDN 1 Mekarsari', 'SD', 62, 45, 78, 66, 80, 72], ['PWS-0001', 'SKL-0002', 'SDN 2 Mekarsari', 'SD', 48, 55, 70, 60, 75, 68],
    ['PWS-0002', 'SKL-0003', 'SMPN 1 Sukamaju', 'SMP', 70, 58, 74, 52, 79, 81], ['PWS-0002', 'SKL-0004', 'SMPN 2 Sukamaju', 'SMP', 66, 61, 69, 63, 44, 77]];
  var rpo = [];
  s.Rapor_PKKS = rp.map(function (r) {
    var avg = Math.round((r[4] + r[5] + r[6] + r[7] + r[8] + r[9]) / 6 * 10) / 10;
    rpo.push({ ID_Pengawas: r[0], ID_Sekolah: r[1], Nama_Sekolah: r[2], Jenjang: r[3], Tahun_Periode: '2026', Skor_Literasi: r[4], Skor_Numerasi: r[5], Skor_Karakter: r[6], Skor_Kualitas_Belajar: r[7], Skor_Iklim_Keamanan: r[8], Skor_Iklim_Kebinekaan: r[9] });
    return [nextId('RPK'), r[0], '2026', r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], String(avg), predikat(avg), 'Data awal', N];
  });
  function rk(i, pn) {
    var b = buildRkas(rpo[i], { Nama_Sekolah: rpo[i].Nama_Sekolah, Jenjang: rpo[i].Jenjang });
    return [nextId('RKS'), rpo[i].ID_Pengawas, pn, rpo[i].ID_Sekolah, rpo[i].Nama_Sekolah, rpo[i].Jenjang, '2027', b.Ringkasan_Analisis_Rapor, b.Indikator_Prioritas, b.Akar_Masalah, b.Program_Benahi_PBD, b.Rekomendasi_Kegiatan_RKAS, b.Sumber_Dana_Saran, b.Catatan_Pengawas, 'Belum Dibahas', N, 'Draft', ''];
  }
  s.Rekomendasi_RKAS = [rk(0, 'Drs. Budi Santoso, M.Pd'), rk(3, 'Dra. Siti Rahayu, M.Pd')];
  s.Tindak_Lanjut = [
    [nextId('TLJ'), 'SUP-0001', 'PWS-0001', 'SKL-0001', 'SDN 1 Mekarsari', 'SD', 'Terapkan asesmen diagnostik numerasi', dAhead(14), 'Dalam Proses', 'Sedang disusun', '', '', N],
    [nextId('TLJ'), 'SUP-0002', 'PWS-0001', 'SKL-0002', 'SDN 2 Mekarsari', 'SD', 'Revisi RKT berbasis data', dAgo(10), 'Belum Mulai', '', '', '', N],
    [nextId('TLJ'), 'SUP-0003', 'PWS-0002', 'SKL-0003', 'SMPN 1 Sukamaju', 'SMP', 'Lakukan refleksi bersama MGMP', dAhead(7), 'Menunggu Verifikasi', 'Sudah dilaksanakan', '', '', N]];
  s.Kegiatan_Bimlat = [
    [nextId('BIM'), 'PWS-0001', 'Drs. Budi Santoso, M.Pd', dAgo(15), 'KKG', 'SD', 'Asesmen Diagnostik Numerasi', '30', 'Guru memahami asesmen diagnostik', '', N],
    [nextId('BIM'), 'PWS-0002', 'Dra. Siti Rahayu, M.Pd', dAgo(12), 'MGMP', 'SMP', 'Refleksi Pembelajaran Kolaboratif', '25', 'Disepakati format refleksi bersama', '', N]];
  return s;
}