/**
 * ============================================================
 *  SISTEM AGIHAN TUGAS KUKLA (KUKLA WORKLOAD) — Backend (Code.gs)
 *  Google Apps Script + Google Sheets
 * ------------------------------------------------------------
 *  Formula (sama seperti Access, query "Q-Data Beban Guru"):
 *     Pemberat lantikan = Wajaran Jawatankuasa + Wajaran Tugas
 *     Jumlah pemberat guru = hasil tambah pemberat semua lantikan
 *  Bezanya: lantikan yang wajarannya kosong TIDAK hilang
 *  senyap — ia ditanda dalam paparan Semakan.
 *
 *  Status dalam tab Guru:
 *     AKTIF    = staf biasa (dikira pemberat)
 *     PINDAH   = sudah berpindah (sejarah dikekalkan)
 *     KUMPULAN = senarai kehormat/rujukan, cth. "KETUA-KETUA JABATAN"
 *     LUAR     = pihak luar / pelajar, cth. "PENGARAH MARA NEGERI"
 *  KUMPULAN & LUAR dipaparkan dalam senarai AJK tetapi TIDAK
 *  dikira dalam pemberat, ringkasan atau laporan.
 *
 *  LANGKAH PERTAMA: jalankan setup() SEKALI dari editor.
 * ============================================================
 */

const SH = {
  GURU: { name: 'Guru', keys: ['id', 'nogaji', 'nama', 'jn', 'jabatan', 'subjek', 'jawatan', 'gred', 'emel', 'status', 'catatan', 'ahli_kumpulan'],
    headers: ['ID', 'No. Gaji', 'Nama', 'Jantina', 'Jabatan', 'Subjek', 'Jawatan', 'Gred', 'E-mel', 'Status', 'Catatan', 'Ahli Kumpulan'] },
  JK: { name: 'Jawatankuasa', keys: ['kod', 'unit', 'jenis', 'nama', 'wattage', 'status', 'catatan', 'berat'],
    headers: ['Kod', 'Unit', 'Jenis (T/K)', 'Nama Jawatankuasa', 'Wajaran Jawatankuasa', 'Status', 'Catatan', 'JK Berat'] },
  TUGAS: { name: 'Tugasan', keys: ['tugas', 'susun', 'wajar'],
    headers: ['Tugas', 'Susun', 'Wajaran Tugas'] },
  LANTIKAN: { name: 'Lantikan', keys: ['id', 'tahun', 'kod', 'guru', 'tugas', 'keterangan', 'nama_asal', 'status', 'nota', 'dikemaskini', 'ahli'],
    headers: ['ID', 'Tahun', 'Kod', 'ID Guru', 'Tugas', 'Keterangan', 'Nama Asal', 'Status', 'Nota', 'Dikemaskini', 'Ahli Terlibat'] },
  TETAPAN: { name: 'Tetapan', keys: ['kunci', 'nilai', 'keterangan'],
    headers: ['Kunci', 'Nilai', 'Keterangan'] }
};

const DEFAULT_TETAPAN = [
  ['NAMA_SISTEM', 'Sistem Agihan Tugas KuKla (KuKla Workload)', 'Tajuk app'],
  ['NAMA_INSTITUSI', 'MRSM Kuala Klawang', 'Nama maktab'],
  ['TAHUN_AKTIF', 2027, 'Tahun yang dipaparkan secara lalai'],
  ['HAD_PEMBERAT', 300, 'Jumlah pemberat MELEBIHI nilai ini ditanda merah dalam app'],
  ['NAMA_PENGETUA', 'MOHD JUNAIDI BIN JULAM', 'Penandatangan Surat Pelantikan'],
  ['JAWATAN_PENANDATANGAN', 'Pengetua', 'Jawatan di bawah tandatangan'],
  ['NAMA_PENUH_INSTITUSI', 'Maktab Rendah Sains MARA Kuala Klawang', 'Untuk ruangan "Daripada" dalam surat'],
  ['LOKASI_INSTITUSI', 'MRSM Kuala Klawang, Negeri Sembilan', 'Baris terakhir blok tandatangan & tajuk surat'],
  ['RUJUKAN_PREFIX', 'FP', 'Rujukan Kami = prefix + No. Gaji'],
  ['SLOGAN', 'MALAYSIA MADANI|BERKHIDMAT UNTUK NEGARA|LUAR BANDAR SEJAHTERA', 'Slogan surat, dipisah dengan |'],
  ['SLOGAN_KAKI', 'Keusahawanan dan Pendidikan Global|Amanah Rakyat', 'Kaki surat, dipisah dengan |'],
  ['MOD_AKSES', 'SEMUA_LIHAT', 'SEMUA_LIHAT = semua pengguna boleh melihat; ADMIN_SAHAJA = hanya admin & pengguna DASHBOARD_EMEL'],
  ['ADMIN_EMEL', '', '[ISI] E-mel admin tambahan, dipisah koma. Log masuk dengan e-mel ini + ADMIN_PIN. Pemilik skrip sentiasa admin.'],
  ['ADMIN_PIN', '', '[ISI] PIN admin (sekurang-kurangnya 6 aksara). Kosong = log masuk admin dimatikan.'],
  ['DASHBOARD_EMEL', '', '[ISI] E-mel yang boleh melihat Dashboard SAHAJA (cth. Pengetua, TP), dipisah koma. Log masuk dengan e-mel ini + DASHBOARD_PIN.'],
  ['DASHBOARD_PIN', '', '[ISI] PIN dashboard (sekurang-kurangnya 6 aksara, berbeza daripada ADMIN_PIN). Kosong = log masuk dashboard dimatikan.'],
  ['AMBANG_AMARAN', 270, 'Dashboard: pemberat dari nilai ini hingga HAD_PEMBERAT = zon amaran (kuning)'],
  ['AMBANG_RENDAH', 150, 'Dashboard: pemberat BAWAH nilai ini = kurang beban (calon menerima tugas)'],
  ['AMBANG_PERUBAHAN', 80, 'Dashboard: perubahan pemberat berbanding tahun lepas melebihi nilai ini = anomali'],
  ['AMBANG_BERAT', 4, 'Dashboard: staf yang memegang sekurang-kurangnya bilangan JK Berat ini disenaraikan untuk perhatian']
];

/** JK Berat: label amaran sahaja (TIDAK mengubah wajaran/pemberat). Ditanda "YA" dalam lajur "JK Berat" tab Jawatankuasa.
 *  Senarai ini hanya digunakan SEKALI oleh setup() ketika lajur "JK Berat" mula-mula ditambah. Selepas itu, ubah melalui
 *  borang Ubah Jawatankuasa dalam app (atau terus dalam lajur tersebut). */
const JK_BERAT_AWAL = ['AT1', 'AT2', 'AT4', 'AT7', 'AT8', 'AT10', 'PT3', 'PT4', 'PT6', 'PT12', 'PT14', 'BT1', 'BT2', 'BT5'];
function yaBerat_(v) { return /^(YA|Y|1|TRUE|BERAT|JK BERAT)$/i.test(String(v === undefined || v === null ? '' : v).trim()) ? 'YA' : ''; }

const UNIT_SAH = ['TPKA', 'TPPB', 'TPPP', 'APB', 'P'];
const STATUS_LANTIKAN = ['OK', 'AUTO', 'SEMAK'];
const _c = {};

/* ============================================================ WEB APP */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(tetapan_().NAMA_SISTEM)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ============================================================ SETUP */
function setup() {
  const aktif = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const pemilik = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (aktif && aktif !== pemilik) throw new Error('Akses ditolak: setup() hanya untuk pemilik skrip.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Buka Apps Script melalui Sheet (Extensions → Apps Script), kemudian jalankan setup().');
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());

  Object.keys(SH).forEach(function (k) {
    const def = SH[k];
    let sh = ss.getSheetByName(def.name);
    if (!sh) sh = ss.insertSheet(def.name);
    if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
    const baru = lengkapHeader_(sh, k);
    if (k === 'JK' && baru.indexOf('berat') > -1) tandaBeratAwal_(sh);
    const head = sh.getRange(1, 1, 1, def.headers.length).getValues()[0].map(String);
    def.headers.forEach(function (h, i) {
      if (head[i] !== h) throw new Error('Tab "' + def.name + '" lajur ' + (i + 1) + ' sepatutnya "' + h + '" tetapi "' + head[i] + '".');
    });
    sh.getRange(1, 1, 1, def.headers.length).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  });
  const tet = ss.getSheetByName(SH.TETAPAN.name);
  const ada = tet.getLastRow() > 1 ? tet.getRange(2, 1, tet.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  DEFAULT_TETAPAN.forEach(function (r) { if (ada.indexOf(r[0]) === -1) tet.appendRow(r); });
  SpreadsheetApp.flush();
  Logger.log('Setup selesai. Admin utama: ' + pemilik);
}

/** Tambah tajuk lajur baharu yang masih kosong (cth. "JK Berat", "Ahli Kumpulan", "Ahli Terlibat").
 *  Pulangkan senarai kunci lajur yang baru ditambah. Selamat dijalankan berulang kali. */
function lengkapHeader_(sh, k) {
  const def = SH[k], n = def.headers.length;
  if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
  const head = sh.getRange(1, 1, 1, n).getValues()[0].map(function (v) { return String(v).trim(); });
  const baru = [];
  def.headers.forEach(function (h, i) { if (head[i] === '') { sh.getRange(1, i + 1).setValue(h); baru.push(def.keys[i]); } });
  return baru;
}

/** Lajur "JK Berat" baru ditambah: tanda senarai awal JK_BERAT_AWAL (sekali sahaja). */
function tandaBeratAwal_(sh) {
  const n = SH.JK.keys.indexOf('berat') + 1, last = sh.getLastRow();
  if (last >= 2) {
    const kod = sh.getRange(2, 1, last - 1, 1).getValues();
    sh.getRange(2, n, last - 1, 1).setValues(kod.map(function (r) { return [JK_BERAT_AWAL.indexOf(String(r[0]).trim().toUpperCase()) > -1 ? 'YA' : '']; }));
  }
  try {
    sh.getRange(2, n, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['YA'], true).setAllowInvalid(true)
        .setHelpText('YA = JK Berat (label amaran sahaja, tidak mengubah pemberat). Kosongkan untuk buang label.').build());
  } catch (e) { /* pilihan sahaja */ }
  lupa_('JK');
}

/* ============================================================ API AWAM */

/** Data permulaan: pengguna, tetapan, rujukan (guru, jawatankuasa, tugasan), senarai tahun. */
function getInit() {
  const u = pengguna_();
  if (!u.bolehLihat) return { ditolak: true, emel: u.emel };
  const t = tetapan_();
  const tahun = {};
  baca_('LANTIKAN').forEach(function (r) { if (r.tahun) tahun[r.tahun] = 1; });
  tahun[t.TAHUN_AKTIF] = 1;
  return {
    pengguna: u,
    tetapan: { namaSistem: t.NAMA_SISTEM, namaInstitusi: t.NAMA_INSTITUSI, tahunAktif: t.TAHUN_AKTIF, hadPemberat: t.HAD_PEMBERAT,
               ambangAmaran: t.AMBANG_AMARAN, ambangRendah: t.AMBANG_RENDAH, ambangPerubahan: t.AMBANG_PERUBAHAN, ambangBerat: t.AMBANG_BERAT },
    cetak: u.admin ? {
      namaPengetua: String(t.NAMA_PENGETUA || ''), jawatanTT: String(t.JAWATAN_PENANDATANGAN || ''),
      institusiPenuh: String(t.NAMA_PENUH_INSTITUSI || ''), lokasi: String(t.LOKASI_INSTITUSI || ''),
      rujukanPrefix: String(t.RUJUKAN_PREFIX || ''), slogan: String(t.SLOGAN || ''), sloganKaki: String(t.SLOGAN_KAKI || '')
    } : null,
    senaraiTahun: Object.keys(tahun).map(Number).sort(),
    guru: baca_('GURU').map(function (g) {
      const o = buangRow_(g);
      if (!u.admin) { delete o.emel; delete o.catatan; }
      return o;
    }),
    jawatankuasa: baca_('JK').map(buangRow_),
    tugasan: baca_('TUGAS').map(buangRow_).sort(function (a, b) { return a.susun - b.susun; }),
    pilihanGuru: pilihanGuru_()
  };
}

/** Semua lantikan bagi satu tahun. */
function getLantikan(tahun) {
  wajibLihat_();
  const th = tahunSah_(tahun);
  return baca_('LANTIKAN').filter(function (r) { return r.tahun === th; }).map(buangRow_);
}

/** ADMIN: tambah atau ubah satu lantikan. Simpan = disahkan (status OK). */
function simpanLantikan(d) {
  wajibAdmin_();
  d = d || {};
  const bersih = {
    tahun: tahunSah_(d.tahun),
    kod: kodSah_(d.kod),
    guru: guruSah_(d.guru),
    tugas: tugasSah_(d.tugas),
    keterangan: teks_(d.keterangan, 'Keterangan', 0, 150)
  };
  if (d.ahli !== undefined) bersih.ahli = ahliSah_(d.ahli, bersih.guru);
  return kunci_(function () {
    const sh = sheet_('LANTIKAN');
    if (d.id) {
      const r = cari_('LANTIKAN', String(d.id));
      pendua_(bersih, r.id);
      if (bersih.ahli === undefined && !pautanSah_(guruRec_(bersih.guru))) bersih.ahli = '';
      const obj = Object.assign({}, r, bersih, { status: 'OK', nota: r.status === 'OK' ? r.nota : 'Disahkan admin', dikemaskini: kini_() });
      tulisBaris_(sh, 'LANTIKAN', r._row, obj);
      laporanAuto_([bersih.tahun, r.tahun]);
      return buangRow_(obj);
    }
    pendua_(bersih, '');
    const obj = Object.assign({ id: idBaru_(), nama_asal: '', status: 'OK', nota: 'Ditambah admin', dikemaskini: kini_() }, bersih);
    sh.appendRow(SH.LANTIKAN.keys.map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
    laporanAuto_([bersih.tahun]);
    return obj;
  });
}

/** ADMIN: padam lantikan. */
function padamLantikan(id) {
  wajibAdmin_();
  return kunci_(function () {
    const r = cari_('LANTIKAN', String(id || ''));
    sheet_('LANTIKAN').deleteRow(r._row);
    laporanAuto_([r.tahun]);
    return { id: r.id };
  });
}

/** ADMIN: sahkan padanan automatik (AUTO → OK) secara pukal. */
function sahkanLantikan(ids) {
  wajibAdmin_();
  if (!Array.isArray(ids) || !ids.length) throw new Error('Tiada lantikan dipilih.');
  const set = {}; ids.forEach(function (i) { set[String(i)] = 1; });
  return kunci_(function () {
    const sh = sheet_('LANTIKAN'), last = sh.getLastRow();
    if (last < 2) return { disahkan: 0 };
    const cS = SH.LANTIKAN.keys.indexOf('status'), cK = SH.LANTIKAN.keys.indexOf('dikemaskini');
    const all = sh.getRange(2, 1, last - 1, SH.LANTIKAN.keys.length).getValues();
    const kolS = [], kolK = [];
    let n = 0;
    const masa = kini_();
    all.forEach(function (r) {
      let s = r[cS], k = r[cK];
      if (set[String(r[0])] && s === 'AUTO' && String(r[3]).trim()) { s = 'OK'; k = masa; n++; }
      kolS.push([s]); kolK.push([k]);
    });
    if (n) {
      sh.getRange(2, cS + 1, kolS.length, 1).setValues(kolS);
      sh.getRange(2, cK + 1, kolK.length, 1).setValues(kolK);
    }
    return { disahkan: n };
  });
}

/** ADMIN: salin lantikan beberapa jawatankuasa dari satu tahun ke tahun lain (tanpa pendua). */
function salinLantikan(kodList, dariTahun, keTahun) {
  wajibAdmin_();
  const dari = tahunSah_(dariTahun), ke = tahunSah_(keTahun);
  if (dari === ke) throw new Error('Tahun sumber dan sasaran mesti berbeza.');
  if (!Array.isArray(kodList) || !kodList.length) throw new Error('Pilih sekurang-kurangnya satu jawatankuasa.');
  const kods = {}; kodList.forEach(function (k) { kods[kodSah_(k)] = 1; });
  return kunci_(function () {
    const semua = baca_('LANTIKAN');
    const wujud = {};
    semua.forEach(function (r) { if (r.tahun === ke) wujud[r.kod + '|' + r.guru + '|' + r.tugas] = 1; });
    const baris = [];
    semua.forEach(function (r) {
      if (r.tahun !== dari || !kods[r.kod] || !r.guru || r.status === 'SEMAK') return;
      const k = r.kod + '|' + r.guru + '|' + r.tugas;
      if (wujud[k]) return;
      wujud[k] = 1;
      const obj = { id: idBaru_(), tahun: ke, kod: r.kod, guru: r.guru, tugas: r.tugas, keterangan: r.keterangan,
        nama_asal: r.nama_asal, status: 'OK', nota: 'Disalin dari ' + dari, dikemaskini: kini_(), ahli: r.ahli || '' };
      baris.push(SH.LANTIKAN.keys.map(function (k2) { return obj[k2]; }));
    });
    if (baris.length) {
      const sh = sheet_('LANTIKAN'), mula = sh.getLastRow() + 1;
      pastikanBaris_(sh, mula + baris.length - 1);
      sh.getRange(mula, 1, baris.length, baris[0].length).setValues(baris);
      laporanAuto_([ke]);
    }
    return { disalin: baris.length };
  });
}

/** ADMIN: tambah atau ubah jawatankuasa (termasuk wajaran). */
function simpanJawatankuasa(d) {
  wajibAdmin_();
  d = d || {};
  const kod = String(d.kod || '').trim().toUpperCase();
  if (!/^[A-Z]{1,3}\d{1,3}$/.test(kod)) throw new Error('Kod tidak sah (contoh: AT27, BK21, PT24).');
  const bersih = {
    kod: kod,
    unit: pilih_(d.unit, 'Unit', UNIT_SAH),
    jenis: pilih_(d.jenis, 'Jenis', ['T', 'K']),
    nama: teks_(d.nama, 'Nama jawatankuasa', 3, 200),
    wattage: d.wattage === '' || d.wattage === null || d.wattage === undefined ? '' : nombor_(d.wattage, 'Wajaran Jawatankuasa', 0, 50),
    status: pilih_(d.status || 'AKTIF', 'Status', ['AKTIF', 'TIDAK AKTIF']),
    catatan: teks_(d.catatan, 'Catatan', 0, 300),
    berat: yaBerat_(d.berat)
  };
  return kunci_(function () {
    const sh = sheet_('JK');
    if (lengkapHeader_(sh, 'JK').indexOf('berat') > -1) tandaBeratAwal_(sh); // jika setup() belum dijalankan selepas kemas kini kod
    const r = baca_('JK').filter(function (x) { return x.kod === kod; })[0];
    if (d.baru && r) throw new Error('Kod ' + kod + ' sudah wujud.');
    if (r) tulisBaris_(sh, 'JK', r._row, bersih);
    else sh.appendRow(SH.JK.keys.map(function (k) { return bersih[k]; }));
    laporanAuto_(null);
    return bersih;
  });
}

/** ADMIN: tulis laporan pemberat satu tahun ke tab "Laporan <tahun>".
 *  (Kini dikemas kini AUTOMATIK selepas setiap perubahan data; fungsi ini dikekalkan untuk jana manual dari editor.) */
function janaLaporan(tahun) {
  wajibAdmin_();
  const th = tahunSah_(tahun);
  return kunci_(function () { return tulisLaporan_(th); });
}

/** Tulis tab "Laporan <tahun>" (dalaman — dipanggil dalam kunci_). */
function tulisLaporan_(th) {
  const jk = peta_(baca_('JK'), 'kod'), tg = peta_(baca_('TUGAS'), 'tugas');
  const agg = {};
  baca_('GURU').forEach(function (g) {
    if (String(g.status).toUpperCase() === 'KUMPULAN' || String(g.status).toUpperCase() === 'LUAR') return; // bukan staf: tidak dikira
    agg[g.id] = { g: g, bil: 0, pemberat: 0, TPKA: 0, TPPB: 0, TPPP: 0, LAIN: 0, T: 0, K: 0, tidakDikira: 0 };
  });
  baca_('LANTIKAN').forEach(function (r) {
    if (r.tahun !== th || !r.guru || r.status === 'SEMAK' || !agg[r.guru]) return;
    const a = agg[r.guru], j = jk[r.kod] || {};
    const p = pemberat_(j, tg[r.tugas]);
    a.bil++;
    a[UNIT_SAH.slice(0, 3).indexOf(j.unit) > -1 ? j.unit : 'LAIN']++;
    a[j.jenis === 'K' ? 'K' : 'T']++;
    if (p === null) a.tidakDikira++; else a.pemberat += p;
  });
  const rows = Object.keys(agg).map(function (k) { return agg[k]; })
    .filter(function (a) { return a.bil > 0; })
    .sort(function (a, b) { return b.pemberat - a.pemberat; })
    .map(function (a, i) {
      return [i + 1, a.g.nama, a.g.nogaji, a.g.jabatan, a.g.jawatan, a.g.gred, a.bil, a.TPKA, a.TPPB, a.TPPP, a.LAIN, a.T, a.K, a.pemberat, a.tidakDikira];
    });
  const head = ['Bil', 'Nama', 'No. Gaji', 'Jabatan', 'Jawatan', 'Gred', 'Bil. JK', 'TPKA', 'TPPB', 'TPPP', 'Lain', 'Tahunan', 'Berkala', 'Jumlah Pemberat', 'Lantikan Tidak Dikira'];
  const ss = ss_(), nama = 'Laporan ' + th;
  let sh = ss.getSheetByName(nama);
  if (!sh) sh = ss.insertSheet(nama);
  sh.clear();
  sh.getRange(1, 1).setValue('Laporan Pemberat Jawatankuasa ' + th + ' — ' + tetapan_().NAMA_INSTITUSI + ' (dikemas kini automatik ' + kini_() + ')').setFontWeight('bold');
  sh.getRange(3, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  if (rows.length) sh.getRange(4, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(3);
  return { bil: rows.length, tab: nama };
}

/** Kemas kini tab "Laporan <tahun>" selepas perubahan data. tahunList = senarai tahun terlibat; null = semua tahun.
 *  Ralat di sini TIDAK menggagalkan simpanan (data utama sudah ditulis). */
function laporanAuto_(tahunList) {
  tandaMatriks_(tahunList);
  try {
    lupa_('LANTIKAN'); lupa_('JK'); lupa_('GURU'); lupa_('TUGAS');
    let ys = tahunList;
    if (!ys) { const m = {}; baca_('LANTIKAN').forEach(function (r) { if (r.tahun) m[r.tahun] = 1; }); ys = Object.keys(m); }
    const u = {}; ys.forEach(function (y) { const n = Number(y); if (n >= 2000 && n <= 2100) u[n] = 1; });
    Object.keys(u).forEach(function (y) { tulisLaporan_(Number(y)); });
    return '';
  } catch (e) {
    console.error('laporanAuto_: ' + (e && e.stack || e));
    return String(e && e.message || e);
  }
}



/* ============================================================ EKSPORT MATRIKS JAWATAN (ADMIN) */
const UNIT_MATRIKS = [['TPKA', '#fbd5c0', '#fdeee6'], ['TPPP', '#cfe3c0', '#ecf4e5'], ['TPPB', '#c9dcf3', '#e9f1fb']];
const JAB_URUT = ['SAINS', 'MATEMATIK', 'BAHASA', 'SAINS SOSIAL', 'PENGURUSAN'];
const KOD_LAIN = { 'PENASIHAT': 'PN', 'BENDAHARI': 'B', 'BENDAHARI 1': 'B', 'BENDAHARI 2': 'B', 'PENOLONG BENDAHARI': 'PB', 'PEMERHATI': 'PM', 'URUSETIA': 'U',
  'PENDAKWA': 'PD', 'PENDAKWA SILIH GANTI': 'PD', 'CEO': 'CEO', 'ACEO': 'ACEO', 'NAIB PENGERUSI': 'NP', 'NAIB PRESIDEN': 'NP', 'TIMBALAN PENGERUSI': 'NP',
  'PENGERUSI SILIH GANTI': 'PSG', 'PENOLONG SETIAUSAHA': 'PS', 'KETUA ELEMEN': 'KE', 'KETUA ZON': 'KZ', 'KETUA AJK': 'KA', 'MENTOR': 'M', 'KETUA PENILAI': 'KP',
  'PENILAI': 'PNL', 'PENOLONG KETUA GURU ASRAMA': 'PKGA', 'PENOLONG PENYELARAS': 'PP', 'EX-OFFICIO': 'EX', 'PEGAWAI PENGESAH': 'PG', 'PEGAWAI PENYEMAK': 'PG', 'PEGAWAI PENYEDIA': 'PG' };
const KUMP_EKSPORT = { GURU: 'Guru (akademik)', PENGURUSAN: 'Pengurusan tertinggi', KAKITANGAN: 'Kakitangan sokongan', SEMUA: 'Semua staf aktif' };

/** P = Penyelaras/Pengerusi/Presiden/Ketua Guru Asrama/Ketua Jabatan, S = Setiausaha, A = AJK/Ahli, L = lain-lain */
function katTugas_(t) {
  t = String(t || '').toUpperCase().trim();
  if (/^(PENYELARAS( BERKALA)?|PENGERUSI( \d)?|PRESIDEN|KETUA GURU ASRAMA|KETUA JABATAN)$/.test(t)) return 'P';
  if (/^SETIAUSAHA( BERKALA| \d)?$/.test(t)) return 'S';
  if (/^(AJK( BERKALA)?|AHLI)$/.test(t)) return 'A';
  return 'L';
}
function kodSel_(t) {
  const k = katTugas_(t); if (k !== 'L') return k;
  const u = String(t || '').toUpperCase().trim();
  return KOD_LAIN[u] || u.split(/\s+/).map(function (w) { return w.charAt(0); }).join('');
}
function kumpStaf_(g) {
  if (!g || String(g.status || 'AKTIF').toUpperCase() !== 'AKTIF') return '';
  if (['PENGETUA', 'TPKA', 'TPPB', 'TPPP'].indexOf(String(g.jawatan || '').toUpperCase()) > -1) return 'PENGURUSAN';
  if (String(g.jabatan || '').toUpperCase() === 'PENTADBIRAN') return 'KAKITANGAN';
  return 'GURU';
}
function natKod_(a, b) { return String(a).localeCompare(String(b), 'en', { numeric: true }); }
function formulaRingkas_(rng, lain) {
  const c = function (x) { return 'COUNTIF(' + rng + ',"' + x + '")'; };
  let f = '=TEXTJOIN(" + ",TRUE,IF(' + c('P') + '>0,' + c('P') + '&"P",""),IF(' + c('S') + '>0,' + c('S') + '&"S",""),IF(' + c('A') + '>0,' + c('A') + '&"A","")';
  if (lain) f += ',IF(COUNTA(' + rng + ')-' + c('P') + '-' + c('S') + '-' + c('A') + '>0,COUNTA(' + rng + ')-' + c('P') + '-' + c('S') + '-' + c('A') + '&" lain","")';
  return f + ')';
}
function tabBaru_(ss, nama, perluBaris, perluLajur) {
  let sh = ss.getSheetByName(nama);
  if (sh) { sh.clear(); try { sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart(); } catch (e) { /* tiada merge */ } }
  else sh = ss.insertSheet(nama);
  // Tab baharu Google Sheets hanya ada 26 lajur (A–Z) & 1000 baris: tambah jika perlu
  const mc = sh.getMaxColumns(), mr = sh.getMaxRows();
  if (perluLajur && mc < perluLajur) sh.insertColumnsAfter(mc, perluLajur - mc);
  if (perluBaris && mr < perluBaris) sh.insertRowsAfter(mr, perluBaris - mr);
  return sh;
}

/** ADMIN: jana 4 tab (Senarai JK & Matriks bagi Tahunan dan Berkala) dalam Google Sheet sistem. */
function eksportMatriks(tahun, kump, muatTurun) {
  wajibAdmin_();
  const th = tahunSah_(tahun);
  kump = KUMP_EKSPORT[kump] ? kump : 'GURU';
  try { PropertiesService.getScriptProperties().setProperty('MATRIKS_KUMP', kump); } catch (e) { /* abaikan */ }
  const hasil = janaMatriks_(th, kump);
  if (muatTurun) hasil.fail = failXlsx_(hasil.tabs, 'Matriks_Jawatan_' + th + '_' + kump + '.xlsx');
  return hasil;
}

/** Jana 4 tab (Senarai JK & Matriks, Tahunan & Berkala) bagi satu tahun — dalaman, tanpa semakan akses. */
function janaMatriks_(th, kump) {
  const G = peta_(baca_('GURU'), 'id'), J = peta_(baca_('JK'), 'kod');
  const L = baca_('LANTIKAN').filter(function (r) { return r.tahun === th; });
  if (!L.length) throw new Error('Tiada lantikan bagi tahun ' + th + '.');
  // jawatan khas = JK tanpa sebarang slot P/S/A (cth. Guru Kelas, Penasihat Kelab)
  const adaPSA = {}, semua = {};
  L.forEach(function (l) { semua[l.kod] = 1; if (katTugas_(l.tugas) !== 'L') adaPSA[l.kod] = 1; });
  const khas = Object.keys(semua).filter(function (k) { return !adaPSA[k]; });
  const staf = Object.keys(G).map(function (id) { return G[id]; })
    .filter(function (g) { const kp = kumpStaf_(g); return kp && (kump === 'SEMUA' || kp === kump); })
    .sort(function (a, b) {
      let ja = JAB_URUT.indexOf(String(a.jabatan).toUpperCase()), jb = JAB_URUT.indexOf(String(b.jabatan).toUpperCase()); ja = ja < 0 ? 99 : ja; jb = jb < 0 ? 99 : jb;
      return ja - jb || String(a.jabatan).localeCompare(String(b.jabatan)) ||
        ((String(b.jawatan).toUpperCase() === 'KETUA JABATAN') - (String(a.jawatan).toUpperCase() === 'KETUA JABATAN')) || String(a.nama).localeCompare(String(b.nama));
    });
  const inst = tetapan_().NAMA_INSTITUSI, masa = kini_();
  return kunci_(function () {
    const ss = ss_(), tabs = [];
    ['T', 'K'].forEach(function (jenis) {
      const lbl = jenis === 'K' ? 'Berkala' : 'Tahunan';
      // senarai JK ikut unit
      const K = [];
      UNIT_MATRIKS.forEach(function (u) {
        const ks = Object.keys(semua).filter(function (k) { const j = J[k]; return j && j.unit === u[0] && (j.jenis === 'K' ? 'K' : 'T') === jenis && khas.indexOf(k) < 0; }).sort(natKod_);
        ks.forEach(function (k, i) { K.push({ kod: k, unit: u[0], warna: u[1], cerah: u[2], no: i + 1 }); });
      });
      if (!K.length) return;
      const idx = {}; K.forEach(function (k, i) { idx[k.kod] = i; });
      const per = K.map(function () { return { P: [], S: [], A: 0, L: 0, kos: 0 }; });
      const sel = {};
      L.forEach(function (l) {
        const i = idx[l.kod]; if (i === undefined) return;
        const kat = katTugas_(l.tugas), d = per[i];
        if (!l.guru || l.status === 'SEMAK') { d.kos++; return; }
        const nm = G[l.guru] ? G[l.guru].nama : (l.nama_asal || '?');
        if (kat === 'P') d.P.push(nm); else if (kat === 'S') d.S.push(nm); else if (kat === 'A') d.A++; else d.L++;
        const m = sel[l.guru] || (sel[l.guru] = {}); const v = m[i] || (m[i] = []); const ks = kodSel_(l.tugas); if (v.indexOf(ks) < 0) v.push(ks);
      });

      // ---- Tab 1: Senarai JK
      const sh1 = tabBaru_(ss, 'Senarai JK ' + lbl + ' ' + th, K.length + 10, 12);
      const head1 = ['Unit', 'Bil', '#', 'Nama Jawatankuasa', 'Kod', 'Penyelaras', 'Setiausaha', 'AJK', 'Lain-lain', 'Slot kosong'];
      sh1.getRange(1, 1).setValue('SENARAI JAWATANKUASA ' + lbl.toUpperCase() + ' ' + th + ' — ' + inst).setFontWeight('bold').setFontSize(13);
      sh1.getRange(2, 1).setValue('Dijana daripada Sistem Agihan Tugas KuKla pada ' + masa + '. Jangan ubah tab ini secara manual — jana semula dari app.').setFontStyle('italic').setFontColor('#6b7686');
      sh1.getRange(4, 1, 1, head1.length).setValues([head1]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
      const rows1 = K.map(function (k, i) {
        const d = per[i];
        return [k.no === 1 ? k.unit : '', i + 1, k.no, J[k.kod].nama, k.kod, d.P.join('\n'), d.S.join('\n'), d.A || '', d.L || '', d.kos || ''];
      });
      sh1.getRange(5, 1, rows1.length, head1.length).setValues(rows1).setVerticalAlignment('top').setWrap(true);
      sh1.getRange(5, 1, rows1.length, head1.length).setBackgrounds(K.map(function (k) { return head1.map(function () { return k.cerah; }); }));
      sh1.getRange(5, 1, rows1.length, 1).setFontWeight('bold');
      sh1.setColumnWidth(1, 60); sh1.setColumnWidth(2, 40); sh1.setColumnWidth(3, 36); sh1.setColumnWidth(4, 360); sh1.setColumnWidth(5, 55);
      sh1.setColumnWidth(6, 260); sh1.setColumnWidth(7, 260); [8, 9, 10].forEach(function (c) { sh1.setColumnWidth(c, 75); });
      sh1.getRange(5, 8, rows1.length, 3).setHorizontalAlignment('center');
      sh1.setFrozenRows(4);
      tabs.push(sh1.getName());

      // ---- Tab 2: Matriks
      const c0 = 4, nK = K.length, cJ = c0 + nK;               // lajur D.. = JK, lajur selepas = JUMLAH
      const sh2 = tabBaru_(ss, 'Matriks ' + lbl + ' ' + th, staf.length + 30 + 15, cJ + 2);
      sh2.getRange(1, 1).setValue('MATRIKS JAWATAN ' + lbl.toUpperCase() + ' ' + th + ' — ' + KUMP_EKSPORT[kump] + ' — ' + inst).setFontWeight('bold').setFontSize(13);
      sh2.getRange(2, 1).setValue('Dijana ' + masa + ' · P = Penyelaras/Pengerusi · S = Setiausaha · A = AJK/Ahli · PN Penasihat · B Bendahari · PM Pemerhati · U Urusetia · PD Pendakwa · PSG Pengerusi Silih Ganti · NP Naib/Timbalan · KE Ketua Elemen · KZ Ketua Zon · KA Ketua AJK · PKGA Penolong Ketua Guru Asrama · KP Ketua Penilai · PNL Penilai · M Mentor · PG Pegawai · EX Ex-Officio')
        .setFontStyle('italic').setFontColor('#6b7686');
      // jalur unit (baris 3), no. JK (baris 4), nama JK (baris 5)
      let c = c0;
      UNIT_MATRIKS.forEach(function (u) {
        const n = K.filter(function (k) { return k.unit === u[0]; }).length; if (!n) return;
        const r = sh2.getRange(3, c, 1, n); if (n > 1) r.merge();
        r.setValue(u[0]).setBackground(u[1]).setFontWeight('bold').setHorizontalAlignment('center'); c += n;
      });
      sh2.getRange(4, c0, 1, nK).setValues([K.map(function (k) { return k.no; })]).setHorizontalAlignment('center').setFontWeight('bold');
      sh2.getRange(5, c0, 1, nK).setValues([K.map(function (k) { return J[k.kod].nama + ' (' + k.kod + ')'; })])
        .setTextRotation(90).setVerticalAlignment('bottom').setHorizontalAlignment('center').setFontSize(8).setFontWeight('bold');
      sh2.getRange(4, c0, 2, nK).setBackgrounds([K.map(function (k) { return k.cerah; }), K.map(function (k) { return k.cerah; })]);
      sh2.getRange(5, 1, 1, 3).setValues([['', 'BIL', 'NAMA / JAWATANKUASA']]).setFontWeight('bold').setVerticalAlignment('bottom');
      sh2.getRange(5, cJ).setValue('JUMLAH').setFontWeight('bold').setVerticalAlignment('bottom');
      sh2.setRowHeight(5, 230);
      // baris guru
      const data = [], warna = [], fwarna = [], jenisBaris = []; let jab = null, bil = 0;
      staf.forEach(function (g) {
        if (g.jabatan !== jab) {
          jab = g.jabatan; const r = ['', '', String(jab || '—').toUpperCase()]; for (let i = 0; i < nK; i++) r.push(''); r.push('');
          data.push(r); warna.push(r.map(function () { return '#eef2f6'; })); fwarna.push(r.map(function () { return '#1f3a5f'; })); jenisBaris.push('G');
        }
        bil++;
        const m = sel[g.id] || {}, r = ['', bil, g.nama + (String(g.jawatan).toUpperCase() === 'KETUA JABATAN' ? ' (KJ)' : '')], w = ['#ffffff', '#ffffff', '#ffffff'], f = ['#000000', '#000000', '#000000'];
        for (let i = 0; i < nK; i++) {
          const v = m[i] ? m[i].join('/') : ''; r.push(v);
          const k0 = v ? v.split('/')[0] : '';
          w.push(k0 === 'P' ? '#dbeafe' : k0 === 'S' ? '#dcfce7' : (k0 && k0 !== 'A') ? '#f3e8ff' : '#ffffff');
          f.push(k0 === 'P' ? '#1e40af' : k0 === 'S' ? '#166534' : (k0 && k0 !== 'A') ? '#6b21a8' : '#334155');
        }
        r.push(''); w.push('#ffffff'); f.push('#000000');
        data.push(r); warna.push(w); fwarna.push(f); jenisBaris.push('R');
      });
      const r0 = 6, nR = data.length, nC = cJ;
      if (nR) {
        const rg = sh2.getRange(r0, 1, nR, nC);
        rg.setValues(data); rg.setBackgrounds(warna); rg.setFontColors(fwarna);
        sh2.getRange(r0, c0, nR, nK).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(9);
        const huruf = function (col) { let s = ''; while (col > 0) { const m = (col - 1) % 26; s = String.fromCharCode(65 + m) + s; col = Math.floor((col - 1) / 26); } return s; };
        const cA = huruf(c0), cZ = huruf(cJ - 1);
        const fm = jenisBaris.map(function (t, i) { return [t === 'R' ? formulaRingkas_(cA + (r0 + i) + ':' + cZ + (r0 + i), true) : '']; });
        sh2.getRange(r0, cJ, nR, 1).setFormulas(fm).setFontWeight('bold');
        jenisBaris.forEach(function (t, i) { if (t === 'G') sh2.getRange(r0 + i, 1, 1, nC).setFontWeight('bold'); });
        // baris jumlah setiap JK
        const rj = r0 + nR + 1;
        sh2.getRange(rj, 3).setValue('JUMLAH SETIAP JAWATANKUASA').setFontWeight('bold');
        sh2.getRange(rj, c0, 1, nK).setFormulas([K.map(function (k, i) { const col = huruf(c0 + i); return formulaRingkas_(col + r0 + ':' + col + (r0 + nR - 1), false); })])
          .setTextRotation(90).setFontWeight('bold').setFontSize(8).setHorizontalAlignment('center').setBackground('#f1f5f9');
        sh2.setRowHeight(rj, 80);
        sh2.getRange(rj + 1, 3).setValue('Slot belum dilantik').setFontStyle('italic');
        sh2.getRange(rj + 1, c0, 1, nK).setValues([per.map(function (d) { return d.kos || ''; })]).setHorizontalAlignment('center').setFontColor('#dc2626');
      }
      sh2.setColumnWidth(1, 10); sh2.setColumnWidth(2, 36); sh2.setColumnWidth(3, 290);
      for (let i = 0; i < nK; i++) sh2.setColumnWidth(c0 + i, 28);
      sh2.setColumnWidth(cJ, 150);
      sh2.setFrozenRows(5); sh2.setFrozenColumns(3);
      tabs.push(sh2.getName());
    });
    return { tabs: tabs, staf: staf.length, kumpulan: KUMP_EKSPORT[kump] };
  });
}

/* ---- Kemas kini automatik tab Matriks & Senarai JK ----
 * Supaya simpanan kekal pantas, tab matriks TIDAK dijana semasa simpan. Setiap perubahan hanya
 * "menanda" tahun terlibat dan menjadualkan satu trigger ~1 minit kemudian. Banyak perubahan
 * berturut-turut digabung menjadi satu kemas kini. */
const MATRIKS_TUNDA_MS = 60 * 1000;
function tandaMatriks_(tahunList) {
  try {
    const p = PropertiesService.getScriptProperties();
    let lama = []; try { lama = JSON.parse(p.getProperty('MATRIKS_KOTOR') || '[]'); } catch (e) { lama = []; }
    const baru = tahunList ? tahunList.map(Number).filter(function (y) { return y >= 2000 && y <= 2100; }) : ['*'];
    const gabung = lama.concat(baru).filter(function (v, i, a) { return a.indexOf(v) === i; });
    p.setProperty('MATRIKS_KOTOR', JSON.stringify(gabung));
    const ada = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'kemaskiniMatriksAuto'; });
    if (!ada) ScriptApp.newTrigger('kemaskiniMatriksAuto').timeBased().after(MATRIKS_TUNDA_MS).create();
  } catch (e) { console.error('tandaMatriks_: ' + (e && e.stack || e)); }
}

/** Dijalankan oleh trigger masa (atau admin dari editor): jana semula tab matriks bagi tahun yang berubah.
 *  Hanya tahun aktif, dan tahun lain yang tab matriksnya sudah wujud, dikemas kini. */
function kemaskiniMatriksAuto(e) {
  if (!(e && e.triggerUid)) wajibAdmin_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'kemaskiniMatriksAuto') ScriptApp.deleteTrigger(t); });
  const p = PropertiesService.getScriptProperties();
  let kotor = []; try { kotor = JSON.parse(p.getProperty('MATRIKS_KOTOR') || '[]'); } catch (x) { kotor = []; }
  p.deleteProperty('MATRIKS_KOTOR');
  const kump = KUMP_EKSPORT[p.getProperty('MATRIKS_KUMP')] ? p.getProperty('MATRIKS_KUMP') : 'GURU';
  const aktif = Number(tetapan_().TAHUN_AKTIF), ss = ss_();
  let tahun = kotor.indexOf('*') > -1
    ? Object.keys(baca_('LANTIKAN').reduce(function (m, r) { if (r.tahun) m[r.tahun] = 1; return m; }, {})).map(Number)
    : kotor.map(Number);
  tahun = tahun.filter(function (y, i, a) { return a.indexOf(y) === i && (y === aktif || ss.getSheetByName('Matriks Tahunan ' + y)); });
  const hasil = [];
  tahun.forEach(function (y) {
    try { lupa_('LANTIKAN'); lupa_('JK'); lupa_('GURU'); hasil.push(y + ': ' + janaMatriks_(y, kump).tabs.length + ' tab'); }
    catch (x) { console.error('kemaskiniMatriksAuto ' + y + ': ' + (x && x.message || x)); hasil.push(y + ': gagal'); }
  });
  return hasil;
}

/** Salin tab-tab terpilih ke fail sementara, eksport sebagai .xlsx (base64), kemudian buang fail sementara.
 *  Fail dijana oleh akaun pemilik skrip, jadi pengguna tidak perlu akses ke Google Sheet sistem. */
function failXlsx_(tabs, nama) {
  const src = ss_(), tmp = SpreadsheetApp.create('SEMENTARA - ' + nama);
  try {
    const asal = tmp.getSheets();
    tabs.forEach(function (n) { const sh = src.getSheetByName(n); if (sh) sh.copyTo(tmp).setName(n); });
    asal.forEach(function (s) { tmp.deleteSheet(s); });
    SpreadsheetApp.flush();
    const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('Tab berjaya dijana dalam Sheet, tetapi fail Excel gagal disediakan (kod ' + res.getResponseCode() + ').');
    return { nama: nama, data: Utilities.base64Encode(res.getBlob().getBytes()) };
  } finally {
    try { DriveApp.getFileById(tmp.getId()).setTrashed(true); } catch (e) { /* abaikan */ }
  }
}

/* ============================================================ PENGURUSAN GURU / STAF (ADMIN) */

const STATUS_GURU = ['AKTIF', 'PINDAH', 'KUMPULAN', 'LUAR'];

/** Senarai pilihan dropdown = nilai sedia ada dalam tab Guru (tidak kosong, unik, tersusun). */
function pilihanGuru_() {
  const p = { jabatan: {}, subjek: {}, jawatan: {}, gred: {} };
  baca_('GURU').forEach(function (g) {
    Object.keys(p).forEach(function (k) {
      const v = String(g[k] || '').trim().toUpperCase();
      if (v) p[k][v] = 1;
    });
  });
  const out = {};
  Object.keys(p).forEach(function (k) { out[k] = Object.keys(p[k]).sort(); });
  out.jn = ['L', 'P'];
  out.status = STATUS_GURU.slice();
  return out;
}

/** ADMIN: tambah guru/staf baharu (tiada d.id) atau ubah maklumat (ada d.id). */
function simpanGuru(d) {
  wajibAdmin_();
  d = d || {};
  return kunci_(function () {
    lupa_('GURU');
    const semua = baca_('GURU');
    const lama = d.id ? semua.filter(function (g) { return g.id === String(d.id); })[0] : null;
    if (d.id && !lama) throw new Error('Rekod guru tidak dijumpai — sila muat semula.');
    const pil = pilihanGuru_();
    // Dropdown: mesti dari senarai sedia ada (nilai asal rekod yang diubah juga dibenarkan)
    const dariSenarai = function (v, label, list, wajib) {
      const s = String(v || '').trim().toUpperCase();
      if (!s) { if (wajib) throw new Error(label + ' wajib dipilih.'); return ''; }
      const asal = lama ? String(lama[label === 'Jantina' ? 'jn' : label.toLowerCase()] || '').trim().toUpperCase() : '';
      if (list.indexOf(s) === -1 && s !== asal) throw new Error(label + ' "' + s + '" tiada dalam senarai pilihan.');
      return s;
    };
    const nama = teks_(String(d.nama || '').toUpperCase(), 'Nama', 3, 120).replace(/\s+/g, ' ');
    const nogaji = String(d.nogaji || '').trim();
    if (nogaji && !/^\d{4,8}$/.test(nogaji)) throw new Error('No. Gaji mesti nombor (4–8 digit).');
    const status = pilih_(d.status || 'AKTIF', 'Status', STATUS_GURU);
    const bukanStaf = status === 'KUMPULAN' || status === 'LUAR';
    semua.forEach(function (g) {
      if (lama && g.id === lama.id) return;
      if (String(g.nama).trim().toUpperCase() === nama) throw new Error('Nama "' + nama + '" sudah wujud dalam senarai.');
      if (nogaji && String(g.nogaji) === nogaji) throw new Error('No. Gaji ' + nogaji + ' sudah digunakan oleh ' + g.nama + '.');
    });
    const emel = String(d.emel || '').trim().toLowerCase();
    if (emel && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(emel)) throw new Error('Format e-mel tidak sah.');
    const obj = {
      id: lama ? lama.id : idGuruBaru_(semua),
      nogaji: nogaji,
      nama: nama,
      jn: dariSenarai(d.jn, 'Jantina', pil.jn, !bukanStaf),
      jabatan: dariSenarai(d.jabatan, 'Jabatan', pil.jabatan, !bukanStaf),
      subjek: dariSenarai(d.subjek, 'Subjek', pil.subjek, false),
      jawatan: dariSenarai(d.jawatan, 'Jawatan', pil.jawatan, !bukanStaf),
      gred: dariSenarai(d.gred, 'Gred', pil.gred, false),
      emel: emel,
      status: status,
      catatan: lama ? (lama.catatan || '') : '',
      ahli_kumpulan: status !== 'KUMPULAN' ? '' : (d.ahli_kumpulan === undefined ? (lama ? lama.ahli_kumpulan || '' : '') : pautanKumpulanSah_(d.ahli_kumpulan))
    };
    const sh = sheet_('GURU');
    const row = SH.GURU.keys.map(function (k) { return obj[k] === undefined ? '' : obj[k]; });
    if (lama) sh.getRange(lama._row, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    lupa_('GURU');
    laporanAuto_(null);
    return obj;
  });
}

/**
 * ADMIN: urus guru yang berpindah.
 *   mod 'PINDAH' : kekalkan rekod & semua lantikan, status ditukar PINDAH
 *   mod 'SERAH'  : semua lantikan diserahkan kepada pengganti, kemudian rekod dipadam
 *                  (lantikan yang pengganti sudah pegang — tahun, JK & tugas sama — dibuang, tidak diduakan)
 *   mod 'PADAM'  : rekod DAN semua lantikan dipadam
 */
function padamGuru(id, mod, penggantiId) {
  wajibAdmin_();
  id = String(id || '');
  mod = pilih_(mod, 'Tindakan', ['PINDAH', 'SERAH', 'PADAM']);
  return kunci_(function () {
    lupa_('GURU');
    const g = baca_('GURU').filter(function (x) { return x.id === id; })[0];
    if (!g) throw new Error('Rekod guru tidak dijumpai — sila muat semula.');

    if (mod === 'PINDAH') {
      const sh = sheet_('GURU');
      sh.getRange(g._row, SH.GURU.keys.indexOf('status') + 1).setValue('PINDAH');
      lupa_('GURU');
      laporanAuto_(null);
      return { mod: mod, nama: g.nama };
    }

    let ganti = null;
    if (mod === 'SERAH') {
      ganti = baca_('GURU').filter(function (x) { return x.id === String(penggantiId || ''); })[0];
      if (!ganti) throw new Error('Sila pilih pengganti yang sah.');
      if (ganti.id === g.id) throw new Error('Pengganti tidak boleh orang yang sama.');
    }

    const shL = sheet_('LANTIKAN'), keys = SH.LANTIKAN.keys, last = shL.getLastRow();
    const iG = keys.indexOf('guru'), iT = keys.indexOf('tahun'), iKod = keys.indexOf('kod'), iTg = keys.indexOf('tugas'),
          iN = keys.indexOf('nota'), iK = keys.indexOf('dikemaskini'), iS = keys.indexOf('status');
    let diserah = 0, dipadam = 0;
    if (last >= 2) {
      const all = shL.getRange(2, 1, last - 1, keys.length).getValues();
      const wujud = {};
      if (ganti) all.forEach(function (r) { if (String(r[iG]) === ganti.id) wujud[[r[iT], r[iKod], r[iTg]].join('|')] = 1; });
      const masa = kini_();
      const baki = [];
      all.forEach(function (r) {
        if (String(r[0]).trim() === '') return;
        if (String(r[iG]) !== g.id) { baki.push(r); return; }
        if (ganti) {
          const k = [r[iT], r[iKod], r[iTg]].join('|');
          if (wujud[k]) { dipadam++; return; }
          wujud[k] = 1;
          r[iG] = ganti.id; r[iN] = 'Diserahkan dari ' + g.nama; r[iK] = masa;
          if (r[iS] === 'AUTO') r[iS] = 'OK';
          diserah++; baki.push(r);
        } else { dipadam++; }
      });
      if (diserah || dipadam) {
        shL.getRange(2, 1, last - 1, keys.length).clearContent();
        if (baki.length) shL.getRange(2, 1, baki.length, keys.length).setValues(baki);
      }
    }
    sheet_('GURU').deleteRow(g._row);
    lupa_('GURU');
    laporanAuto_(null);
    return { mod: mod, nama: g.nama, diserah: diserah, dipadam: dipadam, pengganti: ganti ? ganti.nama : '' };
  });
}

/* ============================================================ DALAMAN (_ = tidak boleh dipanggil dari browser) */

function ss_() {
  if (_c.ss) return _c.ss;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  _c.ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!_c.ss) throw new Error('Sistem belum disediakan. Jalankan setup() dahulu.');
  return _c.ss;
}

function sheet_(k) {
  const sh = ss_().getSheetByName(SH[k].name);
  if (!sh) throw new Error('Tab "' + SH[k].name + '" tiada. Jalankan setup().');
  if (!_c['lj_' + k] && sh.getMaxColumns && sh.getMaxColumns() < SH[k].keys.length) sh.insertColumnsAfter(sh.getMaxColumns(), SH[k].keys.length - sh.getMaxColumns());
  _c['lj_' + k] = 1;
  return sh;
}

function baca_(k) {
  if (_c['t_' + k]) return _c['t_' + k];
  const def = SH[k], sh = sheet_(k), last = sh.getLastRow();
  const out = [];
  if (last >= 2) {
    const nc = sh.getMaxColumns ? Math.min(def.keys.length, sh.getMaxColumns()) : def.keys.length;
    sh.getRange(2, 1, last - 1, nc).getValues().forEach(function (r, i) {
      if (String(r[0]).trim() === '') return;
      const o = { _row: i + 2 };
      def.keys.forEach(function (key, j) {
        let v = j < r.length ? r[j] : '';
        if (Object.prototype.toString.call(v) === '[object Date]') v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
        o[key] = typeof v === 'string' ? v.trim() : v;
      });
      out.push(o);
    });
  }
  out.forEach(function (o) {
    if (k === 'LANTIKAN') { o.tahun = Number(o.tahun); o.id = String(o.id); o.guru = String(o.guru || ''); o.ahli = String(o.ahli || ''); }
    if (k === 'GURU') { o.id = String(o.id); o.nogaji = String(o.nogaji || ''); o.gred = String(o.gred || ''); o.emel = String(o.emel || '').toLowerCase(); o.ahli_kumpulan = String(o.ahli_kumpulan || ''); }
    if (k === 'JK') { o.kod = String(o.kod).toUpperCase(); o.wattage = o.wattage === '' ? '' : Number(o.wattage); o.berat = yaBerat_(o.berat); }
    if (k === 'TUGAS') { o.wajar = o.wajar === '' ? '' : Number(o.wajar); o.susun = Number(o.susun) || 999; }
  });
  _c['t_' + k] = out;
  return out;
}

function lupa_(k) { delete _c['t_' + k]; }
/** Pastikan tab mempunyai sekurang-kurangnya n baris (Google menolak getRange di luar saiz tab). */
function pastikanBaris_(sh, n) { const m = sh.getMaxRows(); if (n > m) sh.insertRowsAfter(m, n - m); }

function tulisBaris_(sh, k, row, obj) {
  sh.getRange(row, 1, 1, SH[k].keys.length).setValues([SH[k].keys.map(function (key) { return obj[key] === undefined ? '' : obj[key]; })]);
}

function cari_(k, id) {
  const r = baca_(k).filter(function (x) { return String(x.id) === id; })[0];
  if (!id || !r) throw new Error('Rekod tidak dijumpai — mungkin telah dipadam. Sila muat semula.');
  return r;
}

function peta_(list, key) { const m = {}; list.forEach(function (x) { m[x[key]] = x; }); return m; }

function buangRow_(r) { const o = Object.assign({}, r); delete o._row; return o; }

function kunci_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    lupa_('LANTIKAN'); lupa_('JK');
    const hasil = fn();
    SpreadsheetApp.flush();
    return hasil;
  } finally {
    lock.releaseLock();
  }
}

function tetapan_() {
  if (_c.tet) return _c.tet;
  const m = {};
  DEFAULT_TETAPAN.forEach(function (r) { m[r[0]] = r[1]; });
  try { baca_('TETAPAN').forEach(function (r) { if (r.kunci && String(r.nilai) !== '') m[String(r.kunci)] = r.nilai; }); } catch (e) { /* lalai */ }
  m.TAHUN_AKTIF = Number(m.TAHUN_AKTIF) || new Date().getFullYear();
  m.HAD_PEMBERAT = Number(m.HAD_PEMBERAT) > 0 ? Number(m.HAD_PEMBERAT) : 300;
  m.MOD_AKSES = String(m.MOD_AKSES).toUpperCase() === 'ADMIN_SAHAJA' ? 'ADMIN_SAHAJA' : 'SEMUA_LIHAT';
  m.AMBANG_AMARAN = Number(m.AMBANG_AMARAN) > 0 ? Number(m.AMBANG_AMARAN) : Math.round(m.HAD_PEMBERAT * 0.9);
  m.AMBANG_RENDAH = Number(m.AMBANG_RENDAH) >= 0 ? Number(m.AMBANG_RENDAH) : Math.round(m.HAD_PEMBERAT * 0.5);
  m.AMBANG_PERUBAHAN = Number(m.AMBANG_PERUBAHAN) > 0 ? Number(m.AMBANG_PERUBAHAN) : 80;
  m.AMBANG_BERAT = Number(m.AMBANG_BERAT) >= 1 ? Math.round(Number(m.AMBANG_BERAT)) : 4;
  _c.tet = m;
  return m;
}

/* ============================================================ LOG MASUK (E-MEL + PIN)
 * Google tidak mendedahkan e-mel pengguna luar domain pemilik skrip (Execute as: Me),
 * jadi akses admin & dashboard disahkan melalui E-MEL + PIN:
 *   ADMIN_EMEL + ADMIN_PIN         -> admin penuh (termasuk dashboard)
 *   DASHBOARD_EMEL + DASHBOARD_PIN -> dashboard sahaja (paparan)
 * Pemilik skrip sentiasa admin tanpa log masuk.
 * Sesi = token rawak dalam CacheService (tamat 6 jam tanpa aktiviti). Sesi terbatal
 * serta-merta jika e-mel dibuang dari senarai atau PIN ditukar.
 * ============================================================ */
const SESI_SAAT = 21600;           // 6 jam (maksimum CacheService)
const CUBAAN_MAKS = 5;             // cubaan gagal sebelum dikunci
const KUNCI_SAAT = 900;            // dikunci 15 minit
var _sesi = null;                  // sesi bagi panggilan semasa (diisi oleh panggil)

function senaraiEmel_(v) { return String(v || '').toLowerCase().split(/[,;\s]+/).filter(String); }
function normPin_(v) { const t = String(v === null || v === undefined ? '' : v).trim(); return /^\d+$/.test(t) ? String(Number(t)) : t; }
/** PIN dari Tetapan; '' (dimatikan) jika kosong atau kurang 6 aksara */
function pinTetapan_(kunci) { const raw = String(tetapan_()[kunci] === undefined ? '' : tetapan_()[kunci]).trim(); return raw.length >= 6 ? normPin_(raw) : ''; }
function hash_(t) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
/** Peranan yang sah bagi e-mel + PIN mengikut Tetapan semasa ('' jika tiada) */
function peranan_(emel, pinNorm) {
  const t = tetapan_();
  const aPin = pinTetapan_('ADMIN_PIN'), dPin = pinTetapan_('DASHBOARD_PIN');
  if (aPin && pinNorm === aPin && senaraiEmel_(t.ADMIN_EMEL).indexOf(emel) > -1) return 'ADMIN';
  if (dPin && pinNorm === dPin && senaraiEmel_(t.DASHBOARD_EMEL).indexOf(emel) > -1) return 'DASHBOARD';
  return '';
}

/** AWAM: log masuk dengan e-mel + PIN. Pulangkan token sesi. */
function logMasuk(emel, pin) {
  emel = String(emel || '').trim().toLowerCase();
  const pinN = normPin_(pin);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(emel)) throw new Error('E-mel tidak sah.');
  if (!pinN) throw new Error('Sila masukkan PIN.');
  const cache = CacheService.getScriptCache(), kGagal = 'gagal_' + hash_(emel);
  const gagal = Number(cache.get(kGagal) || 0);
  if (gagal >= CUBAAN_MAKS) throw new Error('Terlalu banyak cubaan gagal. Cuba lagi selepas 15 minit.');
  const peranan = peranan_(emel, pinN);
  if (!peranan) {
    cache.put(kGagal, String(gagal + 1), KUNCI_SAAT);
    throw new Error('E-mel atau PIN tidak sah.' + (gagal + 1 >= CUBAAN_MAKS ? ' Akaun dikunci 15 minit.' : ' Baki cubaan: ' + (CUBAAN_MAKS - gagal - 1) + '.'));
  }
  cache.remove(kGagal);
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  cache.put('sesi_' + token, JSON.stringify({ emel: emel, pin: hash_(pinN), peranan: peranan }), SESI_SAAT);
  return { token: token, peranan: peranan, emel: emel };
}

/** AWAM: tamatkan sesi. */
function logKeluar(token) {
  if (token && /^[a-f0-9]{64}$/i.test(String(token))) CacheService.getScriptCache().remove('sesi_' + token);
  return true;
}

/** Baca & sahkan semula sesi dari token (null jika tiada / tamat / terbatal). */
function sesiDari_(token) {
  if (!token || !/^[a-f0-9]{64}$/i.test(String(token))) return null;
  const cache = CacheService.getScriptCache(), k = 'sesi_' + token, raw = cache.get(k);
  if (!raw) return null;
  let s; try { s = JSON.parse(raw); } catch (e) { return null; }
  const t = tetapan_(), senarai = s.peranan === 'ADMIN' ? t.ADMIN_EMEL : t.DASHBOARD_EMEL;
  const pinKini = pinTetapan_(s.peranan === 'ADMIN' ? 'ADMIN_PIN' : 'DASHBOARD_PIN');
  if (!pinKini || hash_(pinKini) !== s.pin || senaraiEmel_(senarai).indexOf(s.emel) === -1) { cache.remove(k); return null; }
  cache.put(k, raw, SESI_SAAT);   // lanjutkan sesi
  return s;
}

/** Semua panggilan dari app melalui fungsi ini supaya token sesi dapat disemak. */
function panggil(fn, args, token) {
  const API = { getInit: getInit, getLantikan: getLantikan, simpanLantikan: simpanLantikan, padamLantikan: padamLantikan,
    sahkanLantikan: sahkanLantikan, salinLantikan: salinLantikan, simpanJawatankuasa: simpanJawatankuasa,
    janaLaporan: janaLaporan, simpanGuru: simpanGuru, padamGuru: padamGuru, eksportMatriks: eksportMatriks };
  if (!Object.prototype.hasOwnProperty.call(API, fn)) throw new Error('Fungsi tidak dibenarkan.');
  _sesi = sesiDari_(token);
  const tamat = !!token && !_sesi;
  try {
    const r = API[fn].apply(null, Array.isArray(args) ? args : []);
    if (fn === 'getInit' && r && tamat) r.sesiTamat = true;
    return r;
  } finally { _sesi = null; }
}

function pengguna_() {
  const aktif = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const pemilik = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  const lihatSemua = tetapan_().MOD_AKSES === 'SEMUA_LIHAT';
  if (aktif && aktif === pemilik) return { emel: aktif, admin: true, dashboard: true, bolehLihat: true, pemilik: true, logMasuk: false };
  if (_sesi) {
    const adm = _sesi.peranan === 'ADMIN';
    return { emel: _sesi.emel, admin: adm, dashboard: true, bolehLihat: true, pemilik: false, logMasuk: true };
  }
  return { emel: aktif, admin: false, dashboard: false, bolehLihat: lihatSemua, pemilik: false, logMasuk: false };
}

function wajibLihat_() { if (!pengguna_().bolehLihat) throw new Error('Akses ditolak.'); }
function wajibAdmin_() { if (!pengguna_().admin) throw new Error('Akses ditolak: fungsi ini untuk admin sahaja.'); }

function pemberat_(jk, tg) {
  if (!jk || !tg || jk.wattage === '' || tg.wajar === '' || isNaN(jk.wattage) || isNaN(tg.wajar)) return null;
  return Number(jk.wattage) + Number(tg.wajar);
}

function tahunSah_(v) {
  const n = Number(v);
  if (!(n >= 2000 && n <= 2100 && Math.floor(n) === n)) throw new Error('Tahun tidak sah.');
  return n;
}
function kodSah_(v) {
  const k = String(v || '').trim().toUpperCase();
  if (!peta_(baca_('JK'), 'kod')[k]) throw new Error('Kod jawatankuasa "' + k + '" tidak wujud.');
  return k;
}
/** "KOD" atau "KOD | tapisan1, tapisan2" — KOD mesti wujud; tapisan = permulaan teks Keterangan lantikan JK itu. */
function pautanKumpulanSah_(v) {
  const s = String(v || '').trim().toUpperCase();
  if (!s) return '';
  const i = s.indexOf('|'), kod = kodSah_(i < 0 ? s : s.slice(0, i));
  const tapis = (i < 0 ? '' : s.slice(i + 1)).split(',').map(function (x) { return x.trim().replace(/\s+/g, ' '); }).filter(String);
  if (tapis.length > 10) throw new Error('Tapisan ahli kumpulan maksimum 10.');
  tapis.forEach(function (t) { if (t.length > 40) throw new Error('Tapisan "' + t + '" terlalu panjang (maksimum 40 aksara).'); });
  return kod + (tapis.length ? ' | ' + tapis.join(', ') : '');
}
function guruRec_(id) { return peta_(baca_('GURU'), 'id')[String(id || '')] || null; }
function pautanSah_(g) { return g && g.status === 'KUMPULAN' ? String(g.ahli_kumpulan || '').trim() : ''; }
/** Senarai ID ahli terlibat (dipisah koma) bagi lantikan KUMPULAN; kosong = semua ahli. */
function ahliSah_(v, guruId) {
  if (!pautanSah_(guruRec_(guruId))) return '';
  const G = peta_(baca_('GURU'), 'id'), out = [];
  String(v || '').split(/[,\s]+/).map(function (x) { return x.trim(); }).filter(String).forEach(function (id) {
    const g = G[id];
    if (!g || g.status === 'KUMPULAN' || g.status === 'LUAR') throw new Error('Ahli terlibat tidak sah: ' + id + '.');
    if (out.indexOf(id) === -1) out.push(id);
  });
  if (out.length > 300) throw new Error('Terlalu banyak ahli terlibat.');
  return out.join(',');
}
function guruSah_(v) {
  const id = String(v || '').trim();
  if (!peta_(baca_('GURU'), 'id')[id]) throw new Error('Sila pilih guru/staf yang sah.');
  return id;
}
function tugasSah_(v) {
  const t = String(v || '').trim().toUpperCase();
  if (!peta_(baca_('TUGAS'), 'tugas')[t]) throw new Error('Tugas "' + t + '" tiada dalam senarai Tugasan.');
  return t;
}
function pendua_(b, kecualiId) {
  const ada = baca_('LANTIKAN').some(function (r) {
    return r.id !== kecualiId && r.tahun === b.tahun && r.kod === b.kod && r.guru === b.guru && r.tugas === b.tugas;
  });
  if (ada) throw new Error('Lantikan yang sama (guru, jawatankuasa, tugas, tahun) sudah wujud.');
}
function teks_(v, label, min, max) {
  const s = String(v === null || v === undefined ? '' : v).trim();
  if (s.length < min) throw new Error(label + ' wajib diisi.');
  if (s.length > max) throw new Error(label + ' terlalu panjang (maks ' + max + ' aksara).');
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function nombor_(v, label, min, max) {
  const n = Number(v);
  if (v === '' || !isFinite(n)) throw new Error(label + ' mesti nombor.');
  if (n < min || n > max) throw new Error(label + ' mesti antara ' + min + ' hingga ' + max + '.');
  return n;
}
function pilih_(v, label, list) {
  const s = String(v || '').trim().toUpperCase();
  if (list.indexOf(s) === -1) throw new Error(label + ' tidak sah.');
  return s;
}
function idGuruBaru_(semua) {
  let max = 0;
  semua.forEach(function (g) { const m = /^G(\d+)$/.exec(String(g.id)); if (m) max = Math.max(max, Number(m[1])); });
  return 'G' + ('00' + (max + 1)).slice(-3);
}
function idBaru_() { return 'L' + Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase(); }
function kini_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'); }