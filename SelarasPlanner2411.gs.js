/**
 * ============================================================
 *  SKRIP SEKALI-GUNA: pindaan planner (semakan 24/11/2026)
 *  PT17, BK1, BK2 (kod BAHARU selepas nombor semula) + nama JK AK12 (PRISM).
 * ------------------------------------------------------------
 *  CARA GUNA (pemilik skrip sahaja): pilih selarasPlanner2411 > Run. Semak Execution log.
 *  SELAMAT: setiap rekod disemak dahulu; rekod yang sudah berubah tidak disentuh. Boleh dijalankan berulang kali.
 * ============================================================
 */
const T24 = 2027, NOTA24 = 'Diselaraskan ikut planner 24/11/2026';
// UBAH: [idLantikan, kod, [guru, tugas, ket] lama, [guru, tugas, ket] baharu, log]
const UBAH_2411 = [
  ['L02647', 'PT17', ['G015', 'SETIAUSAHA', ''], ['G043', 'SETIAUSAHA', ''], 'PT17 Kelab Pencegahan Jenayah S/U: Haslida → Khairil Ezman'],
  ['L02648', 'PT17', ['G043', 'AJK', ''], ['G015', 'AJK', ''], 'PT17 Kelab Pencegahan Jenayah AJK: Khairil Ezman → Haslida'],
  ['L02300', 'BK2', ['G004', 'AJK BERKALA', ''], ['G045', 'AJK BERKALA', ''], 'BK2 Minggu Aktiviti Sem 1 AJK: Ainna → Nashuha']
];
const PADAM_2411 = [];
// TAMBAH: [kod, guru, tugas, ket, log]
const TAMBAH_2411 = [
  ['BK1', 'G048', 'AJK BERKALA', '', 'BK1 MSSD Catur AJK: Nazrul Muhamin (ganti baris Nurin berganda)']
];
// NAMA: [sheet, idRekod, medan, lama, baharu, log]
const NAMA_2411 = [
  ['JK', 'AK12', 'nama', 'EASY SCIENCE VIA CONSTRUCT', 'PREPARATORY READINESS IN SCIENCE MASTERY (PRISM)', 'JK AK12: EASY SCIENCE VIA CONSTRUCT → PRISM']
];

function selarasPlanner2411() {
  const aktif = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const pemilik = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (aktif && aktif !== pemilik) throw new Error('Akses ditolak: skrip ini hanya untuk pemilik skrip.');
  const S = function (a) { return String(a || '').replace(/\s+/g, ' ').trim().toUpperCase(); };
  const log = [];
  const hasil = kunci_(function () {
    const n = { dikemaskini: 0, dipadam: 0, ditambah: 0, sudahBetul: 0, dilangkau: 0 };
    lupa_('LANTIKAN'); lupa_('GURU');
    const sh = sheet_('LANTIKAN'), semua = baca_('LANTIKAN'), by = peta_(semua, 'id'), G = peta_(baca_('GURU'), 'id');
    const K = SH.LANTIKAN.keys, masa = kini_();
    const guruOk = function (id) { const g = G[id]; return g && S(g.status || 'AKTIF') !== 'TIDAK AKTIF' && S(g.status) !== 'PINDAH'; };
    const sama = function (r, x) { return String(r.guru || '') === x[0] && S(r.tugas) === S(x[1]) && S(r.keterangan) === S(x[2]); };
    // 1) ubah
    UBAH_2411.forEach(function (u) {
      const r = by[u[0]];
      if (!r || r.tahun !== T24 || r.kod !== u[1]) { n.dilangkau++; log.push('LANGKAU   ' + u[4] + ' (' + u[0] + ') — rekod tiada'); return; }
      if (sama(r, u[3])) { n.sudahBetul++; log.push('SUDAH ADA ' + u[4]); return; }
      if (!sama(r, u[2])) { n.dilangkau++; log.push('LANGKAU   ' + u[4] + ' — kini ' + r.guru + ' / ' + r.tugas + ' / "' + r.keterangan + '"'); return; }
      if (u[3][0] && !guruOk(u[3][0])) { n.dilangkau++; log.push('LANGKAU   ' + u[4] + ' — guru ' + u[3][0] + ' tiada / tidak aktif'); return; }
      const baru = { guru: u[3][0], tugas: u[3][1], keterangan: u[3][2], dikemaskini: masa, nota: NOTA24 };
      if (u[3][0] !== u[2][0]) { baru.nama_asal = u[3][0] ? G[u[3][0]].nama : ''; baru.status = u[3][0] ? 'OK' : 'SEMAK'; baru.ahli = ''; }
      Object.keys(baru).forEach(function (k) { sh.getRange(r._row, K.indexOf(k) + 1).setValue(baru[k]); });
      n.dikemaskini++; log.push('UBAH      ' + u[4]);
    });
    // 2) padam (baris bawah dahulu)
    const padam = [];
    PADAM_2411.forEach(function (p) {
      const r = by[p[0]];
      if (!r) { n.sudahBetul++; log.push('SUDAH TIADA ' + p[4]); return; }
      if (r.tahun !== T24 || r.kod !== p[1] || r.guru !== p[2] || S(r.tugas) !== S(p[3])) { n.dilangkau++; log.push('LANGKAU   padam ' + p[4] + ' — rekod sudah berubah'); return; }
      padam.push({ r: r, ket: p[4] });
    });
    padam.sort(function (a, b) { return b.r._row - a.r._row; }).forEach(function (x) {
      sh.deleteRow(x.r._row); n.dipadam++; log.push('PADAM     ' + x.ket + ' (' + x.r.id + ')');
    });
    // 3) tambah
    const baris = [];
    TAMBAH_2411.forEach(function (t) {
      if (!guruOk(t[1])) { n.dilangkau++; log.push('LANGKAU   tambah ' + t[4] + ' — guru tiada / tidak aktif'); return; }
      const ada = semua.filter(function (r) { return r.tahun === T24 && r.kod === t[0] && r.guru === t[1] && S(r.tugas) === S(t[2]) && S(r.keterangan) === S(t[3]); })[0];
      if (ada) { n.sudahBetul++; log.push('SUDAH ADA ' + t[4] + ' (' + ada.id + ')'); return; }
      const obj = { id: idBaru_(), tahun: T24, kod: t[0], guru: t[1], tugas: t[2], keterangan: t[3], nama_asal: G[t[1]].nama,
        status: 'OK', nota: NOTA24, dikemaskini: masa, ahli: '' };
      baris.push(K.map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
      n.ditambah++; log.push('TAMBAH    ' + t[4] + ' (' + obj.id + ')');
    });
    if (baris.length) {
      const mula = sh.getLastRow() + 1;
      pastikanBaris_(sh, mula + baris.length - 1);
      sh.getRange(mula, 1, baris.length, baris[0].length).setValues(baris);
    }
    // 4) nama JK / kumpulan
    NAMA_2411.forEach(function (x) {
      lupa_(x[0]);
      const def = SH[x[0]], idk = def.keys[0], r = baca_(x[0]).filter(function (o) { return String(o[idk]) === x[1]; })[0];
      if (!r) { n.dilangkau++; log.push('LANGKAU   ' + x[5] + ' — rekod tiada'); return; }
      if (S(r[x[2]]) === S(x[4])) { n.sudahBetul++; log.push('SUDAH ADA ' + x[5]); return; }
      if (S(r[x[2]]) !== S(x[3])) { n.dilangkau++; log.push('LANGKAU   ' + x[5] + ' — kini "' + r[x[2]] + '"'); return; }
      sheet_(x[0]).getRange(r._row, def.keys.indexOf(x[2]) + 1).setValue(x[4]);
      if (x[0] === 'GURU') semua.forEach(function (l) { if (l.guru === x[1] && S(l.nama_asal) === S(x[3])) sh.getRange(l._row, K.indexOf('nama_asal') + 1).setValue(x[4]); });
      lupa_(x[0]); n.dikemaskini++; log.push('UBAH      ' + x[5]);
    });
    lupa_('LANTIKAN');
    return n;
  });
  try { laporanAuto_([T24]); } catch (e) { log.push('Nota: laporan automatik gagal — ' + e.message); }
  log.forEach(function (x) { Logger.log(x); });
  Logger.log(JSON.stringify(hasil));
  return { hasil: hasil, nota: log };
}