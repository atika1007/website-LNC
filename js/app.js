// =====================================================================
// Peta Jaringan Pelabuhan KPNB - LNC 2027
// Logika peta dan tampilan sheet. Seluruh angka berasal dari js/data.js,
// yang dihasilkan dari Sheet_FIX_LNC.xlsx oleh build_data.py.
// =====================================================================

const PORT_INFO = {
  TKU: { name: 'Tanjung Karang Utama', cls: 'Pusat Barat (Hub)', type: 'hub', tp3: false, prod: 30, bm: 0.85, tsLim: null, factor: 1.00, minCall: 2, stdFul: 0.90, pos: [62, 155], labelOff: [0, 31] },
  TSM: { name: 'Teluk Semeru', cls: 'Pusat Barat (Hub)', type: 'hub', tp3: false, prod: 28, bm: 0.85, tsLim: 110, factor: 1.00, minCall: 2, stdFul: 0.90, pos: [168, 205], labelOff: [0, 31] },
  BNR: { name: 'Bone Raya', cls: 'Pusat Tengah (Sub-hub)', type: 'sub', tp3: false, prod: 20, bm: 0.95, tsLim: 140, factor: 1.00, minCall: 3, stdFul: 0.90, pos: [274, 112], labelOff: [0, -29] },
  PGD: { name: 'Pulau Gading', cls: 'Cabang (3TP)', type: 'tp', tp3: true, prod: 8, bm: 1.25, tsLim: null, factor: 0.80, minCall: 1, stdFul: 0.95, pos: [295, 246], labelOff: [0, 31] },
  LSJ: { name: 'Labuan Senja', cls: 'Cabang', type: 'branch', tp3: false, prod: 12, bm: 1.20, tsLim: null, factor: 0.80, minCall: 1, stdFul: 0.90, pos: [370, 266], labelOff: [0, 31] },
  TRB: { name: 'Teluk Rimba', cls: 'Cabang (Alur Dangkal)', type: 'branch', tp3: false, prod: 11, bm: 1.20, tsLim: null, factor: 0.80, minCall: 1, stdFul: 0.90, pos: [350, 62], labelOff: [0, -29] },
  KRT: { name: 'Karang Timur', cls: 'Cabang Regional', type: 'branch', tp3: false, prod: 14, bm: 1.15, tsLim: 70, factor: 0.85, minCall: 1, stdFul: 0.90, pos: [430, 175], labelOff: [0, 31] },
  TMT: { name: 'Tanjung Mutiara', cls: 'Cabang (3TP)', type: 'tp', tp3: true, prod: 9, bm: 1.25, tsLim: null, factor: 0.85, minCall: 1, stdFul: 0.95, pos: [495, 122], labelOff: [0, -29] },
  SRD: { name: 'Sorindo', cls: 'Cabang (3TP)', type: 'tp', tp3: true, prod: 8, bm: 1.30, tsLim: null, factor: 0.85, minCall: 1, stdFul: 0.95, pos: [634, 155], labelOff: [0, 31] }
};

const EDGES = [
  ['TKU','TSM'],['TSM','BNR'],['BNR','KRT'],['KRT','TMT'],['TMT','SRD'],
  ['TSM','PGD'],['PGD','LSJ'],['LSJ','KRT'],['BNR','TRB'],['TRB','KRT'],
  ['BNR','TMT'],['TSM','TMT'],['TKU','BNR']
];

const ROUTE_COLORS = {
  R1: '#d62728',
  R2: '#1f77b4',
  R3: '#c9a100',
  R4: '#17a398',
  R5: '#8e5fb0',
  R6: '#7f6244',
  R7: '#4c9a2a',
  R8: '#e8731a'
};

const MODE_META = {
  CANDIDATE: {
    title: 'Mode Eksplorasi: 8 Rute Kandidat (R1–R8)',
    desc: 'Menampilkan seluruh jaringan dasar dan 8 rute kandidat pendulum dari studi kasus sebelum optimasi. Klik tombol R1–R8 untuk memeriksa jalur masing-masing kandidat.'
  },
  BASELINE: {
    title: 'Kondisi Awal (Baseline): R1 (4 Kapal L, 14 kn) + R7 (4 Kapal M, 12 kn)',
    desc: 'Jaringan warisan KPNB saat ini. Rugi operasi Rp 109,9 M/th, gagal di seluruh 8 KPI. Teluk Rimba (TRB) tidak terlayani sama sekali (0%), PGD hanya 84,4% (<95%), serta TKU & BNR kekurangan frekuensi singgah.'
  },
  ALT_A: {
    title: 'Alternatif A (Rekomendasi): R2 + R4 + R7 + R8',
    desc: 'Lulus 8/8 KPI. Menghapus R1 yang boros BBM dan menggantinya dengan pengumpan R2 (M, 10,5 kn), R4 (S, 9 kn), R7 (M, 10,5 kn), dan R8 (S, 11 kn). Semua 3 kapal S dan 3 kapal M milik dipakai penuh + sewa 2 S & 3 M, sedangkan 2 kapal L diparkir (lay-up). Biaya/TEU turun 24,3% ke Rp 10,83 juta dan emisi CO₂ turun 41,5%.'
  },
  ALT_B: {
    title: 'Alternatif B (Hibrida Mempertahankan R1): R1 + R2 + R3 + R4',
    desc: 'Lulus 8/8 KPI. Mempertahankan koridor R1 namun menurunkan ukuran kapal menjadi M (12 kn), dipadu R2 (M, 10,5 kn), pengumpan Nusa Tenggara R3 (S, 9 kn, 2×/mgg), dan R4 (S, 9 kn). Kontribusi operasi pada skenario dasar paling tinggi (Rp 3,45 M/th), tetapi biaya/TEU (Rp 10,84 jt) dan emisi (35.387 t) sedikit di bawah Alt A.'
  },
  ALT_C: {
    title: 'Alternatif C (Rute Panjang Langsung): R1 + R7 + R8',
    desc: 'Hanya lulus 2/8 KPI (pemenuhan 100% dan frekuensi singgah terpenuhi, namun gagal di biaya dan emisi). Menggunakan R1 (4 kapal S, 11 kn), R7 (4 kapal L, 12,5 kn), dan R8 (3 kapal M, 12 kn). Total 11 kapal termasuk 4 kapal L membuat biaya membengkak ke Rp 570,0 M/th (rugi Rp 99,8 M/th).'
  }
};


const TAB_GROUPS = {
  'tabs-core': ['Ringkasan', 'Data'],
  'tabs-tugas': ['T1 Baseline', 'T2 Model', 'T3 Alternatif', 'T4 KPI', 'T5 Pemilihan', 'T6 Skenario', 'T7 Rencana 12 Bln', 'T8 Risiko'],
  'tabs-pk': ['PK1', 'PK2', 'PK3', 'PK4', 'PK5', 'PK6', 'Catatan Verifikasi'],
  'tabs-rute': ['Catatan Rute'],
  'tabs-hitung': ['Hitung Baseline', 'Hitung A', 'Hitung B', 'Hitung C', 'Hitung Seleksi Rute', 'Hitung Sensitivitas']
};

// Angka pelabuhan (biaya bongkar muat, faktor singgah, dll.) diambil dari sheet Data lewat data.js
PORTS.forEach(function (code) {
  var p = PORT_INFO[code];
  p.bm = PORT_NUMS.bm[code];
  p.factor = PORT_NUMS.factor[code];
  p.minCall = PORT_NUMS.minCall[code];
  p.stdFul = PORT_NUMS.stdFul[code];
  p.tsLim = PORT_NUMS.tsLim[code];
});

// ---------- fungsi bantu ----------
function idxOf(code) { return PORTS.indexOf(code); }
function getDist(a, b) { return DIST[a][idxOf(b)]; }
function getDemand(a, b) { return DEMAND_BASE[a][idxOf(b)]; }
function getTariff(a, b) { return TARIFF[a][idxOf(b)]; }

function fmtNum(v, dec) {
  if (dec === undefined) dec = 1;
  if (v === null || v === undefined || isNaN(v)) return '-';
  return Number(v).toLocaleString('id-ID', { minimumFractionDigits: dec, maximumFractionDigits: dec });
}
function fmtPct(v, dec) {
  if (dec === undefined) dec = 1;
  if (v === null || v === undefined || isNaN(v)) return '-';
  return fmtNum(v * 100, dec) + '%';
}

// total permintaan keluar dan masuk tiap pelabuhan
function portTotals(code) {
  var i = idxOf(code);
  var keluar = 0;
  var masuk = 0;
  for (var k = 0; k < PORTS.length; k++) {
    keluar += DEMAND_BASE[code][k];
    masuk += DEMAND_BASE[PORTS[k]][i];
  }
  return { outSum: keluar, inSum: masuk };
}

// ---------- popup ----------
var popup = document.getElementById('popup');

function movePopup(e) {
  var x = e.clientX + 14;
  var y = e.clientY + 14;
  if (x + 330 > window.innerWidth) x = e.clientX - 330;
  if (y + 200 > window.innerHeight) y = e.clientY - 200;
  popup.style.left = Math.max(5, x) + 'px';
  popup.style.top = Math.max(5, y) + 'px';
}
function showPopup(html, e) {
  popup.innerHTML = html;
  popup.style.display = 'block';
  movePopup(e);
}
function hidePopup() {
  popup.style.display = 'none';
}
function pasangPopup(el, fungsiHtml) {
  el.addEventListener('mouseenter', function (e) { showPopup(fungsiHtml(), e); });
  el.addEventListener('mousemove', movePopup);
  el.addEventListener('mouseleave', hidePopup);
}

var currentMode = 'ALT_A';
var activeRouteFilter = 'ALL';

function baris(k, v) {
  return '<tr><td class="pk">' + k + '</td><td><b>' + v + '</b></td></tr>';
}

function portPopupHtml(code) {
  var p = PORT_INFO[code];
  var i = idxOf(code);
  var tot = portTotals(code);
  var tsTxt = 'Tidak';
  if (p.tsLim) tsTxt = 'Ya (maks ' + p.tsLim + ' TEU/mgg)';
  var lT = BERTH_TIME.L[i];
  if (lT === null) lT = '-';

  var h = '<b>' + code + ' - ' + p.name + '</b><br>' + p.cls;
  h += '<table>';
  h += baris('Permintaan masuk / keluar', tot.inSum + ' / ' + tot.outSum + ' TEU/mgg');
  h += baris('Produktivitas', p.prod + ' TEU/jam');
  h += baris('Biaya bongkar muat', 'Rp ' + p.bm.toFixed(2).replace('.', ',') + ' jt');
  h += baris('Transshipment', tsTxt);
  h += baris('Waktu sandar S/M/L', BERTH_TIME.S[i] + ' / ' + BERTH_TIME.M[i] + ' / ' + lT + ' jam');
  h += '</table>';

  if (currentMode != 'CANDIDATE') {
    var ps = MODELS[currentMode].portStats[code];
    h += '<hr><b>Kinerja di ' + currentMode.replace('_', ' ') + '</b><table>';
    h += baris('Terangkut / permintaan', fmtNum(ps.carried, 1) + ' / ' + ps.demand + ' TEU (' + fmtPct(ps.fulfillment, 1) + ') ' + ps.fulCheck);
    h += baris('Singgah / minimum', ps.calls + 'x / ' + ps.minCalls + 'x per minggu ' + ps.callCheck);
    if (p.tsLim) h += baris('Transshipment terpakai', fmtNum(ps.transship, 1) + ' / ' + p.tsLim);
    h += '</table>';
  }
  return h;
}

function edgePopupHtml(a, b) {
  var d = getDist(a, b);
  var tAB = getTariff(a, b);
  var tBA = getTariff(b, a);
  function rp(v) {
    if (v === null) return '-';
    return 'Rp ' + v.toFixed(1).replace('.', ',') + ' jt';
  }
  var h = '<b>Ruas ' + a + ' - ' + b + '</b> (' + d.toLocaleString('id-ID') + ' nm)<br>';
  h += PORT_INFO[a].name + ' - ' + PORT_INFO[b].name;
  h += '<table>';
  h += baris('Permintaan ' + a + '>' + b + ' / ' + b + '>' + a, getDemand(a, b) + ' / ' + getDemand(b, a) + ' TEU/mgg');
  h += baris('Tarif ' + a + '>' + b + ' / ' + b + '>' + a, rp(tAB) + ' / ' + rp(tBA));
  h += '</table>';

  if (currentMode != 'CANDIDATE') {
    var m = MODELS[currentMode];
    var ada = false;
    var t = '<hr><b>Muatan kapal di ruas ini</b><table>';
    for (var i = 0; i < m.legs.length; i++) {
      var l = m.legs[i];
      if ((l.from == a && l.to == b) || (l.from == b && l.to == a)) {
        ada = true;
        t += baris(l.route + ' (' + m.activeRoutes[l.route].ship + ') ' + l.from + '>' + l.to, fmtNum(l.load, 1) + ' / ' + l.cap + ' TEU (' + fmtPct(l.util, 0) + ')');
      }
    }
    t += '</table>';
    if (ada) h += t;
  }
  return h;
}

// ---------- gambar peta ----------
var NS = 'http://www.w3.org/2000/svg';

// bikin elemen svg
function mk(tag, attrs, parent) {
  var el = document.createElementNS(NS, tag);
  for (var k in attrs) el.setAttribute(k, attrs[k]);
  if (parent) parent.appendChild(el);
  return el;
}

function legCoords(a, b, off, r) {
  var A = PORT_INFO[a].pos;
  var B = PORT_INFO[b].pos;
  var dx = B[0] - A[0];
  var dy = B[1] - A[1];
  var L = Math.sqrt(dx * dx + dy * dy);
  var ux = dx / L;
  var uy = dy / L;
  var nx = -uy * off;
  var ny = ux * off;
  return { x1: A[0] + ux * r + nx, y1: A[1] + uy * r + ny, x2: B[0] - ux * r + nx, y2: B[1] - uy * r + ny };
}

// garis tipis putus-putus untuk semua ruas dasar
var baseG = document.getElementById('base');
for (var e = 0; e < EDGES.length; e++) {
  (function (a, b) {
    var c = legCoords(a, b, 0, 11);
    mk('line', { x1: c.x1, y1: c.y1, x2: c.x2, y2: c.y2, stroke: '#888', 'stroke-width': 1, 'stroke-dasharray': '1 3' }, baseG);
    // garis transparan yang tebal biar gampang di-hover
    var hit = mk('line', { x1: c.x1, y1: c.y1, x2: c.x2, y2: c.y2, stroke: 'transparent', 'stroke-width': 14 }, baseG);
    pasangPopup(hit, function () { return edgePopupHtml(a, b); });
  })(EDGES[e][0], EDGES[e][1]);
}

var nodesG = document.getElementById('nodes');

function renderNodes() {
  nodesG.innerHTML = '';
  for (var n = 0; n < PORTS.length; n++) {
    var code = PORTS[n];
    var p = PORT_INFO[code];
    var x = p.pos[0];
    var y = p.pos[1];
    var warna = '#6a6a6a';
    if (p.tp3) warna = '#c4501a';
    else if (p.type == 'hub') warna = '#1f5fa8';
    else if (p.type == 'sub') warna = '#1e7a63';

    var g = mk('g', { style: 'cursor:pointer' }, nodesG);
    mk('circle', { cx: x, cy: y, r: 17, fill: 'transparent' }, g);
    if (p.tsLim) {
      mk('rect', { x: x - 13, y: y - 13, width: 26, height: 26, fill: 'none', stroke: '#8a5a00', 'stroke-dasharray': '3 2' }, g);
    }
    if (p.tp3) {
      mk('polygon', { points: x + ',' + (y - 9) + ' ' + (x + 9) + ',' + y + ' ' + x + ',' + (y + 9) + ' ' + (x - 9) + ',' + y, fill: warna }, g);
    } else if (p.type == 'hub' || p.type == 'sub') {
      mk('circle', { cx: x, cy: y, r: 8, fill: warna }, g);
    } else {
      mk('circle', { cx: x, cy: y, r: 5.5, fill: warna }, g);
    }

    var ly = y - 18;
    if (p.labelOff[1] > 0) ly = y + 25;
    var nama = p.name.replace('Tanjung Karang Utama', 'T. Karang Utama').replace('Tanjung Mutiara', 'T. Mutiara');
    if (p.tp3) nama += '*';
    var label = mk('text', { x: x, y: ly, 'text-anchor': 'middle' }, nodesG);
    label.textContent = code + ' ' + nama;

    var ly2 = ly - 12;
    if (p.labelOff[1] > 0) ly2 = ly + 12;
    if (currentMode != 'CANDIDATE') {
      var ps = MODELS[currentMode].portStats[code];
      var ok = ps.fulCheck == 'OK' && ps.callCheck == 'OK';
      var sub = mk('text', { x: x, y: ly2, 'text-anchor': 'middle', style: 'font-size:10px;font-weight:bold;fill:' + (ok ? '#217a32' : '#b3261e') }, nodesG);
      sub.textContent = fmtPct(ps.fulfillment, 0) + ' / ' + ps.calls + 'x';
    } else if (p.tsLim) {
      var sub2 = mk('text', { x: x, y: ly2, 'text-anchor': 'middle', style: 'font-size:10px' }, nodesG);
      sub2.textContent = 'TS maks ' + p.tsLim;
    }

    (function (kode) {
      pasangPopup(g, function () { return portPopupHtml(kode); });
    })(code);
  }
}

function renderKpi() {
  var strip = document.getElementById('kpi');
  function kotak(l, v, s) {
    return '<div class="kotak"><div class="l">' + l + '</div><div class="v">' + v + '</div><div class="s">' + s + '</div></div>';
  }
  if (currentMode == 'CANDIDATE') {
    strip.innerHTML =
      kotak('Total permintaan dasar', fmtNum(TARGETS.totalDemand, 0) + ' TEU/mgg', '565 pergi, 182 balik, 81 BNR') +
      kotak('Armada milik KPNB', '8 kapal', '3 S (100), 3 M (250), 2 L (500)') +
      kotak('Target biaya per TEU', 'maks Rp ' + fmtNum(TARGETS.biayaTeu, 2) + ' jt', 'Total biaya maks Rp ' + fmtNum(TARGETS.totalBiaya, 1) + ' M/th') +
      kotak('Target utilisasi', 'min ' + fmtPct(TARGETS.utilTotal, 0) + ' total', 'Arah balik min ' + fmtPct(TARGETS.utilBalik, 0)) +
      kotak('Target layanan', 'min ' + fmtPct(TARGETS.pemenuhan, 0) + ' total', '3TP min 95%, lainnya min 90%') +
      kotak('Target emisi CO2', 'maks ' + fmtNum(TARGETS.emisi, 0) + ' t/th', 'Intensitas maks ' + fmtNum(TARGETS.intensitas, 2) + ' kg/TEU-km');
    return;
  }
  var k = MODELS[currentMode].kpi;
  var lulus = KPI_PASS[currentMode];   // dari T4 KPI (Alt A/B/C) dan T1 Baseline
  var warnaLulus = lulus == 8 ? '#217a32' : '#b3261e';
  strip.innerHTML =
    kotak('Status KPI', '<span style="color:' + warnaLulus + '">' + lulus + ' / 8 lulus</span>', 'Pelanggaran: ' + k['Pelanggaran standar (singgah + waktu)']) +
    kotak('Biaya per TEU', 'Rp ' + fmtNum(k['Biaya per TEU (Rp jt)'], 2) + ' jt', 'Target maks Rp ' + fmtNum(TARGETS.biayaTeu, 2) + ' jt') +
    kotak('Total biaya', 'Rp ' + fmtNum(k['Total biaya (Rp M)'], 1) + ' M', 'Kontribusi: Rp ' + fmtNum(k['Kontribusi operasi (Rp M)'], 2) + ' M') +
    kotak('Utilisasi total / balik', fmtPct(k['Utilisasi slot total'], 1) + ' / ' + fmtPct(k['Utilisasi arah balik'], 1), 'Target min ' + fmtPct(TARGETS.utilTotal, 0) + ' / ' + fmtPct(TARGETS.utilBalik, 0)) +
    kotak('Pemenuhan muatan', fmtPct(k['Pemenuhan total'], 1), fmtNum(k['Muatan terangkut (TEU/mgg)'], 1) + ' / ' + fmtNum(TARGETS.totalDemand, 0) + ' TEU/mgg') +
    kotak('Emisi CO2', fmtNum(k['Emisi CO2 (ton/th)'], 0) + ' t', fmtNum(k['Intensitas kgCO2/TEU-km'], 3) + ' kg/TEU-km');
}

function tombolRute() {
  var btnsEl = document.getElementById('btns');
  btnsEl.innerHTML = 'Filter rute: ';
  var daftar = [];
  if (currentMode == 'CANDIDATE') {
    daftar = Object.keys(ROUTES_DEF);
  } else {
    daftar = ['ALL'].concat(Object.keys(MODELS[currentMode].activeRoutes));
  }
  daftar.forEach(function (id) {
    var b = document.createElement('button');
    if (id == 'ALL') {
      b.textContent = 'Semua rute aktif';
    } else if (currentMode == 'CANDIDATE') {
      b.textContent = id;
    } else {
      var r = MODELS[currentMode].activeRoutes[id];
      b.innerHTML = '<span style="color:' + ROUTE_COLORS[id] + '">&#9632;</span> ' + id + ' (' + r.ship + ', ' + r.kn + ' kn, ' + r.shipsCount + ' kapal)';
    }
    if (activeRouteFilter == id) b.className = 'active';
    b.addEventListener('click', function () {
      activeRouteFilter = id;
      drawMapRoutes();
    });
    btnsEl.appendChild(b);
  });
}

// ---------- catatan dari sheet "Catatan Rute" ----------
function esc(x) {
  return String(x === null || x === undefined ? '' : x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// kotak catatan satu rute: alasan dirancang, pertimbangan, status di Alt A
function catatanRuteHtml(kode, candidate) {
  var n = ROUTE_NOTES[kode];
  if (!n) return '';
  var h = '<div class="rute-note"><h3>Catatan ' + kode + ' - ' + esc(n.name) + '</h3><dl>';
  if (n.jalur) h += '<dt>Jalur dan jarak</dt><dd>' + esc(n.jalur) + '</dd>';
  if (n.pertimbangan) h += '<dt>Pertimbangan</dt><dd>' + esc(n.pertimbangan) + '</dd>';
  if (n.status) h += '<dt>Status pada Alt A</dt><dd><b>' + esc(n.status) + '</b></dd>';
  if (n.fakta) h += '<dt>Fakta hitung (Hitung Seleksi Rute)</dt><dd>' + esc(n.fakta) + '</dd>';
  if (n.alasan) h += '<dt>Alasan</dt><dd>' + esc(n.alasan) + '</dd>';
  return h + '</dl></div>';
}

// kotak catatan alternatif: mengapa muncul dan hasilnya
function catatanAltHtml(mode) {
  var a = ALT_NOTES[mode];
  if (!a) return '';
  return '<div class="alt-note"><b>Mengapa alternatif ini muncul:</b> ' + esc(a.mengapa) +
    '<br><b>Hasil (dari Excel):</b> ' + esc(a.hasil) + '</div>';
}

// gambar satu ruas (panah pergi + panah pulang)
function gambarRuas(rtG, a, b, warnaPergi, warnaPulang, shift, tebal) {
  var cOut = legCoords(a, b, 3.5 + shift, 13);
  var cIn = legCoords(b, a, -3.5 - shift, 13);
  var g1 = mk('line', { x1: cOut.x1, y1: cOut.y1, x2: cOut.x2, y2: cOut.y2, stroke: warnaPergi, 'stroke-width': tebal, 'marker-end': 'url(#arrow)' }, rtG);
  var g2 = mk('line', { x1: cIn.x1, y1: cIn.y1, x2: cIn.x2, y2: cIn.y2, stroke: warnaPulang, 'stroke-width': tebal - 0.5, 'stroke-dasharray': '5 4', 'marker-end': 'url(#arrow)' }, rtG);
  pasangPopup(g1, function () { return edgePopupHtml(a, b); });
  pasangPopup(g2, function () { return edgePopupHtml(a, b); });
}

// lingkaran oranye di ujung rute
function lingkaranUjung(rtG, seq) {
  var ujung = [seq[0], seq[seq.length - 1]];
  for (var i = 0; i < ujung.length; i++) {
    var pos = PORT_INFO[ujung[i]].pos;
    mk('circle', { cx: pos[0], cy: pos[1], r: 15, fill: 'none', stroke: '#e8731a', 'stroke-width': 1.6, 'stroke-dasharray': '3 3', style: 'pointer-events:none' }, rtG);
  }
}

function drawMapRoutes() {
  tombolRute();
  var rtG = document.getElementById('rt');
  rtG.innerHTML = '';
  var info = document.getElementById('info');

  if (currentMode == 'CANDIDATE') {
    var id = activeRouteFilter == 'ALL' ? 'R1' : activeRouteFilter;
    var seq = ROUTES_DEF[id][1];
    var total = 0;
    for (var i = 0; i < seq.length - 1; i++) {
      total += getDist(seq[i], seq[i + 1]);
      gambarRuas(rtG, seq[i], seq[i + 1], '#1f5fa8', '#2e8b57', 0.5, 2.6);
    }
    lingkaranUjung(rtG, seq);
    var balik = seq.slice().reverse();
    info.innerHTML = '<b>' + id + ' - ' + ROUTES_DEF[id][0] + '</b><br>' + ROUTES_DEF[id][2] +
      '<br><b>Berangkat:</b> ' + seq.join(' > ') + '<br><b>Balik:</b> ' + balik.join(' > ') +
      '<br><b>Jarak 1 arah:</b> ' + total.toLocaleString('id-ID') + ' nm' + catatanRuteHtml(id, true);
    return;
  }

  var m = MODELS[currentMode];
  var daftar = Object.keys(m.activeRoutes);
  if (activeRouteFilter != 'ALL') daftar = [activeRouteFilter];

  for (var r = 0; r < daftar.length; r++) {
    var kode = daftar[r];
    var urut = ROUTES_DEF[kode][1];
    var c1 = '#1f5fa8';
    var c2 = '#2e8b57';
    var shift = 0;
    if (activeRouteFilter == 'ALL') {
      c1 = ROUTE_COLORS[kode];
      c2 = ROUTE_COLORS[kode];
      shift = (r - (daftar.length - 1) / 2) * 3.2;
    }
    for (var j = 0; j < urut.length - 1; j++) {
      gambarRuas(rtG, urut[j], urut[j + 1], c1, c2, shift, 2.4);
    }
    if (activeRouteFilter != 'ALL') lingkaranUjung(rtG, urut);
  }

  // tabel ringkasan rute di bawah peta
  var meta = MODE_META[currentMode];
  var t = '<b>' + meta.title + '</b><p>' + meta.desc + '</p>';
  t += '<div class="scroll"><table><tr><th>Rute</th><th>Urutan berangkat</th><th>Kapal</th><th>Kecepatan</th><th>Frek</th><th>Jarak 1 arah</th><th>T putaran</th><th>Jml kapal</th><th>Tempuh 1 arah</th><th>BBM/th</th></tr>';
  var semua = Object.keys(m.activeRoutes);
  for (var q = 0; q < semua.length; q++) {
    var rr = m.activeRoutes[semua[q]];
    t += '<tr><td><span style="color:' + ROUTE_COLORS[rr.code] + '">&#9632;</span> <b>' + rr.code + '</b></td>' +
      '<td>' + ROUTES_DEF[rr.code][1].join(' > ') + '</td>' +
      '<td>' + rr.ship + '</td>' +
      '<td class="num">' + fmtNum(rr.kn, 1) + ' kn</td>' +
      '<td class="num">' + rr.freq + 'x/mgg</td>' +
      '<td class="num">' + fmtNum(rr.dist1Way, 0) + ' nm</td>' +
      '<td class="num">' + fmtNum(rr.tRound, 2) + ' hr</td>' +
      '<td class="num">' + rr.shipsCount + '</td>' +
      '<td class="num">' + fmtNum(rr.transitDays, 2) + ' hr <span class="badge-ok">' + rr.timeCheck + '</span></td>' +
      '<td class="num">' + fmtNum(rr.fuelYear, 0) + ' t</td></tr>';
  }
  t += '</table></div>';
  t += catatanAltHtml(currentMode);
  if (activeRouteFilter != 'ALL') t += catatanRuteHtml(activeRouteFilter, false);
  info.innerHTML = t;
}

// tombol ganti mode
var tombolMode = document.querySelectorAll('#mode-bar button');
for (var i = 0; i < tombolMode.length; i++) {
  tombolMode[i].addEventListener('click', function () {
    currentMode = this.getAttribute('data-mode');
    activeRouteFilter = currentMode == 'CANDIDATE' ? 'R1' : 'ALL';
    for (var k = 0; k < tombolMode.length; k++) {
      tombolMode[k].className = tombolMode[k] == this ? 'active' : '';
    }
    renderKpi();
    renderNodes();
    drawMapRoutes();
    updateBbm();
  });
}

// ---------- label tombol mode: jumlah KPI lulus diambil dari Excel ----------
function labelTombolMode() {
  var teks = {
    CANDIDATE: 'Semua Rute Kandidat (R1-R8)',
    BASELINE: 'Baseline (R1 + R7)',
    ALT_A: 'Alternatif A - Rekomendasi (R2, R4, R7, R8)',
    ALT_B: 'Alternatif B (R1, R2, R3, R4)',
    ALT_C: 'Alternatif C (R1, R7, R8)'
  };
  for (var i = 0; i < tombolMode.length; i++) {
    var m = tombolMode[i].getAttribute('data-mode');
    var t = teks[m];
    if (KPI_PASS[m] !== undefined) t += (KPI_PASS[m] == 8 ? ' - lulus 8/8' : (KPI_PASS[m] == 0 ? ' - gagal 8/8 KPI' : ' - lulus ' + KPI_PASS[m] + '/8'));
    tombolMode[i].textContent = t;
  }
}

// ---------- bagian sheet excel ----------
var activeSheet = 'Ringkasan';

function buatTab() {
  for (var id in TAB_GROUPS) {
    var el = document.getElementById(id);
    el.innerHTML = '';
    TAB_GROUPS[id].forEach(function (nama) {
      var b = document.createElement('button');
      b.textContent = nama;
      if (nama == activeSheet) b.className = 'active';
      b.addEventListener('click', function () { renderSheet(nama); });
      el.appendChild(b);
    });
  }
}

function formatCell(val, colHeader, rowLabel) {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val == 'string') {
    if (val == 'YA' || val == 'OK' || val == 'OK (penuh)' || val == 'Terpenuhi') return '<span class="badge-ok">' + val + '</span>';
    if (val == 'TIDAK' || val == 'LANGGAR' || val == 'Gagal' || val.indexOf('Langgar') >= 0) return '<span class="badge-fail">' + val + '</span>';
    return val;
  }
  var hdr = String(colHeader || '').toLowerCase();
  var rlbl = String(rowLabel || '').toLowerCase();
  var kataPersen = ['pemenuhan', 'utilisasi', 'standar', 'perubahan', 'pengali', 'batas kenaikan', 'batas penurunan'];
  var persen = false;
  kataPersen.forEach(function (w) { if (hdr.indexOf(w) >= 0) persen = true; });
  if (rlbl.indexOf('utilisasi') >= 0 || rlbl.indexOf('pemenuhan') >= 0 || rlbl.indexOf('biaya lay-up') >= 0) persen = true;
  if (persen && Math.abs(val) <= 2 && rlbl.indexOf('jumlah') < 0 && hdr.indexOf('minimum') < 0) return fmtPct(val, 1);
  if (Number.isInteger(val)) return val.toLocaleString('id-ID');
  if (Math.abs(val) >= 1000) return fmtNum(val, 1);
  if (Math.abs(val) >= 10) return fmtNum(val, 2);
  return fmtNum(val, 3);
}

function renderSheet(nama) {
  activeSheet = nama;
  buatTab();
  var rows = EXCEL_SHEETS[nama];
  var exp = SHEET_EXPLANATIONS[nama];
  var html = '';

  if (exp) {
    html += '<div class="explain-box"><h3>' + exp.title + '</h3><ul>';
    exp.points.forEach(function (pt) { html += '<li>' + pt + '</li>'; });
    html += '</ul></div>';
  }

  // pisahkan sheet jadi beberapa tabel, pemisahnya baris kosong
  var blocks = [];
  var cur = [];
  for (var r = 0; r < rows.length; r++) {
    var row = rows[r];
    var isi = row && row.some(function (c) { return c !== null && c !== undefined && c !== ''; });
    if (!isi) {
      if (cur.length > 0) { blocks.push(cur); cur = []; }
    } else {
      cur.push(row);
    }
  }
  if (cur.length > 0) blocks.push(cur);

  blocks.forEach(function (blk, bi) {
    var pertama = blk[0].filter(function (x) { return x !== null && x !== ''; });
    // blok judul di paling atas
    if (bi == 0 && blk.length <= 2 && pertama.length == 1) {
      html += '<p><b style="font-size:15px">' + blk[0][0] + '</b>';
      if (blk[1] && blk[1][0]) html += '<br>' + blk[1][0];
      html += '</p>';
      return;
    }
    if (blk.length == 1 && pertama.length == 1) {
      html += '<div class="note-line">' + esc(pertama[0]) + '</div>';
      return;
    }
    var tableRows = blk;
    if (pertama.length == 1 && blk.length > 1) {
      html += '<p><b>' + pertama[0] + '</b></p>';
      tableRows = blk.slice(1);
    }
    if (tableRows.length == 0) return;

    // baris catatan (hanya 1 sel terisi) di bawah tabel dipisah jadi paragraf
    var catatanBawah = [];
    while (tableRows.length > 1) {
      var lastRow = tableRows[tableRows.length - 1];
      var terisi = lastRow.filter(function (x) { return x !== null && x !== undefined && x !== ''; });
      if (terisi.length == 1 && typeof terisi[0] == 'string' && tableRows[0].length > 2) {
        catatanBawah.unshift(terisi[0]);
        tableRows = tableRows.slice(0, -1);
      } else break;
    }

    var maxCols = 0;
    tableRows.forEach(function (x) { if (x.length > maxCols) maxCols = x.length; });
    var headers = tableRows[0];

    html += '<div class="scroll"><table><tr>';
    for (var c = 0; c < maxCols; c++) {
      var h = headers[c];
      if (h === null || h === undefined) h = '';
      html += '<th>' + h + '</th>';
    }
    html += '</tr>';
    for (var rr = 1; rr < tableRows.length; rr++) {
      html += '<tr>';
      for (var cc = 0; cc < maxCols; cc++) {
        var v = tableRows[rr][cc];
        var kelas = typeof v == 'number' ? ' class="num"' : '';
        html += '<td' + kelas + '>' + formatCell(v, headers[cc], tableRows[rr][0]) + '</td>';
      }
      html += '</tr>';
    }
    html += '</table></div>';
    catatanBawah.forEach(function (c) { html += '<div class="note-line">' + esc(c) + '</div>'; });
  });

  document.getElementById('sheet-viewer').innerHTML = html;
}

// ---------- simulasi harga BBM (dihitung langsung di browser) ----------
// Rumus sama dengan sheet "Hitung Sensitivitas" bagian 2 dan 3:
//   biaya/TEU = (total biaya + biaya BBM x perubahan) x 1000 / (TEU terangkut/mgg x 52)
//   kenaikan maks = (target x TEU/mgg x 52 / 1000 - total biaya) / biaya BBM
// Jaringan dan alokasi muatan dianggap tetap. Ini BUKAN optimasi ulang.
var BBM_MODES = ['BASELINE', 'ALT_A', 'ALT_B', 'ALT_C'];
var BBM_NAMA = {
  BASELINE: 'Baseline (R1 + R7)',
  ALT_A: 'Alternatif A (rekomendasi)',
  ALT_B: 'Alternatif B',
  ALT_C: 'Alternatif C'
};
var BBM_SKALA_MAKS = 20;      // batas kanan batang, Rp juta/TEU
var bbmUbah = 0;              // perubahan harga BBM, pecahan (0.5 = +50%)

// cari nilai pada objek berdasarkan awalan nama kunci, supaya tahan perubahan kecil di label Excel
function kpiByPrefix(obj, prefix) {
  var p = prefix.toLowerCase();
  for (var key in obj) {
    if (key.toLowerCase().indexOf(p) === 0) return obj[key];
  }
  return null;
}

function hargaBbmDasar() {
  var v = kpiByPrefix(PARAMS, 'Harga BBM');
  return typeof v == 'number' ? v : 11;
}

function dataBbm(mode) {
  var k = MODELS[mode].kpi;
  var d = {
    total: k['Total biaya (Rp M)'],
    bbm: kpiByPrefix(k, 'Biaya BBM'),
    teu: k['Muatan terangkut (TEU/mgg)']
  };
  var ok = [d.total, d.bbm, d.teu].every(function (x) { return typeof x == 'number' && isFinite(x); });
  return ok ? d : null;
}

function biayaPerTeuBbm(d, ubah) {
  return (d.total + d.bbm * ubah) * 1000 / (d.teu * 52);
}

function batasKenaikanBbm(d) {
  return (TARGETS.biayaTeu * d.teu * 52 / 1000 - d.total) / d.bbm;
}

function buatBbm() {
  var info = document.getElementById('info');
  if (!info || document.getElementById('bbm-sim')) return;

  var css = document.createElement('style');
  css.textContent =
    '#bbm-sim{margin-top:14px;border:1px solid #bcd0d8;background:#f7fafb;padding:12px 14px}' +
    '#bbm-sim h3{margin:0 0 4px;font-size:15px}' +
    '#bbm-sim .bbm-sub{margin:0 0 10px;font-size:12.5px;color:#444}' +
    '#bbm-sim .bbm-atas{display:flex;flex-wrap:wrap;gap:10px 18px;align-items:center;margin-bottom:10px}' +
    '#bbm-sim input[type=range]{flex:1 1 260px;min-width:200px}' +
    '#bbm-sim .bbm-nilai{font-size:14px}' +
    '#bbm-sim .bbm-pilih button{margin:0 4px 4px 0}' +
    '#bbm-sim table{border-collapse:collapse;width:100%;font-size:13px}' +
    '#bbm-sim th,#bbm-sim td{border:1px solid #cfdde3;padding:5px 8px;text-align:left;vertical-align:middle}' +
    '#bbm-sim th{background:#e4edf1}' +
    '#bbm-sim td.num{text-align:right;white-space:nowrap}' +
    '#bbm-sim tr.bbm-aktif td{background:#eaf3fb;font-weight:bold}' +
    '#bbm-sim .bbm-bar{position:relative;height:14px;min-width:150px;background:#e6ecef}' +
    '#bbm-sim .bbm-isi{position:absolute;left:0;top:0;bottom:0}' +
    '#bbm-sim .bbm-target{position:absolute;top:-3px;bottom:-3px;width:2px;background:#222}' +
    '#bbm-sim .bbm-catatan{margin:8px 0 0;font-size:12px;color:#444}';
  document.head.appendChild(css);

  var box = document.createElement('div');
  box.id = 'bbm-sim';
  box.innerHTML =
    '<h3>Simulasi harga BBM: seberapa jauh biaya per TEU naik?</h3>' +
    '<p class="bbm-sub">Geser harga BBM. Biaya per TEU tiap jaringan dihitung ulang langsung, dengan rumus yang sama seperti sheet Hitung Sensitivitas.</p>' +
    '<div class="bbm-atas">' +
      '<input type="range" id="bbm-slider" min="-20" max="100" step="0.1" value="0" aria-label="Perubahan harga BBM dalam persen">' +
      '<div class="bbm-nilai" id="bbm-nilai"></div>' +
    '</div>' +
    '<div class="bbm-pilih" id="bbm-pilih"></div>' +
    '<div class="scroll"><table><thead><tr><th>Jaringan</th><th>Biaya per TEU</th>' +
    '<th>Terhadap target (garis hitam = Rp ' + fmtNum(TARGETS.biayaTeu, 1) + ' jt)</th><th>Status</th><th>Kenaikan BBM maks</th></tr></thead>' +
    '<tbody id="bbm-isi"></tbody></table></div>' +
    '<p class="bbm-catatan">Jaringan dan pembagian muatan dianggap tetap. Pada harga BBM yang jauh berbeda, jaringan optimal bisa berganti ' +
    '(lihat T6 bagian 6C), jadi simulasi ini menunjukkan ketahanan jaringan yang dipilih, bukan hasil optimasi ulang.</p>';
  info.parentNode.insertBefore(box, info.nextSibling);

  var slider = document.getElementById('bbm-slider');
  slider.addEventListener('input', function () {
    bbmUbah = parseFloat(slider.value) / 100;
    updateBbm();
  });

  var dA = MODELS.ALT_A ? dataBbm('ALT_A') : null;
  var pilihan = [['0%', 0], ['+20%', 20], ['+50%', 50]];
  if (dA) {
    var batasA = batasKenaikanBbm(dA);
    if (batasA > 0) pilihan.push(['Titik impas A (+' + fmtNum(batasA * 100, 1) + '%)', Math.floor(batasA * 1000) / 10]);
  }
  pilihan.push(['+100%', 100]);
  var wadah = document.getElementById('bbm-pilih');
  pilihan.forEach(function (p) {
    var b = document.createElement('button');
    b.textContent = p[0];
    b.addEventListener('click', function () {
      slider.value = p[1];
      bbmUbah = p[1] / 100;
      updateBbm();
    });
    wadah.appendChild(b);
  });

  updateBbm();
}

function updateBbm() {
  var isi = document.getElementById('bbm-isi');
  if (!isi) return;
  var harga = hargaBbmDasar() * (1 + bbmUbah);
  var tanda = bbmUbah > 0 ? '+' : '';
  document.getElementById('bbm-nilai').innerHTML =
    '<b>' + tanda + fmtNum(bbmUbah * 100, 1) + '%</b> = Rp ' + fmtNum(harga, 2) + ' jt/ton ' +
    '<span style="color:#555">(dasar Rp ' + fmtNum(hargaBbmDasar(), 2) + ' jt/ton)</span>';

  var h = '';
  BBM_MODES.forEach(function (mode) {
    if (!MODELS[mode]) return;
    var d = dataBbm(mode);
    var kelas = mode == currentMode ? ' class="bbm-aktif"' : '';
    if (!d) {
      h += '<tr' + kelas + '><td>' + BBM_NAMA[mode] + '</td><td colspan="4">Data biaya BBM tidak ditemukan di sheet Hitung. Cek label baris "Biaya BBM".</td></tr>';
      return;
    }
    var v = biayaPerTeuBbm(d, bbmUbah);
    var lulus = v <= TARGETS.biayaTeu;
    var lebar = Math.min(v / BBM_SKALA_MAKS, 1) * 100;
    var posTarget = Math.min(TARGETS.biayaTeu / BBM_SKALA_MAKS, 1) * 100;
    var batas = batasKenaikanBbm(d);
    var batasTxt = batas > 0
      ? '+' + fmtNum(batas * 100, 1) + '% (Rp ' + fmtNum(hargaBbmDasar() * (1 + batas), 2) + ' jt/ton)'
      : 'sudah di atas target';
    h += '<tr' + kelas + '><td>' + BBM_NAMA[mode] + '</td>' +
      '<td class="num">Rp ' + fmtNum(v, 2) + ' jt</td>' +
      '<td><div class="bbm-bar"><div class="bbm-isi" style="width:' + lebar + '%;background:' + (lulus ? '#4c9a5a' : '#c0463d') + '"></div>' +
      '<div class="bbm-target" style="left:' + posTarget + '%"></div></div></td>' +
      '<td>' + (lulus ? '<span class="badge-ok">Memenuhi target</span>' : '<span class="badge-fail">Melewati target</span>') + '</td>' +
      '<td class="num">' + batasTxt + '</td></tr>';
  });
  isi.innerHTML = h;
}

// jalankan pertama kali
labelTombolMode();
renderKpi();
renderNodes();
drawMapRoutes();
renderSheet('Ringkasan');
buatBbm();