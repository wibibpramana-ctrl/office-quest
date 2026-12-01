// scripts/uji-frontend.js — regresi frontend portabel untuk CI (4.1).
// Adaptasi dari harness lokal uji-2.3.js: fixtures backend/tests/fixtures/
// ada dan bisa dibaca + punya sheet Data, manifes cocok (180 entri),
// dan index.html tidak lagi berisi pemeriksa/generator/aturan cek
// (6.9: skor/lulus/kode tiap fixture dibuktikan backend pytest,
// backend/tests/test_checker.py — bukan lagi pemeriksa frontend).
//
// Dijalankan:  node scripts/uji-frontend.js
//   (dari root repo; butuh SheetJS: npm install --no-save xlsx@0.18.5)
// Keluar 0 bila semua cek lolos; 1 bila ada yang gagal.
//
// Catatan: regresi penuh (harness lokal ~/workspace/oq-test/)
// tetap dijalankan lokal sebelum dorong; yang di CI adalah inti
// ini (71 cek).
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
const XLSX = require('xlsx');
globalThis.XLSX = XLSX;
const store = new Map();
globalThis.localStorage = { getItem: (k) => (store.has(k) ? store.get(k) : null), setItem: (k, v) => store.set(k, String(v)), removeItem: (k) => store.delete(k), clear: () => store.clear() };
let lebarHP = false;
const registry = new Set();
function elStub() {
  const cls = new Set(); const attrs = new Map(); const handlers = {};
  const el = { classList: { add: (...n) => n.forEach((x) => cls.add(x)), remove: (...n) => n.forEach((x) => cls.delete(x)), toggle: (n, f) => { if (f === undefined) { cls.has(n) ? cls.delete(n) : cls.add(n); } else if (f) cls.add(n); else cls.delete(n); }, contains: (n) => cls.has(n) }, style: {}, dataset: {}, children: [], textContent: '', value: '', hidden: false, disabled: false, scrollTop: 0, scrollHeight: 0, offsetWidth: 0, offsetHeight: 0, setAttribute: (k, v) => attrs.set(k, String(v)), getAttribute: (k) => (attrs.has(k) ? attrs.get(k) : null), removeAttribute: (k) => attrs.delete(k), appendChild(c) { this.children.push(c); return c; }, append() {}, querySelector: () => elStub(), querySelectorAll: () => [], addEventListener(type, fn) { (handlers[type] = handlers[type] || []).push(fn); }, removeEventListener() {}, focus() {}, click() {}, scrollIntoView() {}, closest: () => null, contains: () => false, remove() {}, getBoundingClientRect: () => ({ left: 0, top: 0, right: 0, bottom: 0, width: 0, height: 0 }), _handlers: handlers };
  registry.add(el); return el;
}
const byId = new Map(); const bodyCls = new Set();
globalThis.document = { body: { classList: { add: (...n) => n.forEach((x) => bodyCls.add(x)), remove: (...n) => n.forEach((x) => bodyCls.delete(x)), toggle: (n, f) => { if (f === undefined) { bodyCls.has(n) ? bodyCls.delete(n) : bodyCls.add(n); } else if (f) bodyCls.add(n); else bodyCls.delete(n); }, contains: (n) => bodyCls.has(n) } }, activeElement: null, getElementById: (id) => { if (!byId.has(id)) byId.set(id, elStub()); return byId.get(id); }, querySelector: () => elStub(), querySelectorAll: () => [], createElement: () => elStub(), addEventListener() {} };
globalThis.window = globalThis;
globalThis.matchMedia = (q) => ({ matches: false, addEventListener() {}, removeEventListener() {} });
globalThis.addEventListener = () => {};
globalThis.location = { hash: '', pathname: '/office-quest/', search: '' };
globalThis.navigator = {};
globalThis.setTimeout = (fn) => { fn(); return 0; };
const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
const scripts = [...html.matchAll(/<script(?![^>]*\bsrc=)[^>]*>([\s\S]*?)<\/script>/g)];
let src = scripts[scripts.length - 1][1];
src = src.replace(/^\s*init\(\);\s*$/m, '');
src += `\nglobalThis.__g = { state, DATA_TUGAS };`;
eval(src);
const G = globalThis.__g;

let lolos = 0, gagal = 0; const gagalApa = [];
function cek(nama, kondisi, info) {
  if (kondisi) { lolos++; }
  else { gagal++; gagalApa.push(nama + (info ? ' — ' + info : '')); console.log('  GAGAL:', nama, info ? '(' + info + ')' : ''); }
}

const DIR = path.join(ROOT, 'backend', 'tests', 'fixtures');
const manifes = JSON.parse(fs.readFileSync(path.join(DIR, 'manifest.json'), 'utf8'));
cek('manifest punya seed', typeof manifes.seed === 'string' && manifes.seed.length > 0, manifes.seed);
cek('manifest punya 180 entri', Array.isArray(manifes.fixtures) && manifes.fixtures.length === 180, 'dapat ' + (manifes.fixtures || []).length);
const TUGAS = ['rekap_penjualan', 'absensi', 'penilaian_magang', 'stok_gudang', 'anggaran_acara', 'bonus_sales', 'hitung_lembur', 'harga_jual', 'cari_harga', 'laporan_wilayah', 'rapikan_teks', 'jatuh_tempo'];
const VARIAN = ['benar', 'nilai-salah', 'manual', 'error', 'data-diubah'];
cek('semua kombinasi tugas x varian ada', TUGAS.every((t) => VARIAN.every((v) => manifes.fixtures.some((f) => f.tugas === t && f.varian === v))));
// 7.14: tabel hadiah frontend (HADIAH_PER_TUGAS) cocok dengan
// backend/rules/ekonomi.json, dan panel Penilaian menampilkan
// hadiah mengikuti jabatan (bukan angka rata).
const ekonomi = JSON.parse(fs.readFileSync(path.join(ROOT, 'backend', 'rules', 'ekonomi.json'), 'utf8'));
const blokHadiah = (html.match(/const HADIAH_PER_TUGAS = \{[^}]*\};/) || [''])[0];
cek('ekonomi: HADIAH_PER_TUGAS cocok dengan ekonomi.json', Object.entries(ekonomi.hadiah_per_tugas).every(([j, v]) => blokHadiah.includes(j + ': ' + v)));
cek('ekonomi: ambang lulus 70 + bonus 90 di ekonomi.json', ekonomi.ambang_lulus === 70 && ekonomi.ambang_bonus_xp === 90 && ekonomi.bonus_xp === 1.5);
cek('ekonomi: panel Penilaian punya baris hadiah dinamis', html.includes('id="tugas-nilai-hadiah-lulus"') && html.includes('id="tugas-nilai-hadiah-bonus"') && html.includes('renderHadiahPenilaian()'));
cek('ekonomi: teks statis panel = nilai Magang', html.includes('Lulus: +150 XP, +150 koin') && html.includes('Bonus (skor 90+): +225 XP, +150 koin'));
// 8.1: state ekonomi v2 — inventori, energi, cap waktu energi.
cek('ekonomi 8.1: state punya inventori/energi', html.includes('inventori: ["topi_jerami", "set_meja_1"]') && html.includes('energi: 100') && html.includes('energiDiperbarui: null'));
cek('ekonomi 8.1: normalisasi inventori/energi', html.includes('function normalisasiInventori') && html.includes('function normalisasiEnergi') && html.includes('function normalisasiEnergiDiperbarui') && html.includes('INVENTORI_AWAL'));
cek('ekonomi 8.1: simpan lokal menulis ketiganya', html.includes('inventori: state.inventori,') && html.includes('energi: state.energi,') && html.includes('energiDiperbarui: state.energiDiperbarui'));
cek('ekonomi 8.1: server kirim inventori asli (bukan [])', html.includes('inventori: state.inventori,') && !html.includes('inventori: [],'));
cek('ekonomi 8.1: muat server baca inventori/energi', html.includes('jauh.inventori') && html.includes('jauh.energi'));
cek('ekonomi 8.1: terpasang dipastikan dimiliki', html.includes('function pastikanTerpasangDimiliki'));

// 8.2: Toko — katalog di content/toko.json, pembelian sungguhan.
// 8.3: Barang konsumsi — pakai kopi (+20 energi).
cek('konsumsi 8.3: efek kopi +20 energi', html.includes('kopi: { energi: 20 }'));
cek('konsumsi 8.3: pakaiItem ada', html.includes('function pakaiItem(id)') && html.includes('if (state.energi >= ENERGI_MAKS) return { ok: false, alasan: "energi_penuh" };'));
cek('konsumsi 8.3: jumlah habis -> keluar inventori', html.includes('state.inventori = state.inventori.filter(function (x) { return x !== id; });'));
cek('konsumsi 8.3: tombol Pakai di panel', html.includes('id="btn-pakai"') && html.includes('btnPakai.hidden = !(EFEK_HABIS_PAKAI[id]'));
cek('konsumsi 8.3: handler Pakai simpan + render', html.includes('const hasil = pakaiItem(id);') && html.includes('Energi sudah penuh.'));
cek('konsumsi 8.3b: roti 750 (+40 energi)', html.includes('roti: { id: "roti", nama: "Roti", kategori: "kopi", harga: 750, deskripsi: "Pulihkan 40 energi.", emoji: "🍞" }') && html.includes('roti: { energi: 40 }'));
cek('konsumsi 8.3b: buku +1 hint, permen +1 trik', html.includes('buku_catatan: { hint: 1 }') && html.includes('permen: { trik: 1 }') && html.includes('Memberi hint.') && html.includes('Memberi trik.'));
cek('konsumsi 8.3b: kategori Konsumsi, kupon tidak dibuat', html.includes('{ id: "kopi", nama: "Konsumsi" }') && !html.includes('kupon_hint'));
cek('konsumsi 8.3b: batas bantuan 3/hari + jatah penuh', html.includes('const BATAS_BANTUAN_HARIAN = 3;') && html.includes('alasan: "batas_harian"') && html.includes('alasan: "jatah_penuh"'));
cek('konsumsi 8.3b: batas hint ikut bonus barang', html.includes('function batasHintEfektif(panjangDaftar, kata)') && html.includes('batasHintEfektif(daftar.length, konfig.kata)'));
cek('konsumsi 8.3b: bonus + hitungan harian tersimpan', html.includes('bonusBantuan: state.bonusBantuan,') && html.includes('bantuanHariIni: state.bantuanHariIni,') && html.includes('function normalisasiBonusBantuan(') && html.includes('function normalisasiBantuanHariIni('));
// 8.4: Koleksi — hanya item dimiliki + Pakai/Lepas + pratinjau placeholder.
cek('koleksi 8.4: daftar hanya item dimiliki', html.includes('function itemDimilikiKoleksi()') && !html.includes('ITEM_DIMILIKI'));
cek('koleksi 8.4: coba pakai + Pakai menolak tak dimiliki', html.includes('hanya item yang dimiliki yang bisa dicoba pakai') && html.includes('belum kamu miliki.'));
cek('koleksi 8.4: pratinjau menolak item basi', html.includes('item coba pakai yang tidak dimiliki'));
cek('koleksi 8.4: pesan kosong arah ke Toko', html.includes('Belum ada item di kategori ini. Beli dulu di Toko.'));
cek('koleksi 8.4: set meja ikut kepemilikan', html.includes('const terkunci = (state.inventori || []).indexOf(id) === -1;') && html.includes('set meja yang belum dimiliki tidak bisa dipilih'));
cek('koleksi 8.4: daftar karakter utuh (data.terkunci)', html.includes('if (data.terkunci) kartu.setAttribute("aria-label"'));
// 8.5: Pratinjau berlapis — badan dasar + 5 item (keputusan Wibi: 5 slot yang sudah ada).
cek('koleksi 8.5: 5 lapisan di DATA_KARAKTER_KOLEKSI', ['topi_jerami', 'kacamata_hitam', 'kemeja_kotak', 'celana_putih', 'sepatu_cokelat'].every(function (id) { return html.includes(id + ': "data:image/webp;base64,'); }));
cek('koleksi 8.5: wajah ikut ditumpuk sebagai lapisan', html.includes('["sepatu", "celana", "baju", "kepala", "wajah"].forEach(function (slot) {'));
cek('koleksi 8.5: cabang ikon wajah hanya cadangan', html.includes('!(data.lapisan && data.lapisan[idWajah])'));
cek('koleksi 8.5: tiap lapisan <= 40 KB', ['topi_jerami', 'kacamata_hitam', 'kemeja_kotak', 'celana_putih', 'sepatu_cokelat'].every(function (id) {
  const awalan = id + ': "data:image/webp;base64,';
  const mulai = html.indexOf(awalan);
  if (mulai < 0) return false;
  const akhir = html.indexOf('"', mulai + awalan.length);
  return akhir > mulai && (akhir - (mulai + awalan.length)) * 3 / 4 <= 40 * 1024;
}));
// 8.6: Avatar kecil pemain berlapis (bar atas + pop-up + chat).
cek('avatar 8.6: tampilkanAvatarPemain menumpuk dasar + lapisan', html.includes('function tampilkanAvatarPemain(el)') && html.includes('["sepatu", "celana", "baju", "kepala", "wajah"].forEach(function (slot) {'));
cek('avatar 8.6: bar atas punya avatar pemain', html.includes('id="topbar-avatar"') && html.includes('.topbar__avatar {'));
cek('avatar 8.6: pop-up kamu memakai avatar berlapis', html.includes('tampilkanAvatarPemain(document.getElementById("popup-avatar"))'));
cek('avatar 8.6: bar atas disegarkan sesudah Simpan', html.includes('perbaruiAvatarBarAtas();') && html.includes('function perbaruiAvatarBarAtas()'));
cek('avatar 8.6: pesan pemain beravatar di chat', html.includes('chat__avatar-pesan--pemain') && html.includes('tampilkanAvatarPemain(avatarPemain)'));
cek('avatar 8.6: CSS potong avatar ke wajah', html.includes('.avatar-lapis .avatar-lapis__gambar') && html.includes('width: 141%'));
// 8.7: Energi — pulih dari cap waktu, bar energi, biaya mulai Tantangan.
cek('energi 8.7: pulih +1/5 mnt dari cap waktu', html.includes('const ENERGI_PULIH_MS = 5 * 60 * 1000;') && html.includes('function pulihkanEnergi(sekarang)') && html.includes('Math.floor((kini - state.energiDiperbarui) / ENERGI_PULIH_MS)'));
cek('energi 8.7: bar energi di bar atas', html.includes('id="topbar-energi-teks"') && html.includes('id="topbar-energi-fill"') && html.includes('id="topbar-energi-track"') && html.includes('.energi .progress__fill') && html.includes('--energi-fill: #f2b705;'));
cek('energi 8.7: bar disegarkan tiap renderBarAtas', html.includes('function renderBarAtas() {') && html.includes('segarkanEnergi();') && html.includes('function segarkanEnergi(sekarang)') && html.includes('function perbaruiBarEnergi()'));
cek('energi 8.7: biaya Tantangan 10/20/30/40 + ambil memotong di server', html.includes('const BIAYA_TANTANGAN = { Mudah: 10, Sedang: 20, Sulit: 30, "Ekstra Sulit": 40 };') && html.includes('async function ambilTantangan(id)') && html.includes('"/tantangan/ambil"') && html.includes('state.energi = normalisasiEnergi(data.energi);'));
cek('energi 8.7: ambil ditolak bila kurang, ambil ulang gratis, daftar dari server', html.includes('alasan: "energi_kurang"') && html.includes('async function muatTantanganDiambil()') && html.includes('"/tantangan/diambil"') && html.includes('tantanganDiambil: state.tantanganDiambil,') && html.includes('state.tantanganDiambil = normalisasiTantanganDiambil(progresTersimpan.tantanganDiambil);'));
cek('energi 8.7: energi + cap dikirim ke server', html.includes('energi: state.energi,') && html.includes('energi_dihitung_pada:') && html.includes('new Date(state.energiDiperbarui).toISOString()'));
// 8.8: Tantangan batas waktu — tawaran harian, terima/tolak, hitung mundur, hadiah x1,5.
cek('tantangan 8.8: tawaran ikut set harian', html.includes('tantangan: normalisasiTantangan(nilai.tantangan)') && html.includes('function normalisasiTantangan(nilai)') && html.includes('function tawaranTantangan()') && html.includes('function tugasTantanganHariIni()'));
cek('tantangan 8.8: panel + tombol terima/tolak di kartu tugas', html.includes('id="tugas-tantangan"') && html.includes('id="btn-terima-tantangan"') && html.includes('id="btn-tolak-tantangan"') && html.includes('function renderTantanganTugas()') && html.includes('renderTantanganTugas();'));
cek('tantangan 8.8: terima minta tiket server lalu potong 20 energi', html.includes('async function terimaTantanganHarian()') && html.includes('"/tugas/tantangan"') && html.includes('state.energi -= biaya;') && html.includes('alasan: "energi_kurang"'));
cek('tantangan 8.8: hitung mundur dihitung saat render (tanpa interval)', html.includes('function teksSisaTantangan()') && html.includes('function sisaTantanganMs()') && !html.includes('setInterval('));
cek('tantangan 8.8: unggah sertakan tiket tantangan', html.includes('tiketTantanganUntuk(tugasId)') && html.includes('data.append("tiket_tantangan", tiketTantangan);'));
cek('tantangan 8.8: hadiah x1,5 + lencana Jobdesk', html.includes('function terapkanHadiah(tugasId, hasil, pengali)') && html.includes('(Tantangan ×" + teksPengali(') && html.includes('badge--tantangan') && html.includes('data-jobdesk-tantangan'));
// 8.8b: lencana + info Tantangan di kartu daftar Tugas (daftar dibuat ulang dari nol).
cek('tantangan 8.8b: lencana + info di kartu daftar Tugas', html.includes('data-tugas-tantangan') && html.includes('tugas-kartu__tantangan') && html.includes('terbuka sesudah tugas sebelumnya selesai.'));
// 8.9: Tantangan tanpa hint — pengali 1,4, tombol hint/trik nonaktif, terima ditolak bila hint sudah dipakai.
cek('tantangan 8.9: dua jenis + pengali 1,4', html.includes('const JENIS_TANTANGAN = ["batas_waktu", "tanpa_hint", "data_besar", "perbaiki_file_rusak"];') && html.includes('tanpa_hint: 1.4') && html.includes('function teksPengali(pengali)'));
cek('tantangan 8.9: hint/trik nonaktif selama tanpa_hint', html.includes('function tantanganTanpaHintAktif(tugasId)') && html.includes('Hint nonaktif (Tantangan)') && html.includes('alasan: "tantangan_tanpa_hint"'));
cek('tantangan 8.9: terima ditolak bila hint sudah dipakai', html.includes('alasan: "hint_sudah_dipakai"') && html.includes('function jumlahBantuanDipakai(tugasId)') && html.includes('jenis: tawaran.jenis }'));
// 8.10: Tantangan data besar — pengali 1,3, template tier+1, panel + info + toast.
cek('tantangan 8.10: tiga jenis + pengali 1,3', html.includes('data_besar: 1.3') && html.includes('function tantanganDataBesarAktif(tugasId)'));
cek('tantangan 8.10: template bawa tiket tantangan bila data_besar', html.includes('function alamatTemplate(tiketTugas, tiketTantangan)') && html.includes('"&tantangan="') && html.includes('tantanganPerluTemplateKhusus(tugasId) ? tiketTantanganUntuk(tugasId) : null'));
cek('tantangan 8.10: panel + info + toast data_besar', html.includes('data tugas ini satu tier lebih tinggi, hadiah dikali') && html.includes('data 1 tier lebih tinggi') && html.includes('Unduh ulang templatenya.'));
// 8.11: Tantangan perbaiki file rusak — pengali 1,6, template rusak, panel + info + toast.
cek('tantangan 8.11: empat jenis + pengali 1,6', html.includes('perbaiki_file_rusak: 1.6') && html.includes('function tantanganPerluTemplateKhusus(tugasId)'));
cek('tantangan 8.11: panel + info + toast perbaiki', html.includes('template tugas ini rusak') && html.includes('perbaiki file rusak') && html.includes('bersihkan dulu, hadiah'));
// 8.9d: Ulang ("Mulai dari awal") mereset energi ke 100 + cap null.
cek('ulang 8.9d: ulangDariAwal reset energi + cap', html.includes('state.energi = ENERGI_MAKS;') && html.includes('state.energiDiperbarui = null;'));
// 8.9e: Ulang juga mereset daftar Tantangan mandiri yang sudah diambil.
cek('ulang 8.9e: ulangDariAwal reset tantanganDiambil', html.includes('state.tantanganDiambil = [];'));
cek('toko 8.2: toko.json ada di DAFTAR_KONTEN', html.includes('{ kunci: "toko", berkas: "content/toko.json" }'));
cek('toko 8.2: kontenValid punya cabang toko', html.includes('if (kunci === "toko")') && html.includes('data.kategori[0].id !== "semua"'));
cek('toko 8.2: muatKonten gabung toko (ikon dipertahankan)', html.includes('const tokoBaru = hasil.find(function (h) { return h.kunci === "toko"; })') && html.includes('barangBaru[id].ikon = DATA_TOKO[id].ikon'));
cek('toko 8.2: katalog bisa diganti (let)', html.includes('let DATA_TOKO = {') && html.includes('let KATEGORI_TOKO = [') && html.includes('let URUTAN_TOKO = ['));
cek('toko 8.2: beliItem + normalisasiJumlahItem', html.includes('function beliItem(id, jumlah)') && html.includes('function normalisasiJumlahItem(jumlahTersimpan)'));
cek('toko 8.2: jumlahItem ikut disimpan', html.includes('jumlahItem: state.jumlahItem,') && html.includes('state.jumlahItem = normalisasiJumlahItem(progresTersimpan.jumlahItem);'));
cek('toko 8.2: tombol Beli bukan placeholder lagi', !html.includes('tampilkanToast("Toko segera hadir.")') && html.includes('const hasil = beliItem(id, jumlahBeli);'));
cek('toko 8.2: panel punya baris status', html.includes('id="toko-beli-status"') && html.includes('Sudah dimiliki.') && html.includes('Koin kurang'));
cek('toko 8.2: harga bawaan buku_catatan = 200', html.includes('buku_catatan: { id: "buku_catatan", nama: "Buku Catatan", kategori: "kopi", harga: 200'));
cek('toko 8.2: harga bawaan celana_putih = 750', html.includes('celana_putih: { id: "celana_putih", nama: "Celana Putih", kategori: "celana", harga: 750'));
cek('toko 8.2: harga bawaan kacamata_hitam = 500', html.includes('kacamata_hitam: { id: "kacamata_hitam", nama: "Kacamata Hitam", kategori: "wajah", harga: 500'));
cek('toko 8.2: harga bawaan kemeja_kotak = 1500', html.includes('kemeja_kotak: { id: "kemeja_kotak", nama: "Kemeja Kotak", kategori: "baju", harga: 1500'));
cek('toko 8.2: harga bawaan kopi = 500', html.includes('kopi: { id: "kopi", nama: "Kopi", kategori: "kopi", harga: 500'));
cek('toko 8.2: harga bawaan permen = 150', html.includes('permen: { id: "permen", nama: "Permen", kategori: "kopi", harga: 150'));
cek('toko 8.2: harga bawaan sepatu_cokelat = 750', html.includes('sepatu_cokelat: { id: "sepatu_cokelat", nama: "Sepatu Cokelat", kategori: "sepatu", harga: 750'));
cek('toko 8.2: harga bawaan topi_jerami = 1000', html.includes('topi_jerami: { id: "topi_jerami", nama: "Topi Jerami", kategori: "kepala", harga: 1000'));
// Jalur pengerjaan langkah 6: slot khusus tantangan di menu Tugas
// (Grid 2) + panel Grid 1 dua konteks + hasil di Grid 3.
cek('jalur-6: seksi slot ada di Grid 2 menu Tugas', html.includes('id="tugas-tantangan-diambil"') && html.includes('id="tugas-tantangan-diambil-daftar"') && html.includes('id="tugas-tantangan-diambil-kosong"') && html.includes('Tantangan yang Diambil'));
cek('jalur-6: fungsi slot + konteks tantangan ada', html.includes('function renderSlotTantanganDiambil()') && html.includes('async function bukaTantanganDiambil(kode)') && html.includes('function konteksPanelTugas()') && html.includes('function renderKartuTantangan(kode)') && html.includes('function renderPenilaianTantangan(kode)'));
cek('jalur-6: renderTugasAktif bercabang konteks tantangan', html.includes('konteksPanelTugas() === "tantangan"') && html.includes('renderKartuTantangan(tantanganTerpilihKode)') && html.includes('renderPenilaianTantangan(tantanganTerpilihKode)') && html.includes('renderSlotTantanganDiambil();'));
cek('jalur-6: panel syarat tambahan disembunyikan di konteks tantangan', html.includes('if (konteksPanelTugas() === "tantangan") {') && html.includes('panel.hidden = true;'));
cek('jalur-6: unggah tantangan ke /tantangan/periksa', html.includes('async function periksaTantanganKeServer(kode, file)') && html.includes('"/tantangan/periksa"') && html.includes('periksaTantanganKeServer(tantanganTerpilihKode, file)'));
cek('jalur-7: unggah tantangan mengirim token masuk + cabang 401', html.includes('headers: token ? { Authorization: "Bearer " + token } : {}') && html.includes('respons.status === 401') && html.includes('Sesi masukmu sudah habis. Masuk lagi, lalu coba lagi.'));
cek('header-hud: menu gear + tanpa tombol Ulang/Keluar lama + nav solid', html.includes('id="btn-gear"') && html.includes('id="menu-gear-keluar"') && !html.includes('id="btn-ulang"') && !html.includes('id="btn-keluar"') && html.includes('--nav-bawah-bg: #173b32'));
cek('header-hud-mobile: papan + mini bar energi disembunyikan di HP', html.includes('.topbar .logo--papan {\n          display: none;\n        }') && html.includes('.topbar .energi--chip .progress__track {\n          display: none;\n        }'));
cek('fase1-a: chip header nowrap + koin 28.500 + energi 16/100', html.includes('koinTeksEl.textContent = state.koin.toLocaleString("id-ID")') && html.includes('teksEl.textContent = state.energi + "/" + ENERGI_MAKS') && html.includes('id="topbar-koin-teks">0<'));
cek('fase1-b: nav bawah solid di Kantor + pill di dalam bar', html.includes('body.layar-kantor .bottomnav {\n        background: var(--nav-bawah-bg);') && html.includes('--nav-bawah-tinggi: 62px'));
cek('fase1-c: wordmark tanpa kotak krem + overlay dari header-h', html.includes('--header-h: 114px') && html.includes('top: calc(var(--header-h) + 12px)'));
cek('fase1-d: track XP gelap + fill gradasi + nub 0%', html.includes('box-shadow: inset 0 2px 4px rgba(0, 0, 0, 0.45)') && html.includes('linear-gradient(90deg, var(--progress-fill), var(--xp-trek))') && html.includes('min-width: 10px'));
cek('fase1-e: scene 16:9 di tengah + portrait pakai layout mobile', html.includes('left: 50%;\n          top: 50%;\n          transform: translate(-50%, -50%);') && html.includes('object-fit: cover') && html.includes('@media (min-width: 900px) and (orientation: portrait)'));
cek('fase1-f: jobdesk collapse + fade + jarak 12px', html.includes('id="jobdesk-collapse"') && html.includes('class="jobdesk__fade"') && html.includes('/* Fase 1F: 12 px dari tepi kanan (dulu 14 px). */\n          right: 12px;'));
cek('fase1-g: rel 12px + tanpa logo/gear + aria-label', !html.includes('sidebar__logo') && !html.includes('sidebar__gear') && html.includes('aria-label="Kantor"') && html.includes('aria-label="Koleksi"'));
cek('fase1-h: profil tersimpan dipakai namaPemainTampil + label adegan', html.includes('function simpanProfilTampil') && html.includes('muatProfilTampil()') && html.includes('class="hotspot__label-nama"'));
cek('jalur-6: hasil tantangan hadiah koin saja + balasan pemberi', html.includes('hadiah.tantanganKatalog') && html.includes('"Hadiah: +" +') && html.includes('state.chatAktif = kontakBalasanHasil || "bima";'));
cek('jalur-6: unduh template tantangan via /tantangan/template', html.includes('async function unduhTemplateTantangan(kode)') && html.includes('"/tantangan/template?tiket="') && html.includes('unduhTemplateTantangan(tantanganTerpilihKode);'));
cek('jalur-6: masuk layar Tugas kembali ke konteks harian + Ambil menyegarkan slot', html.includes('tantanganTerpilihKode = null;') && html.includes('renderSlotTantanganDiambil();'));
// 6.9: index.html tidak berisi pemeriksa/generator/aturan cek/#uji/SheetJS.
['GENERATOR_TEMPLATE', 'periksaFileXlsx', 'periksaWorkbook', 'buatDataTugas',
  'XLSX', 'xlsx.full.min.js', 'checks: {', 'data-layar="uji"'].forEach((s) => {
  cek('tidak ada ' + s + ' di index.html', !html.includes(s));
});
G.state.seed = manifes.seed;
manifes.fixtures.forEach((f) => {
  const p = `${f.file}: `;
  const filePath = path.join(DIR, f.file);
  cek(p + 'file ada', fs.existsSync(filePath));
  if (!fs.existsSync(filePath)) return;
  const bytes = fs.readFileSync(filePath);
  cek(p + 'bukan file kosong', bytes.length > 1000, bytes.length + ' byte');
  let wb = null;
  try { wb = XLSX.read(bytes, { type: 'buffer', cellFormula: true }); cek(p + 'bisa dibaca SheetJS', true); }
  catch (e) { cek(p + 'bisa dibaca SheetJS', false, e.message); }
  if (wb) cek(p + 'punya sheet Data', !!wb.Sheets.Data, Object.keys(wb.Sheets).join(','));
});
console.log(`\nHASIL uji-frontend: ${lolos} lolos, ${gagal} gagal`);
if (gagal > 0) { console.log('Yang gagal:'); gagalApa.forEach((g) => console.log(' -', g)); process.exit(1); }
