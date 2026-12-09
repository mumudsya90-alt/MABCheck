#!/usr/bin/env node
/*
 * Ceklis Kelengkapan Rekam Medis - server localhost
 * RS Bhakti Mulia
 *
 * - Menyajikan aplikasi di http://localhost:<port>
 * - Menyimpan berkas ke folder data/ (ceklis.json, dengan cadangan harian di data/backup/)
 * - Mengirim setiap berkas yang disimpan ke Google Sheets lewat Apps Script (apps-script/Code.gs)
 * - Bila Google tidak terjangkau, berkas ditandai "menunggu" dan dikirim ulang otomatis tiap menit
 * - Master data pasien (Excel dari SIMRS) disimpan di data/master.json; No. RM jadi kunci pemanggilan nama, ruangan, dan dokter
 * - Sensus Harian rawat inap: master data sensus (Excel SIMRS) diunggah admin; server menghitung sensus per ruangan, indikator, rekap; disimpan di data/sensus.json
 * - Dashboard rawat jalan: master data kunjungan rawat jalan (Excel SIMRS) diunggah admin, disimpan RINGKAS di data/rj.json
 *   (kode kamus; tanpa nama, No. RM, NIK, atau alamat pasien) dan dibaca semua akun untuk dashboard
 * - Berkas yang tidak lengkap dicatat sejak kapan (incSince) agar aplikasi bisa mengingatkan bila lewat 24 jam
 * - Riwayat "pernah tidak lengkap" (riw, riwAt) disimpan terpisah dari isi ceklis: hanya bertambah, tidak berubah saat berkas dilengkapi.
 *   Dipakai untuk penilaian real Dokter, Perawat, dan Ruangan; tidak mempengaruhi pengingat 24 jam.
 * - Riwayat lewat 24 jam (lateLog): berkas yang dilengkapi setelah tidak lengkap lebih dari batas jam dicatat (hanya bertambah, lokal), dipakai Raport "Lewat 24 jam"
 * - Menu Dokumen: unggah berkas pendukung (maksimal 20 MB per file, daftar putih jenis file + cek isi file) ke data/dokumen/, keterangannya di data/dokumen.json
 * - Login terakhir tiap akun (lastLogin, prevLogin, loginCount) disimpan di data/users.json dan ditampilkan di menu Kelola akun
 * - Dapat berjalan tersembunyi (start.bat / start.sh); PID disimpan di data/server.pid untuk stop.bat / stop.sh
 * Hak cipta (c) 2026 Muhammad Mulya Syahbana, A.Md.RMIK
 *
 * Tanpa paket tambahan. Butuh Node.js 18 atau lebih baru.
 */
'use strict';

const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const zlib = require('zlib');
const { spawn } = require('child_process');

const ROOT = __dirname;
const CONFIG_FILE = process.env.RMCEK_CONFIG || path.join(ROOT, 'config.json');
const DATA_DIR = process.env.RMCEK_DATA_DIR || path.join(ROOT, 'data');
const DATA_FILE = path.join(DATA_DIR, 'ceklis.json');
const PUBLIC_DIR = path.join(ROOT, 'public');
const N_ITEMS = 71;  // 32 komponen asli + 9 tambahan + 4 baru (Edukasi, Observasi Bayi, ...) + 10 PPA / administrasi (Nama PPA ... Tanggal Pemberian Informasi) + 2 (Hak dan Kewajiban, Pernyataan Pembiayaan) + 1 (Laporan Kematian) + 6 (Hasil PA Luar, IC Venti Luar, Lembar Rujuk Luar, Resume Medis Luar, BKKBN, Lembar Asuransi) + 2 (Resume Medis, Assesmen Medis Awal; v82) + 5 (Formulir PITC, Code Blue, Persetujuan Rujuk, Transfer Internal, Serah Terima Radiologi; v91)
const N_SB_MIN = 66;                // Code.gs yang membaca rincian butir (v82 ke atas menjawab ping dengan n >= 66)
const OLD_LENGTHS = [32, 41, 45, 55, 57, 58, 64, 66];  // panjang isi ceklis dari versi aplikasi / Code.gs sebelumnya; dilengkapi dengan titik
const CHUNK = 25;                 // jumlah berkas per kiriman ke Apps Script
const SYNC_INTERVAL_MS = 60 * 1000;
const MAX_BODY = 5 * 1024 * 1024;
const MASTER_BODY = 25 * 1024 * 1024;   // unggahan master data (kunjungan satu tahun masih muat)

if (typeof fetch !== 'function' || typeof AbortSignal === 'undefined' || typeof AbortSignal.timeout !== 'function') {
  console.error('Node.js terlalu lama. Pasang Node.js 18 atau lebih baru dari https://nodejs.org (versi LTS).');
  process.exit(1);
}

/* ------------------------------------------------------------------ config */

function readJsonFile(file) {
  return JSON.parse(fs.readFileSync(file, 'utf8').replace(/^﻿/, ''));
}

// Menentukan alamat tujuan dan format permintaan analisa AI. Dua format didukung:
//  - anthropic: POST <alamat>/messages (header x-api-key), dipakai api.anthropic.com
//  - openai:    POST <alamat>/chat/completions (header Authorization: Bearer), dipakai kebanyakan penyedia pihak ketiga
function aiResolve(a) {
  const u = String(a.url || '').trim().replace(/\/+$/, '');
  let parsed = null, fmt = String(a.format || 'auto').toLowerCase();
  try { parsed = new URL(u); } catch (_) { /* alamat tidak valid, ditangani di bawah */ }
  a.problem = '';
  if (!parsed || !/^https?:$/.test(parsed.protocol)) a.problem = 'Alamat layanan AI ("url" atau "api_base") di config.json tidak valid.';
  else if (parsed.protocol === 'http:' && !/^(127\.0\.0\.1|localhost|\[::1\])$/.test(parsed.hostname)) a.problem = 'Alamat layanan AI harus diawali https:// supaya kunci tidak terkirim tanpa enkripsi.';
  if (fmt !== 'anthropic' && fmt !== 'openai') fmt = parsed && (/(^|\.)anthropic\.com$/.test(parsed.hostname) || /\/messages$/.test(u)) ? 'anthropic' : 'openai';
  a.fmt = fmt;
  a.endpoint = fmt === 'openai' ? (/\/chat\/completions$/.test(u) ? u : u + '/chat/completions') : (/\/messages$/.test(u) ? u : u + '/messages');
  return a;
}
function loadConfig() {
  const cfg = { host: '0.0.0.0', port: 3000, openBrowser: true, sheets: { webAppUrl: 'https://script.google.com/macros/s/AKfycbyftHniorCjxsUmWgsJf3QMbBZo_njAo74kjxYCUz0ru9Et6ezkwNzmYeXDnX6-Qln0/exec', token: '626d0759a230ed8c87f869c7578428fb' } };
  cfg.overdueHours = 24;
  cfg.remote = { secret: '', direct: false };                          // v91: akses dari luar jaringan RS (lihat PANDUAN.md, bagian Akses Global)
  cfg.idleMs = 15 * 60 * 1000;                                        // sesi berakhir bila tidak dipakai selama 15 menit (bawaan)
  cfg.ai = { apiKey: '', model: 'claude-sonnet-5-5', url: 'https://api.anthropic.com/v1/messages', maxPerDay: 40 };
  try {
    const user = readJsonFile(CONFIG_FILE);
    if (Number(user.overdueHours) > 0) cfg.overdueHours = Number(user.overdueHours);   // batas jam sebelum berkas tidak lengkap diingatkan
    if (Number(user.idleMinutes) >= 1 && Number(user.idleMinutes) <= 480) cfg.idleMs = Math.round(Number(user.idleMinutes) * 60000);   // batas menit tanpa aktivitas sebelum diminta login ulang
    if (user.host) cfg.host = String(user.host);
    if (user.port) cfg.port = Number(user.port);
    if (typeof user.openBrowser === 'boolean') cfg.openBrowser = user.openBrowser;
    if (user.remote && typeof user.remote === 'object') {         // "remote": { "secret": "kunci panjang acak", "direct": false }
      cfg.remote.secret = String(user.remote.secret || '').trim();
      cfg.remote.direct = user.remote.direct === true;
    }
    if (user.sheets) {
      cfg.sheets.webAppUrl = String(user.sheets.webAppUrl || '').trim();
      cfg.sheets.token = String(user.sheets.token || '').trim();
    }
    if (user.ai && typeof user.ai === 'object') {                  // analisa AI opsional di menu Home (mati bila apiKey kosong)
      const a = user.ai;                                           // nama bawaan atau nama gaya penyedia (api_key, api_base) sama-sama diterima
      cfg.ai.apiKey = String(a.apiKey || a.api_key || '').trim();
      if (a.model) cfg.ai.model = String(a.model).trim();
      const base = String(a.url || a.apiBase || a.api_base || '').trim();   // alamat lengkap atau alamat dasar (mis. https://host/v1)
      if (base) cfg.ai.url = base;
      if (a.format) cfg.ai.format = String(a.format).trim().toLowerCase();  // anthropic | openai (bawaan: dikenali otomatis dari alamat)
      if (Number(user.ai.maxPerDay) > 0) cfg.ai.maxPerDay = Math.min(1000, Math.floor(Number(user.ai.maxPerDay)));
    }
  } catch (e) {
    if (e.code === 'ENOENT') {
      try {
        fs.copyFileSync(path.join(ROOT, 'config.example.json'), CONFIG_FILE);
        console.log('config.json dibuat dari config.example.json. Isi bagian "sheets" agar data terkirim ke Google Sheets.');
      } catch (_) { /* tanpa config, jalan dengan bawaan */ }
    } else {
      console.error('config.json tidak bisa dibaca: ' + e.message);
      console.error('Periksa tanda kutip dan koma, lalu jalankan lagi.');
      process.exit(1);
    }
  }
  if (process.env.PORT) cfg.port = Number(process.env.PORT);
  if (process.env.RMCEK_SHEETS_URL) cfg.sheets.webAppUrl = process.env.RMCEK_SHEETS_URL;
  if (process.env.RMCEK_SHEETS_TOKEN) cfg.sheets.token = process.env.RMCEK_SHEETS_TOKEN;
  if (process.env.RMCEK_NO_BROWSER) cfg.openBrowser = false;
  if (process.env.RMCEK_REMOTE_SECRET) cfg.remote.secret = process.env.RMCEK_REMOTE_SECRET.trim();
  if (process.env.RMCEK_REMOTE_DIRECT === '1') cfg.remote.direct = true;
  if (cfg.remote.secret && cfg.remote.secret.length < 16) {
    console.error('"remote.secret" di config.json terlalu pendek (minimal 16 karakter), akses dari luar dinonaktifkan sampai diperbaiki.');
    cfg.remote.secret = '';
  }
  if (Number(process.env.RMCEK_IDLE_MS) >= 500) cfg.idleMs = Math.round(Number(process.env.RMCEK_IDLE_MS));   // khusus pengujian
  if (process.env.RMCEK_AI_KEY) cfg.ai.apiKey = process.env.RMCEK_AI_KEY.trim();
  if (process.env.RMCEK_AI_MODEL) cfg.ai.model = process.env.RMCEK_AI_MODEL.trim();
  if (process.env.RMCEK_AI_URL) cfg.ai.url = process.env.RMCEK_AI_URL.trim();
  if (process.env.RMCEK_AI_BASE) cfg.ai.url = process.env.RMCEK_AI_BASE.trim();
  if (process.env.RMCEK_AI_FORMAT) cfg.ai.format = process.env.RMCEK_AI_FORMAT.trim().toLowerCase();
  aiResolve(cfg.ai);
  if (cfg.ai.apiKey && cfg.ai.problem) console.error('Analisa AI dinonaktifkan: ' + cfg.ai.problem);
  if (!Number.isInteger(cfg.port) || cfg.port < 1 || cfg.port > 65535) {
    console.error('Port di config.json tidak valid.');
    process.exit(1);
  }
  return cfg;
}
const cfg = loadConfig();
function sheetsConfigured() { return !!(cfg.sheets.webAppUrl && cfg.sheets.token); }

/* -------------------------------------------------------------------- data */

let data = { records: [], pendingDeletes: [], deletedLog: [] };

function loadData() {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  if (!fs.existsSync(DATA_FILE)) return;
  try {
    const d = readJsonFile(DATA_FILE);
    data.records = Array.isArray(d.records) ? d.records : [];
    data.pendingDeletes = Array.isArray(d.pendingDeletes) ? d.pendingDeletes : [];
    data.deletedLog = Array.isArray(d.deletedLog) ? d.deletedLog : [];
    data.records.forEach(r => { r.it = (String(r.it || '') + '.'.repeat(N_ITEMS)).slice(0, N_ITEMS); trackInc(r); ensureHist(r); if (r.sb !== undefined && !SUB_RE.test(String(r.sb))) delete r.sb; if (applyRiw(r, '', 0, 0) && (r.riw || r.riwSb) && r.sync === 'ok') r.sync = 'pending'; });   // riwayat awal ikut dikirim ke Google Sheets (kolom BY-CA)
      // berkas lama tanpa incSince: pakai waktu simpan terakhir; berkas lama tanpa riwayat: komponen yang tidak lengkap saat ini menjadi riwayat awal
  } catch (e) {
    const bad = DATA_FILE + '.rusak-' + Date.now();
    fs.copyFileSync(DATA_FILE, bad);
    console.error('data/ceklis.json rusak, salinannya disimpan di ' + bad + '. Mulai dari data kosong; ambil cadangan di data/backup bila perlu.');
  }
  try {   // cadangan harian
    const dir = path.join(DATA_DIR, 'backup');
    fs.mkdirSync(dir, { recursive: true });
    const d = new Date();
    const stamp = d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0');
    const file = path.join(dir, 'ceklis-' + stamp + '.json');
    if (!fs.existsSync(file)) fs.copyFileSync(DATA_FILE, file);
    fs.readdirSync(dir).filter(f => /^ceklis-\d{8}\.json$/.test(f)).sort().slice(0, -30).forEach(f => fs.unlinkSync(path.join(dir, f)));
  } catch (_) { /* cadangan bersifat tambahan */ }
}

function saveData() {
  const tmp = DATA_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(data, null, 1));
  fs.renameSync(tmp, DATA_FILE);
}

/* ------------------------------------------------------------- master data */

const MASTER_FILE = path.join(DATA_DIR, 'master.json');
const PID_FILE = path.join(DATA_DIR, 'server.pid');
let master = { meta: null, visits: [] };      // visits: { id, rm, nama, ruangan, dokter, tgl }
let masterIdx = new Map();                    // kunci RM ternormalisasi -> [kunjungan]
let masterPats = [];                          // v91: satu entri per pasien (kunjungan terbaru + jumlah kunjungan), untuk pencarian No. RM / nama di menu Dokumen

// Kunci pemanggilan: buang tanda baca dan spasi, huruf besar, lalu buang angka nol di depan.
// "000371498", "371498", dan "00-37-14-98" semuanya menjadi "371498". Hanya sama persis yang cocok.
function rmKey(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^0-9A-Z]/g, '').replace(/^0+/, ''); }

function indexMaster() {
  masterIdx = new Map();
  master.visits.forEach(v => {
    const k = rmKey(v.rm);
    if (!k) return;
    if (!masterIdx.has(k)) masterIdx.set(k, []);
    masterIdx.get(k).push(v);
  });
  masterPats = [];
  masterIdx.forEach((list, k) => {
    let last = list[0];
    list.forEach(v => { if ((v.tgl || '') > (last.tgl || '')) last = v; });
    masterPats.push({ key: k, rm: last.rm, nama: last.nama, ruangan: last.ruangan || '', dokter: last.dokter || '', tgl: last.tgl || '', n: list.length, nl: String(last.nama).toLowerCase() });
  });
}
function loadMaster() {
  try {
    if (fs.existsSync(MASTER_FILE)) {
      const d = readJsonFile(MASTER_FILE);
      master = { meta: d.meta || null, visits: Array.isArray(d.visits) ? d.visits : [] };
    }
  } catch (e) {
    console.error('data/master.json tidak bisa dibaca (' + e.message + '). Unggah ulang master data dari menu Master Data.');
  }
  indexMaster();
}
function saveMaster() {
  const tmp = MASTER_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(master));
  fs.renameSync(tmp, MASTER_FILE);
}
// Master Data adalah sumber data bersama: file SIMRS yang diunggah di menu Master Data juga mengisi Sensus Harian dan Pemberkasan.
// Ringkasan ikut memuat keadaan dua penerima itu supaya admin melihat ketiganya sudah sejalan atau belum.
function masterConsumers() {
  const one = (meta, n) => meta ? { rows: n, fileName: meta.fileName || '', uploadedAt: meta.uploadedAt || 0, uploadedBy: meta.uploadedBy || '' } : null;
  return { sensus: one(snMeta, snRows.length), pemberkasan: one(pb.meta, pb.rows.length) };
}
function masterSummary() {
  const consumers = masterConsumers();
  if (!master.visits.length) return { loaded: false, consumers };
  let from = '', to = '';
  master.visits.forEach(v => { if (v.tgl) { if (!from || v.tgl < from) from = v.tgl; if (!to || v.tgl > to) to = v.tgl; } });
  return Object.assign({}, master.meta, { loaded: true, visits: master.visits.length, patients: masterIdx.size, from, to, consumers });
}
function cleanVisit(v) {
  const rm = clip(v && v.rm, 40), key = rmKey(rm);
  if (!key) return null;
  const tgl = /^\d{4}-\d{2}-\d{2}$/.test(String(v.tgl || '')) ? String(v.tgl) : '';
  const nama = clip(v.nama, 150);
  if (!nama) return null;
  return { id: clip(v.id, 80) || key + '|' + tgl, rm, nama, ruangan: clip(v.ruangan, 100), dokter: clip(v.dokter, 150), tgl };
}
// Pencarian pasien dari Master Data: angka (dengan atau tanpa tanda baca / nol di depan) mencocokkan awal atau bagian No. RM; huruf mencocokkan semua kata pada nama.
function searchMaster(q, limit) {
  q = String(q == null ? '' : q).trim().toLowerCase();
  limit = Math.max(1, Math.min(30, Number(limit) || 15));
  if (q.length < 2) return [];
  const digits = rmKey(q), onlyNum = /^[0-9\-.\s/]+$/.test(q);
  const words = q.split(/\s+/).filter(Boolean);
  const hits = [];
  for (const p of masterPats) {
    let score = -1;
    if (onlyNum) {
      if (!digits) continue;
      if (p.key === digits) score = 0; else if (p.key.startsWith(digits)) score = 1; else if (p.key.includes(digits)) score = 2;
    } else if (words.every(w => p.nl.includes(w) || p.key.includes(rmKey(w)) && rmKey(w))) score = p.nl.startsWith(words[0]) ? 1 : 2;
    if (score < 0) continue;
    hits.push([score, p]);
  }
  hits.sort((a, b) => a[0] - b[0] || a[1].nama.localeCompare(b[1].nama, 'id'));
  return hits.slice(0, limit).map(h => { const p = h[1]; return { rm: p.rm, nama: p.nama, ruangan: p.ruangan, dokter: p.dokter, tgl: p.tgl, n: p.n }; });
}
function lookupMaster(rm) {
  const k = rmKey(rm);
  const list = k ? (masterIdx.get(k) || []) : [];
  return list.slice().sort((a, b) => (b.tgl || '').localeCompare(a.tgl || ''));   // kunjungan terbaru dulu
}


/* ---------------------------------------------------- dashboard rawat jalan */
// Data kunjungan rawat jalan untuk dashboard disimpan per kolom dan dikodekan lewat kamus, jadi kecil dan cepat dibaca.
// Yang disimpan hanya yang dibutuhkan untuk statistik: ID kunjungan (kunci gabung), tanggal, jam, poliklinik, dokter, baru/lama,
// jaminan, diagnosa, tindakan, dan wilayah (kecamatan, kota). TIDAK ada nama, No. RM, NIK, tanggal lahir, atau alamat lengkap.
const RJ_FILE = path.join(DATA_DIR, 'rj.json');
const RJ_COLS = ['id', 'd', 't', 'u', 'k', 'b', 'j', 'dg', 'tn', 'a'];                       // id, tanggal (yyyymmdd), menit sejak 00:00, unit, dokter, baru, jaminan, diagnosa, tindakan, area
const RJ_DICT_OF = { u: 'unit', k: 'dokter', j: 'jam', dg: 'diag', tn: 'tind', a: 'area' };    // kolom -> kamus
const RJ_PAIR = { unit: true, area: true };                                                  // unit = [poliklinik, spesialis], area = [kecamatan, kota]
const RJ_MAX_ROWS = 400000, RJ_MAX_DICT = 20000;
function emptyRj() {
  const o = { meta: null, dict: { unit: [], dokter: [], jam: [], diag: [], tind: [], area: [] }, cols: {} };
  RJ_COLS.forEach(c => { o.cols[c] = []; });
  return o;
}
let rj = emptyRj();
let rjCache = null;                                                                           // { etag, json, gz }

function loadRj() {
  try {
    if (!fs.existsSync(RJ_FILE)) return;
    const d = readJsonFile(RJ_FILE), o = emptyRj();
    const n = Array.isArray(d.cols && d.cols.id) ? d.cols.id.length : 0;
    if (!n || !RJ_COLS.every(c => Array.isArray(d.cols[c]) && d.cols[c].length === n)) return;
    RJ_COLS.forEach(c => { o.cols[c] = d.cols[c]; });
    Object.keys(o.dict).forEach(k => { if (Array.isArray(d.dict && d.dict[k])) o.dict[k] = d.dict[k]; });
    o.meta = d.meta || null;
    rj = o;
  } catch (e) {
    console.error('data/rj.json tidak bisa dibaca (' + e.message + '). Unggah ulang dari menu Dashboard RJ.');
  }
  rjCache = null;
}
function saveRj() {
  const tmp = RJ_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(rj));
  fs.renameSync(tmp, RJ_FILE);
  rjCache = null;
}
function rjSummary() {
  const n = rj.cols.id.length;
  if (!n) return { loaded: false };
  let from = 0, to = 0;
  const months = new Set();
  rj.cols.d.forEach(d => { if (!from || d < from) from = d; if (d > to) to = d; months.add(Math.floor(d / 100)); });
  return Object.assign({}, rj.meta, { loaded: true, rows: n, from, to, months: months.size });
}
function rjPayload() {
  if (!rjCache) {
    const json = JSON.stringify({ ok: true, rj: Object.assign(rjSummary(), { dict: rj.dict, cols: rj.cols }) });
    rjCache = { etag: 'W/"rj-' + ((rj.meta && rj.meta.uploadedAt) || 0) + '-' + rj.cols.id.length + '"', json, gz: zlib.gzipSync(json, { level: 6 }) };
  }
  return rjCache;
}

function rjStr(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, 200); }
function rjValidDate(n) {
  if (!Number.isInteger(n) || n < 20000101 || n > 20991231) return false;
  const y = Math.floor(n / 10000), m = Math.floor(n / 100) % 100, d = n % 100, dt = new Date(Date.UTC(y, m - 1, d));
  return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
}
// Membaca kiriman dari browser (kolom + kamus), memeriksa setiap nilai, dan mengubahnya ke baris dengan nilai kamus yang sudah lengkap.
function rjIncoming(body) {
  const cols = body && body.cols, dict = body && body.dict;
  if (!cols || !dict) throw userError('Format data dashboard tidak dikenali.');
  const n = Array.isArray(cols.id) ? cols.id.length : 0;
  if (!n) throw userError('Tidak ada data kunjungan di file yang dikirim.');
  if (n > RJ_MAX_ROWS) throw userError('Terlalu banyak baris (maksimal ' + RJ_MAX_ROWS.toLocaleString('id-ID') + ').');
  RJ_COLS.forEach(c => { if (!Array.isArray(cols[c]) || cols[c].length !== n) throw userError('Kolom "' + c + '" tidak lengkap.'); });
  const dd = {};
  Object.keys(RJ_DICT_OF).forEach(c => {
    const name = RJ_DICT_OF[c], src = dict[name];
    if (!Array.isArray(src) || src.length > RJ_MAX_DICT) throw userError('Kamus "' + name + '" tidak valid.');
    dd[name] = src.map(e => RJ_PAIR[name] ? [rjStr(Array.isArray(e) ? e[0] : ''), rjStr(Array.isArray(e) ? e[1] : '')] : rjStr(e));
  });
  const rows = [];
  let skipped = 0;
  for (let i = 0; i < n; i++) {
    const id = cols.id[i], d = cols.d[i];
    if (!Number.isSafeInteger(id) || id <= 0 || !rjValidDate(d)) { skipped++; continue; }
    const t = cols.t[i], r = { id, d, t: Number.isInteger(t) && t >= 0 && t < 1440 ? t : -1, b: cols.b[i] === 1 ? 1 : 0 };
    Object.keys(RJ_DICT_OF).forEach(c => {
      const ix = cols[c][i], name = RJ_DICT_OF[c];
      r[c] = Number.isInteger(ix) && ix >= 0 && ix < dd[name].length ? dd[name][ix] : null;
    });
    rows.push(r);
  }
  return { rows, skipped };
}
// Menggabungkan baris masuk ke penyimpanan. merge: ID kunjungan yang sama diperbarui, sisanya ditambahkan. replace: mengganti seluruhnya.
function rjApply(rows, mode) {
  const out = emptyRj();
  const maps = {};
  Object.keys(out.dict).forEach(k => { maps[k] = new Map(); });
  const posOf = new Map();
  const idxOf = (name, val) => {
    if (val === null || val === undefined) return -1;
    const key = RJ_PAIR[name] ? val[0] + '\u0001' + val[1] : val;
    if (!RJ_PAIR[name] && val === '') return -1;
    if (RJ_PAIR[name] && !val[0] && !val[1]) return -1;
    let ix = maps[name].get(key);
    if (ix === undefined) { ix = out.dict[name].length; out.dict[name].push(val); maps[name].set(key, ix); }
    return ix;
  };
  const push = r => {
    const rec = { id: r.id, d: r.d, t: r.t, b: r.b };
    Object.keys(RJ_DICT_OF).forEach(c => { rec[c] = idxOf(RJ_DICT_OF[c], r[c]); });
    const at = posOf.get(r.id);
    if (at === undefined) { posOf.set(r.id, out.cols.id.length); RJ_COLS.forEach(c => out.cols[c].push(rec[c])); return true; }
    RJ_COLS.forEach(c => { out.cols[c][at] = rec[c]; });
    return false;
  };
  if (mode !== 'replace') {
    const n = rj.cols.id.length;
    for (let i = 0; i < n; i++) {
      const r = { id: rj.cols.id[i], d: rj.cols.d[i], t: rj.cols.t[i], b: rj.cols.b[i] };
      Object.keys(RJ_DICT_OF).forEach(c => { const ix = rj.cols[c][i]; r[c] = ix >= 0 ? rj.dict[RJ_DICT_OF[c]][ix] : null; });
      push(r);
    }
  }
  let added = 0, updated = 0;
  rows.forEach(r => { if (push(r)) added++; else updated++; });
  // urut menurut tanggal, jam, lalu ID agar penyimpanan rapi dan hasil selalu sama
  const n = out.cols.id.length, order = Array.from({ length: n }, (_, i) => i);
  order.sort((a, b) => out.cols.d[a] - out.cols.d[b] || out.cols.t[a] - out.cols.t[b] || out.cols.id[a] - out.cols.id[b]);
  RJ_COLS.forEach(c => { const src = out.cols[c]; out.cols[c] = order.map(i => src[i]); });
  // buang entri kamus yang tidak terpakai lagi (baris lama yang tertimpa)
  Object.keys(RJ_DICT_OF).forEach(c => {
    const name = RJ_DICT_OF[c], used = new Map(), list = [];
    out.cols[c] = out.cols[c].map(ix => {
      if (ix < 0) return -1;
      if (!used.has(ix)) { used.set(ix, list.length); list.push(out.dict[name][ix]); }
      return used.get(ix);
    });
    out.dict[name] = list;
  });
  return { store: out, added, updated };
}

/* ---------------------------------------------------- sensus harian rawat inap */
// Master data sensus (Excel SIMRS "Data Mentah Sensus") diunggah admin, DIBACA DI BROWSER, lalu dikirim sebagai kolom ringkas.
// Server menghitung sensus harian per ruangan (kolom a-l), cek data, indikator, dan ringkasan sehingga semua akun melihat angka yang sama.
// Yang disimpan hanya yang dibutuhkan untuk statistik: ID kunjungan (kunci gabung), tanggal & jam registrasi/pulang, ruangan, awalan bed,
// tindak lanjut, LOS, jaminan, kelas, spesialis, dokter, diagnosa utama, baru/lama. TIDAK ada nama, No. RM, NIK, tanggal lahir, atau alamat.
const SN_FILE = path.join(DATA_DIR, 'sensus.json');
const SN_CONFIG_FILE = path.join(DATA_DIR, 'sensus-config.json');
const SN_STR = ['u', 'bd', 'tl', 'jm', 'kl', 'sp', 'dr', 'dg'];                                // kolom berkamus (teks)
const SN_NUM = ['id', 'r', 'rt', 'x', 'xt', 'los', 'b'];                                       // kolom angka
const SN_MAX_ROWS = 200000, SN_MAX_DICT = 30000;
const SN_EMPTY_ROOM_TT = [0, 0, 0, 0];
const SN_DEFAULT_CONFIG = {
  rs: 'RS Bhakti Mulia',
  // tt = [Kelas 1, Kelas 2, Kelas 3, Khusus]; inRs = TT ruang ini ikut dihitung dalam TT total RS (172 pada Excel Anda)
  rooms: [
    { n: 'Aster', sp: 'Obstetri-Ginekologi', tt: [2, 0, 20, 0], inRs: true },
    { n: 'Seruni', sp: 'Bayi', tt: [0, 0, 0, 9], inRs: true },
    { n: 'Dahlia', sp: 'Bedah', tt: [4, 8, 18, 0], inRs: true },
    { n: 'Camelia', sp: 'VIP', tt: [24, 0, 0, 0], inRs: true },
    { n: 'ICU Melati', sp: 'Perawatan intensif', tt: [0, 0, 0, 11], inRs: true },
    { n: 'HCU', sp: 'Perawatan intensif transisi', tt: [0, 0, 0, 4], inRs: true },
    { n: 'PICU', sp: 'Bayi sakit', tt: [0, 0, 0, 5], inRs: true },
    { n: 'Melati', sp: 'Penyakit Dalam', tt: [1, 12, 20, 0], inRs: true },
    { n: 'Anggrek', sp: 'Paru / Isolasi', tt: [4, 6, 12, 8], inRs: true },
    { n: 'NICU', sp: 'Perawatan intensif bayi baru lahir', tt: [0, 0, 0, 1], inRs: false },
    { n: 'VIP', sp: 'Rawat inap VIP', tt: [0, 0, 0, 4], inRs: true },
    { n: 'ICU Non Isolasi', sp: 'Perawatan intensif non isolasi', tt: [0, 0, 0, 4], inRs: false },
    { n: 'Ruang Transit', sp: 'Transit / ruang tunggu sebelum masuk bangsal', tt: [0, 0, 0, 13], inRs: false }
  ],
  alias: [{ from: 'LILI', to: 'Seruni' }, { from: 'ICU', to: 'ICU Melati' }, { from: 'TRANSIT', to: 'Ruang Transit' }, { from: 'WL VK', to: 'Ruang Transit' }],
  bedRules: [{ p: 'ICU NON ISO', to: 'ICU Non Isolasi' }, { p: 'NICU', to: 'NICU' }, { p: 'TRANSIT', to: 'Ruang Transit' }, { p: 'WL VK', to: 'Ruang Transit' }],
  seruni: { on: true, from: 'Seruni', to: 'PICU', over: 4 },                                  // pasien Seruni dengan lama rawat > 4 hari dicatat di PICU
  ideal: { bor: [60, 85], avlos: [6, 9], toi: [1, 3], bto: [40, 50], ndr: [0, 25], gdr: [0, 45] },   // Depkes RI 2005
  tl: { hidup: ['diperbolehkan pulang', 'rujuk eksternal', 'pulang paksa', 'faskes lain'], mati: ['meninggal'], pindah: ['lanjut perawatan'], belum: ['belum pulang'] }
};
let snConfig = JSON.parse(JSON.stringify(SN_DEFAULT_CONFIG));
let snRows = [];                                                                               // baris kunjungan (objek bernilai teks, bukan indeks kamus)
let snMeta = null;
let snCache = null;                                                                            // Map: kunci dokter ('' = semua) -> { etag, json, gz, calc }; null = perlu dihitung ulang
const SN_CACHE_MAX = 8;                                                                        // jumlah filter dokter yang disimpan sekaligus (yang lama dibuang)
// nilai yang berarti "belum diisi" tidak dianggap nama dokter (sama dengan dasbor di browser)
const SN_NOREC = /^(?:[-–—.\s]*|tidak\s+(?:ada|tercatat|diketahui|terdiagnosa)|belum\s+(?:ada|terisi|diisi|didiagnosa)|null|none|nan|n\/?a|\(tidak tercatat\))$/i;
let snVer = 0;

function snNorm(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toUpperCase(); }
function snDayNum(n) { return Date.UTC(Math.floor(n / 10000), Math.floor(n / 100) % 100 - 1, n % 100) / 86400000; }   // yyyymmdd -> hari sejak 1970
function snYmd(day) { const d = new Date(day * 86400000); return d.getUTCFullYear() * 10000 + (d.getUTCMonth() + 1) * 100 + d.getUTCDate(); }
function snDaysIn(ym) { return new Date(Date.UTC(Math.floor(ym / 100), ym % 100, 0)).getUTCDate(); }
function snNum(v, lo, hi, dflt) { const n = Number(v); return Number.isFinite(n) && n >= lo && n <= hi ? n : dflt; }

// Memeriksa dan merapikan pengaturan (dari browser atau berkas). Menolak yang tidak masuk akal, tidak pernah menyimpan yang setengah jadi.
function snCleanConfig(b, strict) {
  const bad = m => { if (strict) throw userError(m); };
  if (!b || typeof b !== 'object') { bad('Format pengaturan tidak dikenali.'); return JSON.parse(JSON.stringify(SN_DEFAULT_CONFIG)); }
  const out = { rs: clip(b.rs, 100) || SN_DEFAULT_CONFIG.rs, rooms: [], alias: [], bedRules: [] };
  if (!Array.isArray(b.rooms) || !b.rooms.length) { bad('Daftar ruangan kosong. Minimal ada satu ruangan.'); return JSON.parse(JSON.stringify(SN_DEFAULT_CONFIG)); }
  if (b.rooms.length > 40) bad('Terlalu banyak ruangan (maksimal 40).');
  const seen = new Set();
  b.rooms.slice(0, 40).forEach(r => {
    const n = clip(r && r.n, 40);
    if (!n) { bad('Ada ruangan tanpa nama.'); return; }
    if (seen.has(snNorm(n))) { bad('Nama ruangan "' + n + '" muncul dua kali.'); return; }
    seen.add(snNorm(n));
    const tt = (Array.isArray(r.tt) ? r.tt : SN_EMPTY_ROOM_TT).slice(0, 4).map(v => Math.round(snNum(v, 0, 2000, 0)));
    while (tt.length < 4) tt.push(0);
    out.rooms.push({ n, sp: clip(r.sp, 80), tt, inRs: r.inRs !== false });
  });
  const roomOf = name => out.rooms.find(r => snNorm(r.n) === snNorm(name));
  (Array.isArray(b.alias) ? b.alias : []).slice(0, 300).forEach(e => {
    const k = snNorm(e && e.from), to = clip(e && e.to, 40);
    if (!k) return;
    if (to && !roomOf(to)) { bad('Nama ruangan di data "' + k + '" mengarah ke ruangan "' + to + '" yang tidak ada.'); return; }
    if (!out.alias.some(a => a.from === k)) out.alias.push({ from: k, to: to ? roomOf(to).n : '' });
  });
  (Array.isArray(b.bedRules) ? b.bedRules : []).slice(0, 100).forEach(e => {
    const p = snNorm(e && e.p), to = clip(e && e.to, 40);
    if (!p || !to) return;
    if (!roomOf(to)) { bad('Aturan bed "' + p + '" mengarah ke ruangan "' + to + '" yang tidak ada.'); return; }
    out.bedRules.push({ p, to: roomOf(to).n });
  });
  const s = b.seruni || {};
  const sf = roomOf(s.from), st = roomOf(s.to);
  out.seruni = { on: !!s.on && !!sf && !!st && sf !== st, from: sf ? sf.n : 'Seruni', to: st ? st.n : 'PICU', over: Math.round(snNum(s.over, 0, 365, 4)) };
  if (s.on && (!sf || !st || sf === st)) bad('Aturan pindah ruangan berdasarkan lama rawat harus memakai dua ruangan yang berbeda dan terdaftar.');
  out.ideal = {};
  Object.keys(SN_DEFAULT_CONFIG.ideal).forEach(k => {
    const v = b.ideal && Array.isArray(b.ideal[k]) ? b.ideal[k] : SN_DEFAULT_CONFIG.ideal[k];
    let lo = snNum(v[0], 0, 100000, SN_DEFAULT_CONFIG.ideal[k][0]), hi = snNum(v[1], 0, 100000, SN_DEFAULT_CONFIG.ideal[k][1]);
    if (lo > hi) { bad('Batas ideal ' + k.toUpperCase() + ': nilai minimal tidak boleh lebih besar dari maksimal.'); const t = lo; lo = hi; hi = t; }
    out.ideal[k] = [lo, hi];
  });
  out.tl = {};
  Object.keys(SN_DEFAULT_CONFIG.tl).forEach(k => {
    const v = b.tl && Array.isArray(b.tl[k]) ? b.tl[k] : SN_DEFAULT_CONFIG.tl[k];
    out.tl[k] = Array.from(new Set(v.slice(0, 40).map(x => clip(x, 60).toLowerCase()).filter(Boolean)));
  });
  return out;
}

function loadSensus() {
  snRows = []; snMeta = null; snCache = null;
  try {
    if (fs.existsSync(SN_CONFIG_FILE)) snConfig = snCleanConfig(readJsonFile(SN_CONFIG_FILE), false);
  } catch (e) { console.error('data/sensus-config.json tidak bisa dibaca (' + e.message + '). Memakai pengaturan bawaan.'); snConfig = JSON.parse(JSON.stringify(SN_DEFAULT_CONFIG)); }
  try {
    if (!fs.existsSync(SN_FILE)) return;
    const d = readJsonFile(SN_FILE);
    const n = Array.isArray(d.cols && d.cols.id) ? d.cols.id.length : 0;
    if (!n || !SN_NUM.concat(SN_STR).every(c => Array.isArray(d.cols[c]) && d.cols[c].length === n)) return;
    const dict = d.dict || {};
    const rows = new Array(n);
    for (let i = 0; i < n; i++) {
      const r = {};
      SN_NUM.forEach(c => { r[c] = d.cols[c][i]; });
      SN_STR.forEach(c => { const ix = d.cols[c][i], list = dict[c]; r[c] = Array.isArray(list) && ix >= 0 && ix < list.length ? String(list[ix]) : ''; });
      rows[i] = r;
    }
    snRows = rows; snMeta = d.meta || null;
  } catch (e) {
    console.error('data/sensus.json tidak bisa dibaca (' + e.message + '). Unggah ulang dari menu Sensus Harian.');
  }
}
function snAtomic(file, text) { const tmp = file + '.tmp'; fs.writeFileSync(tmp, text); fs.renameSync(tmp, file); }
function saveSensus() {
  backupDaily(SN_FILE, 'sensus');                                                               // keadaan sebelum perubahan pertama hari itu
  const dict = {}, maps = {}, cols = {};
  SN_STR.forEach(c => { dict[c] = []; maps[c] = new Map(); cols[c] = []; });
  SN_NUM.forEach(c => { cols[c] = []; });
  snRows.forEach(r => {
    SN_NUM.forEach(c => cols[c].push(r[c]));
    SN_STR.forEach(c => {
      const v = r[c];
      if (!v) { cols[c].push(-1); return; }
      let ix = maps[c].get(v);
      if (ix === undefined) { ix = dict[c].length; dict[c].push(v); maps[c].set(v, ix); }
      cols[c].push(ix);
    });
  });
  snAtomic(SN_FILE, JSON.stringify({ meta: snMeta, dict, cols }));
  snCache = null;
}
function saveSnConfig() { backupDaily(SN_CONFIG_FILE, 'sensus-config'); snAtomic(SN_CONFIG_FILE, JSON.stringify(snConfig)); snCache = null; }

// Membaca kiriman browser (kolom + kamus), memeriksa setiap nilai, dan mengubahnya ke baris bernilai teks.
function snIncoming(body) {
  const cols = body && body.cols, dict = body && body.dict;
  if (!cols || !dict) throw userError('Format data sensus tidak dikenali.');
  const n = Array.isArray(cols.id) ? cols.id.length : 0;
  if (!n) throw userError('Tidak ada data kunjungan di file yang dikirim.');
  if (n > SN_MAX_ROWS) throw userError('Terlalu banyak baris (maksimal ' + SN_MAX_ROWS.toLocaleString('id-ID') + ').');
  SN_NUM.concat(SN_STR).forEach(c => { if (!Array.isArray(cols[c]) || cols[c].length !== n) throw userError('Kolom "' + c + '" tidak lengkap.'); });
  const dd = {};
  SN_STR.forEach(c => {
    const src = dict[c];
    if (!Array.isArray(src) || src.length > SN_MAX_DICT) throw userError('Kamus "' + c + '" tidak valid.');
    dd[c] = src.map(e => rjStr(e));
  });
  const rows = [];
  let skipped = 0;
  for (let i = 0; i < n; i++) {
    const id = cols.id[i], r = cols.r[i], x = cols.x[i];
    if (!Number.isSafeInteger(id) || id <= 0 || !rjValidDate(r) || (x !== 0 && !rjValidDate(x))) { skipped++; continue; }
    const t = (v, hi) => Number.isInteger(v) && v >= 0 && v < hi ? v : -1;
    const row = { id, r, rt: t(cols.rt[i], 1440), x, xt: x ? t(cols.xt[i], 1440) : -1, los: t(cols.los[i], 3651), b: cols.b[i] === 1 ? 1 : 0 };
    SN_STR.forEach(c => { const ix = cols[c][i]; row[c] = Number.isInteger(ix) && ix >= 0 && ix < dd[c].length ? dd[c][ix] : ''; });
    rows.push(row);
  }
  return { rows, skipped };
}
// mode: merge (ID sama diperbarui), month (ganti semua kunjungan yang registrasinya jatuh di bulan-bulan yang ada di file), replace (ganti seluruhnya)
function snApply(rows, mode) {
  let base = mode === 'replace' ? [] : snRows;
  if (mode === 'month') {
    const months = new Set(rows.map(r => Math.floor(r.r / 100)));
    base = snRows.filter(r => !months.has(Math.floor(r.r / 100)));
  }
  const pos = new Map();
  const out = [];
  base.forEach(r => { pos.set(r.id, out.length); out.push(r); });
  let added = 0, updated = 0;
  rows.forEach(r => {
    const at = pos.get(r.id);
    if (at === undefined) { pos.set(r.id, out.length); out.push(r); added++; } else { out[at] = r; updated++; }
  });
  out.sort((a, b) => a.r - b.r || a.rt - b.rt || a.id - b.id);
  return { rows: out, added, updated, removed: mode === 'month' ? snRows.length - base.length : 0 };
}

/* -- mesin hitung: kunjungan -> sensus harian per ruangan (a-l), cek data, indikator -- */
// Satu pasien = satu interval [hari registrasi, hari pulang). Pasien akhir hari t = pasien yang registrasinya <= t dan belum pulang (pulang > t atau belum ada
// tanggal pulang). Pasien awal hari t = pasien akhir hari t-1. Dengan begitu a + b + c - d - e - f - g = h SELALU berlaku, tanpa selisih pembulatan.
function snInd(t, tt, days, yd, ideal) {
  const hp = t[9], ld = t[10], out = t[11], f = t[5], g = t[6], avail = tt * days;
  const r6 = v => v == null ? null : Math.round(v * 1e6) / 1e6;
  const o = {
    days, tt, hp, out, ld, avail,
    bor: avail > 0 ? r6(hp / avail) : null,
    avlos: out > 0 ? r6(ld / out) : null,
    toi: out > 0 && avail > 0 ? r6((avail - hp) / out) : null,
    bto: out > 0 && tt > 0 ? r6(out / tt) : null,
    ndr: out > 0 ? r6(g / out * 1000) : null,
    gdr: out > 0 ? r6((f + g) / out * 1000) : null
  };
  o.btoYr = o.bto == null ? null : r6(o.bto * yd / days);
  const rng = (v, lim) => v == null ? null : v < lim[0] ? 'bawah' : v > lim[1] ? 'atas' : 'ideal';
  const cap = (v, lim) => v == null ? null : v < lim[1] ? 'sesuai' : 'lebih';
  o.st = { bor: rng(o.bor == null ? null : o.bor * 100, ideal.bor), avlos: rng(o.avlos, ideal.avlos), toi: rng(o.toi, ideal.toi), bto: rng(o.btoYr, ideal.bto), ndr: cap(o.ndr, ideal.ndr), gdr: cap(o.gdr, ideal.gdr) };
  return o;
}
function snYmOf(ymd) { return Math.floor(ymd / 100); }
function snAsOfJakarta(ts) { const d = new Date(ts + 7 * 3600e3); return d.getUTCFullYear() * 10000 + (d.getUTCMonth() + 1) * 100 + d.getUTCDate(); }

// dok: nama dokter persis seperti di data; kosong = semua dokter. Daftar bulan, bulan berjalan, dan peringatan "bulan sebelumnya belum diunggah"
// selalu dari seluruh data, supaya struktur bulan sama untuk setiap dokter; yang disaring hanya pasien yang ikut dihitung.
function snCompute(dok) {
  const cfg = snConfig, rooms = cfg.rooms, ideal = cfg.ideal;
  const issues = { unmapped: {}, ignored: 0, outBeforeReg: 0, derivedOut: 0, tlUnknown: {}, noOut: 0 };
  const roomIdx = new Map(rooms.map((r, i) => [snNorm(r.n), i]));
  const alias = new Map(cfg.alias.map(a => [a.from, a.to ? snNorm(a.to) : '']));
  const tlSet = {};
  Object.keys(cfg.tl).forEach(k => { tlSet[k] = new Set(cfg.tl[k]); });
  const S = cfg.seruni, sFrom = S.on ? roomIdx.get(snNorm(S.from)) : -1, sTo = S.on ? roomIdx.get(snNorm(S.to)) : -1;

  // 1) kunjungan -> ruangan, tanggal pulang, jenis keluar, lama dirawat
  const V = [];
  snRows.forEach(v => {
    const rDay = snDayNum(v.r);
    const tl = String(v.tl || '').trim().toLowerCase();
    const isBelum = tlSet.belum.has(tl), isMati = tlSet.mati.has(tl), isPindah = tlSet.pindah.has(tl), isHidup = tlSet.hidup.has(tl);
    let x = v.x, derived = false;
    const fl = {};
    if (x && snDayNum(x) < rDay) { fl.obr = true; x = 0; }
    if (isBelum) x = 0;
    if (!x && !isBelum && (isMati || isPindah || isHidup) && v.los >= 0) { x = snYmd(rDay + Math.max(1, v.los)); derived = true; fl.der = true; }
    const xDay = x ? snDayNum(x) : 0;
    const los = x ? Math.max(1, xDay - rDay) : v.los;
    let kind = 0;
    if (x) {
      if (isMati) {
        const hours = v.rt >= 0 && v.xt >= 0 ? ((xDay - rDay) * 1440 + v.xt - v.rt) / 60 : (xDay - rDay) * 24;
        kind = hours < 48 ? 2 : 3;
      } else if (isPindah) kind = 4;
      else {
        kind = 1;
        if (!isHidup) fl.tlu = tl || '(kosong)';
      }
    } else fl.noOut = true;
    // ruangan: aturan bed lebih dulu, lalu nama ruangan (atau padanannya), lalu aturan lama rawat
    const u = snNorm(v.u), bd = snNorm(v.bd);
    let room = -1, ignored = false;
    const br = cfg.bedRules.find(b => bd && bd.startsWith(b.p));
    if (br) room = roomIdx.has(snNorm(br.to)) ? roomIdx.get(snNorm(br.to)) : -1;
    if (room < 0) {
      if (alias.has(u)) { const t = alias.get(u); if (t === '') ignored = true; else if (roomIdx.has(t)) room = roomIdx.get(t); }
      else if (roomIdx.has(u)) room = roomIdx.get(u);
    }
    if (room >= 0 && room === sFrom && sTo >= 0 && los > S.over) room = sTo;
    if (ignored) fl.ign = true;
    else if (room < 0) fl.unm = v.u || '(kosong)';
    V.push({ v, room, ignored, rDay, xDay, x, kind, los, derived, fl });
  });

  // pasien yang ikut dihitung: semua, atau hanya pasien satu dokter
  const F = dok ? V.filter(e => e.v.dr === dok) : V;
  F.forEach(e => {
    const f = e.fl;
    if (f.obr) issues.outBeforeReg++;
    if (f.der) issues.derivedOut++;
    if (f.tlu) issues.tlUnknown[f.tlu] = (issues.tlUnknown[f.tlu] || 0) + 1;
    if (f.noOut) issues.noOut++;
    if (f.ign) issues.ignored++;
    if (f.unm) issues.unmapped[f.unm] = (issues.unmapped[f.unm] || 0) + 1;
  });

  // 2) bulan yang tampil = bulan yang punya registrasi; rentang hitung = dari bulan pertama sampai bulan terakhir
  const regCount = new Map(), fReg = new Map();
  V.forEach(e => { const ym = snYmOf(e.v.r); regCount.set(ym, (regCount.get(ym) || 0) + 1); });
  F.forEach(e => { const ym = snYmOf(e.v.r); fReg.set(ym, (fReg.get(ym) || 0) + 1); });
  const listed = Array.from(regCount.keys()).sort((a, b) => a - b);
  const out = { months: [], vis: null, issues };
  if (!listed.length) return out;
  const first = listed[0], last = listed[listed.length - 1];
  const ym01 = ym => Date.UTC(Math.floor(ym / 100), ym % 100 - 1, 1) / 86400000;
  const G0 = ym01(first);
  // bulan terakhir yang masih berjalan saat diunggah dihitung sampai tanggal registrasi terakhirnya saja (hari setelahnya belum ada datanya)
  let lastThrough = snDaysIn(last);
  if (snMeta && snMeta.asOf && snYmOf(snMeta.asOf) === last) {
    let mx = 0;
    V.forEach(e => { if (snYmOf(e.v.r) === last && e.v.r % 100 > mx) mx = e.v.r % 100; if (e.x && snYmOf(e.x) === last && e.x % 100 > mx) mx = e.x % 100; });
    if (mx && mx < lastThrough) lastThrough = mx;
  }
  const gEnd = ym01(last) + lastThrough - 1, N = gEnd - G0 + 1;
  const A = rooms.map(() => ({ b: new Int32Array(N), d: new Int32Array(N), e: new Int32Array(N), f: new Int32Array(N), g: new Int32Array(N), i: new Int32Array(N), k: new Int32Array(N), dh: new Int32Array(N + 1) }));
  F.forEach(e => {
    if (e.room < 0) return;
    const R = A[e.room], ri = e.rDay - G0;
    if (ri < 0 || ri >= N) return;
    R.b[ri]++; R.dh[ri]++;
    if (!e.x) return;
    const xi = e.xDay - G0;
    if (xi >= N) return;
    R[['', 'e', 'f', 'g', 'd'][e.kind]][xi]++;
    if (e.kind !== 4) R.k[xi] += e.los;
    R.dh[xi]--;
    if (xi === ri) R.i[ri]++;
  });
  const H = A.map(R => { const h = new Int32Array(N); let s = 0; for (let t = 0; t < N; t++) { s += R.dh[t]; h[t] = s; } return h; });

  // 3) potong per bulan
  listed.forEach(ym => {
    const days = snDaysIn(ym), through = ym === last ? lastThrough : days, off = ym01(ym) - G0;
    const yd = Math.floor(ym / 100) % 4 === 0 && (Math.floor(ym / 100) % 100 !== 0 || Math.floor(ym / 100) % 400 === 0) ? 366 : 365;
    const m = { ym, days, through, partial: through < days, carryMissing: !regCount.has(ym % 100 === 1 ? ym - 89 : ym - 1), regs: fReg.get(ym) || 0, rooms: [], rs: null, issues: { later: 0, over: 0, tt0: [], bor100: [] } };
    const rsRows = new Array(through * 12).fill(0);
    const rsTot = new Array(12).fill(0);
    let ttRs = 0;
    rooms.forEach((rm, ri) => {
      const R = A[ri], tt = rm.tt.reduce((s, v) => s + v, 0);
      const rows = [], chk = [], tot = new Array(12).fill(0);
      let act = 0;
      for (let t = 0; t < through; t++) {
        const gi = off + t, a = gi > 0 ? H[ri][gi - 1] : 0, h = H[ri][gi];
        const b = R.b[gi], d = R.d[gi], e = R.e[gi], f = R.f[gi], g = R.g[gi], i = R.i[gi], k = R.k[gi];
        const row = [a, b, 0, d, e, f, g, h, i, h + i, k, e + f + g];
        for (let c = 0; c < 12; c++) { rows.push(row[c]); rsRows[t * 12 + c] += row[c]; }
        chk.push(h < 0 ? 1 : (tt > 0 && h > tt) ? 2 : i > b ? 3 : 0);
        if (a + b + h + d + e + f + g > 0) act++;
        for (let c = 0; c < 12; c++) if (c !== 0 && c !== 7) tot[c] += row[c];
        if (t === 0) tot[0] = a;
        if (t === through - 1) tot[7] = h;
      }
      const flagged = chk.filter(c => c).length;
      m.issues.over += flagged;
      if (tt === 0 && act) m.issues.tt0.push(rm.n);
      const ind = snInd(tot, tt, through, yd, ideal);
      if (ind.bor != null && ind.bor > 1) m.issues.bor100.push(rm.n);
      m.rooms.push({ n: rm.n, tt, rows, chk, tot, ind });
      for (let c = 0; c < 12; c++) rsTot[c] += tot[c];
      if (rm.inRs) ttRs += tt;
    });
    // pasien yang registrasinya bulan ini tetapi pulang sesudah akhir bulan (atau belum pulang)
    F.forEach(e => { if (snYmOf(e.v.r) === ym && e.room >= 0 && (!e.x || e.xDay - G0 > off + through - 1)) m.issues.later++; });
    m.rs = { tt: ttRs, rows: rsRows, tot: rsTot, ind: snInd(rsTot, ttRs, through, yd, ideal) };
    if (m.rs.ind.bor != null && m.rs.ind.bor > 1) m.issues.bor100.push('Total RS');
    out.months.push(m);
  });

  // 4) kolom kunjungan untuk dasbor (tanpa identitas)
  const dict = { tl: [], jm: [], kl: [], sp: [], dr: [], dg: [] }, maps = {};
  Object.keys(dict).forEach(k => { maps[k] = new Map(); });
  const ix = (k, val) => {
    if (!val) return -1;
    let n = maps[k].get(val);
    if (n === undefined) { n = dict[k].length; dict[k].push(val); maps[k].set(val, n); }
    return n;
  };
  const cols = { rm: [], r: [], x: [], k: [], los: [], b: [], tl: [], jm: [], kl: [], sp: [], dr: [], dg: [] };
  F.forEach(e => {
    if (e.ignored) return;
    cols.rm.push(e.room); cols.r.push(e.v.r); cols.x.push(e.x); cols.k.push(e.kind); cols.los.push(e.los); cols.b.push(e.v.b);
    ['tl', 'jm', 'kl', 'sp', 'dr', 'dg'].forEach(k => cols[k].push(ix(k, e.v[k])));
  });
  out.vis = { dict, cols };
  return out;
}

function snSummary() {
  if (!snRows.length) return { loaded: false };
  let from = 0, to = 0;
  const months = new Set();
  snRows.forEach(r => { if (!from || r.r < from) from = r.r; if (r.r > to) to = r.r; months.add(snYmOf(r.r)); });
  return Object.assign({}, snMeta, { loaded: true, rows: snRows.length, from, to, months: months.size });
}
// daftar dokter pada data (tanpa nilai "belum diisi"), urut abjad; selalu dari seluruh data, bukan dari hasil saringan
function snDoctors() {
  const m = new Map();
  snRows.forEach(r => { const d = r.dr; if (d && !SN_NOREC.test(d)) m.set(d, (m.get(d) || 0) + 1); });
  return Array.from(m, e => ({ n: e[0], c: e[1] })).sort((a, b) => a.n.localeCompare(b.n, 'id', { sensitivity: 'base' }) || (a.n < b.n ? -1 : 1));
}
function snPayload(dok) {
  dok = String(dok || '').slice(0, 200);
  if (!snCache) snCache = new Map();
  let hit = snCache.get(dok);
  if (!hit) {
    const calc = snCompute(dok);
    const json = JSON.stringify({ ok: true, sensus: Object.assign(snSummary(), { config: snConfig, months: calc.months, vis: calc.vis, issues: calc.issues, dokter: dok, dokterList: snDoctors() }) });
    hit = { etag: 'W/"sn-' + crypto.createHash('sha1').update(json).digest('base64').replace(/[^A-Za-z0-9]/g, '').slice(0, 20) + '"', json, gz: zlib.gzipSync(json, { level: 6 }), calc };
    if (snCache.size >= SN_CACHE_MAX) snCache.delete(snCache.keys().next().value);       // buang yang paling lama dibuat
    snCache.set(dok, hit);
  }
  return hit;
}

/* ---------- Home: data Barber-Johnson dari Sensus + analisa AI (opsional) ---------- */
// Titik Barber-Johnson = (AVLOS, TOI) per ruangan. Server hanya meringkas hasil mesin Sensus (hari perawatan, lama dirawat, pasien keluar, hari TT tersedia)
// per bulan dan per ruangan; angka indikator dihitung di sini dengan rumus yang sama seperti snInd, jadi selalu sama dengan menu Sensus Harian.
// Tidak ada data pasien (nama, No. RM, dokter, diagnosa): hanya angka agregat per ruangan.
const BJ_CRIT = { bor: [75, 85], los: [3, 12], toi: [1, 3], btoMin: 30 };   // daerah efisien Barber-Johnson
function bjCell(tt, tot) { return { tt, hp: tot[9], ld: tot[10], out: tot[11] }; }
function bjData() {
  if (!snRows.length) return { loaded: false };
  const calc = snPayload('').calc;
  const months = calc.months.map(m => ({
    ym: m.ym, days: m.days, through: m.through, partial: !!m.partial, carryMissing: !!m.carryMissing,
    rs: bjCell(m.rs.tt, m.rs.tot), rooms: m.rooms.map(r => Object.assign({ n: r.n }, bjCell(r.tt, r.tot)))
  }));
  return {
    loaded: true, asOf: (snMeta && snMeta.asOf) || 0, uploadedAt: (snMeta && snMeta.uploadedAt) || 0, ideal: snConfig.ideal,
    rooms: snConfig.rooms.map(r => ({ n: r.n, inRs: !!r.inRs })), months, crit: BJ_CRIT
  };
}
function bjYd(y) { return (y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0)) ? 366 : 365; }
// menjumlahkan beberapa bulan untuk satu ruangan ('RS' = total RS), lalu hitung indikatornya
function bjMetrics(ms, key, y) {
  let hp = 0, ld = 0, out = 0, avail = 0, days = 0;
  ms.forEach(m => {
    const r = key === 'RS' ? m.rs : m.rooms.find(x => x.n === key);
    if (!r) return;
    hp += r.hp; ld += r.ld; out += r.out; avail += r.tt * m.through; days += m.through;
  });
  const tt = days ? avail / days : 0, r2 = v => v == null ? null : Math.round(v * 100) / 100;
  return {
    tt: Math.round(tt * 10) / 10, hp, out, avail,
    bor: avail > 0 ? r2(hp / avail * 100) : null,
    avlos: out > 0 ? r2(ld / out) : null,
    toi: out > 0 && avail > 0 ? r2((avail - hp) / out) : null,
    btoYr: out > 0 && tt > 0 && days > 0 ? r2(out / tt * bjYd(y) / days) : null
  };
}
function bjAiInput(y, mo, key) {
  const d = bjData();
  if (!d.loaded) throw userError('Belum ada data Sensus. Unggah Master Data di menu Sensus Harian terlebih dahulu.');
  const ms = d.months.filter(m => Math.floor(m.ym / 100) === y && (!mo || m.ym % 100 === mo));
  if (!ms.length) throw userError('Tidak ada data Sensus pada periode itu.');
  const MON = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const names = d.rooms.map(r => r.n);
  if (key && key !== 'RS' && !names.includes(key)) throw userError('Ruangan tidak dikenal.');
  const periode = mo ? MON[mo - 1] + ' ' + y : 'Tahun ' + y + (ms.length < 12 ? ' (' + ms.length + ' bulan terisi)' : '');
  const ruangan = names.map(n => Object.assign({ ruangan: n }, bjMetrics(ms, n, y))).filter(r => r.out > 0 && r.avlos != null);
  const trenBulan = d.months.filter(m => Math.floor(m.ym / 100) === y && (!mo || m.ym % 100 <= mo)).slice(-6);
  const tren = trenBulan.map(m => Object.assign({ bulan: MON[m.ym % 100 - 1] + ' ' + y }, (({ bor, avlos, toi, btoYr, out }) => ({ bor, avlos, toi, btoTahunan: btoYr, pasienKeluar: out }))(bjMetrics([m], key && key !== 'RS' ? key : 'RS', y))));
  const catatan = [];
  if (ms.some(m => m.partial)) catatan.push('Bulan terakhir belum penuh (data sampai tanggal terakhir yang diunggah).');
  if (ms.some(m => m.carryMissing)) catatan.push('Ada bulan yang bulan sebelumnya belum diunggah, sehingga pasien awal bulan bisa terlalu rendah.');
  const over = ruangan.filter(r => r.bor != null && r.bor > 100).map(r => r.ruangan);
  if (over.length) catatan.push('BOR di atas 100% pada: ' + over.join(', ') + ' (periksa jumlah TT atau data).');
  const few = ruangan.filter(r => r.out < 10).map(r => r.ruangan);
  if (few.length) catatan.push('Pasien keluar kurang dari 10 pada: ' + few.join(', ') + ' (nilai kurang stabil).');
  return {
    periode, fokus: key && key !== 'RS' ? key : 'Total RS',
    kriteriaDaerahEfisien: 'BOR 75-85%, AVLOS 3-12 hari, TOI 1-3 hari, BTO minimal 30 kali per tahun',
    totalRS: Object.assign({ ruangan: 'Total RS' }, bjMetrics(ms, 'RS', y)),
    ruangan, tren, catatanData: catatan
  };
}
const AI_SYSTEM = 'Anda analis mutu dan manajemen informasi kesehatan rumah sakit di Indonesia. Tugas Anda: membuat analisa kualitatif Grafik Barber-Johnson dari data agregat indikator rawat inap yang diberikan pengguna. ' +
  'Gunakan HANYA angka yang diberikan; jangan mengarang angka, nama, atau fakta lain. Jangan memberi diagnosis atau saran klinis untuk pasien. Penyebab yang Anda sebut adalah DUGAAN yang perlu diverifikasi oleh unit terkait. ' +
  'Susunan jawaban: (1) Ringkasan 2-3 kalimat; (2) Posisi ruangan terhadap daerah efisien (kelompokkan ruangan yang mirip); (3) Tren bila ada; (4) Kemungkinan penyebab (dugaan); (5) Rekomendasi tindak lanjut yang praktis (3-5 butir); (6) Keterbatasan data. ' +
  'Bahasa Indonesia yang ringkas dan formal, maksimal 350 kata, tanpa tabel. Gunakan judul bagian dalam huruf tebal (**...**) dan butir yang diawali tanda minus.';
const aiCache = new Map();          // sidik jari data -> { text, at }; dipakai ulang agar tidak memanggil layanan AI untuk data yang sama
const aiLast = new Map();           // akun -> waktu permintaan terakhir (jeda antar permintaan)
let aiDay = { day: '', n: 0 };
const AI_COOLDOWN_MS = 15000, AI_CACHE_TTL = 6 * 3600e3, AI_CACHE_MAX = 60;
function aiStatus() { const on = !!cfg.ai.apiKey && !cfg.ai.problem; return { enabled: on, model: on ? cfg.ai.model : '' }; }
// teks jawaban dari dua format (anthropic: content[]; openai: choices[0].message.content)
function aiText(j) {
  if (!j || typeof j !== 'object') return '';
  const part = b => typeof b === 'string' ? b : (b && typeof b.text === 'string' && (!b.type || b.type === 'text') ? b.text : '');
  if (Array.isArray(j.content)) return j.content.map(part).filter(Boolean).join('\n').trim();
  const m = Array.isArray(j.choices) && j.choices[0] && j.choices[0].message;
  if (m) { if (typeof m.content === 'string') return m.content.trim(); if (Array.isArray(m.content)) return m.content.map(part).filter(Boolean).join('\n').trim(); }
  return '';
}
// pesan galat dari penyedia (dipotong, dan kunci API disamarkan bila ikut tertulis)
function aiErrMsg(j) {
  let m = j && typeof j === 'object' ? ((j.error && (j.error.message || j.error)) || j.message || j.detail || '') : '';
  if (typeof m !== 'string') { try { m = JSON.stringify(m); } catch (_) { m = ''; } }
  m = m.replace(/\s+/g, ' ').trim();
  if (cfg.ai.apiKey) m = m.split(cfg.ai.apiKey).join('***');
  return m.slice(0, 160);
}
async function aiAnalyze(user, y, mo, key) {
  if (!cfg.ai.apiKey) throw userError('Analisa AI belum diaktifkan. Isi "ai" > "apiKey" di config.json (lihat PANDUAN), lalu jalankan ulang aplikasi. Analisa otomatis lokal tetap tersedia.', 400);
  if (cfg.ai.problem) throw userError('Analisa AI belum bisa dipakai: ' + cfg.ai.problem, 400);
  const input = bjAiInput(y, mo, key);
  const body = JSON.stringify(input);
  const fp = crypto.createHash('sha1').update(cfg.ai.endpoint + '|' + cfg.ai.model + '|' + body).digest('hex');
  const hit = aiCache.get(fp);
  if (hit && Date.now() - hit.at < AI_CACHE_TTL) return { text: hit.text, cached: true, at: hit.at, model: cfg.ai.model };
  const now = Date.now(), last = aiLast.get(user.u) || 0;
  if (now - last < AI_COOLDOWN_MS) throw userError('Tunggu ' + Math.ceil((AI_COOLDOWN_MS - (now - last)) / 1000) + ' detik sebelum meminta analisa AI lagi.', 429);
  const today = snAsOfJakarta(now);
  if (aiDay.day !== today) aiDay = { day: today, n: 0 };
  if (aiDay.n >= cfg.ai.maxPerDay) throw userError('Batas analisa AI hari ini (' + cfg.ai.maxPerDay + ' permintaan) sudah tercapai. Coba lagi besok atau naikkan "maxPerDay" di config.json.', 429);
  aiLast.set(user.u, now); aiDay.n++;
  const ctl = new AbortController(), timer = setTimeout(() => ctl.abort(), 45000);
  let res;
  try {
    const ask = 'Data agregat indikator rawat inap (JSON). Buat analisa kualitatif Grafik Barber-Johnson dari data ini.\n' + body;
    const oa = cfg.ai.fmt === 'openai';
    res = await fetch(cfg.ai.endpoint, {
      method: 'POST', signal: ctl.signal,
      headers: oa ? { 'content-type': 'application/json', authorization: 'Bearer ' + cfg.ai.apiKey } : { 'content-type': 'application/json', 'x-api-key': cfg.ai.apiKey, 'anthropic-version': '2023-06-01' },
      body: JSON.stringify(oa ? { model: cfg.ai.model, max_tokens: 1400, messages: [{ role: 'system', content: AI_SYSTEM }, { role: 'user', content: ask }] }
        : { model: cfg.ai.model, max_tokens: 1400, system: AI_SYSTEM, messages: [{ role: 'user', content: ask }] })
    });
  } catch (e) {
    aiDay.n = Math.max(0, aiDay.n - 1);
    throw userError(e && e.name === 'AbortError' ? 'Layanan AI terlalu lama menjawab. Coba lagi sebentar lagi.' : 'Tidak dapat terhubung ke layanan AI. Periksa koneksi internet komputer server. Analisa otomatis lokal tetap tersedia.', 502);
  } finally { clearTimeout(timer); }
  let j = null;
  try { j = await res.json(); } catch (_) { /* bukan JSON */ }
  if (!res.ok) {
    const em = aiErrMsg(j), more = em ? ' (' + em + ')' : '';
    if (res.status === 401 || res.status === 403) throw userError('Kunci API AI ditolak. Periksa "apiKey" (atau "api_key") di config.json.', 502);
    if (res.status === 402) throw userError('Layanan AI menolak karena saldo atau kuota habis (402). Periksa akun layanan AI Anda.', 502);
    if (res.status === 404) throw userError('Alamat atau model AI tidak ditemukan (404)' + more + '. Periksa "api_base" dan "model" di config.json.', 502);
    if (res.status === 400 || res.status === 422) throw userError('Layanan AI menolak permintaan (' + res.status + ')' + more + '. Periksa "model" di config.json.', 502);
    if (res.status === 429) throw userError('Layanan AI sedang membatasi permintaan. Coba lagi beberapa menit lagi.', 502);
    throw userError('Layanan AI menjawab dengan galat (' + res.status + '). Coba lagi nanti.', 502);
  }
  const text = aiText(j);
  if (!text) { const em = aiErrMsg(j); throw userError('Layanan AI tidak mengembalikan teks' + (em ? ' (' + em + ')' : '') + '. Coba lagi.', 502); }
  const clipped = text.slice(0, 6000);
  if (aiCache.size >= AI_CACHE_MAX) aiCache.delete(aiCache.keys().next().value);
  aiCache.set(fp, { text: clipped, at: Date.now() });
  return { text: clipped, cached: false, at: Date.now(), model: cfg.ai.model };
}

function userError(message, status) {
  const e = new Error(message);
  e.user = true;
  e.status = status || 400;
  return e;
}

/* ---------- Pemberkasan: kunjungan rawat inap dari file EMR + status pengerjaan berkas oleh petugas ---------- */
// Kunci baris = ID Kunjungan dari SIMRS/EMR. Mengunggah ulang file memperbarui nama, tanggal, dan ruangan, tetapi TIDAK menyentuh Status, petugas, dan
// tanggal dikerjakan. Petugas dan tanggal dikerjakan diisi SERVER dari akun yang login saat Status dipilih (halaman tidak bisa memalsukannya).
const PB_FILE = path.join(DATA_DIR, 'pemberkasan.json');
const PB_STATUS = ['Selesai', 'Diruang Keperawatan', 'N/A'];
const PB_MAX_ROWS = 30000;
const PB_HIST_MAX = 30;
let pb = { rows: [], meta: null };
let pbIndex = new Map();
function pbReindex() { pbIndex = new Map(pb.rows.map(r => [r.id, r])); }
function pbDt(s) {                                  // 'YYYY-MM-DD' atau 'YYYY-MM-DD HH:MM' yang benar-benar ada di kalender; selain itu ''
  const m = /^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2}))?$/.exec(String(s == null ? '' : s).trim());
  if (!m) return '';
  const y = +m[1], mo = +m[2], d = +m[3];
  if (y < 2000 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  if (m[4] !== undefined && (+m[4] > 23 || +m[5] > 59)) return '';
  if (new Date(Date.UTC(y, mo - 1, d)).getUTCMonth() !== mo - 1) return '';
  return m[0];
}
function pbSortRows() {                             // otomatis urut dari tanggal 1 sampai akhir bulan (tanggal dan jam registrasi), lalu ID kunjungan
  pb.rows.sort((a, b) => a.reg < b.reg ? -1 : a.reg > b.reg ? 1 : (a.id.length - b.id.length) || (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
}
function pbCleanHist(h) {
  return (Array.isArray(h) ? h : []).slice(-PB_HIST_MAX).map(e => ({
    at: Number.isFinite(Number(e && e.at)) ? Number(e.at) : 0, by: clip(e && e.by, 150),
    from: PB_STATUS.indexOf(e && e.from) > -1 ? e.from : '', to: PB_STATUS.indexOf(e && e.to) > -1 ? e.to : ''
  }));
}
function loadPb() {
  pb = { rows: [], meta: null };
  try {
    if (fs.existsSync(PB_FILE)) {
      const d = readJsonFile(PB_FILE);
      (Array.isArray(d.rows) ? d.rows : []).forEach(e => {
        const id = String(e && e.id != null ? e.id : ''), reg = pbDt(e && e.reg);
        if (!/^\d{1,18}$/.test(id) || !reg) return;
        const st = PB_STATUS.indexOf(e.st) > -1 ? e.st : '';
        pb.rows.push({ id, rm: clip(e.rm, 30), nama: clip(e.nama, 120), reg, out: e.out ? pbDt(e.out) : '', ruang: clip(e.ruang, 60).toUpperCase(),
          st, by: st ? clip(e.by, 150) : '', at: st && Number.isFinite(Number(e.at)) ? Number(e.at) : 0, hist: pbCleanHist(e.hist) });
      });
      pb.meta = d.meta && typeof d.meta === 'object' ? d.meta : null;
    }
  } catch (e) { console.error('data/pemberkasan.json tidak bisa dibaca (' + e.message + '). Unggah ulang dari menu Pemberkasan.'); }
  pbSortRows(); pbReindex();
}
function savePb() {
  backupDaily(PB_FILE, 'pemberkasan');                                                          // keadaan sebelum perubahan pertama hari itu
  snAtomic(PB_FILE, JSON.stringify({ meta: pb.meta, rows: pb.rows }));
}
function pbPub(r) { return { id: r.id, rm: r.rm, nama: r.nama, reg: r.reg, out: r.out, ruang: r.ruang, st: r.st, by: r.by, at: r.at, hn: r.hist.length }; }
function pbMonths() {
  const m = new Map();
  pb.rows.forEach(r => {
    const k = r.reg.slice(0, 7);
    let e = m.get(k);
    if (!e) { e = { ym: k, n: 0, c: [0, 0, 0] }; m.set(k, e); }
    e.n++;
    const i = PB_STATUS.indexOf(r.st);
    if (i > -1) e.c[i]++;
  });
  return Array.from(m.values()).sort((a, b) => a.ym < b.ym ? -1 : 1);
}
function pbPayload(ym) {
  const months = pbMonths();
  const month = /^\d{4}-\d{2}$/.test(ym || '') && months.some(x => x.ym === ym) ? ym : (months.length ? months[months.length - 1].ym : '');
  return { ok: true, statuses: PB_STATUS, months, month, rows: pb.rows.filter(r => r.reg.slice(0, 7) === month).map(pbPub), meta: pb.meta };
}
// Membaca kiriman browser (satu objek per kunjungan), memeriksa setiap nilai.
function pbIncoming(body) {
  const list = body && body.rows;
  if (!Array.isArray(list) || !list.length) throw userError('Tidak ada data kunjungan di file yang dikirim.');
  if (list.length > PB_MAX_ROWS) throw userError('Terlalu banyak baris (maksimal ' + PB_MAX_ROWS.toLocaleString('id-ID') + ').');
  const rows = [], seen = new Map();
  let skipped = 0, dup = 0;
  list.forEach(e => {
    const id = String(e && e.id != null ? e.id : '').trim(), reg = pbDt(e && e.reg), out = e && e.out ? pbDt(e.out) : '';
    const rm = clip(e && e.rm, 30), nama = clip(e && e.nama, 120), ruang = clip(e && e.ruang, 60).toUpperCase();
    if (!/^\d{1,18}$/.test(id) || !reg || !rm || !nama) { skipped++; return; }
    const row = { id, rm, nama, reg, out, ruang };
    if (seen.has(id)) { rows[seen.get(id)] = row; dup++; } else { seen.set(id, rows.length); rows.push(row); }
  });
  return { rows, skipped, dup };
}
function pbApply(rows) {
  let added = 0, updated = 0, unchanged = 0;
  const months = new Set(rows.map(r => r.reg.slice(0, 7))), inFile = new Set(rows.map(r => r.id));
  rows.forEach(r => {
    const cur = pbIndex.get(r.id);
    if (!cur) {
      const n = Object.assign({ st: '', by: '', at: 0, hist: [] }, r);
      pb.rows.push(n); pbIndex.set(n.id, n); added++;
    } else if (cur.rm !== r.rm || cur.nama !== r.nama || cur.reg !== r.reg || cur.out !== r.out || cur.ruang !== r.ruang) {
      cur.rm = r.rm; cur.nama = r.nama; cur.reg = r.reg; cur.out = r.out; cur.ruang = r.ruang; updated++;
    } else unchanged++;
  });
  pbSortRows();
  const missing = pb.rows.filter(r => months.has(r.reg.slice(0, 7)) && !inFile.has(r.id)).length;   // baris lama pada bulan yang sama yang tidak ada di file ini (dibiarkan)
  return { added, updated, unchanged, missing };
}

function keyOf(rm, date) { return String(rm).trim().toLowerCase() + '|' + date; }

/* ------------------------------------------------------------ rincian butir (v82)
   Empat komponen punya daftar butir tambahan. Status komponen (Lengkap / Tidak Lengkap / N/A) DITENTUKAN oleh butirnya:
     - ada butir Tidak Lengkap                      -> komponen Tidak Lengkap
     - semua butir terisi, minimal satu Lengkap     -> komponen Lengkap
     - semua butir N/A                              -> komponen N/A
     - sebagian butir masih kosong (tanpa T)        -> komponen belum diisi (Draf)
     - semua butir kosong                           -> rincian belum dipakai; status komponen tetap seperti yang diisi langsung (berkas lama)
   Disimpan di rekaman sebagai sb: 25 karakter (urutan SUBS, butir demi butir) berisi L / T / N / titik.
   riwSb: 25 karakter, T = butir itu PERNAH Tidak Lengkap (hanya bertambah, seperti riw untuk komponen). */
const SUBS = [
  { i: 39, o: 0,  n: ['Identitas Pasien', 'Nama PPA', 'TTD PPA', 'Diagnosa', 'Alternatif & Resiko', 'Lembar Edukasi', 'Tanggal Pemberian Informasi'] },
  { i: 18, o: 7,  n: ['Identitas Pasien', 'Tindakan Operasi', 'Tindakan Pembiusan', 'Diagnosis', 'Tanda Tangan dr Anestesi', 'Saksi RS', 'Tanda Tangan Pasien/Wali'] },
  { i: 41, o: 14, n: ['Komponen Edukasi Terisi'] },
  { i: 65, o: 15, n: ['Anamnesis', 'Keluhan', 'Riwayat Penyakit', 'TTV', 'Pemeriksaan Lain', 'Diagnosa', 'Prognosis', 'Obat', 'Tindak Lanjut', 'Instruksi'] }
];
const SUB_N = SUBS.reduce((a, x) => a + x.n.length, 0);   // 25
const SUB_RE = new RegExp('^[LTN.]{' + SUB_N + '}$');
function subDerive(seg) {                                  // status komponen menurut butirnya; null = rincian belum dipakai
  let l = 0, t = 0, n = 0, b = 0;
  for (let k = 0; k < seg.length; k++) { const ch = seg.charAt(k); if (ch === 'L') l++; else if (ch === 'T') t++; else if (ch === 'N') n++; else b++; }
  if (!l && !t && !n) return null;
  if (t) return 'T';
  if (b) return '.';
  return l ? 'L' : 'N';
}
// Menyelaraskan isi komponen (it) dengan butirnya (sb). mode 'sub': butir menang (status komponen dihitung ulang).
// mode 'parent': status komponen diubah langsung oleh orang (di Google Sheets / Excel / halaman lama) -> butir komponen itu dikosongkan.
function reconcileSub(it, sb, mode) {
  const a = String(it).split(''), b = String(sb).split('');
  SUBS.forEach(S => {
    const d = subDerive(b.slice(S.o, S.o + S.n.length).join(''));
    if (d === null || a[S.i] === d) return;
    if (mode === 'parent') { for (let k = 0; k < S.n.length; k++) b[S.o + k] = '.'; }
    else a[S.i] = d;
  });
  return { it: a.join(''), sb: b.join('') };
}
// Data yang tidak bisa disimpan Code.gs dengan kapasitas `from` komponen (64 = v81, 66 = v82 - v90, 71 = v91): komponen di belakang `from`,
// riwayatnya, dan (hanya bila kapasitas lama belum membaca rincian butir) rincian butir.
function hasNewData(r, from) {
  from = from || 64;
  return /[LTN]/.test(String(r.it || '').slice(from)) || /T/.test(String(r.riw || '').slice(from)) ||
    (from < N_SB_MIN && (/[LTN]/.test(String(r.sb || '')) || /T/.test(String(r.riwSb || ''))));
}

function cleanRecord(r, mode) {
  const rm = String(r && r.rm != null ? r.rm : '').trim();
  const nama = String(r && r.nama != null ? r.nama : '').trim();
  const date = String(r && r.date || '').trim();
  let it = String(r && r.it || '');
  const rawLen = it.length;
  if (OLD_LENGTHS.indexOf(it.length) > -1) it += '.'.repeat(N_ITEMS - it.length);   // berkas lama (32, 41, 45, 55, 57, atau 58 komponen)
  if (!rm) throw userError('No. RM kosong.');
  if (!nama) throw userError('Nama pasien kosong untuk No. RM ' + rm + '.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw userError('Tanggal tidak valid untuk No. RM ' + rm + '.');
  if (!new RegExp('^[LTN.]{' + N_ITEMS + '}$').test(it)) throw userError('Isi ceklis tidak valid untuk No. RM ' + rm + '.');
  const c = {
    rm: rm.slice(0, 60), nama: nama.slice(0, 150), date, it,
    k24: String(r.k24 || '').trim().slice(0, 200), k32: String(r.k32 || '').trim().slice(0, 200),
    k40: String(r.k40 || '').trim().slice(0, 200), perawat: String(r.perawat || '').trim().slice(0, 100)
  };
  if (rawLen < N_ITEMS) Object.defineProperty(c, 'rawLen', { value: rawLen, enumerable: false });   // kiriman dari halaman / file versi lama: komponen yang belum ada di sana tidak boleh mengosongkan isian yang sudah tersimpan
  if (r.ruangan !== undefined) c.ruangan = clip(r.ruangan, 100);   // dari master data; kiriman lama tanpa field ini tidak menghapus isian
  if (r.dokter !== undefined) c.dokter = clip(r.dokter, 150);
  if (r.k47 !== undefined) c.k47 = String(r.k47 || '').trim().slice(0, 200);   // keterangan Tanda Tangan PPA (isi manual)
  if (r.k2 !== undefined) c.k2 = String(r.k2 || '').trim().slice(0, 200);      // keterangan Penolakan Tindakan: tindakan apa yang ditolak (isi manual)
  if (r.k64 !== undefined) c.k64 = String(r.k64 || '').trim().slice(0, 200);   // keterangan Lembar Asuransi: asuransi apa (isi manual)
  if (r.sb !== undefined) {                                                    // rincian butir; kosong / tidak valid diabaikan (rincian yang sudah tersimpan tidak dihapus)
    const sbv = String(r.sb == null ? '' : r.sb).trim();
    if (SUB_RE.test(sbv)) { const rc = reconcileSub(c.it, sbv, mode === 'parent' ? 'parent' : 'sub'); c.it = rc.it; c.sb = rc.sb; }
  }
  if (r.riwSb !== undefined) {                                                 // riwayat butir "pernah tidak lengkap": hanya ditambahkan
    const rs = String(r.riwSb || '').trim();
    if (/^[T.]+$/.test(rs) && rs.length <= SUB_N) c.riwSb = rs.indexOf('T') > -1 ? rs + '.'.repeat(SUB_N - rs.length) : '';
    else if (!rs) c.riwSb = '';
  }
  if (r.riw !== undefined) {                                                   // riwayat "pernah tidak lengkap": dari Excel / Google Sheets; hanya ditambahkan ke yang sudah ada
    const rw = String(r.riw || '').trim();
    if (/^[T.]+$/.test(rw) && rw.length <= N_ITEMS) c.riw = rw.indexOf('T') > -1 ? rw + '.'.repeat(N_ITEMS - rw.length) : '';
    else if (!rw) c.riw = '';
    const at = Number(r.riwAt);
    if (c.riw && at > Date.UTC(2020, 0, 1) && at < Date.now() + 86400000) c.riwAt = Math.round(at);
  }
  return c;
}
function clip(v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n); }
function sameVal(a, b) { return String(a == null ? '' : a) === String(b == null ? '' : b); }

function newId() { return crypto.randomBytes(6).toString('hex'); }
// incSince = kapan berkas pertama kali tercatat tidak lengkap (ada komponen "T"). Dihapus saat tidak ada lagi komponen tidak lengkap,
// sehingga berkas yang dilengkapi lalu bermasalah lagi mulai dihitung dari awal.
// Riwayat lewat 24 jam (lateLog): saat berkas dilengkapi setelah tidak lengkap lebih dari batas jam (cfg.overdueHours), lama tidak lengkapnya dicatat
// { s: sejak kapan tidak lengkap, e: kapan dilengkapi }. Hanya bertambah; dipakai Raport "Lewat 24 jam". Disimpan lokal (tidak dikirim ke Google Sheets).
const LATE_LOG_MAX = 20;
function trackInc(rec, at) {
  if (String(rec.it || '').indexOf('T') > -1) { if (!rec.incSince) rec.incSince = rec.ts || Date.now(); }
  else if (rec.incSince) {
    const done = Number(at) > 0 ? Number(at) : Date.now();
    if (done - rec.incSince >= (cfg.overdueHours || 24) * 3600000) {
      const log = Array.isArray(rec.lateLog) ? rec.lateLog : [];
      log.push({ s: rec.incSince, e: done });
      rec.lateLog = log.slice(-LATE_LOG_MAX);
    }
    delete rec.incSince;
  }
}

// Riwayat "pernah tidak lengkap" (riw): 64 karakter, T = komponen itu PERNAH berstatus Tidak Lengkap pada penyimpanan mana pun.
// Terpisah dari isi ceklis (it): riw hanya bertambah, tidak berubah saat berkas dilengkapi, dan tidak ada jalan di aplikasi untuk menguranginya.
// riwAt = kapan berkas pertama kali tercatat tidak lengkap. Pengingat 24 jam (incSince) tetap bekerja sendiri dan tidak terpengaruh.
function onlyT(s) { return String(s == null ? '' : s).replace(/[^T]/g, '.'); }
function unionRiw() {
  const out = new Array(N_ITEMS).fill('.');
  for (let a = 0; a < arguments.length; a++) {
    const t = String(arguments[a] == null ? '' : arguments[a]);
    for (let i = 0; i < N_ITEMS && i < t.length; i++) if (t.charAt(i) === 'T') out[i] = 'T';
  }
  const j = out.join('');
  return j.indexOf('T') > -1 ? j : '';
}
function unionRiwSb() {
  const out = new Array(SUB_N).fill('.');
  for (let a = 0; a < arguments.length; a++) {
    const t = String(arguments[a] == null ? '' : arguments[a]);
    for (let i = 0; i < SUB_N && i < t.length; i++) if (t.charAt(i) === 'T') out[i] = 'T';
  }
  const j = out.join('');
  return j.indexOf('T') > -1 ? j : '';
}
function applyRiw(rec, extra, extraAt, nowTs, extraSb) {
  const before = rec.riw ? (rec.riw + '.'.repeat(N_ITEMS)).slice(0, N_ITEMS) : '', beforeAt = rec.riwAt || 0;   // kode lama yang lebih pendek (58 karakter) hanya dilebarkan dengan titik: itu bukan perubahan
  const next = unionRiw(before, onlyT(rec.it), extra);
  rec.riw = next;
  if (next) {
    const first = Number(extraAt) > 0 ? Number(extraAt) : 0;
    if (!rec.riwAt) rec.riwAt = first || nowTs || rec.incSince || rec.ts || Date.now();
    else if (first && first < rec.riwAt - 60000) rec.riwAt = first;               // waktu paling awal yang diketahui (Sheets hanya menyimpan sampai menit, selisih di bawah semenit diabaikan)
  }
  const sbBefore = rec.riwSb || '', sbNext = unionRiwSb(sbBefore, onlyT(rec.sb || ''), extraSb);   // butir yang pernah Tidak Lengkap (v82)
  if (sbNext || rec.riwSb !== undefined) rec.riwSb = sbNext;
  return next !== before || (rec.riwAt || 0) !== beforeAt || sbNext !== sbBefore;
}


/* ------------------------------------------------------------ riwayat berkas
   Setiap berkas punya catatan perubahan (hist) yang hanya bertambah, supaya nama petugas sebelumnya tidak hilang ketika berkas dibuka dan
   diubah petugas lain. Siapa (akun yang login) dan kapan diisi SERVER, bukan halaman, jadi tidak bisa dipalsukan.
   Entri: { at, by, act, pg, ch, f, s }
     act : 'buat' (disimpan pertama kali) | 'ubah' | 'impor' (lewat file Excel) | 'sheets' (berubah lewat Google Sheets) | 'buka' | 'awal' (sebelum riwayat dicatat)
     by  : nama akun; pg : isian "Nama perawat" pada saat itu
     ch  : perubahan komponen [[indeks, dari, ke], ...] dengan kode L / T / N / titik (belum diisi)
     f   : perubahan isian lain { nama: [lama, baru], ... }
     s   : hitungan [lengkap, tidak lengkap, N/A] sesudah perubahan
   Disimpan di ceklis.json saja (tidak dikirim utuh ke halaman; halaman mengambilnya per berkas). Ringkasannya dikirim ke kolom CI Google Sheets. */
const HIST_MAX = 300;                              // paling banyak per berkas; yang terlama setelah entri pertama dibuang
const HIST_OPEN_GAP = 15 * 60 * 1000;              // membuka berkas lagi oleh orang yang sama dalam 15 menit tidak dicatat ulang
const HIST_FIELDS = ['nama', 'rm', 'date', 'k24', 'k32', 'k40', 'perawat', 'ruangan', 'dokter', 'k47', 'k2', 'k64'];
const HIST_DELETED_MAX = 300;
function itCounts(it) {
  let l = 0, t = 0, n = 0;
  const x = String(it || '');
  for (let i = 0; i < x.length; i++) { const ch = x.charAt(i); if (ch === 'L') l++; else if (ch === 'T') t++; else if (ch === 'N') n++; }
  return [l, t, n];
}
function diffRec(before, after) {
  const f = {}, ch = [];
  HIST_FIELDS.forEach(k => { if (after[k] !== undefined && !sameVal(before[k], after[k])) f[k] = [clip(before[k], 80), clip(after[k], 80)]; });
  const a = String(before.it || ''), b = String(after.it || '');
  for (let i = 0; i < N_ITEMS; i++) { const x = a.charAt(i) || '.', y = b.charAt(i) || '.'; if (x !== y) ch.push([i, x, y]); }
  if (after.sb !== undefined) {                                                  // perubahan rincian butir: f['sb:<nomor butir>'] = [lama, baru]
    const sa = String(before.sb || '.'.repeat(SUB_N)), sb2 = String(after.sb);
    for (let k = 0; k < SUB_N; k++) { const x = sa.charAt(k) || '.', y = sb2.charAt(k) || '.'; if (x !== y) f['sb:' + k] = [x, y]; }
  }
  return { f, ch };
}
function ensureHist(rec) {                         // berkas yang dibuat sebelum riwayat ada: petugas terakhir yang tercatat menjadi entri awal
  if (Array.isArray(rec.hist)) return;
  rec.hist = [];
  if (rec.by || rec.perawat) rec.hist.push({ at: rec.ts || rec.inputAt || 0, by: clip(rec.by, 150), act: 'awal', pg: clip(rec.perawat, 100), s: itCounts(rec.it) });
}
function histPush(rec, e) {
  ensureHist(rec);
  const h = { at: e.at || Date.now(), by: clip(e.by, 150), act: e.act };
  if (e.pg) h.pg = clip(e.pg, 100);
  if (e.ch && e.ch.length) h.ch = e.ch;
  if (e.f && Object.keys(e.f).length) h.f = e.f;
  if (e.s) h.s = e.s;
  rec.hist.push(h);
  if (rec.hist.length > HIST_MAX) rec.hist.splice(1, rec.hist.length - HIST_MAX);
  return h;
}
function pubRec(r) {                               // daftar berkas ke halaman tanpa riwayat lengkap (hn = jumlah entri)
  if (!r.hist) return r;
  const o = Object.assign({}, r);
  delete o.hist;
  o.hn = r.hist.length;
  return o;
}
function p2s(n) { return n < 10 ? '0' + n : String(n); }
function fmtLocal(ms) {
  if (!ms) return '-';
  const d = new Date(ms);
  return p2s(d.getDate()) + '/' + p2s(d.getMonth() + 1) + '/' + d.getFullYear() + ' ' + p2s(d.getHours()) + ':' + p2s(d.getMinutes());
}
// Ringkasan untuk kolom "Riwayat Petugas" di Google Sheets: 8 entri terakhir selain "dibuka", dari yang lama ke yang baru.
function histText(r) {
  const ACT = { buat: 'buat', ubah: 'ubah', impor: 'impor', sheets: 'diubah di Sheets', awal: 'awal' };
  const list = (r.hist || []).filter(h => h.act !== 'buka').slice(-8);
  return list.map(h => fmtLocal(h.at) + ' ' + String(h.by || '-').split(',')[0].trim() + ' (' + (ACT[h.act] || h.act) + ')' + (h.pg ? ' · perawat: ' + h.pg : '')).join(' | ').slice(0, 1500);
}

function upsertMany(list, by, src) {
  const subMode = src === 'impor' ? 'parent' : 'sub';
  const cleaned = list.map(r => ({ id: r.id ? String(r.id) : '', c: cleanRecord(r, subMode) }));
  const stats = { created: 0, updated: 0, unchanged: 0 };
  const saved = [];
  const base = Date.now();
  cleaned.forEach(({ id, c }, i) => {
    const inRiw = c.riw, inRiwAt = c.riwAt, inRiwSb = c.riwSb;           // dari impor Excel: hanya boleh MENAMBAH riwayat, tidak pernah menggantinya
    delete c.riw; delete c.riwAt; delete c.riwSb;
    let rec = id ? data.records.find(r => r.id === id) : null;
    const key = keyOf(c.rm, c.date);
    const sameKey = data.records.find(r => keyOf(r.rm, r.date) === key);
    if (rec && sameKey && sameKey !== rec) throw userError('Berkas dengan No. RM ' + c.rm + ' dan tanggal yang sama sudah ada.', 409);
    if (!rec) rec = sameKey || null;
    if (!rec) {
      rec = Object.assign({ id: newId(), ts: base + i, inputAt: base, sync: 'pending', syncError: '', by: by || '' }, c);   // inputAt = jam input (jam komputer server), tidak berubah saat diedit
      trackInc(rec);
      applyRiw(rec, inRiw, inRiwAt, base, inRiwSb);
      rec.hist = [];
      histPush(rec, { act: src === 'impor' ? 'impor' : 'buat', by, at: base, pg: rec.perawat, s: itCounts(rec.it) });
      data.records.push(rec);
      stats.created++;
    } else {
      applyRiw(rec, '', 0, base);                      // tangkap dulu komponen tidak lengkap pada isi lama sebelum ditimpa
      if (c.rawLen !== undefined && rec.it) c.it = c.it.slice(0, c.rawLen) + String(rec.it).slice(c.rawLen);   // kiriman lebih pendek (versi lama): bagian komponen baru dibiarkan seperti yang tersimpan
      {                                                // halaman lama tidak mengirim rincian: status komponen yang diubah langsung membuat rincian komponen itu dikosongkan
        const sbNow = c.sb !== undefined ? c.sb : rec.sb;
        if (sbNow) { const rc = reconcileSub(c.it, sbNow, c.sb !== undefined ? subMode : 'parent'); c.it = rc.it; if (c.sb !== undefined || rc.sb !== sbNow) c.sb = rc.sb; }
      }
      const changed = Object.keys(c).some(k => !sameVal(rec[k], c[k]));
      if (changed) {
        ensureHist(rec);                                 // sebelum ditimpa: petugas sebelumnya dicatat dulu bila berkas ini belum punya riwayat
        const d = diffRec(rec, c);
        Object.assign(rec, c, { ts: base + i, sync: 'pending', syncError: '', by: by || rec.by || '' });
        histPush(rec, { act: src === 'impor' ? 'impor' : 'ubah', by, at: base, pg: rec.perawat, ch: d.ch, f: d.f, s: itCounts(rec.it) });
        if (!rec.inputAt) rec.inputAt = base;            // berkas lama atau hasil tarikan dari Sheets: jam input = saat pertama diceklis di aplikasi ini
        trackInc(rec, base + i);
        applyRiw(rec, inRiw, inRiwAt, base, inRiwSb);
        stats.updated++;
      } else if (applyRiw(rec, inRiw, inRiwAt, base, inRiwSb)) {
        Object.assign(rec, { ts: base + i, sync: 'pending', syncError: '' });
        stats.updated++;
      } else {
        stats.unchanged++;
      }
    }
    saved.push(rec);
  });
  saveData();
  return { saved, stats };
}

/* ------------------------------------------------------------ Google Sheets */

const sheetsState = { ok: null, lastOkAt: null, lastError: '' };

function sheetsStatus() {
  return {
    configured: sheetsConfigured(),
    ok: sheetsState.ok,
    lastOkAt: sheetsState.lastOkAt,
    lastError: sheetsState.lastError,
    pending: data.records.filter(r => r.sync !== 'ok').length + data.pendingDeletes.length,
    busy: syncWaiting > 0
  };
}

// Menerjemahkan galat dari Google ke petunjuk yang bisa ditindaklanjuti petugas IT.
function explainSheetsError(msg) {
  const m = String(msg || '');
  if (/pilihan tidak dikenal|validation|validasi/i.test(m)) {
    return m + ' [Sel di spreadsheet punya aturan dropdown yang menolak isian ini. Tempel Code.gs terbaru ke Apps Script lalu buat versi deployment baru; skrip akan membersihkan aturan dropdown di kolom teks.]';
  }
  if (/isi ceklis tidak valid/i.test(m)) {
    return m + ' [Code.gs di Apps Script masih versi lama (kurang dari 64 komponen). Tempel Code.gs terbaru lalu buat versi deployment baru.]';
  }
  if (/timeZone|zona waktu/i.test(m)) {
    return m + ' [Spreadsheet belum punya zona waktu dan Code.gs di Apps Script masih versi lama yang tidak menanganinya. Tempel Code.gs terbaru lalu buat versi deployment baru; berkas akan terkirim otomatis. Bisa juga atur zona waktu di spreadsheet: File > Setelan > Zona waktu.]';
  }
  return m;
}

async function callSheets(action, payload) {
  let res;
  try {
    res = await fetch(cfg.sheets.webAppUrl, {
      method: 'POST',
      redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(Object.assign({ token: cfg.sheets.token, action }, payload || {})),
      signal: AbortSignal.timeout(90 * 1000)
    });
  } catch (e) {
    const why = e && e.name === 'TimeoutError' ? 'Google tidak menjawab (waktu habis)' : 'tidak ada koneksi ke Google';
    throw new Error(why);
  }
  const text = await res.text();
  let j;
  try { j = JSON.parse(text); } catch (_) {
    throw new Error(res.ok
      ? 'balasan Google bukan data. Periksa URL web app (harus berakhiran /exec) dan akses "Siapa saja"'
      : 'Google membalas HTTP ' + res.status);
  }
  if (!j.ok) throw new Error(explainSheetsError(j.error) || 'Google Sheets menolak permintaan');
  return j;
}

/*
 * Kelompok dokter (v84): Dokter Spesialis (S) atau Dokter Umum (U).
 * Otomatis dari gelar pada nama: "Sp." / "Sp" + huruf besar (SpOG) / "Subsp" / kata "spesialis" berarti Spesialis; selain itu Umum (dokter umum, drg. tanpa Sp.).
 * Admin bisa mengoreksi per dokter; koreksi disimpan di data/kelompok-dokter.json { "nama dokter (huruf kecil)": "S" | "U" } dan menang atas otomatis.
 * Nama kosong = tidak ada kelompok ('').
 */
const KEL_FILE = path.join(DATA_DIR, 'kelompok-dokter.json');
const KEL_TEXT = { S: 'Spesialis', U: 'Umum' };
let kelMap = {};
/*
 * Sub spesialis (v85): bidang di bawah Dokter Spesialis, otomatis dari gelar pada nama (Sp.PD, Sp.A, Sp.OG, Sp.JP, ...).
 * Yang dibaca hanya gelar dasar: tambahan konsultan/subspesialis (-KGEH, (K), Subsp.) tidak memisahkan bidang.
 * Gelar yang tidak dikenali masuk "Bidang belum dikenali" (LAIN); admin bisa memilih bidang yang benar.
 * Koreksi admin disimpan di berkas yang sama dengan kelompok: "S" (Spesialis, bidang otomatis), "U", atau "S:KUNCI" (Spesialis bidang KUNCI).
 * Tabel ini dicerminkan di public/index.html (SPES); ubah keduanya bersama.
 */
const SPES = [
  ['PD', 'Penyakit Dalam', 'pd'], ['A', 'Anak', 'a'], ['OG', 'Obstetri dan Ginekologi', 'og'], ['B', 'Bedah Umum', 'b'], ['BS', 'Bedah Saraf', 'bs'],
  ['BP', 'Bedah Plastik', 'bp'], ['BTKV', 'Bedah Toraks, Kardiak dan Vaskular', 'btkv'], ['BA', 'Bedah Anak', 'ba'], ['BM', 'Bedah Mulut', 'bm'],
  ['U', 'Urologi', 'u'], ['OT', 'Orthopaedi dan Traumatologi', 'ot'], ['JP', 'Jantung dan Pembuluh Darah', 'jp'], ['P', 'Paru', 'p'],
  ['S', 'Saraf', 's n'], ['KJ', 'Kedokteran Jiwa', 'kj'], ['M', 'Mata', 'm'], ['THT', 'THT-KL', 'tht thtkl'], ['KK', 'Kulit dan Kelamin', 'kk dv'],
  ['AN', 'Anestesiologi', 'an'], ['RAD', 'Radiologi', 'rad'], ['PK', 'Patologi Klinik', 'pk'], ['PA', 'Patologi Anatomi', 'pa'],
  ['MK', 'Mikrobiologi Klinik', 'mk'], ['PAR', 'Parasitologi Klinik', 'par park'], ['KFR', 'Kedokteran Fisik dan Rehabilitasi', 'kfr rm'],
  ['GK', 'Gizi Klinik', 'gk'], ['FM', 'Forensik dan Medikolegal', 'fm f'], ['KO', 'Kedokteran Olahraga', 'ko'], ['ONKRAD', 'Onkologi Radiasi', 'onk.rad'],
  ['EM', 'Kedokteran Emergensi', 'em'], ['KN', 'Kedokteran Nuklir', 'kn'], ['OK', 'Kedokteran Okupasi', 'ok'], ['AND', 'Andrologi', 'and'],
  ['KG', 'Konservasi Gigi', 'kg'], ['ORT', 'Ortodonti', 'ort'], ['PERIO', 'Periodonsia', 'perio'], ['PROS', 'Prostodonsia', 'pros'],
  ['KGA', 'Kedokteran Gigi Anak', 'kga pedo'], ['PM', 'Penyakit Mulut', 'pm'], ['RKG', 'Radiologi Kedokteran Gigi', 'rkg'],
  ['LAIN', 'Bidang belum dikenali', '']
];
const SPES_NAME = {}, SPES_CODE = {};
SPES.forEach(x => { SPES_NAME[x[0]] = x[1]; x[2].split(' ').filter(Boolean).forEach(c => { SPES_CODE[c] = x[0]; }); });
function normDok(n) { return String(n == null ? '' : n).replace(/\s+/g, ' ').trim(); }
function autoSpes(n) {                                   // kunci bidang dari gelar pertama yang dikenali, '' bila tidak ada
  n = normDok(n);
  const re = /(?:^|[^A-Za-z])(?:Sp|SP)(?:\.\s*|(?=[A-Z]))([A-Za-z]+(?:\.[A-Za-z]+)*)/g;
  let m;
  while ((m = re.exec(n))) {
    const seg = m[1].split('.');
    for (let len = seg.length; len >= 1; len--) { const k = SPES_CODE[seg.slice(0, len).join('.').toLowerCase()]; if (k) return k; }
  }
  return '';
}
function kelVal(v) { return v === 'S' || v === 'U' || (typeof v === 'string' && /^S:[A-Z]+$/.test(v) && !!SPES_NAME[v.slice(2)] && v !== 'S:LAIN'); }
function autoKel(n) {
  n = normDok(n);
  if (!n) return '';
  if (/(^|[^A-Za-z])(?:Sp|SP)(?:\.|[A-Z]|\b)/.test(n) || /(^|[^A-Za-z])subsp/i.test(n) || /\bspesialis\b/i.test(n)) return 'S';
  return 'U';
}
function kelOf(n) {
  const s = normDok(n);
  if (!s) return '';
  const o = kelMap[s.toLowerCase()];
  return o === 'U' ? 'U' : o && o.charAt(0) === 'S' ? 'S' : autoKel(s);
}
function spesOf(n) {                                     // kunci bidang untuk dokter Spesialis, '' untuk lainnya
  const s = normDok(n);
  if (!s || kelOf(s) !== 'S') return '';
  const o = kelMap[s.toLowerCase()];
  if (o && o.length > 2 && o.charAt(1) === ':') return o.slice(2);
  return autoSpes(s) || 'LAIN';
}
function spText(n) { const k = spesOf(n); return k ? SPES_NAME[k] : ''; }
(function loadKel() {
  try {
    if (!fs.existsSync(KEL_FILE)) return;
    const j = readJsonFile(KEL_FILE);
    Object.keys(j || {}).forEach(k => { const v = j[k], key = normDok(k).toLowerCase(); if (key && kelVal(v)) kelMap[key] = v; });
  } catch (e) { console.error('data/kelompok-dokter.json tidak bisa dibaca (' + e.message + '). Memakai pengelompokan otomatis.'); kelMap = {}; }
})();
function saveKel() { backupDaily(KEL_FILE, 'kelompok-dokter'); snAtomic(KEL_FILE, JSON.stringify(kelMap)); }

// Code.gs lama menolak isi ceklis yang lebih panjang dari kemampuannya. Server menanyakan kemampuan Code.gs lewat aksi 'ping' (n: 64, 66, atau 71 dari v91) dan
// mengirim hanya sejumlah komponen itu. Begitu Code.gs diperbarui, berkas yang punya data baru dikirim ulang otomatis.
const sheetsCaps = { n: 64, kd: false, sp: false, known: false, at: 0 };      // kd: Code.gs v84 (kolom Kelompok Dokter dan tab Rekap Dokter); sp: Code.gs v85 (kolom Sub Spesialis)
const CAPS_TTL = 10 * 60 * 1000;
function capRiw(v, n) { const t = String(v || '').slice(0, n); return t.indexOf('T') > -1 ? t : ''; }
async function probeCaps(force) {
  if (!sheetsConfigured()) return;
  if (!force && sheetsCaps.known && Date.now() - sheetsCaps.at < CAPS_TTL) return;
  let j;
  try { j = await callSheets('ping'); } catch (_) { return; }               // tidak terjangkau: tetap 64 (aman untuk Code.gs versi mana pun)
  const jn = Number(j && j.n) || 0;
  const n = jn >= N_ITEMS ? N_ITEMS : jn >= N_SB_MIN ? N_SB_MIN : 64;      // 71 (v91), 66 (v82 - v90), 64 (lebih lama)
  sheetsCaps.at = Date.now(); sheetsCaps.known = true;
  const grew = n > sheetsCaps.n;
  const kd = !!(j && j.kd), kdGrew = kd && !sheetsCaps.kd;
  const sp = !!(j && j.sp), spGrew = sp && !sheetsCaps.sp;
  sheetsCaps.n = n; sheetsCaps.kd = kd; sheetsCaps.sp = sp;
  if (grew || kdGrew || spGrew) {
    data.records.forEach(r => {
      if (r.sync !== 'ok') return;
      if ((grew && (r.sn || 64) < n && hasNewData(r, r.sn || 64)) || (kdGrew && normDok(r.dokter) && r.skd !== kelOf(r.dokter)) || (spGrew && normDok(r.dokter) && (r.ssp || '') !== spesOf(r.dokter))) { r.sync = 'pending'; r.syncError = ''; }
    });
    saveData();
  }
}
function toSheetRecord(r, n) {
  n = n || sheetsCaps.n;
  const prev = r.sheetKey && keyOf(r.sheetKey.rm, r.sheetKey.date) !== keyOf(r.rm, r.date) ? r.sheetKey : null;
  const it = (String(r.it) + '.'.repeat(N_ITEMS)).slice(0, n);
  const o = { rm: r.rm, nama: r.nama, date: r.date, it, k24: r.k24 || '', k32: r.k32 || '', k40: r.k40 || '', perawat: r.perawat || '', ruangan: r.ruangan || '', dokter: r.dokter || '', k47: r.k47 || '', k2: r.k2 || '', k64: r.k64 || '', riw: capRiw(r.riw, n), riwAt: r.riwAt || 0, hs: histText(r), prev };
  if (n >= N_SB_MIN) {                                                                   // hanya Code.gs v82 ke atas yang membaca rincian butir
    if (r.sb !== undefined) { o.sb = r.sb; o.sbt = subText(r); }
    if (r.riwSb !== undefined) o.riwSb = r.riwSb;
  }
  if (sheetsCaps.kd) o.kd = KEL_TEXT[kelOf(r.dokter)] || '';                              // hanya Code.gs v84 yang menulis kolom Kelompok Dokter
  if (sheetsCaps.sp) o.sp = spText(r.dokter);                                              // hanya Code.gs v85 yang menulis kolom Sub Spesialis
  return o;
}
// Ringkasan keterangan butir yang tidak lengkap untuk kolom baca-saja di Sheets, mis. "Formulir Tindakan: Diagnosa, TTD PPA | Assesmen Medis Awal: TTV".
const SUB_COMP_NAME = { 39: 'Formulir Tindakan', 18: 'Lembar anestesi pra sedasi', 41: 'Lembar Edukasi', 65: 'Assesmen Medis Awal' };
function subText(r) {
  const sb = String(r.sb || '');
  return SUBS.map(S => {
    const bad = S.n.filter((nm, k) => sb.charAt(S.o + k) === 'T');
    return bad.length ? SUB_COMP_NAME[S.i] + ': ' + bad.join(', ') : '';
  }).filter(Boolean).join(' | ').slice(0, 1500);
}

let syncChain = Promise.resolve();
let syncWaiting = 0;                                     // jumlah pengiriman yang berjalan atau antre (dilaporkan ke halaman sebagai sheets.busy)
function syncAll() {
  syncWaiting++;
  const run = () => doSync().finally(() => { syncWaiting--; });
  syncChain = syncChain.then(run, run);
  return syncChain;
}

async function doSync() {
  if (!sheetsConfigured()) {
    data.records.forEach(r => { if (r.sync !== 'ok') r.sync = 'off'; });
    saveData();
    return;
  }
  data.records.forEach(r => { if (r.sync === 'off') r.sync = 'pending'; });
  try {
    await probeCaps(false);
    while (data.pendingDeletes.length) {
      const batch = data.pendingDeletes.slice(0, 100);
      await callSheets('deleteMany', { keys: batch });
      data.pendingDeletes = data.pendingDeletes.filter(d => !batch.includes(d));
      saveData();
    }
    const pending = data.records.filter(r => r.sync !== 'ok');
    for (let i = 0; i < pending.length; i += CHUNK) {
      const chunk = pending.slice(i, i + CHUNK);
      const stamps = chunk.map(r => r.ts), capN = sheetsCaps.n;
      const j = await callSheets('upsertMany', { records: chunk.map(r => toSheetRecord(r, capN)) });
      const results = j.results || [];
      chunk.forEach((r, k) => {
        const res = results[k];
        if (r.ts !== stamps[k]) return;                 // diedit saat pengiriman berlangsung: kirim lagi nanti
        if (res && res.ok) {
          r.sync = 'ok'; r.syncedAt = Date.now(); r.syncError = ''; r.sn = capN;
          if (sheetsCaps.kd) r.skd = kelOf(r.dokter);
          if (sheetsCaps.sp) r.ssp = spesOf(r.dokter);
          r.sheetKey = { rm: r.rm, date: r.date };
        } else {
          r.sync = 'pending'; r.syncError = explainSheetsError(res && res.error) || 'tidak ada hasil dari Google';
        }
      });
      saveData();
    }
    const failed = data.records.find(r => r.sync !== 'ok' && r.syncError);
    sheetsState.ok = !failed;
    sheetsState.lastError = failed ? failed.syncError : '';
    if (!failed) { sheetsState.lastOkAt = Date.now(); scheduleRekap(); }       // v87: tab Rekap Dokter ditulis ulang setelah penyimpanan mereda, tidak pada setiap Simpan
  } catch (e) {
    sheetsState.ok = false;
    sheetsState.lastError = e.message;
    data.records.forEach(r => { if (r.sync !== 'ok') { r.sync = 'pending'; r.syncError = e.message; } });
    saveData();
  }
}

/*
 * Tab "Rekap Dokter" di Google Sheets (Code.gs v84): dokter dikelompokkan Dokter Spesialis, Dokter Umum, lalu tanpa nama dokter. Tiap kelompok diawali baris SUBTOTAL.
 * v85: Dokter Spesialis dibagi lagi per bidang (kolom Sub Spesialis), tiap bidang punya baris SUBTOTAL sendiri; kolom beku bertambah menjadi 3.
 * v90: rumus tab ini (seluruh periode, tanpa berkas contoh), per elemen:
 *   Lengkap = berkas yang elemennya Lengkap saat ini; Tidak Lengkap = yang masih Tidak Lengkap saat ini; Total Berkas = Lengkap + Tidak Lengkap (N/A dan belum diisi tidak dihitung);
 *   Berkas REAL = Lengkap saat ini dan tidak pernah tercatat Tidak Lengkap; Hasil = Berkas REAL / Lengkap; Hasil REAL = Berkas REAL / Total Berkas.
 *   Jumlah Berkas = semua berkas dokter itu. Rumus yang sama dipakai Code.gs v90 pada tab Rekap Dokter, Rekap Dokter Spesialis, dan Rekap Dokter Umum.
 * Code.gs v88 ke atas menghitung tab ini sendiri per bulan dari tab data (dengan dropdown bulan); kiriman writeTab di bawah menjadi tanda untuk menghitung ulang.
 * Isi yang dikirim (seluruh periode) hanya tampil bila Code.gs di Apps Script masih versi lama.
 */
const REK_FOKUS = [{ i: 39, s: 'Formulir Tindakan' }, { i: 18, s: 'Anestesi Pra Sedasi' }, { i: 64, s: 'Resume Medis' }, { i: 41, s: 'Catatan Edukasi' }, { i: 65, s: 'Assesmen Medis Awal' }];
const rekapState = { hash: '', at: 0, error: '', pushed: 0 };
function rekapDokterTab() {
  const blank = () => ({ n: 0, f: REK_FOKUS.map(() => ({ num: 0, bad: 0, real: 0 })) });
  const groups = { S: {}, U: {}, '': {} }, sums = { S: blank(), U: blank(), '': blank(), all: blank() }, spSums = {};
  const add = (g, r) => {
    g.n++;
    REK_FOKUS.forEach((f, k) => {
      const ch = String(r.it || '').charAt(f.i), ev = String(r.riw || '').charAt(f.i) === 'T', x = g.f[k];
      if (ch === 'L') x.num++;
      if (ch === 'T') x.bad++;
      if (ch === 'L' && !ev) x.real++;
    });
  };
  data.records.filter(r => !r.ex).forEach(r => {
    const nm = normDok(r.dokter), kel = kelOf(nm), key = nm.toLowerCase(), sp = spesOf(nm);
    const d = groups[kel][key] || (groups[kel][key] = Object.assign(blank(), { names: {}, sp }));
    if (nm) d.names[nm] = (d.names[nm] || 0) + 1;
    add(d, r); add(sums[kel], r); add(sums.all, r);
    if (sp) add(spSums[sp] || (spSums[sp] = blank()), r);
  });
  const nameOf = d => { let best = '', bn = 0; Object.keys(d.names).forEach(k => { if (d.names[k] > bn) { bn = d.names[k]; best = k; } }); return best || '(Tanpa nama dokter)'; };
  const head = ['Kelompok', 'Sub Spesialis', 'Nama Dokter', 'Jumlah Berkas (semua)'];
  const pct = [];
  REK_FOKUS.concat([{ s: 'Gabungan 5 elemen' }]).forEach(f => { head.push(f.s + ': Lengkap', f.s + ': Tidak Lengkap', f.s + ': Total Berkas', f.s + ': Berkas REAL', f.s + ': Hasil', f.s + ': Hasil REAL'); pct.push(head.length - 2, head.length - 1); });
  const line = (kel, sp, name, g) => {
    const row = [kel, sp, name, g.n];
    let tn = 0, tb = 0, tr = 0;
    const part = (num, bad, real) => row.push(num, bad, num + bad, real, num ? Math.min(1, real / num) : '', num + bad ? Math.min(1, real / (num + bad)) : '');
    g.f.forEach(x => { tn += x.num; tb += x.bad; tr += x.real; part(x.num, x.bad, x.real); });
    part(tn, tb, tr);
    return row;
  };
  const rows = [['Rekap per dokter: Dokter Spesialis (per bidang) dan Dokter Umum'], [''], head], bold = [0, 2];
  const label = { S: 'Dokter Spesialis', U: 'Dokter Umum', '': 'Tanpa nama dokter' };
  const byName = (a, b) => a < b ? -1 : a > b ? 1 : 0;
  ['S', 'U', ''].forEach(kel => {
    const keys = Object.keys(groups[kel]).sort(byName);
    if (!keys.length) return;
    bold.push(rows.length);
    rows.push(line(label[kel], '', kel ? 'SUBTOTAL (' + keys.length + ' dokter)' : 'SUBTOTAL', sums[kel]));
    if (kel === 'S') {
      const bySp = {};
      keys.forEach(k => { const sp = groups.S[k].sp || 'LAIN'; (bySp[sp] = bySp[sp] || []).push(k); });
      Object.keys(bySp).sort((a, b) => a === 'LAIN' ? 1 : b === 'LAIN' ? -1 : SPES_NAME[a].localeCompare(SPES_NAME[b], 'id')).forEach(sp => {
        bold.push(rows.length);
        rows.push(line(label.S, SPES_NAME[sp], 'SUBTOTAL ' + SPES_NAME[sp] + ' (' + bySp[sp].length + ' dokter)', spSums[sp]));
        bySp[sp].forEach(k => rows.push(line(label.S, SPES_NAME[sp], nameOf(groups.S[k]), groups.S[k])));
      });
    } else if (kel) keys.forEach(k => rows.push(line(label[kel], '', nameOf(groups[kel][k]), groups[kel][k])));
    rows.push([]);
  });
  bold.push(rows.length);
  rows.push(line('Semua', '', 'TOTAL SEMUA DOKTER', sums.all));
  // sidik jari ikut memuat tanggal pulang tiap berkas: perpindahan bulan tidak mengubah total seluruh periode, tetapi mengubah rekap bulanan di Sheets
  const perMonth = data.records.filter(r => !r.ex).map(r => [r.date, normDok(r.dokter).toLowerCase(), kelOf(r.dokter), spesOf(r.dokter),
    REK_FOKUS.map(f => String(r.it || '').charAt(f.i) + (String(r.riw || '').charAt(f.i) === 'T' ? '!' : '')).join('')].join('|')).sort();
  const hash = crypto.createHash('sha1').update(JSON.stringify([rows.slice(2), perMonth])).digest('hex');
  const stamp = new Date(Date.now() + 7 * 3600 * 1000).toISOString().replace('T', ' ').slice(0, 16);
  rows[1] = ['Diperbarui ' + stamp + ' WIB oleh aplikasi Ceklis. Seluruh periode, tanpa berkas contoh. Tab ini ditulis ulang otomatis, jangan diedit. Total Berkas = Lengkap + Tidak Lengkap; Berkas REAL = Lengkap dan tidak pernah tercatat Tidak Lengkap; Hasil = Berkas REAL / Lengkap; Hasil REAL = Berkas REAL / Total Berkas. Dokter Spesialis dibagi per bidang dari gelar pada nama.'];
  return { rows, bold, pct, hash };
}
async function pushRekapDokter() {
  if (!sheetsConfigured() || !sheetsCaps.kd) return;
  try {
    const t = rekapDokterTab();
    if (t.hash === rekapState.hash) return;
    await callSheets('writeTab', { tab: 'Rekap Dokter', rows: t.rows, bold: t.bold, pct: t.pct, pctFrom: 3, freeze: 3, freezeCols: 3 });
    rekapState.hash = t.hash; rekapState.at = Date.now(); rekapState.error = ''; rekapState.pushed++;
  } catch (e) { rekapState.error = e.message; }                     // tab ini tidak boleh mengganggu sinkron data berkas
}

/*
 * v87: tab Rekap Dokter adalah tab turunan (dihitung dari berkas), jadi tidak ditulis ulang pada setiap Simpan: satu penulisan memakai satu giliran penuh
 * ke Google dan menahan pengiriman berkas berikutnya. Penulisan ditunda sampai penyimpanan mereda (REKAP_TUNGGU_MS sejak sinkron terakhir; paling lambat
 * REKAP_MAKS_MS sejak penjadwalan pertama) dan dijalankan di antrean sinkron yang sama supaya tidak bertabrakan dengan pengiriman berkas.
 */
const REKAP_ENV = process.env.RMCEK_REKAP_MS;
const REKAP_TUNGGU_MS = REKAP_ENV !== undefined && REKAP_ENV !== '' && Number(REKAP_ENV) >= 0 ? Number(REKAP_ENV) : 20 * 1000;
const REKAP_MAKS_MS = 2 * 60 * 1000;
let rekapTimer = null, rekapSince = 0;
function scheduleRekap() {
  if (!sheetsConfigured() || !sheetsCaps.kd) return;
  const now = Date.now();
  if (!rekapSince) rekapSince = now;
  if (rekapTimer) clearTimeout(rekapTimer);
  const wait = Math.max(0, Math.min(REKAP_TUNGGU_MS, rekapSince + REKAP_MAKS_MS - now));
  rekapTimer = setTimeout(() => {
    rekapTimer = null; rekapSince = 0;
    syncChain = syncChain.then(pushRekapDokter, pushRekapDokter);
  }, wait);
  rekapTimer.unref();
}

function withTimeout(promise, ms) {
  return Promise.race([promise, new Promise(resolve => setTimeout(resolve, ms))]);
}

async function pullFromSheets() {
  if (!sheetsConfigured()) throw userError('Google Sheets belum disambungkan. Isi config.json dulu.');
  await probeCaps(true);                                // Code.gs baru terpasang? Kirim dulu data berkas yang punya rincian sebelum membaca balik
  await syncAll();
  let j;
  try { j = await callSheets('list'); } catch (e) {
    sheetsState.ok = false; sheetsState.lastError = e.message;
    throw userError(e.message, 502);
  }
  sheetsState.ok = true; sheetsState.lastError = ''; sheetsState.lastOkAt = Date.now();
  const out = { added: 0, updated: 0, skipped: 0 };
  const base = Date.now();
  (j.records || []).forEach((s, i) => {
    let c;
    try { c = cleanRecord(s, 'parent'); } catch (_) { out.skipped++; return; }
    const existing = data.records.find(r => keyOf(r.rm, r.date) === keyOf(c.rm, c.date));
    const sLen = String(s.it).length;
    if (existing && sLen < N_ITEMS) c.it = c.it.slice(0, sLen) + existing.it.slice(sLen);   // Code.gs lama (32 / 41 / 45 / 55 / 57 / 58 komponen): jangan hapus isian lokal
    if (existing && s.perawat === undefined) { c.perawat = existing.perawat || ''; c.k40 = existing.k40 || ''; }
    if (existing && s.ruangan === undefined) { c.ruangan = existing.ruangan || ''; c.dokter = existing.dokter || ''; }   // Code.gs lama: tanpa kolom ruangan / dokter
    if (existing && s.k47 === undefined) c.k47 = existing.k47 || '';                                                       // Code.gs lama: tanpa kolom Tanda Tangan PPA
    if (existing && s.k2 === undefined) c.k2 = existing.k2 || '';                                                          // Code.gs lama: tanpa kolom Ket. Penolakan Tindakan
    if (existing && s.k64 === undefined) c.k64 = existing.k64 || '';                                                       // Code.gs lama: tanpa kolom Ket. Lembar Asuransi
    if (existing && c.sb === undefined && existing.sb) { const rc = reconcileSub(c.it, existing.sb, 'parent'); c.it = rc.it; c.sb = rc.sb; }   // Code.gs lama / kolom rincian kosong: rincian lokal dipertahankan, kecuali status komponennya diubah langsung di Sheets
    const sRiwSb = c.riwSb; delete c.riwSb;
    const sRiw = c.riw, sRiwAt = c.riwAt || 0;     // riwayat menurut Sheets (kolom CA); undefined bila Code.gs di Apps Script masih versi lama
    if (!existing) {
      const added = Object.assign({ id: newId(), ts: base + i, sync: 'ok', syncedAt: Date.now(), syncError: '', sheetKey: { rm: c.rm, date: c.date } }, c);
      delete added.riw; delete added.riwAt;
      trackInc(added);
      applyRiw(added, sRiw, sRiwAt, base, sRiwSb);
      added.hist = [];
      histPush(added, { act: 'sheets', by: 'Google Sheets', at: base, pg: added.perawat, s: itCounts(added.it) });
      data.records.push(added);
      out.added++;
    } else {
      let moved = false;
      if (existing.sync !== 'ok') {
        out.skipped++;                                  // ada perubahan lokal yang belum terkirim: jangan ditimpa
      } else if (['nama', 'it', 'sb', 'k24', 'k32', 'k40', 'perawat', 'ruangan', 'dokter', 'k47', 'k2', 'k64'].some(k => c[k] !== undefined && !sameVal(existing[k], c[k]))) {
        const keepRiw = existing.riw, keepAt = existing.riwAt, keepRiwSb = existing.riwSb;
        ensureHist(existing);
        const d = diffRec(existing, c);
        Object.assign(existing, c, { ts: base + i, sync: 'ok', syncedAt: Date.now(), syncError: '' });
        histPush(existing, { act: 'sheets', by: 'Google Sheets', at: base, pg: existing.perawat, ch: d.ch, f: d.f, s: itCounts(existing.it) });
        delete existing.riw; delete existing.riwAt;
        delete existing.riwSb;
        if (keepRiw) existing.riw = keepRiw;
        if (keepAt) existing.riwAt = keepAt;
        if (keepRiwSb) existing.riwSb = keepRiwSb;
        trackInc(existing, base);
        moved = true;
        out.updated++;
      }
      const grew = applyRiw(existing, sRiw, sRiwAt, base, sRiwSb);   // riwayat selalu digabung (union): dari lokal, dari Sheets, dan dari isi Sheets saat ini
      if (existing.sync === 'ok' && sRiw !== undefined && capRiw(existing.riw, sheetsCaps.n) !== capRiw(sRiw, sheetsCaps.n)) { existing.sync = 'pending'; existing.syncError = ''; }   // lokal punya riwayat yang belum ada di Sheets: kirim ulang
      if (existing.sync === 'ok' && sRiwSb !== undefined && sheetsCaps.n >= N_SB_MIN && (existing.riwSb || '') !== sRiwSb) { existing.sync = 'pending'; existing.syncError = ''; }
      if (grew && !moved && existing.sync === 'ok') out.updated++;
    }
  });
  saveData();
  return out;
}

/*
 * v87: kemampuan Code.gs (ping) disegarkan di latar belakang sebelum masa berlakunya habis, di antrean sinkron yang sama, sehingga pengiriman berkas
 * tidak perlu menunggu ping. Bila ping mendapati Code.gs baru (berkas ditandai menunggu), pengiriman ulang dijalankan setelahnya.
 */
let capsRefreshing = false;                               // satu penyegaran sekali waktu, supaya tidak menumpuk di antrean bila Google lambat atau tidak terjangkau
function refreshCapsSoon() {
  if (!sheetsConfigured() || capsRefreshing) return;
  capsRefreshing = true;
  const after = () => { capsRefreshing = false; if (data.pendingDeletes.length || data.records.some(r => r.sync !== 'ok')) syncAll().catch(() => {}); };
  syncChain = syncChain.then(() => probeCaps(true)).then(after, after);
}
setInterval(() => {
  if (!sheetsConfigured()) return;
  if (data.pendingDeletes.length || data.records.some(r => r.sync !== 'ok')) syncAll().catch(() => {});
  else if (!sheetsCaps.known || Date.now() - sheetsCaps.at >= CAPS_TTL - 2 * SYNC_INTERVAL_MS) refreshCapsSoon();
}, SYNC_INTERVAL_MS).unref();

/* -------------------------------------------------------------------- akun */

const USERS_FILE = path.join(DATA_DIR, 'users.json');
const SESSION_MS = 12 * 60 * 60 * 1000;
// kerja = jenis jam kerja: 'office' (Office Hour), 'shift' (Shifting), atau '' (belum diatur; admin mengisinya di menu Akun).
const SEED = [
  { u: 'mulya', name: 'Muhammad Mulya Syahbana, A.Md.RMIK', role: 'admin', title: 'Kepala Rekam Medis', kerja: 'office' },
  { u: 'ranny', name: 'Ranny Juliandini Ulfa, A.Md.RMIK', role: 'staff', title: 'Staf Rekam Medis', kerja: 'office' },
  { u: 'arif', name: 'Arif Fitra Fajari', role: 'staff', title: 'Staf Rekam Medis', kerja: 'shift' },
  { u: 'isnandar', name: 'Isnandar Passawa', role: 'staff', title: 'Staf Rekam Medis', kerja: 'shift' },
  { u: 'felisha', name: 'Felisha', role: 'staff', title: 'Staf Rekam Medis', kerja: 'shift' }
];
// users.json lama (dibuat sebelum ada fitur izin / cuti / lembur) belum punya isian kerja: diisi dari daftar ini saat server dimulai.
const KERJA_AWAL = { mulya: 'office', ranny: 'office', arif: 'shift', isnandar: 'shift', felisha: 'shift' };
/*
 * Peran akun (v86): admin (Kepala Rekam Medis), staff (Staf Rekam Medis), perawat.
 * Perawat hanya boleh memakai lima menu: Ceklis, Daftar Berkas, Rekap, Raport, dan Dashboard RJ. Pembatasan ada DI SERVER (daftar putih):
 * rute API yang tidak tercantum di PERAWAT_RUTE ditolak 403, jadi rute baru yang ditambahkan kelak otomatis tertutup bagi Perawat.
 * Menyembunyikan menu di layar hanya pelengkap. Tombol Impor Excel, "Kirim ulang semua", dan "Tarik dari Google Sheets" juga tidak dibuka untuk Perawat.
 * Daftar rute ini dicerminkan oleh tampilan di public/index.html (PERAWAT_VIEWS); ubah keduanya bersama.
 */
const PERAN = ['admin', 'staff', 'perawat'];
const JUDUL_BAWAAN = { admin: 'Kepala Rekam Medis', staff: 'Staf Rekam Medis', perawat: 'Perawat' };
const peranOf = r => r === 'admin' ? 'admin' : r === 'perawat' ? 'perawat' : 'staff';
const PERAWAT_RUTE = [
  ['GET', /^\/api\/records$/],                                  // daftar berkas (Ceklis, Daftar Berkas, Rekap, Raport)
  ['GET', /^\/api\/records\/status$/],                           // status kirim ke Google untuk berkas yang baru disimpan (v87)
  ['GET', /^\/api\/records\/[^/]+\/riwayat$/],                  // riwayat satu berkas
  ['POST', /^\/api\/records\/[^/]+\/buka$/],                    // catatan "dibuka oleh"
  ['POST', /^\/api\/records\/bulk$/],                           // simpan berkas dari Ceklis (impor Excel ditolak di rutenya)
  ['GET', /^\/api\/master\/lookup$/],                           // isi otomatis dari No. RM di Ceklis
  ['GET', /^\/api\/rj$/],                                       // data Dashboard RJ (hanya baca)
  ['GET', /^\/api\/status$/],
  ['POST', /^\/api\/sync$/]                                     // "Kirim ulang sekarang" (kirim ulang semua ditolak di rutenya)
];
const perawatBoleh = (m, pth) => PERAWAT_RUTE.some(r => r[0] === m && r[1].test(pth));
const staffUsers = () => users.filter(u => u.role !== 'perawat');   // izin, cuti, lembur, dan jadwal hanya untuk staf Rekam Medis
let users = [];
const sessions = new Map();   // token -> { u, exp, last, dead }; last = aktivitas terakhir, dead = 'idle' bila sesi sudah ditutup karena tidak dipakai; hilang bila server dimulai ulang (petugas tinggal masuk lagi)
const fails = new Map();      // alamat IP -> { n, until }

function hashPw(pw) {
  const salt = crypto.randomBytes(16).toString('hex');
  return { salt, hash: crypto.scryptSync(String(pw), salt, 32).toString('hex') };
}
function checkPw(u, pw) {
  return crypto.timingSafeEqual(crypto.scryptSync(String(pw == null ? '' : pw), u.salt, 32), Buffer.from(u.hash, 'hex'));
}
function newPw() {
  const abc = 'abcdefghjkmnpqrstuvwxyz23456789';
  return Array.from(crypto.randomBytes(8), b => abc[b % abc.length]).join('');
}
function saveUsers() {
  const tmp = USERS_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(users, null, 1));
  fs.renameSync(tmp, USERS_FILE);
}
function loadUsers() {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  if (fs.existsSync(USERS_FILE)) {
    try {
      users = readJsonFile(USERS_FILE);
      if (!Array.isArray(users) || !users.length) throw new Error('isinya kosong');
      let migrated = false;
      users.forEach(u => { if (u.kerja === undefined) { u.kerja = KERJA_AWAL[u.u] || ''; migrated = true; } });
      if (migrated) { try { saveUsers(); } catch (_) { /* dicoba lagi pada perubahan berikutnya */ } }
      return;
    } catch (e) {
      console.error('data/users.json tidak bisa dibaca (' + e.message + '). Perbaiki, atau hapus file itu agar sandi awal dibuat ulang.');
      process.exit(1);
    }
  }
  const lines = [];
  users = SEED.map(s => {
    const pw = newPw();
    lines.push(s.name + ' (' + s.title + ') : ' + pw);
    return Object.assign({}, s, hashPw(pw), { mustChange: true });
  });
  saveUsers();
  const f = path.join(DATA_DIR, 'akun-awal.txt');
  fs.writeFileSync(f, 'Sandi awal petugas. Berikan ke masing-masing orang, lalu HAPUS file ini.\nTiap petugas diminta mengganti sandi saat pertama kali masuk.\n\n' + lines.join('\n') + '\n');
  console.log('\n  Akun petugas dibuat. Sandi awal ada di: ' + f);
}
// Username dari nama: kata pertama (awalan umum dilewati), huruf kecil tanpa tanda baca.
function suggestUsername(input) {
  const raw = String(input || '').trim();
  if (/^[a-z0-9_]+$/.test(raw) && raw.length <= 20) return raw;                       // sudah berupa username
  const skip = new Set(['muhammad', 'muhamad', 'mohammad', 'mohamad', 'moh', 'muh', 'm', 'dr', 'drg', 'ns', 'hj', 'h']);
  const words = raw.split(',')[0].toLowerCase().split(/\s+/).map(w => w.replace(/[^a-z0-9]/g, '')).filter(Boolean);
  let base = words.find(w => !skip.has(w)) || words[0] || '';
  base = base.slice(0, 16);
  if (base.length < 3) base = (base + 'user').slice(0, 8);
  let u = base, n = 2;
  while (users.some(x => x.u === u) || hr.deleted.some(x => x.u === u)) u = base + n++;
  return u;
}
const pubUser = u => ({ u: u.u, name: u.name, role: u.role, title: u.title, kerja: u.kerja || '', mustChange: !!u.mustChange, lastLogin: u.lastLogin || 0, prevLogin: u.prevLogin || 0, loginCount: u.loginCount || 0 });
function tokenOf(req) {
  const m = /(?:^|;\s*)rmsid=([a-f0-9]{48})(?:;|$)/.exec(req.headers.cookie || '');
  return m ? m[1] : '';
}
/*
 * Sesi berakhir bila (a) 12 jam sejak masuk, atau (b) tidak ada aktivitas selama cfg.idleMs (bawaan 15 menit).
 * Aktivitas = login, POST /api/ping (browser mengirimnya saat petugas mengetik, mengklik, atau menggulir), dan setiap permintaan yang
 * mengubah data. Muat ulang otomatis di latar (GET) TIDAK dihitung, kalau tidak sesi tidak akan pernah habis.
 * idle:true di sini yang membuat browser menampilkan pop up "login kembali" (bukan sekadar layar login).
 */
function sessionLookup(req) {
  const t = tokenOf(req), s = t && sessions.get(t), now = Date.now();
  if (!s) return { user: null, idle: false };
  if (s.exp < now) { sessions.delete(t); return { user: null, idle: false }; }
  if (s.dead) return { user: null, idle: s.dead === 'idle' };
  if (cfg.idleMs && now - s.last > cfg.idleMs) { s.dead = 'idle'; return { user: null, idle: true }; }
  const user = users.find(u => u.u === s.u);
  if (!user) { sessions.delete(t); return { user: null, idle: false }; }
  return { user, idle: false, s };
}
function sessionUser(req) { return sessionLookup(req).user; }
function idleText() { return cfg.idleMs >= 60000 ? Math.round(cfg.idleMs / 60000) + ' menit' : Math.round(cfg.idleMs / 1000) + ' detik'; }
function idleLeft(s) { return cfg.idleMs ? Math.max(0, s.last + cfg.idleMs - Date.now()) : 0; }
function throttled(ip, max) { const f = fails.get(ip); return !!f && f.n >= (max || 5) && Date.now() < f.until; }
function noteFail(ip) {
  const f = fails.get(ip), t = Date.now();
  if (!f || t > f.until) fails.set(ip, { n: 1, until: t + 5 * 60 * 1000 }); else f.n++;
}
function sendWithCookie(res, obj, cookie) {
  res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store', 'Set-Cookie': cookie });
  res.end(JSON.stringify(obj));
}

/* ------------------------------------------------------- izin, cuti, lembur */

/*
 * Aturan (dari Kepala Rekam Medis):
 *  - Office Hour : Senin-Jumat 08.00-17.00.
 *  - Shifting    : Senin-Sabtu, Shift 1 07.00-14.00 | Shift 2 14.00-21.00.
 *  - Tanggal merah / libur nasional dihitung libur (tidak jadi hari cuti, tidak bisa diajukan izin).
 *  - Izin  : maksimal 4 jam, dihitung dari jam mulai izin, di dalam jam kerja.
 *  - Cuti  : dihitung per hari kerja; akhir pekan dan tanggal merah tidak dihitung.
 *  - Lembur: jam mulai dan jam selesai diisi manual (Office Hour dan Shifting); total jam dihitung otomatis. Boleh di tanggal mana
 *            pun, termasuk Sabtu, Minggu, dan tanggal merah (Office Hour maupun Shifting). Selesai lewat tengah malam: centang
 *            "hari berikutnya" (nextDay). Dua lembur milik satu orang tidak boleh bertabrakan. Data lama (Office Hour mulai 17.00 dan
 *            Shifting "1 shift", unit 'shift') tetap tersimpan dan tampil apa adanya.
 *  - Persetujuan izin, cuti, lembur hanya oleh admin (Kepala Rekam Medis). Pengajuan admin sendiri disetujui otomatis.
 * Data: data/pengajuan.json (dengan cadangan harian di data/backup/). Tidak dikirim ke Google Sheets.
 */
const HR_FILE = path.join(DATA_DIR, 'pengajuan.json');
const KERJA = {
  office: { label: 'Office Hour', hari: 'Senin–Jumat', text: 'Senin–Jumat, 08.00–17.00', days: [1, 2, 3, 4, 5] },
  shift: { label: 'Shifting', hari: 'Senin–Sabtu', text: 'Senin–Sabtu. Shift 1: 07.00–14.00 | Shift 2: 14.00–21.00', days: [1, 2, 3, 4, 5, 6] }
};
const SHIFTS = { 1: { start: '07:00', end: '14:00' }, 2: { start: '14:00', end: '21:00' } };
const OFFICE_START = '08:00', OFFICE_END = '17:00';
const IZIN_MAX_MIN = 240;                 // izin maksimal 4 jam dari jam mulai izin
const CUTI_JENIS = ['Cuti Tahunan', 'Cuti Sakit', 'Cuti Melahirkan', 'Cuti Alasan Penting', 'Lainnya'];
const CUTI_MAX_SPAN = 120;                // hari kalender dalam satu pengajuan
const CUTI_JATAH = 12;                    // jatah cuti bawaan: 12 hari kerja per periode 12 bulan (admin dapat mengubahnya di menu Cuti)
const CUTI_JATAH_MAX = 60;
const DAY_NAMES = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const HOLIDAY_TYPES = ['nasional', 'bersama', 'khusus'];

// [tanggal, keterangan, jenis]. jenis: 'nasional' = libur nasional (tanggal merah), 'bersama' = cuti bersama.
// Sumber: SKB 3 Menteri No. 1497 Tahun 2025 (libur 2026) dan No. 1205 Tahun 2026 (libur 2027), setneg.go.id.
// Pemerintah dapat merevisi tanggal (mis. Idulfitri); admin menyesuaikan di menu Hari Libur.
const LIBUR_BAWAAN = [
  ['2026-01-01', 'Tahun Baru 2026 Masehi', 'nasional'],
  ['2026-01-16', 'Isra Mikraj Nabi Muhammad SAW', 'nasional'],
  ['2026-02-16', 'Cuti Bersama Tahun Baru Imlek 2577', 'bersama'],
  ['2026-02-17', 'Tahun Baru Imlek 2577 Kongzili', 'nasional'],
  ['2026-03-18', 'Cuti Bersama Hari Suci Nyepi', 'bersama'],
  ['2026-03-19', 'Hari Suci Nyepi Tahun Baru Saka 1948', 'nasional'],
  ['2026-03-20', 'Cuti Bersama Idulfitri 1447 H', 'bersama'],
  ['2026-03-21', 'Idulfitri 1447 H', 'nasional'],
  ['2026-03-22', 'Idulfitri 1447 H', 'nasional'],
  ['2026-03-23', 'Cuti Bersama Idulfitri 1447 H', 'bersama'],
  ['2026-03-24', 'Cuti Bersama Idulfitri 1447 H', 'bersama'],
  ['2026-04-03', 'Wafat Yesus Kristus', 'nasional'],
  ['2026-04-05', 'Kebangkitan Yesus Kristus (Paskah)', 'nasional'],
  ['2026-05-01', 'Hari Buruh Internasional', 'nasional'],
  ['2026-05-14', 'Kenaikan Yesus Kristus', 'nasional'],
  ['2026-05-15', 'Cuti Bersama Kenaikan Yesus Kristus', 'bersama'],
  ['2026-05-27', 'Iduladha 1447 H', 'nasional'],
  ['2026-05-28', 'Cuti Bersama Iduladha 1447 H', 'bersama'],
  ['2026-05-31', 'Hari Raya Waisak 2570 BE', 'nasional'],
  ['2026-06-01', 'Hari Lahir Pancasila', 'nasional'],
  ['2026-06-16', 'Tahun Baru Islam 1448 H', 'nasional'],
  ['2026-08-17', 'Proklamasi Kemerdekaan RI', 'nasional'],
  ['2026-08-25', 'Maulid Nabi Muhammad SAW', 'nasional'],
  ['2026-12-24', 'Cuti Bersama Natal', 'bersama'],
  ['2026-12-25', 'Kelahiran Yesus Kristus (Natal)', 'nasional'],
  ['2027-01-01', 'Tahun Baru 2027 Masehi', 'nasional'],
  ['2027-01-05', 'Isra Mikraj Nabi Muhammad SAW', 'nasional'],
  ['2027-02-05', 'Cuti Bersama Tahun Baru Imlek 2578', 'bersama'],
  ['2027-02-06', 'Tahun Baru Imlek 2578 Kongzili', 'nasional'],
  ['2027-03-08', 'Hari Suci Nyepi Tahun Baru Saka 1949', 'nasional'],
  ['2027-03-09', 'Cuti Bersama Idulfitri 1448 H', 'bersama'],
  ['2027-03-10', 'Idulfitri 1448 H', 'nasional'],
  ['2027-03-11', 'Idulfitri 1448 H', 'nasional'],
  ['2027-03-12', 'Cuti Bersama Idulfitri 1448 H', 'bersama'],
  ['2027-03-15', 'Cuti Bersama Idulfitri 1448 H', 'bersama'],
  ['2027-03-25', 'Cuti Bersama Wafat Yesus Kristus', 'bersama'],
  ['2027-03-26', 'Wafat Yesus Kristus', 'nasional'],
  ['2027-03-28', 'Kebangkitan Yesus Kristus (Paskah)', 'nasional'],
  ['2027-05-01', 'Hari Buruh Internasional', 'nasional'],
  ['2027-05-06', 'Kenaikan Yesus Kristus', 'nasional'],
  ['2027-05-17', 'Iduladha 1448 H', 'nasional'],
  ['2027-05-18', 'Cuti Bersama Iduladha 1448 H', 'bersama'],
  ['2027-05-19', 'Cuti Bersama Hari Raya Waisak 2571 BE', 'bersama'],
  ['2027-05-20', 'Hari Raya Waisak 2571 BE', 'nasional'],
  ['2027-06-01', 'Hari Lahir Pancasila', 'nasional'],
  ['2027-06-06', 'Tahun Baru Islam 1449 H', 'nasional'],
  ['2027-08-15', 'Maulid Nabi Muhammad SAW', 'nasional'],
  ['2027-08-17', 'Proklamasi Kemerdekaan RI', 'nasional'],
  ['2027-12-24', 'Cuti Bersama Natal', 'bersama'],
  ['2027-12-25', 'Kelahiran Yesus Kristus (Natal)', 'nasional'],
  ['2027-12-26', 'Isra Mikraj Nabi Muhammad SAW', 'nasional']
];

// cuti.mulai: titik awal periode jatah per karyawan (diisi saat admin mereset); cuti.log: riwayat reset dan perubahan pengaturan jatah.
let hr = { holidays: [], removedHolidays: [], settings: { cutiBersamaLibur: false, cutiJatah: CUTI_JATAH, cutiPotong: CUTI_JENIS.slice() }, requests: [], deleted: [], cuti: { mulai: {}, jatah: {}, log: [] } };

/* -- tanggal dan jam (tanggal 'YYYY-MM-DD' dihitung dalam UTC agar tidak terpengaruh zona waktu komputer) -- */
function isoOk(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s + 'T00:00:00Z');
  return !isNaN(d) && d.toISOString().slice(0, 10) === s;
}
function needDate(s, label) {
  s = String(s || '').trim();
  if (!isoOk(s)) throw userError(label + ' belum diisi atau tidak valid.');
  const y = +s.slice(0, 4);
  if (y < 2020 || y > 2100) throw userError(label + ' di luar rentang yang wajar.');
  return s;
}
function dowOf(iso) { return new Date(iso + 'T00:00:00Z').getUTCDay(); }
function addDays(iso, n) { const d = new Date(iso + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function daysBetween(a, b) { return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400000); }
function todayIso() { if (/^\d{4}-\d{2}-\d{2}$/.test(process.env.RMCEK_TODAY || '')) return process.env.RMCEK_TODAY; const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
function dmy(iso) { const a = iso.split('-'); return a[2] + '/' + a[1] + '/' + a[0]; }
function dayDesc(iso) { return DAY_NAMES[dowOf(iso)] + ', ' + dmy(iso); }
function toMin(s) { const m = /^([01]\d|2[0-3]):([0-5]\d)$/.exec(String(s || '')); return m ? (+m[1]) * 60 + (+m[2]) : -1; }
function clock(min) { return String(Math.floor(min / 60)).padStart(2, '0') + '.' + String(min % 60).padStart(2, '0'); }
function jamText(min) { return String(Math.round(min / 60 * 100) / 100).replace('.', ','); }          // 150 menit -> "2,5" (jam desimal)
function minText(min) { const h = Math.floor(min / 60), m = min % 60; return (h ? h + ' jam' : '') + (h && m ? ' ' : '') + (m || !h ? m + ' menit' : ''); }
function shiftWin(n) { return { s: toMin(SHIFTS[n].start), e: toMin(SHIFTS[n].end), label: 'Shift ' + n }; }
function isActive(r) { return r.status === 'pending' || r.status === 'approved'; }

/* -- hari libur -- */
function holidayOn(date) {
  const h = hr.holidays.find(x => x.date === date);
  if (!h) return null;
  if (h.jenis === 'bersama' && !hr.settings.cutiBersamaLibur) return null;   // cuti bersama dihitung libur hanya bila admin menyalakannya
  return h;
}
function isWorkDay(kerja, date) { return KERJA[kerja].days.includes(dowOf(date)) && !holidayOn(date); }
function notWorkDay(kerja, date) {
  const h = holidayOn(date);
  return dayDesc(date) + ' bukan hari kerja ' + KERJA[kerja].label + ' (' + (h ? 'tanggal merah: ' + h.nama : 'hari kerja ' + KERJA[kerja].hari) + ').';
}
function missingYears(dates) {
  const ys = Array.from(new Set(dates.map(d => d.slice(0, 4))));
  return ys.filter(y => !hr.holidays.some(h => h.date.startsWith(y + '-')));
}

/* -- penyimpanan -- */
function backupDaily(file, prefix) {
  try {
    if (!fs.existsSync(file)) return;
    const dir = path.join(DATA_DIR, 'backup');
    fs.mkdirSync(dir, { recursive: true });
    const d = new Date();
    const stamp = d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0');
    const dest = path.join(dir, prefix + '-' + stamp + '.json');
    if (!fs.existsSync(dest)) fs.copyFileSync(file, dest);                  // keadaan sebelum perubahan pertama hari itu
    const re = new RegExp('^' + prefix + '-\\d{8}\\.json$');
    fs.readdirSync(dir).filter(f => re.test(f)).sort().slice(0, -30).forEach(f => fs.unlinkSync(path.join(dir, f)));
  } catch (_) { /* cadangan bersifat tambahan */ }
}
function saveHr() {
  backupDaily(HR_FILE, 'pengajuan');
  const tmp = HR_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(hr, null, 1));
  fs.renameSync(tmp, HR_FILE);
}
function loadHr() {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  if (fs.existsSync(HR_FILE)) {
    try {
      const d = readJsonFile(HR_FILE);
      hr.holidays = Array.isArray(d.holidays) ? d.holidays.filter(h => h && isoOk(String(h.date))) : [];
      hr.removedHolidays = Array.isArray(d.removedHolidays) ? d.removedHolidays.map(String) : [];
      hr.requests = Array.isArray(d.requests) ? d.requests.filter(r => r && r.id) : [];
      hr.settings = Object.assign({ cutiBersamaLibur: false, cutiJatah: CUTI_JATAH, cutiPotong: CUTI_JENIS.slice() }, d.settings || {});
      const jt = Number(hr.settings.cutiJatah);
      hr.settings.cutiJatah = Number.isInteger(jt) && jt >= 1 && jt <= CUTI_JATAH_MAX ? jt : CUTI_JATAH;
      hr.settings.cutiPotong = Array.isArray(hr.settings.cutiPotong) ? CUTI_JENIS.filter(x => hr.settings.cutiPotong.includes(x)) : CUTI_JENIS.slice();
      const dc = d.cuti && typeof d.cuti === 'object' ? d.cuti : {};          // berkas dari versi sebelum ada jatah cuti tidak punya bagian ini
      hr.cuti = { mulai: {}, jatah: {}, log: Array.isArray(dc.log) ? dc.log.filter(x => x && x.at).slice(-300) : [] };
      Object.keys(dc.mulai || {}).forEach(k => { if (isoOk(String(dc.mulai[k]))) hr.cuti.mulai[k] = String(dc.mulai[k]); });
      Object.keys(dc.jatah || {}).forEach(k => {                               // jatah khusus per akun (menimpa jatah standar); berkas lama tidak punya bagian ini
        const v = dc.jatah[k];
        if (/^[a-z0-9_]+$/.test(k) && Number.isInteger(v) && v >= 0 && v <= CUTI_JATAH_MAX) hr.cuti.jatah[k] = v;
      });
      hr.deleted = Array.isArray(d.deleted) ? d.deleted.filter(x => x && /^[a-z0-9_]+$/.test(String(x.u)) && x.at).map(x => ({
        u: String(x.u), name: clip(x.name, 100), title: clip(x.title, 60), role: peranOf(x.role), kerja: x.kerja === 'office' || x.kerja === 'shift' ? x.kerja : '',
        at: Number(x.at), by: clip(x.by, 100), batal: Number(x.batal) || 0 })) : [];
      backupDaily(HR_FILE, 'pengajuan');
    } catch (e) {
      const bad = HR_FILE + '.rusak-' + Date.now();
      try { fs.copyFileSync(HR_FILE, bad); } catch (_) { /* abaikan */ }
      console.error('data/pengajuan.json rusak, salinannya disimpan di ' + bad + '. Mulai dari data kosong; ambil cadangan di data/backup (pengajuan-TANGGAL.json) bila perlu.');
    }
  }
  // Libur bawaan yang belum ada ditambahkan (kecuali yang sengaja dihapus admin).
  let changed = !fs.existsSync(HR_FILE);
  LIBUR_BAWAAN.forEach(([date, nama, jenis]) => {
    if (hr.holidays.some(h => h.date === date) || hr.removedHolidays.includes(date)) return;
    hr.holidays.push({ date, nama, jenis, bawaan: true });
    changed = true;
  });
  if (changed) { try { saveHr(); } catch (e) { console.error('data/pengajuan.json gagal disimpan: ' + e.message); } }
}

/* -- jatah cuti: 12 hari kerja per periode 12 bulan -- */
function addYears(iso, n) {
  const y = +iso.slice(0, 4) + n, m = +iso.slice(5, 7), d = +iso.slice(8, 10);
  const last = new Date(Date.UTC(y, m, 0)).getUTCDate();                    // 29 Februari di tahun biasa jatuh pada 28 Februari
  return String(y).padStart(4, '0') + '-' + String(m).padStart(2, '0') + '-' + String(Math.min(d, last)).padStart(2, '0');
}
// Periode jatah yang memuat tanggal itu (akhir periode eksklusif). Tanpa titik mulai (bawaan) = tahun kalender.
// Setelah admin mereset, periode dihitung 12 bulan demi 12 bulan dari tanggal mulai yang dipilih dan bergulir sendiri.
function cutiPeriod(u, date) {
  const a = hr.cuti.mulai[u];
  if (!a) { const y = +date.slice(0, 4); return { start: y + '-01-01', end: (y + 1) + '-01-01' }; }
  let k = +date.slice(0, 4) - +a.slice(0, 4);
  while (addYears(a, k) > date) k--;
  while (addYears(a, k + 1) <= date) k++;
  return { start: addYears(a, k), end: addYears(a, k + 1) };
}
// Jatah satu akun: jatah khusus bila admin mengaturnya, kalau tidak jatah standar (Pengaturan jatah di menu Cuti).
function jatahOf(u) { const v = hr.cuti.jatah[u]; return Number.isInteger(v) ? v : hr.settings.cutiJatah; }
// Yang menunggu persetujuan ikut dihitung agar jatah tidak terlampaui; ditolak atau dibatalkan membebaskan jatah.
function cutiUsage(u, per) {
  let used = 0, pend = 0;
  hr.requests.forEach(r => {
    if (r.u !== u || r.type !== 'cuti' || !isActive(r) || !hr.settings.cutiPotong.includes(r.jenis)) return;
    const n = (r.dates || []).filter(d => d >= per.start && d < per.end).length;
    if (r.status === 'approved') used += n; else pend += n;
  });
  return { used, pend, sisa: jatahOf(u) - used - pend };
}
function cutiInfo(u, date) {
  const per = cutiPeriod(u, date);
  return Object.assign({ u, mulai: hr.cuti.mulai[u] || '', start: per.start, end: addDays(per.end, -1), jatah: jatahOf(u), khusus: Object.prototype.hasOwnProperty.call(hr.cuti.jatah, u) }, cutiUsage(u, per));
}
function periodText(per) { return dmy(per.start) + ' – ' + dmy(addDays(per.end, -1)); }
function cutiLog(by, entry) {
  hr.cuti.log.push(Object.assign({ at: Date.now(), by }, entry));
  if (hr.cuti.log.length > 300) hr.cuti.log = hr.cuti.log.slice(-300);
}
function resetCuti(me, b) {
  const today = todayIso();
  const mulai = b.mulai ? needDate(b.mulai, 'Tanggal mulai periode baru') : today;
  if (mulai > today) throw userError('Tanggal mulai periode baru tidak boleh di masa depan.');
  const note = clip(b.note, 300);
  let targets;
  if (b.all === true) targets = staffUsers();
  else {
    const t = users.find(x => x.u === String(b.u || ''));
    if (!t) throw userError('Karyawan tidak ditemukan.', 404);
    if (t.role === 'perawat') throw userError('Akun Perawat tidak memakai izin, cuti, dan lembur.');
    targets = [t];
  }
  targets.forEach(t => {
    const before = cutiInfo(t.u, today);
    hr.cuti.mulai[t.u] = mulai;
    cutiLog(me.name, { act: 'reset', u: t.u, name: t.name, mulai, note, before: { start: before.start, end: before.end, used: before.used, pend: before.pend } });
  });
  saveHr();
}
// Jatah cuti per akun: {u, jatah: 0..60} memberi jatah khusus; {u, jatah: null} mengembalikan akun itu ke jatah standar.
function setCutiJatah(me, b) {
  const t = users.find(x => x.u === String(b.u || ''));
  if (!t) throw userError('Akun tidak ditemukan.', 404);
  if (t.role === 'perawat') throw userError('Akun Perawat tidak memakai izin, cuti, dan lembur.');
  let jt = null;
  const raw = typeof b.jatah === 'string' ? b.jatah.trim() : b.jatah;
  if (raw !== null && raw !== undefined && raw !== '') {                    // kosong = kembali ke jatah standar
    const j = typeof raw === 'number' ? raw : /^\d{1,3}$/.test(raw) && typeof raw === 'string' ? Number(raw) : NaN;   // hanya angka atau teks angka; larik, objek, true ditolak
    if (!Number.isInteger(j) || j < 0 || j > CUTI_JATAH_MAX) throw userError('Jatah cuti harus bilangan bulat 0 sampai ' + CUTI_JATAH_MAX + ' hari.');
    jt = j;
  }
  const had = Object.prototype.hasOwnProperty.call(hr.cuti.jatah, t.u), before = jatahOf(t.u);
  if ((had ? hr.cuti.jatah[t.u] : null) === jt) return;                      // tidak ada yang berubah
  if (jt === null) delete hr.cuti.jatah[t.u]; else hr.cuti.jatah[t.u] = jt;
  cutiLog(me.name, { act: 'jatah', u: t.u, name: t.name, before, after: jatahOf(t.u), khusus: jt !== null, note: clip(b.note, 300) });
  saveHr();
}
function updateSettings(me, b) {
  const s = hr.settings, changes = [];
  let jatah = s.cutiJatah, potong = s.cutiPotong, libur = s.cutiBersamaLibur;
  if (typeof b.cutiBersamaLibur === 'boolean') libur = b.cutiBersamaLibur;
  if (b.cutiJatah !== undefined) {
    const j = Number(b.cutiJatah);
    if (!Number.isInteger(j) || j < 1 || j > CUTI_JATAH_MAX) throw userError('Jatah cuti harus bilangan bulat 1 sampai ' + CUTI_JATAH_MAX + ' hari.');
    jatah = j;
  }
  if (b.cutiPotong !== undefined) {
    if (!Array.isArray(b.cutiPotong) || b.cutiPotong.some(x => !CUTI_JENIS.includes(x))) throw userError('Jenis cuti tidak dikenal.');
    potong = CUTI_JENIS.filter(x => b.cutiPotong.includes(x));
  }
  if (jatah !== s.cutiJatah) changes.push('Jatah cuti ' + s.cutiJatah + ' → ' + jatah + ' hari');
  if (potong.join('|') !== s.cutiPotong.join('|')) changes.push('Jenis cuti yang memotong jatah: ' + (potong.length ? potong.join(', ') : 'tidak ada'));
  s.cutiBersamaLibur = libur; s.cutiJatah = jatah; s.cutiPotong = potong;       // semua divalidasi dulu, baru diubah
  if (changes.length) cutiLog(me.name, { act: 'pengaturan', note: changes.join('. ') });
  saveHr();
}

/* -- validasi dan perhitungan: satu sumber untuk pratinjau (check) dan penyimpanan (requests) -- */
function evaluate(user, b) {
  const kerja = user.kerja;
  if (!KERJA[kerja]) throw userError('Jenis jam kerja akun ini belum diatur. Minta admin (Kepala Rekam Medis) mengisinya di menu Akun.');
  const type = String(b.type || '');
  const today = todayIso();
  const warnings = [];
  const mine = hr.requests.filter(r => r.u === user.u && isActive(r));
  const rec = { type, u: user.u, name: user.name, kerja };
  let text, dates;

  if (type === 'izin') {
    const date = needDate(b.date, 'Tanggal izin');
    if (!isWorkDay(kerja, date)) throw userError(notWorkDay(kerja, date));
    const s = toMin(b.start), e = toMin(b.end);
    if (s < 0 || e < 0) throw userError('Isi jam mulai dan jam selesai izin.');
    let win, shift = null;
    if (kerja === 'office') win = { s: toMin(OFFICE_START), e: toMin(OFFICE_END), label: 'jam kerja Office Hour' };
    else {
      shift = Number(b.shift);
      if (!SHIFTS[shift]) throw userError('Pilih shift tempat Anda izin.');
      win = shiftWin(shift);
    }
    if (e <= s) throw userError('Jam selesai harus setelah jam mulai.');
    const min = e - s;
    if (min > IZIN_MAX_MIN) throw userError('Izin maksimal 4 jam, dihitung dari jam mulai izin. Yang diajukan ' + minText(min) + '; bila mulai ' + clock(s) + ', paling lambat selesai ' + clock(Math.min(s + IZIN_MAX_MIN, win.e)) + '.');
    if (s < win.s || e > win.e) throw userError('Jam izin harus berada di dalam ' + win.label + ' (' + clock(win.s) + '–' + clock(win.e) + ').');
    const cuti = mine.find(r => r.type === 'cuti' && (r.dates || []).includes(date));
    if (cuti) throw userError('Pada ' + dayDesc(date) + ' Anda sudah punya pengajuan cuti (' + dmy(cuti.from) + ' – ' + dmy(cuti.to) + ').');
    const clash = mine.find(r => r.type === 'izin' && r.date === date && toMin(r.start) < e && s < toMin(r.end));
    if (clash) throw userError('Bertabrakan dengan izin lain pada hari itu (' + clock(toMin(clash.start)) + '–' + clock(toMin(clash.end)) + ').');
    if (date < today) warnings.push('Tanggal izin sudah lewat. Ini dicatat sebagai pengajuan susulan.');
    dates = [date];
    Object.assign(rec, { date, start: b.start, end: b.end, minutes: min, shift });
    text = 'Izin ' + minText(min) + ', ' + clock(s) + '–' + clock(e) + (shift ? ' (' + win.label + ')' : '') + ' · ' + dayDesc(date);

  } else if (type === 'cuti') {
    const from = needDate(b.from, 'Tanggal mulai cuti');
    const to = b.to ? needDate(b.to, 'Tanggal selesai cuti') : from;
    if (to < from) throw userError('Tanggal selesai cuti tidak boleh sebelum tanggal mulai.');
    const span = daysBetween(from, to) + 1;
    if (span > CUTI_MAX_SPAN) throw userError('Satu pengajuan cuti maksimal ' + CUTI_MAX_SPAN + ' hari kalender. Pecah menjadi beberapa pengajuan.');
    const jenis = CUTI_JENIS.includes(b.jenis) ? b.jenis : '';
    if (!jenis) throw userError('Pilih jenis cuti.');
    dates = [];
    for (let d = from; d <= to; d = addDays(d, 1)) if (isWorkDay(kerja, d)) dates.push(d);
    if (!dates.length) throw userError('Semua tanggal yang dipilih adalah tanggal merah atau hari tidak kerja (' + KERJA[kerja].hari + '), jadi tidak ada hari cuti yang dihitung.');
    for (const r of mine) {
      if (r.type === 'cuti' && (r.dates || []).some(d => dates.includes(d))) throw userError('Bertabrakan dengan pengajuan cuti lain (' + dmy(r.from) + ' – ' + dmy(r.to) + ').');
      if ((r.type === 'izin' || r.type === 'lembur') && dates.includes(r.date)) throw userError('Pada ' + dayDesc(r.date) + ' Anda sudah punya pengajuan ' + r.type + '. Batalkan dulu pengajuan itu bila ingin cuti di tanggal tersebut.');
    }
    let jatahText = ' · Jenis cuti ini tidak memotong jatah.';
    if (hr.settings.cutiPotong.includes(jenis)) {          // jatah: dicek per periode, karena satu pengajuan bisa melintasi pergantian periode
      const groups = new Map(), parts = [];
      dates.forEach(d => { const per = cutiPeriod(user.u, d), g = groups.get(per.start) || { per, n: 0 }; g.n++; groups.set(per.start, g); });
      for (const g of groups.values()) {
        const us = cutiUsage(user.u, g.per);
        if (g.n > us.sisa) {
          throw userError('Jatah cuti tidak cukup. Jatah ' + jatahOf(user.u) + ' hari kerja untuk periode ' + periodText(g.per) + ': terpakai ' + us.used +
            (us.pend ? ', menunggu persetujuan ' + us.pend : '') + ', sisa ' + Math.max(0, us.sisa) + ' hari, sedangkan yang diajukan ' + g.n + ' hari pada periode itu.' +
            (user.role === 'admin' ? '' : ' Hubungi Kepala Rekam Medis bila jatah perlu diatur ulang.'));
        }
        parts.push((groups.size > 1 ? periodText(g.per) + ': ' : '') + (us.sisa - g.n) + ' hari');
      }
      jatahText = ' · Sisa jatah setelah ini: ' + parts.join('; ') + '.';
    }
    if (from < today) warnings.push('Tanggal mulai cuti sudah lewat. Ini dicatat sebagai pengajuan susulan.');
    const skipped = span - dates.length;
    Object.assign(rec, { jenis, from, to, dates, days: dates.length });
    text = jenis + ': ' + dates.length + ' hari kerja, ' + dmy(from) + (to !== from ? ' – ' + dmy(to) : '') + (skipped ? ' (' + skipped + ' hari akhir pekan / tanggal merah tidak dihitung)' : '') + jatahText;

  } else if (type === 'lembur') {
    const date = needDate(b.date, 'Tanggal lembur');
    const cuti = mine.find(r => r.type === 'cuti' && (r.dates || []).includes(date));
    if (cuti) throw userError('Pada ' + dayDesc(date) + ' Anda sedang cuti (' + dmy(cuti.from) + ' – ' + dmy(cuti.to) + ').');
    // Lembur boleh di tanggal mana pun (Office Hour maupun Shifting), termasuk Sabtu, Minggu, dan tanggal merah.
    // Jam mulai dan jam selesai diisi sendiri (Office Hour dan Shifting); total jam dihitung dari keduanya.
    const s = toMin(b.start), e0 = toMin(b.end), next = b.nextDay === true || b.nextDay === 'true' || b.nextDay === 1 || b.nextDay === '1';
    if (s < 0) throw userError('Isi jam mulai lembur.');
    if (e0 < 0) throw userError('Isi jam selesai lembur.');
    const e = next ? e0 + 1440 : e0, min = e - s;
    if (!next && e0 <= s) throw userError('Jam selesai harus setelah jam mulai. Bila lembur selesai lewat tengah malam, centang "Selesai di hari berikutnya".');
    if (next && (min <= 0 || min >= 1440)) throw userError('Untuk lembur yang selesai di hari berikutnya, jam selesai harus lebih awal dari jam mulai (lamanya kurang dari 24 jam).');
    const dayAbs = d => daysBetween('1970-01-01', d) * 1440, a0 = dayAbs(date) + s, a1 = dayAbs(date) + e;
    const clash = mine.find(r => {                       // termasuk data lama (1 shift) dan lembur yang melewati tengah malam
      if (r.type !== 'lembur') return false;
      const rs = toMin(r.start), re = toMin(r.end);
      if (rs < 0 || re < 0) return false;
      const b0 = dayAbs(r.date) + rs, b1 = dayAbs(r.date) + re + (r.nextDay ? 1440 : 0);
      return a0 < b1 && b0 < a1;
    });
    if (clash) throw userError('Bertabrakan dengan lembur lain pada ' + dayDesc(clash.date) + ', ' + clock(toMin(clash.start)) + '–' + clock(toMin(clash.end)) + (clash.nextDay ? ' (hari berikutnya)' : '') + '.');
    if (min > 720) warnings.push('Total lembur lebih dari 12 jam. Pastikan jam mulai dan jam selesai sudah benar.');
    Object.assign(rec, { date, start: b.start, end: b.end, nextDay: next, minutes: min, unit: 'jam', shift: null });
    text = 'Total lembur ' + minText(min) + (min % 60 ? ' (' + jamText(min) + ' jam)' : '') + ', ' + clock(s) + '–' + clock(e0) + (next ? ' (selesai hari berikutnya)' : '') + ' · ' + dayDesc(date);
    if (date < today) warnings.push('Tanggal lembur sudah lewat. Ini dicatat sebagai pengajuan susulan.');
    dates = [date];

  } else {
    throw userError('Jenis pengajuan tidak dikenal.');
  }
  if (type !== 'lembur') missingYears(dates).forEach(y => warnings.push('Daftar hari libur tahun ' + y + ' belum diisi, jadi tanggal merah di tahun itu belum diperhitungkan. Admin dapat menambahkannya di menu Hari Libur.'));
  return { rec, summary: { text }, warnings };
}

function createRequest(user, b) {
  const ev = evaluate(user, b);
  const reason = clip(b.reason, 300);
  if (reason.length < 3) throw userError('Alasan atau keterangan wajib diisi.');
  const t = Date.now();
  const rec = Object.assign({ id: newId(), status: 'pending', createdAt: t, reason, log: [{ at: t, by: user.name, act: 'diajukan' }] }, ev.rec);
  if (user.role === 'admin') {                         // tidak ada atasan di atas admin: disetujui otomatis dan tercatat
    rec.status = 'approved'; rec.decidedBy = user.name; rec.decidedAt = t; rec.note = 'Disetujui otomatis (pengaju adalah penyetuju).';
    rec.log.push({ at: t, by: user.name, act: 'disetujui', note: rec.note });
  }
  hr.requests.push(rec);
  saveHr();
  return rec;
}

function decideRequest(me, id, act, note) {
  const r = hr.requests.find(x => x.id === id);
  if (!r) throw userError('Pengajuan tidak ditemukan.', 404);
  note = clip(note, 300);
  if (act === 'approve' || act === 'reject') {
    if (me.role !== 'admin') throw userError('Hanya admin (Kepala Rekam Medis) yang boleh menyetujui atau menolak.', 403);
    if (r.status !== 'pending') throw userError('Pengajuan ini sudah diproses.', 409);
    if (act === 'reject' && note.length < 3) throw userError('Tulis alasan penolakan agar pengaju tahu sebabnya.');
    r.status = act === 'approve' ? 'approved' : 'rejected';
  } else {
    if (me.role === 'admin') {
      if (!isActive(r)) throw userError('Pengajuan ini sudah tidak aktif.', 409);
    } else if (r.u === me.u) {
      if (r.status !== 'pending') throw userError('Pengajuan yang sudah diproses hanya bisa dibatalkan oleh admin.', 409);
    } else {
      throw userError('Anda hanya bisa membatalkan pengajuan sendiri.', 403);
    }
    r.status = 'cancelled';
  }
  const t = Date.now();
  r.decidedBy = me.name; r.decidedAt = t; r.note = note;
  r.log.push({ at: t, by: me.name, act: { approve: 'disetujui', reject: 'ditolak', cancel: 'dibatalkan' }[act], note });
  saveHr();
}

function hrPayload(me) {
  const admin = me.role === 'admin';
  const people = (admin ? staffUsers() : [me]).map(u => ({ u: u.u, name: u.name, title: u.title, kerja: u.kerja || '' }));
  const requests = admin ? hr.requests : hr.requests.filter(r => r.u === me.u);
  const today = todayIso();
  return {
    ok: true, today, now: Date.now(),
    me: { u: me.u, kerja: me.kerja || '' },
    rules: { kerja: KERJA, shifts: SHIFTS, izinMaxMin: IZIN_MAX_MIN, cutiJenis: CUTI_JENIS, cutiMaxSpan: CUTI_MAX_SPAN, cutiJatahMax: CUTI_JATAH_MAX },
    requests, people,
    holidays: hr.holidays.slice().sort((a, b) => a.date < b.date ? -1 : 1),
    settings: hr.settings,
    cuti: {                                                  // jatah periode berjalan; admin melihat semua karyawan dan riwayat reset
      people: (admin ? staffUsers() : [me]).map(u => Object.assign({ name: u.name }, cutiInfo(u.u, today))),
      log: admin ? hr.cuti.log.slice(-40).reverse() : []
    }
  };
}

/* ------------------------------------------------------------ jadwal masuk */

/*
 * Jadwal Masuk bulanan (menu Akun > Jadwal Masuk). Dihitung otomatis dari aturan Kepala Rekam Medis; semua akun boleh melihat,
 * hanya admin yang boleh mengubah.
 *
 *  - Staf Shifting (Senin-Sabtu). Shift: Pagi 07.00-14.00 | Middle 09.00-16.00 | Siang 14.00-21.00 (jam dapat diatur admin).
 *      3 staf masuk -> 1 Pagi, 1 Middle, 1 Siang.
 *      2 staf masuk -> Pagi dan Siang (satu staf cuti / event).
 *      1 staf masuk -> satu orang "Pagi dan Siang" (dua staf cuti / event).
 *      Tanggal merah (libur nasional / libur khusus RS) -> semua Libur. Cuti bersama bukan libur, kecuali admin menyalakannya di Rekap & Libur.
 *      Aturan tetap (bawaan: Isnandar Passawa setiap Jumat = Siang) dapat dinyalakan / dimatikan admin.
 *  - Staf Office Hour (Senin-Jumat): selalu Pagi, 08.00-21.00 (jam dapat diatur admin).
 *  - Cuti diambil dari menu Cuti (hanya yang sudah disetujui). Event, Libur pengganti, dan penetapan shift manual dicatat admin;
 *    penetapan manual tidak merusak hari itu: staf lain disusun ulang di sekitarnya.
 *  - Rotasi: urutan Pagi -> Middle -> Siang bergeser tiap minggu (nomor minggu global, jadi tersambung antar bulan dan adil tanpa data lama).
 *    Bila ada yang tidak masuk, penyusun memilih pembagian yang paling dekat dengan rotasi minggu itu; seri dipecah oleh jumlah shift yang
 *    sudah dijalani bulan itu.
 *  - Bulan yang sudah lewat dikunci (disalin sebagai hasil akhir) agar riwayat tidak berubah bila nanti staf pindah jenis jam kerja.
 *    Cuti susulan yang disetujui kemudian tetap tampil sebagai Cuti.
 * Data: data/jadwal.json (cadangan harian di data/backup/). Tidak dikirim ke Google Sheets.
 */
const JD_FILE = path.join(DATA_DIR, 'jadwal.json');
const JD_FIRST = '2026-11', JD_LAST = '2027-12';           // rentang bulan yang tersedia
const JD_EPOCH = '2026-01-05';                              // Senin; acuan nomor minggu untuk rotasi
const JD_LOG_MAX = 300, JD_PIN_MAX = 20, JD_NOTE_MAX = 60;
const JD_LABEL = { P: 'Pagi', M: 'Middle', S: 'Siang', PS: 'Pagi dan Siang', L: 'Libur', C: 'Cuti', E: 'Event' };
const JD_SET_SHIFT = ['P', 'M', 'S', 'PS', 'L', 'E'];      // pilihan admin per sel, staf Shifting
const JD_SET_OFFICE = ['P', 'L', 'E'];                      // pilihan admin per sel, staf Office Hour
const JD_JAM_BAWAAN = { P: ['07:00', '14:00'], M: ['09:00', '16:00'], S: ['14:00', '21:00'], O: ['08:00', '21:00'] };
const JD_ORDER_BAWAAN = ['isnandar', 'arif', 'felisha'];
const JD_KERJA_AWAL = { mulya: 'office', ranny: 'office', arif: 'shift', isnandar: 'shift', felisha: 'shift' };
const JD_BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const jdPinBawaan = () => ({ id: 'isnandar-jumat', u: 'isnandar', dow: 5, code: 'S', on: true });

let jd = { order: JD_ORDER_BAWAAN.slice(), pins: [jdPinBawaan()], jam: JSON.parse(JSON.stringify(JD_JAM_BAWAAN)), cells: {}, frozen: {}, log: [] };

/* -- mesin penyusun (fungsi murni: semua masukan lewat parameter, agar mudah diuji) -- */
// Komposisi shift untuk k staf yang masuk.
function jdPattern(k) {
  if (k <= 0) return [];
  if (k === 1) return ['PS'];
  if (k === 2) return ['P', 'S'];
  const out = ['P', 'M', 'S'], extra = ['P', 'S', 'M'];
  for (let i = 3; i < k; i++) out.push(extra[(i - 3) % 3]);
  return out;
}
function jdWeek(date) { return Math.floor(daysBetween(JD_EPOCH, date) / 7); }
const JD_POS = { P: 0, M: 1, S: 2 };
// Shift "bawaan rotasi" untuk staf ke-idx pada minggu itu.
function jdPrefSlot(idx, week, kAll) {
  const pat = jdPattern(kAll);
  if (!pat.length) return 'P';
  const c = pat[(((idx + week) % pat.length) + pat.length) % pat.length];
  return c === 'PS' ? 'P' : c;
}
// Cocokkan orang dengan slot shift dengan biaya total terkecil. Seri: urutan pertama yang ditemukan (deterministik).
function jdAssign(ids, slots, cost) {
  const n = ids.length;
  if (!n) return [];
  if (n > 7) {                                               // daftar staf sangat besar: rakus agar tetap cepat
    const left = slots.slice(), out = [];
    ids.forEach(u => {
      let bi = 0, bc = Infinity;
      left.forEach((c, i) => { const v = cost(u, c); if (v < bc) { bc = v; bi = i; } });
      out.push(left.splice(bi, 1)[0]);
    });
    return out;
  }
  let best = null, bestCost = Infinity;
  const used = new Array(n).fill(false), cur = new Array(n);
  (function rec(i, acc) {
    if (acc >= bestCost) return;
    if (i === n) { bestCost = acc; best = cur.slice(); return; }
    for (let j = 0; j < n; j++) {
      if (used[j]) continue;
      used[j] = true; cur[i] = slots[j];
      rec(i + 1, acc + cost(ids[i], slots[j]));
      used[j] = false;
    }
  })(0, 0);
  return best;
}
// Satu hari kerja Shifting. o: { staff:[{u,idx}], kAll, week, dow, gone:{u:'C'|'E'|'L'}, fixed:{u:kode}, pins:[{id,u,dow,code}], cnt:{u:{P,M,S}} }
function jdPlanDay(o) {
  const codes = {}, why = {}, skipped = [], A = [];
  o.staff.forEach(s => {
    const g = o.gone[s.u];
    if (g) { codes[s.u] = g; why[s.u] = g === 'C' ? 'cuti' : g === 'E' ? 'event' : 'libur'; } else A.push(s);
  });
  const k = A.length;
  if (!k) return { codes, why, skipped };
  const T = jdPattern(k);
  const take = c => { const i = T.indexOf(c); if (i < 0) return false; T.splice(i, 1); return true; };
  A.forEach(s => { const c = o.fixed[s.u]; if (c) { codes[s.u] = c; why[s.u] = 'man'; take(c); } });     // penetapan admin menempati slotnya lebih dulu
  (o.pins || []).forEach(p => {                                                                           // lalu aturan tetap
    const s = A.find(x => x.u === p.u);
    if (!s || codes[s.u] || p.dow !== o.dow || k === 1) return;                                           // satu-satunya yang masuk memang Pagi dan Siang
    if (take(p.code)) { codes[s.u] = p.code; why[s.u] = 'pin'; } else skipped.push(p.id);
  });
  const rest = A.filter(s => !codes[s.u]);
  while (T.length > rest.length) { const i = T.indexOf('M'); T.splice(i >= 0 ? i : T.length - 1, 1); }     // hanya terjadi bila penetapan manual tidak sesuai komposisi
  const pref = s => jdPrefSlot(s.idx, o.week, o.kAll);
  const got = jdAssign(rest.map(s => s.u), T, (u, c) => {
    if (c === 'PS') return 0;
    const s = rest.find(x => x.u === u);
    return 100 * Math.abs(JD_POS[pref(s)] - JD_POS[c]) + ((o.cnt[u] && o.cnt[u][c]) || 0);
  });
  rest.forEach((s, i) => { codes[s.u] = got[i]; why[s.u] = got[i] === pref(s) ? 'rot' : 'adj'; });
  return { codes, why, skipped };
}
// Satu bulan. ctx: { shift:[{u}], office:[{u}], hol(date)->{nama,jenis}|null, cuti(u,date)->bool, cells:{date:{u:{c,n}}}, pins:[{id,u,dow,code}] }
function jdPlanMonth(ym, ctx) {
  const nd = new Date(Date.UTC(+ym.slice(0, 4), +ym.slice(5, 7), 0)).getUTCDate();
  const days = [], rows = {}, cnt = {}, kAll = ctx.shift.length;
  ctx.shift.concat(ctx.office).forEach(s => { rows[s.u] = {}; });
  ctx.shift.forEach(s => { cnt[s.u] = { P: 0, M: 0, S: 0 }; });
  const staffIdx = ctx.shift.map((s, i) => ({ u: s.u, idx: i }));
  for (let d = 1; d <= nd; d++) {
    const date = ym + '-' + String(d).padStart(2, '0'), dow = dowOf(date), hol = ctx.hol(date);
    const cd = (ctx.cells && ctx.cells[date]) || {};
    const ws = dow >= 1 && dow <= 6, wo = dow >= 1 && dow <= 5;
    const put = (u, c, w, extra) => { rows[u][date] = Object.assign({ c, w, m: 0, n: '' }, extra || {}); };
    const day = { date, dow, hol: hol ? { nama: hol.nama, jenis: hol.jenis } : null, ws, wo, skip: [] };
    if (!ws) ctx.shift.forEach(s => put(s.u, '', ''));
    else if (hol) ctx.shift.forEach(s => put(s.u, 'L', 'hol'));
    else {
      const gone = {}, fixed = {};
      ctx.shift.forEach(s => {
        const c = cd[s.u];
        if (ctx.cuti(s.u, date)) gone[s.u] = 'C';
        else if (c && (c.c === 'E' || c.c === 'L')) gone[s.u] = c.c;
        else if (c && JD_SET_SHIFT.indexOf(c.c) >= 0) fixed[s.u] = c.c;
      });
      const r = jdPlanDay({ staff: staffIdx, kAll, week: jdWeek(date), dow, gone, fixed, pins: ctx.pins || [], cnt });
      day.skip = r.skipped;
      ctx.shift.forEach(s => {
        const c = cd[s.u], code = r.codes[s.u], man = c && r.why[s.u] !== 'cuti' ? 1 : 0;
        put(s.u, code, r.why[s.u], { m: man, n: man ? c.n || '' : '' });
        if (code === 'P' || code === 'M' || code === 'S') cnt[s.u][code]++;
        else if (code === 'PS') { cnt[s.u].P++; cnt[s.u].S++; }
      });
    }
    ctx.office.forEach(s => {
      const c = cd[s.u];
      if (!wo) put(s.u, '', '');
      else if (hol) put(s.u, 'L', 'hol');
      else if (ctx.cuti(s.u, date)) put(s.u, 'C', 'cuti');
      else if (c && (c.c === 'E' || c.c === 'L')) put(s.u, c.c, c.c === 'E' ? 'event' : 'libur', { m: 1, n: c.n || '' });
      else put(s.u, 'P', c && c.c === 'P' ? 'man' : 'office', { m: c && c.c === 'P' ? 1 : 0, n: c && c.c === 'P' ? c.n || '' : '' });
    });
    days.push(day);
  }
  return { days, rows };
}
function jdSpan(a) { return (toMin(a[1]) - toMin(a[0])) / 60; }
function jdHours(kerja, code, jam) {
  if (kerja === 'office') return code === 'P' ? jdSpan(jam.O) : 0;
  if (code === 'PS') return jdSpan(jam.P) + jdSpan(jam.S);
  return jam[code] ? jdSpan(jam[code]) : 0;
}
// Hitung ulang keterangan tiap hari, peringatan, dan ringkasan dari baris akhir (dipakai bulan hidup maupun bulan terkunci).
function jdAnnotate(res, staff, jam) {
  const shift = staff.filter(s => s.kerja === 'shift'), office = staff.filter(s => s.kerja === 'office');
  const warnings = [], summary = {};
  staff.forEach(s => { summary[s.u] = { P: 0, M: 0, S: 0, PS: 0, L: 0, C: 0, E: 0, masuk: 0, jam: 0 }; });
  const at = (s, date) => (res.rows[s.u] && res.rows[s.u][date]) || { c: '' };
  res.days.forEach(day => {
    day.k = 0; day.gone = [];
    shift.forEach(s => {
      const c = at(s, day.date).c;
      if (c === 'P' || c === 'M' || c === 'S' || c === 'PS') day.k++;
      else if (c === 'C' || c === 'E' || (c === 'L' && !day.hol)) day.gone.push({ u: s.u, c });
    });
    if (day.ws && !day.hol && shift.length) {
      const cs = shift.map(s => at(s, day.date).c), has = c => cs.indexOf(c) >= 0;
      if (!day.k) warnings.push({ date: day.date, msg: 'Tidak ada staf Shifting yang masuk.' });
      else {
        if (!has('P') && !has('PS')) warnings.push({ date: day.date, msg: 'Belum ada petugas Pagi.' });
        if (!has('S') && !has('PS')) warnings.push({ date: day.date, msg: 'Belum ada petugas Siang.' });
        if (day.k >= 3 && !has('M')) warnings.push({ date: day.date, msg: 'Belum ada petugas Middle.' });
      }
    }
    if (day.wo && !day.hol && office.length && !office.some(s => at(s, day.date).c === 'P')) warnings.push({ date: day.date, msg: 'Tidak ada staf Office Hour yang masuk.' });
  });
  staff.forEach(s => {
    Object.keys(res.rows[s.u] || {}).forEach(date => {
      const x = res.rows[s.u][date], sm = summary[s.u];
      if (!x.c) return;
      sm[x.c]++;
      if (x.c === 'P' || x.c === 'M' || x.c === 'S' || x.c === 'PS') { sm.masuk++; sm.jam += jdHours(s.kerja, x.c, jam); }
    });
  });
  return { warnings, summary };
}

/* -- data: muat, simpan, catat -- */
function jdSave() {
  backupDaily(JD_FILE, 'jadwal');
  const tmp = JD_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(jd, null, 1));
  fs.renameSync(tmp, JD_FILE);
}
function jdLog(by, t) {
  jd.log.push({ at: Date.now(), by, t });
  if (jd.log.length > JD_LOG_MAX) jd.log = jd.log.slice(-JD_LOG_MAX);
}
const jdCode = (c, allowed) => typeof c === 'string' && allowed.indexOf(c) >= 0;
const jdHm = s => typeof s === 'string' && toMin(s) >= 0;
function jdClean(d) {
  const out = { order: JD_ORDER_BAWAAN.slice(), pins: [], jam: JSON.parse(JSON.stringify(JD_JAM_BAWAAN)), cells: {}, frozen: {}, log: [] };
  if (Array.isArray(d.order)) out.order = d.order.map(String).filter(x => /^[a-z0-9_]+$/.test(x));
  if (Array.isArray(d.pins)) {
    d.pins.forEach(p => {
      if (!p || !/^[a-z0-9_-]{1,40}$/.test(String(p.id)) || !/^[a-z0-9_]+$/.test(String(p.u))) return;
      const dow = Number(p.dow);
      if (!Number.isInteger(dow) || dow < 1 || dow > 6 || ['P', 'M', 'S'].indexOf(p.code) < 0) return;
      out.pins.push({ id: String(p.id), u: String(p.u), dow, code: p.code, on: p.on !== false });
    });
  } else out.pins = [jdPinBawaan()];
  if (d.jam && typeof d.jam === 'object') {
    Object.keys(JD_JAM_BAWAAN).forEach(k => {
      const a = d.jam[k];
      if (Array.isArray(a) && a.length === 2 && jdHm(a[0]) && jdHm(a[1]) && toMin(a[0]) < toMin(a[1])) out.jam[k] = [a[0], a[1]];
    });
  }
  if (d.cells && typeof d.cells === 'object') {
    Object.keys(d.cells).forEach(date => {
      if (!isoOk(date) || !d.cells[date] || typeof d.cells[date] !== 'object') return;
      Object.keys(d.cells[date]).forEach(u => {
        const c = d.cells[date][u];
        if (!c || !/^[a-z0-9_]+$/.test(u) || !jdCode(c.c, JD_SET_SHIFT)) return;
        (out.cells[date] = out.cells[date] || {})[u] = { c: c.c, n: clip(c.n, JD_NOTE_MAX), by: clip(c.by, 100), at: Number(c.at) || 0 };
      });
    });
  }
  if (d.frozen && typeof d.frozen === 'object') {
    Object.keys(d.frozen).forEach(ym => {
      const f = d.frozen[ym];
      if (!/^\d{4}-\d{2}$/.test(ym) || !f || !Array.isArray(f.staff) || !Array.isArray(f.days) || !f.rows || typeof f.rows !== 'object') return;
      out.frozen[ym] = f;
    });
  }
  if (Array.isArray(d.log)) out.log = d.log.filter(x => x && x.at && x.t).map(x => ({ at: Number(x.at), by: clip(x.by, 100), t: clip(x.t, 300) })).slice(-JD_LOG_MAX);
  return out;
}
function loadJadwal() {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  const first = !fs.existsSync(JD_FILE);
  if (!first) {
    try { jd = jdClean(readJsonFile(JD_FILE)); backupDaily(JD_FILE, 'jadwal'); }
    catch (e) {
      const bad = JD_FILE + '.rusak-' + Date.now();
      try { fs.copyFileSync(JD_FILE, bad); } catch (_) { /* abaikan */ }
      console.error('data/jadwal.json rusak, salinannya disimpan di ' + bad + '. Mulai dari pengaturan bawaan; ambil cadangan di data/backup (jadwal-TANGGAL.json) bila perlu.');
    }
  } else {
    // Pertama kali: staf yang belum punya jenis jam kerja diisi sesuai susunan Rekam Medis (3 staf Shifting, 2 Office Hour).
    let moved = false;
    users.forEach(u => {
      if (!u.kerja && JD_KERJA_AWAL[u.u]) { u.kerja = JD_KERJA_AWAL[u.u]; moved = true; jdLog('Sistem', u.name.split(',')[0] + ' diatur sebagai staf ' + (u.kerja === 'shift' ? 'Shifting' : 'Office Hour') + ' (jam kerja belum diisi sebelumnya).'); }
    });
    if (moved) { try { saveUsers(); } catch (e) { console.error('data/users.json gagal disimpan: ' + e.message); } }
  }
  try { jdFreezePast(); if (first) jdSave(); } catch (e) { console.error('data/jadwal.json gagal disimpan: ' + e.message); }
}

/* -- konteks dari data aplikasi: staf, tanggal merah, cuti -- */
function jdMonths() {
  const out = [];
  for (let y = +JD_FIRST.slice(0, 4), m = +JD_FIRST.slice(5, 7); ; ) {
    const ym = y + '-' + String(m).padStart(2, '0');
    out.push(ym);
    if (ym >= JD_LAST) break;
    if (++m > 12) { m = 1; y++; }
  }
  return out;
}
function jdMonthLabel(ym) { return JD_BULAN[+ym.slice(5, 7) - 1] + ' ' + ym.slice(0, 4); }
function jdMonthStrict(ym) {
  ym = String(ym || '');
  if (!/^\d{4}-\d{2}$/.test(ym) || ym < JD_FIRST || ym > JD_LAST) throw userError('Jadwal tersedia untuk ' + jdMonthLabel(JD_FIRST) + ' sampai ' + jdMonthLabel(JD_LAST) + '.');
  return ym;
}
function jdMonthDefault(ym) {
  if (/^\d{4}-\d{2}$/.test(String(ym || '')) && ym >= JD_FIRST && ym <= JD_LAST) return ym;
  const cur = todayIso().slice(0, 7);
  return cur < JD_FIRST ? JD_FIRST : cur > JD_LAST ? JD_LAST : cur;
}
function jdStaffLive() {
  const ord = jd.order, rank = u => { const i = ord.indexOf(u.u); return i < 0 ? 1000 + users.indexOf(u) : i; };
  const mk = u => ({ u: u.u, name: u.name, kerja: u.kerja });
  return {
    shift: staffUsers().filter(u => u.kerja === 'shift').sort((a, b) => rank(a) - rank(b)).map(mk),
    office: staffUsers().filter(u => u.kerja === 'office').map(mk)
  };
}
function jdCutiSets() {
  const ok = new Set(), pend = new Set(), izin = new Map();
  hr.requests.forEach(r => {
    if (r.type === 'cuti' && (r.status === 'approved' || r.status === 'pending')) (r.dates || []).forEach(d => (r.status === 'approved' ? ok : pend).add(r.u + '|' + d));
    else if (r.type === 'izin' && (r.status === 'approved' || r.status === 'pending') && r.date) {
      izin.set(r.u + '|' + r.date, 'Izin ' + clock(toMin(r.start)) + '–' + clock(toMin(r.end)) + (r.status === 'pending' ? ' (menunggu persetujuan)' : ''));
    }
  });
  return { ok, pend, izin };
}
// Hasil satu bulan dari keadaan st ({cells, frozen}); st = jd untuk tampilan, salinan untuk pratinjau perubahan.
function jdResult(ym, st) {
  const sets = jdCutiSets(), fz = st.frozen[ym];
  let staff, res;
  if (fz) {
    staff = fz.staff.map(s => ({ u: String(s.u), name: String(s.name), kerja: s.kerja }));
    const rows = {};
    staff.forEach(s => {
      rows[s.u] = {};
      const src = (fz.rows[s.u]) || {};
      Object.keys(src).forEach(date => {
        const x = src[date], hol = fz.days.find(d => d.date === date);
        const over = sets.ok.has(s.u + '|' + date) && ['P', 'M', 'S', 'PS', 'E'].indexOf(x.c) >= 0 && !(hol && hol.hol);   // cuti susulan tetap tampil
        rows[s.u][date] = over ? { c: 'C', w: 'cuti', m: 0, n: '', b: x.b } : { c: x.c, w: x.w, m: x.m ? 1 : 0, n: x.n || '', b: x.b };
      });
    });
    res = { days: fz.days.map(d => ({ date: d.date, dow: d.dow, hol: d.hol, ws: d.ws, wo: d.wo, skip: [] })), rows };
  } else {
    const live = jdStaffLive();
    staff = live.shift.concat(live.office);
    res = jdPlanMonth(ym, {
      shift: live.shift, office: live.office,
      hol: date => { const h = holidayOn(date); return h ? { nama: h.nama, jenis: h.jenis } : null; },
      cuti: (u, date) => sets.ok.has(u + '|' + date),
      cells: st.cells, pins: jd.pins.filter(p => p.on)
    });
  }
  const an = jdAnnotate(res, staff, jd.jam);
  return { ym, frozen: !!fz, staff, days: res.days, rows: res.rows, warnings: an.warnings, summary: an.summary, sets };
}
// Kunci bulan yang sudah lewat: hasil akhir (dan hasil tanpa penetapan manual, untuk tombol "kembalikan otomatis") disalin.
function jdFreeze(ym) {
  const live = jdStaffLive(), sets = jdCutiSets();
  const mk = cells => jdPlanMonth(ym, {
    shift: live.shift, office: live.office,
    hol: date => { const h = holidayOn(date); return h ? { nama: h.nama, jenis: h.jenis } : null; },
    cuti: (u, date) => sets.ok.has(u + '|' + date), cells, pins: jd.pins.filter(p => p.on)
  });
  const fin = mk(jd.cells), base = mk({}), rows = {};
  Object.keys(fin.rows).forEach(u => {
    rows[u] = {};
    Object.keys(fin.rows[u]).forEach(date => { const x = fin.rows[u][date]; rows[u][date] = { c: x.c, b: base.rows[u][date].c, w: x.w, m: x.m, n: x.n || '' }; });
  });
  jd.frozen[ym] = {
    at: Date.now(), staff: live.shift.concat(live.office),
    days: fin.days.map(d => ({ date: d.date, dow: d.dow, hol: d.hol, ws: d.ws, wo: d.wo })), rows
  };
  Object.keys(jd.cells).forEach(d => { if (d.slice(0, 7) === ym) delete jd.cells[d]; });
  jdLog('Sistem', 'Jadwal ' + jdMonthLabel(ym) + ' dikunci sebagai riwayat (bulan sudah lewat).');
}
function jdFreezePast() {
  const cur = todayIso().slice(0, 7);
  let changed = false;
  jdMonths().forEach(ym => { if (ym < cur && !jd.frozen[ym]) { jdFreeze(ym); changed = true; } });
  if (changed) jdSave();
}

/* -- tampilan untuk klien -- */
function jdPayload(me, ym) {
  ym = jdMonthDefault(ym);
  jdFreezePast();
  const admin = me.role === 'admin';
  const r = jdResult(ym, jd), sets = r.sets;
  const nameOf = u => { const x = users.find(y => y.u === u); return x ? x.name : u; };
  const rows = {};
  r.staff.forEach(s => {
    rows[s.u] = {};
    Object.keys(r.rows[s.u]).forEach(date => {
      const x = r.rows[s.u][date], o = { c: x.c };
      if (x.w) o.w = x.w;
      if (x.m) o.m = 1;
      if (x.n) o.n = x.n;
      if (x.c && x.c !== 'C' && sets.pend.has(s.u + '|' + date)) o.p = 1;
      const iz = sets.izin.get(s.u + '|' + date);
      if (iz) o.i = iz;
      rows[s.u][date] = o;
    });
  });
  const today = todayIso(), tYm = today.slice(0, 7);
  let now = null;
  if (tYm >= JD_FIRST && tYm <= JD_LAST) {
    const tr = tYm === ym ? r : jdResult(tYm, jd);
    now = { date: today, codes: {} };
    tr.staff.forEach(s => { now.codes[s.u] = ((tr.rows[s.u] || {})[today] || {}).c || ''; });
    now.staff = tr.staff.map(s => ({ u: s.u, name: s.name, kerja: s.kerja }));
  }
  return {
    ok: true, ym, first: JD_FIRST, last: JD_LAST, months: jdMonths(), today, now, canEdit: admin,
    frozen: r.frozen, jam: jd.jam, labels: JD_LABEL,
    staff: r.staff.map(s => ({ u: s.u, name: s.name, kerja: s.kerja })),
    days: r.days.map(d => {
      const h = hr.holidays.find(x => x.date === d.date), o = { date: d.date, dow: d.dow, hol: d.hol, ws: d.ws, wo: d.wo, k: d.k, gone: d.gone, skip: d.skip || [] };
      if (h && h.jenis === 'bersama' && !d.hol) o.cb = h.nama;                  // cuti bersama: hari kerja biasa, hanya diberi tanda
      return o;
    }),
    rows, warnings: r.warnings, summary: r.summary,
    pins: jd.pins.map(p => ({ id: p.id, u: p.u, name: nameOf(p.u), dow: p.dow, code: p.code, on: p.on })),
    people: admin ? staffUsers().map(u => ({ u: u.u, name: u.name, kerja: u.kerja || '' })) : [],
    log: jd.log.slice(-40).reverse()
  };
}

/* -- perubahan oleh admin -- */
function jdApplyCells(st, ym, u, dates, code, note, by) {
  const fz = st.frozen[ym];
  dates.forEach(date => {
    if (fz) {
      const row = fz.rows[u] && fz.rows[u][date];
      if (!row) return;
      if (code === 'auto') { row.c = row.b !== undefined ? row.b : row.c; row.m = 0; row.n = ''; row.w = 'rot'; }
      else { row.c = code; row.m = 1; row.n = note; row.w = 'man'; }
    } else if (code === 'auto') {
      if (st.cells[date]) { delete st.cells[date][u]; if (!Object.keys(st.cells[date]).length) delete st.cells[date]; }
    } else {
      (st.cells[date] = st.cells[date] || {})[u] = { c: code, n: note, by, at: Date.now() };
    }
  });
}
function jdSel(me, b, dry) {
  const ym = jdMonthStrict(b.bulan);
  jdFreezePast();
  const cur = jdResult(ym, jd);
  const st = cur.staff.find(s => s.u === String(b.u || ''));
  if (!st) throw userError('Staf itu tidak ada di jadwal ' + jdMonthLabel(ym) + '. Atur jam kerjanya (Shifting / Office Hour) dulu.', 404);
  const code = String(b.c || '');
  if (code !== 'auto' && !jdCode(code, st.kerja === 'shift' ? JD_SET_SHIFT : JD_SET_OFFICE)) throw userError('Pilihan itu tidak tersedia untuk staf ' + (st.kerja === 'shift' ? 'Shifting' : 'Office Hour (hanya Pagi, Libur, Event)') + '.');
  const from = needDate(b.from, 'Tanggal'), to = b.to ? needDate(b.to, 'Tanggal akhir') : from;
  if (to < from) throw userError('Tanggal akhir tidak boleh sebelum tanggal mulai.');
  if (from.slice(0, 7) !== ym || to.slice(0, 7) !== ym) throw userError('Tanggal harus berada di bulan ' + jdMonthLabel(ym) + '.');
  const note = clip(b.n, JD_NOTE_MAX);
  if (code === 'E' && note.length < 3) throw userError('Tulis keterangan event (mis. Pelatihan, Rapat) minimal 3 huruf.');
  const dates = [], skipped = { libur: 0, kerja: 0, cuti: 0 };
  for (let d = from; d <= to; d = addDays(d, 1)) {
    const day = cur.days.find(x => x.date === d);
    if (!(st.kerja === 'shift' ? day.ws : day.wo)) skipped.kerja++;
    else if (day.hol) skipped.libur++;
    else if (cur.sets.ok.has(st.u + '|' + d)) skipped.cuti++;
    else dates.push(d);
  }
  if (!dates.length) {
    const why = [];
    if (skipped.kerja) why.push(skipped.kerja + ' hari bukan hari kerja ' + (st.kerja === 'shift' ? 'Shifting' : 'Office Hour'));
    if (skipped.libur) why.push(skipped.libur + ' hari tanggal merah');
    if (skipped.cuti) why.push(skipped.cuti + ' hari staf sedang cuti (diatur di menu Cuti)');
    throw userError('Tidak ada hari yang bisa diubah pada rentang itu: ' + why.join(', ') + '.');
  }
  const copy = x => JSON.parse(JSON.stringify(x));
  const trial = { cells: copy(jd.cells), frozen: Object.assign({}, jd.frozen) };
  if (trial.frozen[ym]) trial.frozen[ym] = copy(trial.frozen[ym]);
  jdApplyCells(trial, ym, st.u, dates, code, note, me.name);
  const after = jdResult(ym, trial);
  const changes = [];
  cur.days.forEach(day => {
    const ch = [];
    cur.staff.forEach(s => {
      const a = (cur.rows[s.u] || {})[day.date], z = (after.rows[s.u] || {})[day.date];
      if (a && z && (a.c !== z.c || !!a.m !== !!z.m)) ch.push({ u: s.u, name: s.name, from: a.c, to: z.c });
    });
    if (ch.length) changes.push({ date: day.date, rows: ch });
  });
  const warn = after.warnings.filter(w => dates.indexOf(w.date) >= 0 || changes.some(c => c.date === w.date));
  const skippedText = [skipped.kerja && skipped.kerja + ' hari bukan hari kerja', skipped.libur && skipped.libur + ' hari tanggal merah', skipped.cuti && skipped.cuti + ' hari cuti'].filter(Boolean).join(', ');
  if (dry) return { ok: true, dry: true, dates: dates.length, skipped: skippedText, changes: changes.slice(0, 31), warnings: warn };
  const first = (cur.rows[st.u] || {})[dates[0]];
  jdApplyCells(jd, ym, st.u, dates, code, note, me.name);
  const when = dates.length === 1 ? dmy(dates[0]) : dmy(dates[0]) + '–' + dmy(dates[dates.length - 1]) + ' (' + dates.length + ' hari)';
  jdLog(me.name, st.name.split(',')[0] + ', ' + when + ': ' + (code === 'auto' ? 'dikembalikan ke otomatis' : (first && first.c ? JD_LABEL[first.c] : '–') + ' → ' + JD_LABEL[code] + (note ? ' (' + note + ')' : '')));
  jdSave();
  return { ok: true, saved: true, dates: dates.length, skipped: skippedText, changes: changes.slice(0, 31), warnings: warn };
}
function jdResetMonth(me, ym) {
  ym = jdMonthStrict(ym);
  jdFreezePast();
  let n = 0;
  if (jd.frozen[ym]) {
    const fz = jd.frozen[ym];
    Object.keys(fz.rows).forEach(u => Object.keys(fz.rows[u]).forEach(date => { const x = fz.rows[u][date]; if (x.m) { n++; x.c = x.b !== undefined ? x.b : x.c; x.m = 0; x.n = ''; x.w = 'rot'; } }));
  } else {
    Object.keys(jd.cells).forEach(date => { if (date.slice(0, 7) === ym) { n += Object.keys(jd.cells[date]).length; delete jd.cells[date]; } });
  }
  if (!n) throw userError('Tidak ada perubahan manual di ' + jdMonthLabel(ym) + '. Jadwal sudah sepenuhnya otomatis.');
  jdLog(me.name, 'Atur ulang ' + jdMonthLabel(ym) + ': ' + n + ' penetapan manual dihapus, kembali ke jadwal otomatis.');
  jdSave();
  return n;
}
function jdPinAdd(me, b) {
  const u = users.find(x => x.u === String(b.u || ''));
  if (!u || u.kerja !== 'shift') throw userError('Pilih staf Shifting.');
  const dow = Number(b.dow);
  if (!Number.isInteger(dow) || dow < 1 || dow > 6) throw userError('Pilih hari Senin sampai Sabtu.');
  const code = String(b.code || '');
  if (['P', 'M', 'S'].indexOf(code) < 0) throw userError('Pilih shift Pagi, Middle, atau Siang.');
  if (jd.pins.length >= JD_PIN_MAX) throw userError('Aturan tetap maksimal ' + JD_PIN_MAX + '. Hapus yang tidak dipakai.');
  if (jd.pins.some(p => p.u === u.u && p.dow === dow && p.code === code)) throw userError('Aturan itu sudah ada.', 409);
  jd.pins.push({ id: newId(), u: u.u, dow, code, on: true });
  jdLog(me.name, 'Aturan tetap ditambah: ' + u.name.split(',')[0] + ' setiap ' + DAY_NAMES[dow] + ' = ' + JD_LABEL[code] + '.');
  jdSave();
}
function jdPinSet(me, id, on) {
  const p = jd.pins.find(x => x.id === id);
  if (!p) throw userError('Aturan tidak ditemukan.', 404);
  p.on = !!on;
  const x = users.find(y => y.u === p.u);
  jdLog(me.name, 'Aturan tetap ' + (p.on ? 'dinyalakan' : 'dimatikan') + ': ' + (x ? x.name.split(',')[0] : p.u) + ' setiap ' + DAY_NAMES[p.dow] + ' = ' + JD_LABEL[p.code] + '.');
  jdSave();
}
function jdPinDel(me, id) {
  const i = jd.pins.findIndex(x => x.id === id);
  if (i < 0) throw userError('Aturan tidak ditemukan.', 404);
  const p = jd.pins.splice(i, 1)[0], x = users.find(y => y.u === p.u);
  jdLog(me.name, 'Aturan tetap dihapus: ' + (x ? x.name.split(',')[0] : p.u) + ' setiap ' + DAY_NAMES[p.dow] + ' = ' + JD_LABEL[p.code] + '.');
  jdSave();
}
function jdJamSet(me, b) {
  const next = JSON.parse(JSON.stringify(jd.jam)), names = { P: 'Pagi', M: 'Middle', S: 'Siang', O: 'Office Hour' }, ch = [];
  Object.keys(JD_JAM_BAWAAN).forEach(k => {
    if (b[k] === undefined) return;
    const a = b[k];
    if (!Array.isArray(a) || a.length !== 2 || !jdHm(a[0]) || !jdHm(a[1])) throw userError('Jam ' + names[k] + ' tidak valid (format 07:00).');
    if (toMin(a[0]) >= toMin(a[1])) throw userError('Jam selesai ' + names[k] + ' harus setelah jam mulai.');
    if (a[0] !== next[k][0] || a[1] !== next[k][1]) ch.push(names[k] + ' ' + clock(toMin(next[k][0])) + '–' + clock(toMin(next[k][1])) + ' → ' + clock(toMin(a[0])) + '–' + clock(toMin(a[1])));
    next[k] = [a[0], a[1]];
  });
  if (!ch.length) throw userError('Tidak ada jam yang berubah.');
  jd.jam = next;
  jdLog(me.name, 'Jam kerja diubah: ' + ch.join('; ') + '.');
  jdSave();
}

/* --------------------------------------------------------------------- http */

const MIME = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8', '.png': 'image/png', '.svg': 'image/svg+xml', '.ico': 'image/x-icon'
};

function sendJson(res, status, obj) {
  const body = JSON.stringify(obj);
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(body);
}

function readJson(req, max) {
  const limit = max || MAX_BODY;
  return new Promise((resolve, reject) => {
    let size = 0;
    const chunks = [];
    req.on('data', c => {
      size += c.length;
      if (size > limit) { reject(userError('Data terlalu besar.', 413)); req.destroy(); return; }
      chunks.push(c);
    });
    req.on('end', () => {
      if (!chunks.length) return resolve({});
      try { resolve(JSON.parse(Buffer.concat(chunks).toString('utf8'))); } catch (_) { reject(userError('Data bukan JSON yang valid.')); }
    });
    req.on('error', reject);
  });
}

/*
 * Akses dari luar jaringan RS (v91). Halaman yang dilayani Apps Script meneruskan permintaan ke server ini lewat alamat https publik
 * (mis. Cloudflare Tunnel). Permintaan seperti itu dikenali dari: kepala proxy (Cloudflare / X-Forwarded-For), atau alamat sumber yang
 * bukan alamat lokal / jaringan RS. Aturannya:
 *   - Permintaan lokal (localhost dan WiFi / LAN RS): berjalan seperti biasa.
 *   - Permintaan dari luar dengan kepala X-Rmcek-Key yang cocok dengan "remote.secret": diterima (lewat Apps Script).
 *   - Permintaan dari luar tanpa kunci: ditolak, kecuali "remote.direct" diaktifkan (alamat tunnel dibuka langsung di browser).
 * Login tetap wajib untuk semua data; kunci hanya membuktikan bahwa permintaan datang dari Apps Script milik RS.
 */
function isRemoteReq(req) {
  const h = req.headers;
  if (h['cf-connecting-ip'] || h['cf-ray'] || h['x-forwarded-for'] || h['x-forwarded-host'] || h['forwarded'] || h['x-real-ip'] || h['x-rmcek-key'] !== undefined) return true;
  const a = String(req.socket.remoteAddress || '').replace(/^::ffff:/i, '').toLowerCase();
  if (!a || a === '::1' || a === '127.0.0.1') return false;
  if (/^(10\.|192\.168\.|172\.(1[6-9]|2\d|3[01])\.|169\.254\.|f[cd][0-9a-f]{2}:|fe80:)/.test(a)) return false;
  return true;
}
function keyOk(given) {
  const sec = cfg.remote.secret;
  if (!sec || typeof given !== 'string' || !given) return false;
  const a = crypto.createHash('sha256').update(given).digest(), b = crypto.createHash('sha256').update(sec).digest();
  return crypto.timingSafeEqual(a, b);
}
// Mengembalikan 'local' | 'gas' | 'direct'; permintaan yang ditolak dijawab di sini dan hasilnya ''.
function remoteGate(req, res) {
  if (!isRemoteReq(req)) return 'local';
  const key = req.headers['x-rmcek-key'];
  if (key !== undefined) { if (keyOk(String(key))) return 'gas'; }
  else if (cfg.remote.direct) return 'direct';
  res.writeHead(403, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(JSON.stringify({ ok: false, error: !cfg.remote.secret && key !== undefined ? 'Akses dari luar belum diaktifkan di server RS ("remote" di config.json).' : 'Akses dari luar hanya lewat halaman Apps Script milik RS.' }));
  return '';
}

function hostAllowed(req) {
  if (!['127.0.0.1', 'localhost', '::1'].includes(cfg.host)) return true;     // mode jaringan RS: dibuka sengaja
  const h = String(req.headers.host || '').toLowerCase().replace(/:\d+$/, '');
  return h === 'localhost' || h === '127.0.0.1' || h === '[::1]';
}

function originAllowed(req) {
  const o = req.headers.origin;
  if (!o) return true;
  try { return new URL(o).host.toLowerCase() === String(req.headers.host || '').toLowerCase(); } catch (_) { return false; }
}

/* ----------------------------------------------------------------- dokumen */
// Menu Dokumen: unggah berkas pendukung (rujukan, penunjang luar, dll). File disimpan apa adanya di data/dokumen/<id>.<ekstensi>,
// keterangannya di data/dokumen.json. Batas 20 MB per file, jenis file dibatasi daftar putih dan isi file dicocokkan dengan ekstensinya.
const DOK_DIR = path.join(DATA_DIR, 'dokumen');
const DOK_FILE = path.join(DATA_DIR, 'dokumen.json');
const DOK_MAX = 20 * 1024 * 1024;
const DOK_KUNJUNGAN = ['Rawat Inap', 'Rawat Jalan', 'IGD', 'Pribadi'];
const DOK_JENIS_AWAL = ['Berkas Rujukan', 'Pemeriksaan Penunjang Luar', 'Hasil Laboratorium', 'Hasil Radiologi', 'Resume Medis', 'Persetujuan Tindakan (Informed Consent)', 'Surat Jaminan / SEP', 'Identitas Pasien', 'Surat Keterangan', 'Lainnya'];
const DOK_JENIS_MAX = 40;
const DOK_RM_OPSIONAL = ['Pribadi'];            // v91: tiap dokumen terkait No. RM dari Master Data, kecuali jenis kunjungan ini (bukan dokumen pasien)
const DOK_EXT = {   // ekstensi -> tipe isi; inline = boleh dibuka langsung di browser (selain itu hanya diunduh)
  pdf: { mime: 'application/pdf', inline: true },
  jpg: { mime: 'image/jpeg', inline: true }, jpeg: { mime: 'image/jpeg', inline: true },
  png: { mime: 'image/png', inline: true }, gif: { mime: 'image/gif', inline: true }, webp: { mime: 'image/webp', inline: true },
  tif: { mime: 'image/tiff' }, tiff: { mime: 'image/tiff' }, bmp: { mime: 'image/bmp' },
  doc: { mime: 'application/msword' }, docx: { mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  xls: { mime: 'application/vnd.ms-excel' }, xlsx: { mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  ppt: { mime: 'application/vnd.ms-powerpoint' }, pptx: { mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' },
  txt: { mime: 'text/plain; charset=utf-8' }, csv: { mime: 'text/csv; charset=utf-8' }
};
let dok = { jenis: DOK_JENIS_AWAL.slice(), docs: [] };

function loadDokumen() {
  fs.mkdirSync(DOK_DIR, { recursive: true });
  if (!fs.existsSync(DOK_FILE)) return;
  try {
    const d = readJsonFile(DOK_FILE);
    if (Array.isArray(d.jenis) && d.jenis.length) dok.jenis = d.jenis.map(x => clip(x, 60)).filter(Boolean).slice(0, DOK_JENIS_MAX);
    dok.docs = (Array.isArray(d.docs) ? d.docs : []).filter(x => x && /^[a-f0-9]{16}$/.test(String(x.id)) && DOK_EXT[x.ext]);
  } catch (e) {
    const bad = DOK_FILE + '.rusak-' + Date.now();
    try { fs.copyFileSync(DOK_FILE, bad); } catch (_) { /* tidak ada */ }
    console.error('data/dokumen.json rusak (' + e.message + '), salinannya disimpan di ' + bad + '. Daftar dokumen dimulai kosong; ambil data/backup bila perlu. File di data/dokumen tidak dihapus.');
  }
}
function saveDokumen() {
  backupDaily(DOK_FILE, 'dokumen');
  const tmp = DOK_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(dok, null, 1));
  fs.renameSync(tmp, DOK_FILE);
}
function dokPath(d) { return path.join(DOK_DIR, d.id + '.' + d.ext); }
// Isi file harus sesuai ekstensinya (bukan program / HTML yang hanya diganti namanya).
function dokSniff(buf, ext) {
  const at = (off, str) => buf.length >= off + str.length && buf.toString('latin1', off, off + str.length) === str;
  switch (ext) {
    case 'pdf': return buf.subarray(0, 1024).indexOf('%PDF-') > -1;
    case 'jpg': case 'jpeg': return buf[0] === 0xFF && buf[1] === 0xD8 && buf[2] === 0xFF;
    case 'png': return at(1, 'PNG\r\n') && buf[0] === 0x89;
    case 'gif': return at(0, 'GIF87a') || at(0, 'GIF89a');
    case 'webp': return at(0, 'RIFF') && at(8, 'WEBP');
    case 'tif': case 'tiff': return (at(0, 'II') && buf[2] === 0x2A && buf[3] === 0) || (at(0, 'MM') && buf[2] === 0 && buf[3] === 0x2A);
    case 'bmp': return at(0, 'BM');
    case 'docx': case 'xlsx': case 'pptx': return buf[0] === 0x50 && buf[1] === 0x4B && buf[2] === 3 && buf[3] === 4;
    case 'doc': case 'xls': case 'ppt': return buf.length > 8 && buf.subarray(0, 8).equals(Buffer.from([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]));
    case 'txt': case 'csv': { const h = buf.subarray(0, 8192); return h.indexOf(0) < 0 && !at(0, 'MZ') && !at(0, '\x7fELF'); }
    default: return false;
  }
}
// Membaca badan permintaan mentah. Kelebihan dari batas tidak disimpan; permintaan baru ditolak setelah selesai agar browser menerima pesan 413 yang jelas.
function readRaw(req, limit) {
  return new Promise((resolve, reject) => {
    let size = 0, over = false;
    const chunks = [];
    req.on('data', c => {
      size += c.length;
      if (size > limit * 2) { reject(userError('Ukuran file melebihi batas ' + Math.round(limit / 1048576) + ' MB.', 413)); req.destroy(); return; }
      if (size > limit) { over = true; return; }
      chunks.push(c);
    });
    req.on('end', () => over ? reject(userError('Ukuran file melebihi batas ' + Math.round(limit / 1048576) + ' MB.', 413)) : resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}
function dokMeta() { return { jenis: dok.jenis, kunjungan: DOK_KUNJUNGAN, maxBytes: DOK_MAX, exts: Object.keys(DOK_EXT), now: Date.now(), masterLoaded: master.visits.length > 0, rmOptional: DOK_RM_OPSIONAL }; }
function dokList() { return dok.docs.slice().sort((a, b) => b.at - a.at); }
function dokCheckFields(q, current) {
  const kunjungan = String(q.kunjungan || '');
  if (!DOK_KUNJUNGAN.includes(kunjungan)) throw userError('Pilih Jenis Kunjungan: ' + DOK_KUNJUNGAN.join(', ') + '.');
  const jenis = clip(q.jenis, 80);
  if (!jenis) throw userError('Pilih Jenis Dokumen.');
  if (!dok.jenis.includes(jenis) && !(current && current.jenis === jenis)) throw userError('Jenis Dokumen "' + jenis + '" tidak ada di daftar.');
  return Object.assign({ kunjungan, jenis }, dokCheckRm(q.rm, kunjungan, current));
}
// No. RM harus ada di Master Data (menu Master Data); nama pasien diambil dari sana, bukan diketik. Dokumen lama tanpa No. RM tetap boleh diubah
// keterangannya tanpa mengisi No. RM; dokumen baru (current kosong) wajib punya No. RM kecuali jenis kunjungannya Pribadi.
function dokCheckRm(rmIn, kunjungan, current) {
  if (rmIn === undefined && current) return { rm: current.rm || '', pasien: current.pasien || '' };   // kiriman dari halaman lama tanpa field rm: tidak diubah
  const rm = clip(rmIn, 40);
  if (!rm) {
    if (DOK_RM_OPSIONAL.includes(kunjungan) || (current && !current.rm)) return { rm: '', pasien: '' };
    throw userError('Pilih pasien (No. RM) dari Master Data terlebih dahulu.');
  }
  if (current && current.rm && rmKey(current.rm) === rmKey(rm)) return { rm: current.rm, pasien: current.pasien || '' };   // tidak diubah
  if (!master.visits.length) throw userError('Master Data belum diunggah. Minta admin mengunggahnya di menu Master Data, lalu coba lagi.');
  const v = lookupMaster(rm)[0];
  if (!v) throw userError('No. RM ' + rm + ' tidak ditemukan di Master Data. Pilih pasien dari daftar pencarian.');
  return { rm: v.rm, pasien: v.nama };
}
function dokFileName(d) { return clip(d.fname, 200) || (d.nama + '.' + d.ext); }

function publicRecords() { return data.records.map(pubRec); }
// Waktu server dan batas jam ikut dikirim agar jam di tiap komputer tidak mempengaruhi hitungan "lewat 24 jam".
function recMeta() { return { now: Date.now(), overdueHours: cfg.overdueHours || 24, kel: kelMap }; }

/*
 * Hapus akun (admin). Yang terjadi: akun dan sandinya hilang, semua sesi akun itu langsung ditutup, pengajuan izin / cuti / lembur
 * yang MASIH MENUNGGU dibatalkan (tercatat), jatah cuti khusus dan titik mulai periodenya dibuang, dan akun itu keluar dari
 * Jadwal Masuk yang belum terkunci. Yang tetap: pengajuan yang sudah diproses, bulan Jadwal yang sudah terkunci, dan catatan berkas
 * (nama petugas tertulis di data). Username tidak bisa dipakai lagi oleh akun baru, supaya riwayat lama tidak menempel ke orang lain.
 */
function deleteAccount(me, t, confirmU) {
  if (t === me || t.u === me.u) throw userError('Akun yang sedang dipakai tidak bisa dihapus. Masuk dengan akun admin lain bila akun ini memang harus dihapus.', 409);
  if (String(confirmU || '') !== t.u) throw userError('Ketik username akun (' + t.u + ') persis untuk memastikan penghapusan.');
  backupDaily(USERS_FILE, 'users');                                          // salinan daftar akun sebelum penghapusan pertama hari itu (data/backup/users-TANGGAL.json)
  const at = Date.now(), idx = users.indexOf(t);
  users.splice(idx, 1);
  try { saveUsers(); } catch (e) { users.splice(idx, 0, t); throw e; }          // gagal menyimpan: akun dikembalikan, tidak setengah terhapus
  for (const [k, s] of sessions) if (s.u === t.u) sessions.delete(k);
  let batal = 0;
  hr.requests.forEach(r => {
    if (r.u !== t.u || r.status !== 'pending') return;
    r.status = 'cancelled'; r.decidedBy = me.name; r.decidedAt = at; r.note = 'Akun dihapus oleh admin.';
    (r.log = r.log || []).push({ at, by: me.name, act: 'dibatalkan', note: r.note });
    batal++;
  });
  delete hr.cuti.mulai[t.u]; delete hr.cuti.jatah[t.u];
  hr.deleted.push({ u: t.u, name: t.name, title: t.title, role: t.role, kerja: t.kerja || '', at, by: me.name, batal });
  if (hr.deleted.length > 200) hr.deleted = hr.deleted.slice(-200);
  try { saveHr(); } catch (e) { console.error('data/pengajuan.json gagal disimpan setelah akun dihapus: ' + e.message); }
  let jdChanged = false;
  const pins = jd.pins.length; jd.pins = jd.pins.filter(x => x.u !== t.u); if (jd.pins.length !== pins) jdChanged = true;
  if (jd.order.includes(t.u)) { jd.order = jd.order.filter(x => x !== t.u); jdChanged = true; }
  Object.keys(jd.cells).forEach(date => { if (jd.cells[date][t.u]) { delete jd.cells[date][t.u]; jdChanged = true; if (!Object.keys(jd.cells[date]).length) delete jd.cells[date]; } });
  if (jdChanged || t.kerja) {
    try { jdLog(me.name, 'Akun ' + t.name.split(',')[0] + ' dihapus; keluar dari Jadwal Masuk yang belum terkunci.'); jdSave(); } catch (e) { console.error('data/jadwal.json gagal disimpan: ' + e.message); }
  }
  return { batal };
}

async function handleApi(req, res, url) {
  const p = url.pathname;
  const m = req.method;
  if (m !== 'GET' && !originAllowed(req)) throw userError('Permintaan dari asal yang tidak diizinkan.', 403);

  /* ---- akun: login, sesi, sandi ---- */
  if (m === 'GET' && p === '/api/login-users') return sendJson(res, 200, { ok: true, users: users.map(u => ({ u: u.u, name: u.name })) });
  if (m === 'POST' && p === '/api/login') {
    const b = await readJson(req);
    // Lewat tunnel / Apps Script semua petugas tampak berasal dari alamat yang sama, jadi percobaan gagal dihitung per nama akun
    // (batas 5), ditambah batas keseluruhan 40 percobaan gagal per 5 menit agar tebak sandi massal tidak bisa terus-menerus.
    const viaOut = req.via !== 'local';
    const fk = viaOut ? ['gas|' + String(b.u || '').toLowerCase().slice(0, 60), 'gas|*'] : [req.socket.remoteAddress || ''];
    if (throttled(fk[0]) || (viaOut && throttled('gas|*', 40))) throw userError('Terlalu banyak percobaan gagal. Coba lagi 5 menit lagi.', 429);
    const u = users.find(x => x.u === String(b.u || ''));
    if (!u || !checkPw(u, b.p)) { fk.forEach(noteFail); throw userError('Nama atau kata sandi salah.', 401); }
    fails.delete(fk[0]);
    u.prevLogin = u.lastLogin || 0;                                  // login terakhir akun (ditampilkan di menu Kelola akun); prevLogin = login sebelumnya, untuk sapaan saat masuk
    u.lastLogin = Date.now();
    u.loginCount = (u.loginCount || 0) + 1;
    try { saveUsers(); } catch (e) { console.error('Waktu login tidak tersimpan: ' + e.message); }
    const t = crypto.randomBytes(24).toString('hex');
    const nowT = Date.now();
    for (const [k, s] of sessions) if (s.exp < nowT) sessions.delete(k);          // sapu sesi yang sudah lewat 12 jam
    sessions.set(t, { u: u.u, exp: nowT + SESSION_MS, last: nowT });
    return sendWithCookie(res, { ok: true, user: pubUser(u), idleMs: cfg.idleMs }, 'rmsid=' + t + '; HttpOnly; SameSite=Strict; Path=/; Max-Age=' + SESSION_MS / 1000);
  }
  const sess = sessionLookup(req), me = sess.user;
  if (!me) {
    const e = userError(sess.idle ? 'Sesi berakhir karena tidak ada aktivitas selama ' + idleText() + '. Silakan login kembali.' : 'Silakan masuk dulu.', 401);
    if (sess.idle) e.idle = true;
    throw e;
  }
  if (m !== 'GET' && p !== '/api/logout' && p !== '/api/ping') sess.s.last = Date.now();     // setiap perubahan data adalah aktivitas
  const needAdmin = () => { if (me.role !== 'admin') throw userError('Hanya admin (Kepala Rekam Medis) yang boleh melakukan ini.', 403); };
  if (m === 'GET' && p === '/api/me') return sendJson(res, 200, { ok: true, user: pubUser(me), idleMs: cfg.idleMs, idleLeft: idleLeft(sess.s) });
  if (m === 'POST' && p === '/api/ping') {                    // browser melapor: ada aktivitas {ago} milidetik yang lalu (laporan ditunda sebentar agar hemat)
    const b = await readJson(req).catch(() => ({})), ago = Math.max(0, Math.min(Number(b && b.ago) || 0, cfg.idleMs || 0)), now = Date.now();
    sess.s.last = Math.max(sess.s.last, now - ago);              // tidak pernah mundur: tab lain mungkin lebih baru
    return sendJson(res, 200, { ok: true, idleMs: cfg.idleMs, idleLeft: idleLeft(sess.s) });
  }
  if (m === 'POST' && p === '/api/logout') {
    sessions.delete(tokenOf(req));
    return sendWithCookie(res, { ok: true }, 'rmsid=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0');
  }
  if (m === 'POST' && p === '/api/password') {
    const b = await readJson(req);
    if (!checkPw(me, b.old)) throw userError('Sandi saat ini salah.', 403);
    const nw = String(b.nw || '');
    if (nw.length < 8) throw userError('Sandi baru minimal 8 karakter.');
    if (nw === String(b.old)) throw userError('Sandi baru harus berbeda dari sandi lama.');
    Object.assign(me, hashPw(nw), { mustChange: false });
    saveUsers();
    return sendJson(res, 200, { ok: true });
  }
  if (me.role === 'perawat' && !perawatBoleh(m, p)) {
    throw userError('Akun Perawat hanya dapat membuka menu Ceklis, Daftar Berkas, Rekap, Raport, dan Dashboard RJ.', 403);
  }
  if (m === 'GET' && p === '/api/users') {
    needAdmin();
    return sendJson(res, 200, { ok: true, cutiStandar: hr.settings.cutiJatah, cutiMax: CUTI_JATAH_MAX, users: users.map(u => { const ci = cutiInfo(u.u, todayIso()); return Object.assign(pubUser(u), { cutiJatah: ci.jatah, cutiKhusus: ci.khusus, cutiUsed: ci.used, cutiPend: ci.pend, cutiSisa: ci.sisa }); }), deleted: hr.deleted.slice(-50).reverse() });
  }
  if (m === 'POST' && p === '/api/users') {
    needAdmin();
    const b = await readJson(req);
    const name = clip(b.name, 100);
    if (name.length < 2) throw userError('Nama lengkap wajib diisi.');
    const role = peranOf(b.role);
    const title = clip(b.title, 60) || JUDUL_BAWAAN[role];
    const u = suggestUsername(String(b.u || '').trim() || name);
    if (!/^[a-z0-9_]{3,20}$/.test(u)) throw userError('Username 3 sampai 20 karakter: huruf kecil, angka, atau garis bawah.');
    if (users.some(x => x.u === u)) throw userError('Username "' + u + '" sudah dipakai. Pilih username lain.', 409);
    if (hr.deleted.some(x => x.u === u)) throw userError('Username "' + u + '" pernah dipakai akun yang sudah dihapus dan riwayat izin / cutinya masih tersimpan. Pilih username lain, misalnya "' + u + '2".', 409);
    if (users.some(x => x.name.toLowerCase() === name.toLowerCase())) throw userError('Sudah ada akun dengan nama yang sama.', 409);
    let pw = String(b.password || '');
    if (pw && pw.length < 8) throw userError('Sandi awal minimal 8 karakter.');
    if (!pw) pw = newPw();
    const kerja = role !== 'perawat' && (b.kerja === 'office' || b.kerja === 'shift') ? b.kerja : '';   // Perawat tidak masuk jadwal Office Hour / Shifting
    const acc = Object.assign({ u, name, role, title, kerja }, hashPw(pw), { mustChange: true });
    users.push(acc);
    saveUsers();
    return sendJson(res, 200, { ok: true, user: pubUser(acc), password: pw });
  }
  const rs = /^\/api\/users\/([a-z0-9_]+)\/reset$/.exec(p);
  if (m === 'POST' && rs) {
    needAdmin();
    const t = users.find(x => x.u === rs[1]);
    if (!t) throw userError('Akun tidak ditemukan.', 404);
    if (t === me) throw userError('Untuk akun sendiri, pakai tombol Ganti sandi.');
    const pw = newPw();
    Object.assign(t, hashPw(pw), { mustChange: true });
    saveUsers();
    for (const [k, s] of sessions) if (s.u === t.u) sessions.delete(k);   // paksa keluar
    return sendJson(res, 200, { ok: true, name: t.name, password: pw });
  }
  const ds = /^\/api\/users\/([a-z0-9_]+)\/delete$/.exec(p);
  if (m === 'POST' && ds) {                                   // hapus akun: konfirmasi {confirm: username}
    needAdmin();
    const t = users.find(x => x.u === ds[1]);
    if (!t) throw userError('Akun tidak ditemukan.', 404);
    const b = await readJson(req);
    const r = deleteAccount(me, t, b.confirm);
    return sendJson(res, 200, { ok: true, name: t.name, batal: r.batal });
  }
  const rl = /^\/api\/users\/([a-z0-9_]+)\/role$/.exec(p);
  if (m === 'POST' && rl) {                                   // ubah peran: Staf <-> Perawat (akun Admin tidak diubah dari sini, supaya tidak ada akun admin yang hilang)
    needAdmin();
    const t = users.find(x => x.u === rl[1]);
    if (!t) throw userError('Akun tidak ditemukan.', 404);
    if (t === me) throw userError('Peran akun sendiri tidak dapat diubah.');
    if (t.role === 'admin') throw userError('Peran Admin tidak diubah dari sini.', 409);
    const b = await readJson(req);
    const role = b.role === 'perawat' ? 'perawat' : b.role === 'staff' ? 'staff' : '';
    if (!role) throw userError('Pilih peran Staf atau Perawat.');
    if (role !== peranOf(t.role)) {
      const lama = JUDUL_BAWAAN[peranOf(t.role)];
      t.role = role;
      if (!t.title || t.title === lama) t.title = JUDUL_BAWAAN[role];
      if (role === 'perawat') t.kerja = '';                      // keluar dari jadwal Office Hour / Shifting
      saveUsers();
      for (const [k, s] of sessions) if (s.u === t.u) sessions.delete(k);   // masuk kembali agar menu sesuai peran baru
    }
    return sendJson(res, 200, { ok: true, user: pubUser(t) });
  }
  const ks = /^\/api\/users\/([a-z0-9_]+)\/kerja$/.exec(p);
  if (m === 'POST' && ks) {                                   // jenis jam kerja: Office Hour / Shifting
    needAdmin();
    const t = users.find(x => x.u === ks[1]);
    if (!t) throw userError('Akun tidak ditemukan.', 404);
    const b = await readJson(req);
    const k = String(b.kerja || '');
    if (k && !KERJA[k]) throw userError('Jenis jam kerja tidak dikenal.');
    if (k && t.role === 'perawat') throw userError('Akun Perawat tidak memakai jam kerja Office Hour / Shifting.');
    t.kerja = k;
    saveUsers();
    return sendJson(res, 200, { ok: true, user: pubUser(t) });
  }

  /* ---- izin, cuti, lembur ---- */
  if (m === 'GET' && p === '/api/hr') return sendJson(res, 200, hrPayload(me));
  if (m === 'POST' && p === '/api/hr/check') {                // pratinjau: aturan yang sama dengan penyimpanan, tanpa menyimpan
    const ev = evaluate(me, await readJson(req));
    return sendJson(res, 200, { ok: true, summary: ev.summary, warnings: ev.warnings });
  }
  if (m === 'POST' && p === '/api/hr/requests') {
    const rec = createRequest(me, await readJson(req));
    return sendJson(res, 200, Object.assign({ created: rec.id, status: rec.status }, hrPayload(me)));
  }
  const ha = /^\/api\/hr\/requests\/([a-f0-9]{12})\/(approve|reject|cancel)$/.exec(p);
  if (m === 'POST' && ha) {
    const b = await readJson(req);
    decideRequest(me, ha[1], ha[2], b.note);
    return sendJson(res, 200, hrPayload(me));
  }
  if (m === 'POST' && p === '/api/hr/holidays') {
    needAdmin();
    const b = await readJson(req);
    const date = needDate(b.date, 'Tanggal libur');
    const nama = clip(b.nama, 100);
    if (nama.length < 3) throw userError('Isi keterangan hari libur.');
    const jenis = HOLIDAY_TYPES.includes(b.jenis) ? b.jenis : 'khusus';
    const dup = hr.holidays.find(h => h.date === date);
    if (dup) throw userError('Tanggal itu sudah ada di daftar (' + dup.nama + '). Hapus dulu bila ingin mengganti.', 409);
    hr.holidays.push({ date, nama, jenis });
    hr.removedHolidays = hr.removedHolidays.filter(d => d !== date);
    saveHr();
    return sendJson(res, 200, hrPayload(me));
  }
  const hd = /^\/api\/hr\/holidays\/(\d{4}-\d{2}-\d{2})$/.exec(p);
  if (m === 'DELETE' && hd) {
    needAdmin();
    const i = hr.holidays.findIndex(h => h.date === hd[1]);
    if (i < 0) throw userError('Tanggal itu tidak ada di daftar.', 404);
    const h = hr.holidays.splice(i, 1)[0];
    if (h.bawaan && !hr.removedHolidays.includes(h.date)) hr.removedHolidays.push(h.date);   // agar tidak ditambahkan lagi saat server dimulai
    saveHr();
    return sendJson(res, 200, hrPayload(me));
  }
  if (m === 'POST' && p === '/api/hr/cuti/reset') {           // reset jatah cuti: satu karyawan ({u}) atau semua ({all:true}); periode baru mulai dari {mulai}, bawaan hari ini
    needAdmin();
    resetCuti(me, await readJson(req));
    return sendJson(res, 200, hrPayload(me));
  }
  if (m === 'POST' && p === '/api/hr/cuti/jatah') {           // jatah cuti per akun: {u, jatah (0-60) atau null = ikut jatah standar, note}
    needAdmin();
    setCutiJatah(me, await readJson(req));
    return sendJson(res, 200, hrPayload(me));
  }
  if (m === 'POST' && p === '/api/hr/settings') {
    needAdmin();
    updateSettings(me, await readJson(req));
    return sendJson(res, 200, hrPayload(me));
  }

  /* ---- jadwal masuk: lihat (semua akun), ubah (hanya admin) ---- */
  if (m === 'GET' && p === '/api/jadwal') return sendJson(res, 200, jdPayload(me, url.searchParams.get('bulan')));
  if (m === 'PUT' && p === '/api/jadwal/sel') {                // satu sel atau rentang tanggal; dry:true = pratinjau dampak tanpa menyimpan
    needAdmin();
    const b = await readJson(req);
    const r = jdSel(me, b, b.dry === true);
    if (r.dry) return sendJson(res, 200, r);
    return sendJson(res, 200, Object.assign(jdPayload(me, b.bulan), { saved: true, info: { dates: r.dates, skipped: r.skipped, changes: r.changes, warnings: r.warnings } }));
  }
  if (m === 'POST' && p === '/api/jadwal/reset') {
    needAdmin();
    const b = await readJson(req);
    const n = jdResetMonth(me, b.bulan);
    return sendJson(res, 200, Object.assign(jdPayload(me, b.bulan), { saved: true, reset: n }));
  }
  if (m === 'POST' && p === '/api/jadwal/pins') {
    needAdmin();
    const b = await readJson(req);
    jdPinAdd(me, b);
    return sendJson(res, 200, jdPayload(me, b.bulan));
  }
  const jpin = /^\/api\/jadwal\/pins\/([a-z0-9_-]{1,40})$/.exec(p);
  if (m === 'PUT' && jpin) {
    needAdmin();
    const b = await readJson(req);
    jdPinSet(me, jpin[1], b.on);
    return sendJson(res, 200, jdPayload(me, b.bulan));
  }
  if (m === 'DELETE' && jpin) {
    needAdmin();
    jdPinDel(me, jpin[1]);
    return sendJson(res, 200, jdPayload(me, url.searchParams.get('bulan')));
  }
  if (m === 'PUT' && p === '/api/jadwal/jam') {
    needAdmin();
    const b = await readJson(req);
    jdJamSet(me, b);
    return sendJson(res, 200, jdPayload(me, b.bulan));
  }

  /* ---- master data: unggah (admin), status, pemanggilan berdasarkan No. RM ---- */
  if (m === 'GET' && p === '/api/master') return sendJson(res, 200, { ok: true, master: masterSummary() });
  if (m === 'GET' && p === '/api/master/search') {
    return sendJson(res, 200, { ok: true, loaded: master.visits.length > 0, patients: searchMaster(url.searchParams.get('q'), url.searchParams.get('limit')) });
  }
  if (m === 'GET' && p === '/api/master/lookup') {
    return sendJson(res, 200, { ok: true, loaded: master.visits.length > 0, visits: lookupMaster(url.searchParams.get('rm')) });
  }
  if (m === 'POST' && p === '/api/master') {
    needAdmin();
    const body = await readJson(req, MASTER_BODY);
    if (!Array.isArray(body.visits) || !body.visits.length) throw userError('Tidak ada data kunjungan di file yang dikirim.');
    if (body.visits.length > 200000) throw userError('Terlalu banyak baris (maksimal 200.000).');
    const mode = body.mode === 'replace' ? 'replace' : 'merge';
    const fresh = new Map();
    let skipped = 0;
    body.visits.forEach(v => { const c = cleanVisit(v); if (c) fresh.set(c.id, c); else skipped++; });
    if (!fresh.size) throw userError('Tidak ada baris yang valid (No. RM dan nama pasien harus terisi).');
    const out = new Map();
    if (mode === 'merge') master.visits.forEach(v => out.set(v.id, v));
    let added = 0, updated = 0;
    fresh.forEach((c, id) => { if (out.has(id)) updated++; else added++; out.set(id, c); });
    master = {
      meta: { fileName: clip(body.fileName, 200), uploadedAt: Date.now(), uploadedBy: me.name, mode, lastAdded: added, lastUpdated: updated },
      visits: Array.from(out.values())
    };
    indexMaster();
    saveMaster();
    return sendJson(res, 200, { ok: true, master: masterSummary(), added, updated, skipped });
  }
  if (m === 'DELETE' && p === '/api/master') {
    needAdmin();
    master = { meta: null, visits: [] };
    indexMaster();
    try { fs.unlinkSync(MASTER_FILE); } catch (_) { /* sudah tidak ada */ }
    return sendJson(res, 200, { ok: true, master: masterSummary() });
  }


  /* ---- dashboard rawat jalan: baca (semua akun), unggah dan hapus (admin) ---- */
  if (m === 'GET' && p === '/api/rj') {
    const c = rjPayload();
    if (req.headers['if-none-match'] === c.etag) { res.writeHead(304, { ETag: c.etag, 'Cache-Control': 'no-cache' }); return res.end(); }
    const gz = /\bgzip\b/.test(String(req.headers['accept-encoding'] || ''));
    const h = { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-cache', ETag: c.etag, Vary: 'Accept-Encoding' };
    if (gz) h['Content-Encoding'] = 'gzip';
    res.writeHead(200, h);
    return res.end(gz ? c.gz : c.json);
  }
  if (m === 'POST' && p === '/api/rj') {
    needAdmin();
    const body = await readJson(req, MASTER_BODY);
    const mode = body.mode === 'replace' ? 'replace' : 'merge';
    const inc = rjIncoming(body);
    if (!inc.rows.length) throw userError('Tidak ada baris yang valid (ID Kunjungan dan Tanggal Registrasi harus terisi).');
    const r = rjApply(inc.rows, mode);
    if (r.store.cols.id.length > RJ_MAX_ROWS) throw userError('Hasil gabungan melebihi ' + RJ_MAX_ROWS.toLocaleString('id-ID') + ' baris. Hapus data lama atau pilih Ganti semua.');
    r.store.meta = {
      fileName: clip(body.fileName, 200), uploadedAt: Date.now(), uploadedBy: me.name, mode, lastRows: inc.rows.length, lastAdded: r.added, lastUpdated: r.updated,
      lastSkipped: inc.skipped + (Number(body.skippedClient) > 0 ? Math.min(Number(body.skippedClient), 1e7) : 0)
    };
    rj = r.store;
    saveRj();
    return sendJson(res, 200, { ok: true, rj: rjSummary(), added: r.added, updated: r.updated, skipped: rj.meta.lastSkipped });
  }
  if (m === 'DELETE' && p === '/api/rj') {
    needAdmin();
    rj = emptyRj();
    rjCache = null;
    try { fs.unlinkSync(RJ_FILE); } catch (_) { /* sudah tidak ada */ }
    return sendJson(res, 200, { ok: true, rj: rjSummary() });
  }

  /* ---- Home: data Barber-Johnson (semua akun yang masuk) dan analisa AI opsional ---- */
  if (m === 'GET' && p === '/api/home') return sendJson(res, 200, { ok: true, bj: bjData(), ai: aiStatus() });
  if (m === 'POST' && p === '/api/home/ai') {
    const body = await readJson(req);
    const y = Math.floor(Number(body.y)), mo = Math.floor(Number(body.m) || 0), key = String(body.room || 'RS').slice(0, 80);
    if (!(y >= 2000 && y <= 2100) || mo < 0 || mo > 12) throw userError('Periode tidak valid.');
    const r = await aiAnalyze(me, y, mo, key);
    return sendJson(res, 200, { ok: true, text: r.text, cached: r.cached, at: r.at, model: r.model });
  }

  /* ---- sensus harian rawat inap: baca (semua akun), unggah / pengaturan / hapus (hanya admin) ---- */
  if (m === 'GET' && p === '/api/sensus') {
    const c = snPayload(url.searchParams.get('dokter'));
    if (req.headers['if-none-match'] === c.etag) { res.writeHead(304, { ETag: c.etag, 'Cache-Control': 'no-cache' }); return res.end(); }
    const gz = /\bgzip\b/.test(String(req.headers['accept-encoding'] || ''));
    const h = { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-cache', ETag: c.etag, Vary: 'Accept-Encoding' };
    if (gz) h['Content-Encoding'] = 'gzip';
    res.writeHead(200, h);
    return res.end(gz ? c.gz : c.json);
  }
  if (m === 'POST' && p === '/api/sensus') {
    needAdmin();
    const body = await readJson(req, MASTER_BODY);
    const mode = body.mode === 'replace' ? 'replace' : body.mode === 'month' ? 'month' : 'merge';
    const inc = snIncoming(body);
    if (!inc.rows.length) throw userError('Tidak ada baris yang valid (ID Kunjungan dan Tanggal Registrasi harus terisi).');
    const r = snApply(inc.rows, mode);
    if (r.rows.length > SN_MAX_ROWS) throw userError('Hasil gabungan melebihi ' + SN_MAX_ROWS.toLocaleString('id-ID') + ' baris. Hapus data lama atau pilih Ganti semua.');
    const latest = rows => rows.reduce((mx, e) => Math.max(mx, snYmOf(e.r)), 0);
    const asOf = latest(inc.rows) >= latest(r.rows) ? snAsOfJakarta(Date.now()) : (snMeta && snMeta.asOf) || 0;   // data bulan terakhir dianggap "sampai hari unggah"
    snRows = r.rows;
    snMeta = {
      fileName: clip(body.fileName, 200), uploadedAt: Date.now(), uploadedBy: me.name, mode, asOf, lastRows: inc.rows.length, lastAdded: r.added, lastUpdated: r.updated, lastRemoved: r.removed,
      lastSkipped: inc.skipped + (Number(body.skippedClient) > 0 ? Math.min(Number(body.skippedClient), 1e7) : 0)
    };
    saveSensus();
    const c = snPayload();
    return sendJson(res, 200, { ok: true, sensus: snSummary(), added: r.added, updated: r.updated, removed: r.removed, skipped: snMeta.lastSkipped, issues: c.calc.issues });
  }
  if (m === 'PUT' && p === '/api/sensus/config') {
    needAdmin();
    const body = await readJson(req);
    snConfig = snCleanConfig(body, true);
    saveSnConfig();
    return sendJson(res, 200, { ok: true, config: snConfig, issues: snPayload().calc.issues });
  }
  if (m === 'DELETE' && p === '/api/sensus') {
    needAdmin();
    snRows = []; snMeta = null; snCache = null;
    try { fs.unlinkSync(SN_FILE); } catch (_) { /* sudah tidak ada */ }
    return sendJson(res, 200, { ok: true, sensus: snSummary() });
  }

  /* ---- pemberkasan: lihat dan pilih Status (semua akun), unggah dan hapus bulan (hanya admin) ---- */
  if (m === 'GET' && p === '/api/pemberkasan') return sendJson(res, 200, pbPayload(url.searchParams.get('bulan')));
  if (m === 'POST' && p === '/api/pemberkasan') {
    needAdmin();
    const body = await readJson(req, MASTER_BODY);
    const inc = pbIncoming(body);
    if (!inc.rows.length) throw userError('Tidak ada baris yang valid (ID Kunjungan, No. RM, Nama Pasien, dan Tanggal Registrasi harus terisi).');
    const r = pbApply(inc.rows);
    if (pb.rows.length > PB_MAX_ROWS) throw userError('Jumlah kunjungan melebihi ' + PB_MAX_ROWS.toLocaleString('id-ID') + '. Hapus bulan lama dulu.');
    const skippedClient = Number(body.skippedClient) > 0 ? Math.min(Number(body.skippedClient), 1e7) : 0;
    pb.meta = { fileName: clip(body.fileName, 200), uploadedAt: Date.now(), uploadedBy: me.name, lastRows: inc.rows.length, lastAdded: r.added, lastUpdated: r.updated, lastSkipped: inc.skipped + skippedClient };
    savePb();
    const latest = inc.rows.reduce((mx, e) => e.reg.slice(0, 7) > mx ? e.reg.slice(0, 7) : mx, '');
    return sendJson(res, 200, Object.assign(pbPayload(latest), { added: r.added, updated: r.updated, unchanged: r.unchanged, missing: r.missing, skipped: pb.meta.lastSkipped, dup: inc.dup }));
  }
  if (m === 'DELETE' && p === '/api/pemberkasan') {
    needAdmin();
    const ym = String(url.searchParams.get('bulan') || '');
    if (!/^\d{4}-\d{2}$/.test(ym)) throw userError('Bulan yang dihapus tidak valid.');
    const before = pb.rows.length;
    pb.rows = pb.rows.filter(r => r.reg.slice(0, 7) !== ym);
    pbReindex();
    if (pb.rows.length !== before) savePb();
    return sendJson(res, 200, Object.assign(pbPayload(''), { removed: before - pb.rows.length }));
  }
  const pbm = /^\/api\/pemberkasan\/(\d{1,18})(\/riwayat)?$/.exec(p);
  if (pbm && m === 'GET' && pbm[2]) {
    const row = pbIndex.get(pbm[1]);
    if (!row) throw userError('Kunjungan tidak ditemukan.', 404);
    return sendJson(res, 200, { ok: true, hist: row.hist, row: pbPub(row) });
  }
  if (pbm && m === 'PUT' && !pbm[2]) {
    const body = await readJson(req);
    const row = pbIndex.get(pbm[1]);
    if (!row) throw userError('Kunjungan tidak ditemukan. Muat ulang daftar.', 404);
    const st = String(body.st == null ? '' : body.st);
    if (st !== '' && PB_STATUS.indexOf(st) < 0) throw userError('Status tidak dikenal.');
    if (body.prev !== undefined && String(body.prev) !== row.st) {      // petugas lain sudah mengubah Status sejak daftar ini dimuat: jangan menimpa diam-diam
      return sendJson(res, 409, { ok: false, error: 'Status berkas ini sudah diubah' + (row.by ? ' oleh ' + String(row.by).split(',')[0] : '') + ' menjadi "' + (row.st || 'belum diisi') + '". Tampilan diperbarui, pilih lagi bila perlu.', row: pbPub(row) });
    }
    let changed = false;
    if (st !== row.st) {
      const now = Date.now();
      row.hist.push({ at: now, by: me.name, from: row.st, to: st });
      if (row.hist.length > PB_HIST_MAX) row.hist.splice(0, row.hist.length - PB_HIST_MAX);
      row.st = st;
      row.by = st ? me.name : '';                                        // petugas dan tanggal dikerjakan terisi otomatis dari akun yang login; dikosongkan bila Status dikosongkan
      row.at = st ? now : 0;
      savePb();
      changed = true;
    }
    return sendJson(res, 200, { ok: true, changed, row: pbPub(row), months: pbMonths() });
  }

  /* ---- dokumen ---- */
  if (m === 'GET' && p === '/api/dokumen') return sendJson(res, 200, { ok: true, docs: dokList(), ...dokMeta() });
  if (m === 'POST' && p === '/api/dokumen') {                      // badan permintaan = isi file; keterangan lewat query string
    const q = {}; ['kunjungan', 'jenis', 'nama', 'fname', 'rm'].forEach(k => { q[k] = url.searchParams.get(k) || ''; });
    const fname = clip(q.fname, 200);
    const ext = ((/\.([A-Za-z0-9]{1,5})$/.exec(fname) || [])[1] || '').toLowerCase();
    if (!DOK_EXT[ext]) throw userError('Jenis file ' + (ext ? '.' + ext : 'tanpa ekstensi') + ' tidak diizinkan. Yang boleh: ' + Object.keys(DOK_EXT).join(', ') + '.', 415);
    const f = dokCheckFields(q);
    const nama = clip(q.nama, 150) || clip(fname.replace(/\.[^.]*$/, ''), 150);
    if (!nama) throw userError('Nama Dokumen wajib diisi.');
    const len = Number(req.headers['content-length']);
    if (len > DOK_MAX + 65536) throw userError('Ukuran file melebihi batas ' + DOK_MAX / 1048576 + ' MB.', 413);
    const buf = await readRaw(req, DOK_MAX);
    if (!buf.length) throw userError('File kosong.');
    if (!dokSniff(buf, ext)) throw userError('Isi file tidak sesuai dengan ekstensi .' + ext + '. File tidak disimpan.', 415);
    const d = { id: crypto.randomBytes(8).toString('hex'), kunjungan: f.kunjungan, jenis: f.jenis, rm: f.rm, pasien: f.pasien, nama, fname, ext, size: buf.length, at: Date.now(), by: me.name, byU: me.u };
    fs.mkdirSync(DOK_DIR, { recursive: true });
    const tmp = dokPath(d) + '.tmp';
    fs.writeFileSync(tmp, buf);
    fs.renameSync(tmp, dokPath(d));
    dok.docs.push(d);
    try { saveDokumen(); } catch (e) { dok.docs.pop(); try { fs.unlinkSync(dokPath(d)); } catch (_) { /* sudah tidak ada */ } throw e; }
    return sendJson(res, 200, { ok: true, doc: d });
  }
  const dk = /^\/api\/dokumen\/([a-f0-9]{16})(\/file)?$/.exec(p);
  if (dk) {
    const d = dok.docs.find(x => x.id === dk[1]);
    if (!d) throw userError('Dokumen tidak ditemukan.', 404);
    const canEdit = me.role === 'admin' || d.byU === me.u;
    if (m === 'GET' && dk[2]) {
      let st; try { st = fs.statSync(dokPath(d)); } catch (_) { throw userError('File dokumen tidak ada di folder data/dokumen (mungkin terhapus atau dipindah).', 404); }
      const info = DOK_EXT[d.ext], asciiName = dokFileName(d).replace(/[^A-Za-z0-9._-]+/g, '_');
      const inline = url.searchParams.get('inline') === '1' && info.inline;
      res.writeHead(200, {
        'Content-Type': info.mime, 'Content-Length': st.size, 'Cache-Control': 'private, no-store', 'X-Content-Type-Options': 'nosniff',
        'Content-Disposition': (inline ? 'inline' : 'attachment') + '; filename="' + asciiName + '"; filename*=UTF-8\'\'' + encodeURIComponent(dokFileName(d))
      });
      return fs.createReadStream(dokPath(d)).on('error', () => res.destroy()).pipe(res);
    }
    if (m === 'POST' && !dk[2]) {                                    // ubah keterangan (bukan isi file)
      if (!canEdit) throw userError('Hanya pengunggah atau admin yang boleh mengubah dokumen ini.', 403);
      const b = await readJson(req);
      const f = dokCheckFields(b, d);
      const nama = clip(b.nama, 150);
      if (!nama) throw userError('Nama Dokumen wajib diisi.');
      Object.assign(d, f, { nama, editedAt: Date.now(), editedBy: me.name });
      saveDokumen();
      return sendJson(res, 200, { ok: true, doc: d });
    }
    if (m === 'DELETE' && !dk[2]) {
      if (!canEdit) throw userError('Hanya pengunggah atau admin yang boleh menghapus dokumen ini.', 403);
      dok.docs = dok.docs.filter(x => x !== d);
      saveDokumen();
      try { fs.unlinkSync(dokPath(d)); } catch (_) { /* file sudah tidak ada */ }
      return sendJson(res, 200, { ok: true });
    }
  }
  if (m === 'POST' && p === '/api/dokumen-jenis') {                  // admin menambah pilihan Jenis Dokumen
    needAdmin();
    const b = await readJson(req);
    const name = clip(b.name, 60);
    if (name.length < 2) throw userError('Nama jenis dokumen minimal 2 karakter.');
    if (dok.jenis.some(x => x.toLowerCase() === name.toLowerCase())) throw userError('Jenis dokumen "' + name + '" sudah ada.', 409);
    if (dok.jenis.length >= DOK_JENIS_MAX) throw userError('Daftar jenis dokumen penuh (maksimal ' + DOK_JENIS_MAX + ').');
    dok.jenis.push(name);
    saveDokumen();
    return sendJson(res, 200, { ok: true, jenis: dok.jenis });
  }
  if (m === 'DELETE' && p === '/api/dokumen-jenis') {                // admin menghapus pilihan (dokumen lama tetap memakai nama jenisnya)
    needAdmin();
    const name = clip(url.searchParams.get('name'), 60);
    if (!dok.jenis.includes(name)) throw userError('Jenis dokumen tidak ditemukan.', 404);
    if (dok.jenis.length <= 1) throw userError('Minimal harus ada satu jenis dokumen.');
    dok.jenis = dok.jenis.filter(x => x !== name);
    saveDokumen();
    return sendJson(res, 200, { ok: true, jenis: dok.jenis });
  }

  if (m === 'GET' && p === '/api/status') return sendJson(res, 200, { ok: true, sheets: sheetsStatus() });
  if (m === 'PUT' && p === '/api/kelompok-dokter') {                // admin: koreksi kelompok dan bidang satu dokter ('' = kembali ke otomatis)
    needAdmin();
    const body = await readJson(req);
    const nama = normDok(body && body.nama), kel = body && body.kel;
    const spes = body && body.spes != null ? body.spes : '';
    if (!nama) throw userError('Nama dokter kosong.');
    if (nama.length > 150) throw userError('Nama dokter terlalu panjang.');
    if (kel !== 'S' && kel !== 'U' && kel !== '') throw userError('Kelompok harus S (Spesialis), U (Umum), atau kosong (otomatis).');
    if (spes !== '' && (typeof spes !== 'string' || !SPES_NAME[spes] || spes === 'LAIN')) throw userError('Bidang spesialis tidak dikenal.');
    if (spes !== '' && kel === 'U') throw userError('Dokter Umum tidak punya bidang spesialis.');
    const key = nama.toLowerCase(), before = kelOf(nama), beforeSp = spesOf(nama);
    if (kel === '' && spes === '') delete kelMap[key]; else kelMap[key] = spes ? 'S:' + spes : kel === '' ? 'S' : kel;
    saveKel();
    if ((kelOf(nama) !== before || spesOf(nama) !== beforeSp) && sheetsConfigured() && sheetsCaps.kd) {      // kolom Kelompok Dokter dan Sub Spesialis di Sheets ikut diperbarui
      data.records.forEach(r => { if (r.sync === 'ok' && normDok(r.dokter).toLowerCase() === key) { r.sync = 'pending'; r.syncError = ''; } });
      saveData();
      syncAll().then(() => pushRekapDokter());
    }
    return sendJson(res, 200, { ok: true, kel: kelMap, nama, now: kelOf(nama), sp: spesOf(nama) });
  }
  if (m === 'GET' && p === '/api/records') return sendJson(res, 200, { ok: true, records: publicRecords(), ...recMeta(), sheets: sheetsStatus() });
  if (m === 'GET' && p === '/api/records/status') {                         // v87: status kirim ke Google untuk beberapa berkas saja (ringan; dipakai halaman setelah Simpan)
    const ids = String(url.searchParams.get('ids') || '').split(',').map(x => x.trim()).filter(Boolean).slice(0, 50);
    const items = ids.map(id => { const r = data.records.find(x => x.id === id); return r ? { id: r.id, sync: r.sync, syncError: r.syncError || '', syncedAt: r.syncedAt || 0 } : { id, gone: true }; });
    return sendJson(res, 200, { ok: true, items, sheets: sheetsStatus() });
  }

  if (m === 'GET' && p === '/api/records/dihapus') {                       // admin: berkas yang pernah dihapus (siapa dan kapan)
    needAdmin();
    return sendJson(res, 200, { ok: true, deleted: data.deletedLog.slice().reverse() });
  }
  if ((m === 'GET' || m === 'POST') && /^\/api\/records\/[^/]+\/(riwayat|buka)$/.test(p)) {
    const parts = p.split('/'), id = decodeURIComponent(parts[3]), rec = data.records.find(r => r.id === id);
    if (!rec) throw userError('Berkas tidak ditemukan.', 404);
    ensureHist(rec);
    if (parts[4] === 'buka') {
      if (m !== 'POST') throw userError('Metode tidak didukung.', 405);
      const last = rec.hist[rec.hist.length - 1], now = Date.now();
      if (!(last && last.by === me.name && now - last.at < HIST_OPEN_GAP)) { histPush(rec, { act: 'buka', by: me.name, at: now }); saveData(); }   // orang yang sama dalam 15 menit tidak dicatat ulang
    } else if (m !== 'GET') throw userError('Metode tidak didukung.', 405);
    return sendJson(res, 200, { ok: true, hist: rec.hist, rm: rec.rm, nama: rec.nama, date: rec.date });
  }

  if (m === 'POST' && p === '/api/records/bulk') {
    const body = await readJson(req);
    if (!Array.isArray(body.records) || !body.records.length) throw userError('Tidak ada berkas yang dikirim.');
    if (body.records.length > 2000) throw userError('Terlalu banyak berkas sekaligus (maksimal 2000).');
    if (me.role === 'perawat' && body.src === 'impor') throw userError('Impor dari Excel tidak tersedia untuk akun Perawat.', 403);
    const { saved, stats } = upsertMany(body.records, me.name, body.src === 'impor' ? 'impor' : '');
    // v87: berkas sudah tersimpan di komputer ini (upsertMany menulis ke disk). Pengiriman ke Google berjalan di latar belakang dan TIDAK ditunggu,
    // supaya Simpan selesai seketika. Halaman menanyakan hasilnya lewat GET /api/records/status; yang gagal tetap menunggu dan dicoba lagi tiap menit.
    if (!sheetsConfigured()) saved.forEach(r => { if (r.sync !== 'ok') r.sync = 'off'; });
    syncAll().catch(() => {});
    const out = { ok: true, saved: saved.map(pubRec), stats, ...recMeta(), sheets: sheetsStatus() };
    if (body.src === 'impor' || body.full === true) out.records = publicRecords();         // Simpan dari Ceklis cukup membawa berkas yang disimpan (daftar penuh bisa ribuan baris)
    return sendJson(res, 200, out);
  }

  if (m === 'DELETE' && p.startsWith('/api/records/')) {
    needAdmin();
    const id = decodeURIComponent(p.slice('/api/records/'.length));
    const i = data.records.findIndex(r => r.id === id);
    if (i < 0) throw userError('Berkas tidak ditemukan.', 404);
    const rec = data.records.splice(i, 1)[0];
    data.deletedLog.push({ rm: rec.rm, nama: rec.nama, date: rec.date, at: Date.now(), by: me.name, hn: (rec.hist || []).length, last: clip(rec.by, 150) });
    if (data.deletedLog.length > HIST_DELETED_MAX) data.deletedLog.splice(0, data.deletedLog.length - HIST_DELETED_MAX);
    if (sheetsConfigured()) {
      const keys = [{ rm: rec.rm, date: rec.date }];
      if (rec.sheetKey && keyOf(rec.sheetKey.rm, rec.sheetKey.date) !== keyOf(rec.rm, rec.date)) keys.push({ rm: rec.sheetKey.rm, date: rec.sheetKey.date });
      keys.forEach(k => data.pendingDeletes.push(k));
    }
    saveData();
    await withTimeout(syncAll().catch(() => {}), 40 * 1000);
    return sendJson(res, 200, { ok: true, records: publicRecords(), ...recMeta(), sheets: sheetsStatus() });
  }

  if (m === 'POST' && p === '/api/sync') {
    const body = await readJson(req);
    if (body.all && me.role === 'perawat') throw userError('"Kirim ulang semua" tidak tersedia untuk akun Perawat.', 403);
    if (body.all) {                                       // kirim ulang semua berkas, mis. setelah spreadsheet diganti
      data.records.forEach(r => { r.sync = 'pending'; r.syncError = ''; });
      saveData();
    }
    await withTimeout(syncAll().catch(() => {}), 10 * 60 * 1000);
    return sendJson(res, 200, { ok: true, records: publicRecords(), ...recMeta(), sheets: sheetsStatus() });
  }

  if (m === 'POST' && p === '/api/pull') {
    const pull = await pullFromSheets();
    return sendJson(res, 200, { ok: true, pull, records: publicRecords(), ...recMeta(), sheets: sheetsStatus() });
  }

  throw userError('Alamat tidak dikenal.', 404);
}

function serveStatic(req, res, url) {
  if (req.method !== 'GET' && req.method !== 'HEAD') { res.writeHead(405); return res.end(); }
  let rel;
  try { rel = decodeURIComponent(url.pathname); } catch (_) { res.writeHead(400); return res.end(); }
  if (rel === '/') rel = '/index.html';
  const file = path.normalize(path.join(PUBLIC_DIR, rel));
  if (file !== PUBLIC_DIR && !file.startsWith(PUBLIC_DIR + path.sep)) { res.writeHead(403); return res.end('Dilarang'); }
  fs.readFile(file, (err, buf) => {
    if (err) { res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' }); return res.end('Tidak ditemukan'); }
    res.writeHead(200, { 'Content-Type': MIME[path.extname(file).toLowerCase()] || 'application/octet-stream', 'Cache-Control': 'no-store' });
    res.end(req.method === 'HEAD' ? undefined : buf);
  });
}

const server = http.createServer(async (req, res) => {
  try {
    req.via = remoteGate(req, res);
    if (!req.via) return;
    if (req.via === 'local' && !hostAllowed(req)) { res.writeHead(403, { 'Content-Type': 'text/plain; charset=utf-8' }); return res.end('Host tidak diizinkan'); }
    const url = new URL(req.url, 'http://0.0.0.0');
    if (url.pathname.startsWith('/api/')) return await handleApi(req, res, url);
    return serveStatic(req, res, url);
  } catch (e) {
    if (res.headersSent) return res.end();
    if (e && e.user) return sendJson(res, e.status || 400, e.idle ? { ok: false, error: e.message, idle: true } : { ok: false, error: e.message });
    console.error(e);
    sendJson(res, 500, { ok: false, error: 'Kesalahan di server lokal: ' + (e && e.message || e) });
  }
});

server.on('error', e => {
  if (e.code === 'EADDRINUSE') {
    console.error('Port ' + cfg.port + ' sedang dipakai program lain (mungkin server ceklis yang sudah berjalan).');
    console.error('Tutup jendela server yang lama, atau ubah "port" di config.json.');
  } else {
    console.error('Server gagal dijalankan: ' + e.message);
  }
  process.exit(1);
});

function openBrowser(url) {
  try {
    const opts = { stdio: 'ignore', detached: true };
    if (process.platform === 'win32') spawn('cmd', ['/c', 'start', '""', url], opts).unref();
    else if (process.platform === 'darwin') spawn('open', [url], opts).unref();
    else spawn('xdg-open', [url], opts).unref();
  } catch (_) { /* buka manual */ }
}

loadData();
loadUsers();
loadHr();
loadMaster();
loadRj();
loadSensus();
loadDokumen();
loadPb();
loadJadwal();
function removePid() { try { if (fs.readFileSync(PID_FILE, 'utf8').trim() === String(process.pid)) fs.unlinkSync(PID_FILE); } catch (_) { /* tidak ada */ } }
process.on('exit', removePid);
process.on('SIGINT', () => process.exit(0));
process.on('SIGTERM', () => process.exit(0));
server.listen(cfg.port, cfg.host, () => {
  try { fs.writeFileSync(PID_FILE, String(process.pid)); } catch (_) { /* tanpa PID, stop.bat memakai cara lain */ }
  const url = 'http://192.168.20.71:' + cfg.port;
  console.log('');
  console.log('  Ceklis Kelengkapan Rekam Medis berjalan di ' + url);
  console.log('  Data lokal   : ' + DATA_DIR);
  console.log('  Master data  : ' + (master.visits.length ? master.visits.length + ' kunjungan (' + masterIdx.size + ' pasien)' : 'belum diunggah (menu Master Data)'));
  console.log('  Google Sheets: ' + (sheetsConfigured() ? 'disambungkan' : 'BELUM disambungkan (lihat PANDUAN.md)'));
  console.log('  Akses global : ' + (cfg.remote.secret ? 'aktif lewat Apps Script (kunci diatur)' : 'mati') + (cfg.remote.direct ? (cfg.remote.secret ? ', ' : '') + 'alamat tunnel boleh dibuka langsung' : '') + (cfg.remote.secret || cfg.remote.direct ? '' : ' (lihat PANDUAN.md, bagian Akses Global)'));
  console.log('  Dokumen      : ' + dok.docs.length + ' berkas (folder data/dokumen, batas ' + (DOK_MAX / 1048576) + ' MB per file)');
  console.log('  Pemberkasan  : ' + pb.rows.length + ' kunjungan rawat inap (data/pemberkasan.json)');
  console.log('  Jadwal Masuk : ' + jd.pins.filter(p => p.on).length + ' aturan tetap aktif, ' + Object.keys(jd.frozen).length + ' bulan terkunci (data/jadwal.json)');
  console.log('  Izin/Cuti/Lembur: ' + hr.requests.length + ' pengajuan, ' + hr.holidays.length + ' tanggal libur (data/pengajuan.json)');
  if (!['127.0.0.1', 'localhost', '::1'].includes(cfg.host)) {
    console.log('  Peringatan   : server terbuka untuk komputer lain di jaringan. Pastikan jaringan ini aman.');
    Object.values(require('os').networkInterfaces()).flat().filter(a => a && a.family === 'IPv4' && !a.internal)
      .forEach(a => console.log('  Alamat HP/tab: http://' + a.address + ':' + cfg.port + '   (HP harus di WiFi yang sama)'));
  }
  console.log('  Batas pengingat: berkas tidak lengkap lebih dari ' + (cfg.overdueHours || 24) + ' jam.');
  console.log('  Keamanan sesi: keluar otomatis bila tidak dipakai ' + Math.round(cfg.idleMs / 60000) + ' menit ("idleMinutes" di config.json).');
  console.log('  Menghentikan server: Ctrl+C bila jendela ini terlihat, atau jalankan stop.bat (stop.sh) bila berjalan tersembunyi.');
  console.log('  (c) 2026 Muhammad Mulya Syahbana, A.Md.RMIK');
  console.log('');
  if (cfg.openBrowser) openBrowser(url);
  if (sheetsConfigured() && (data.pendingDeletes.length || data.records.some(r => r.sync !== 'ok'))) syncAll().catch(() => {});
  else refreshCapsSoon();                                    // v87: kenali kemampuan Code.gs sejak server dimulai, supaya Simpan pertama tidak menunggu ping
});
