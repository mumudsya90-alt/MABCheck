/**
 * Penerima data Ceklis Kelengkapan Rekam Medis -> Google Sheets
 * RS Bhakti Mulia
 *
 * Cara pasang (ringkas, versi lengkap ada di PANDUAN.md):
 *  1. Buka spreadsheet, menu Ekstensi > Apps Script.
 *  2. Hapus isi Code.gs bawaan, tempel seluruh isi file ini.
 *  3. Ganti TOKEN di bawah dengan kata sandi acak yang panjang (minimal 20 karakter).
 *     Kata sandi yang sama harus ditulis di config.json pada komputer yang menjalankan aplikasi.
 *  4. Deploy > Deployment baru > jenis "Aplikasi web":
 *       Jalankan sebagai: Saya
 *       Yang memiliki akses: Siapa saja
 *     Setujui izin yang diminta, lalu salin URL yang berakhiran /exec ke config.json.
 *
 * Skrip ini hanya menulis ke kolom isian (B, C, D, K sampai AR, AS sampai BC untuk komponen 33-41,
 * ket. formulir tindakan, nama perawat, BD sampai BG untuk komponen 42-45, serta BH dan BI untuk ruangan
 * dan dokter dari master data, serta BJ sampai BS untuk komponen 46-55, BT untuk ket. Tanda Tangan PPA,
 * dan BU sampai BV untuk komponen 56-57: Hak dan Kewajiban, Pernyataan Pembiayaan, BW untuk komponen 58: Laporan Kematian,
 * BX untuk ket. Penolakan Tindakan, BY sampai CA riwayat, CB sampai CG untuk komponen 59-64, CH untuk ket. Lembar Asuransi,
 * CI untuk Riwayat Petugas: ringkasan siapa yang menyimpan berkas dan kapan, hanya dituliskan oleh aplikasi) pada tab data.
 * Urutan kolom di sheet TIDAK mengikuti urutan tampilan di aplikasi. Urutan tampilan hanya diatur di index.html (PRIORITY).
 * Kolom rumus (A dan E sampai J) dan sheet Rekap tidak disentuh.
 *
 * Perubahan v91 (formulir baru dan akses global):
 *  - 5 komponen baru (nomor 67 sampai 71): Formulir PITC, Formulir Code Blue, Formulir Persetujuan Rujuk, Formulir Transfer Internal, dan
 *    Formulir Serah Terima Radiologi. Kolomnya ditambahkan di UJUNG tabel (CQ sampai CU, setelah CO Kelompok Dokter dan CP Sub Spesialis), jadi tidak
 *    ada kolom lama yang bergeser. Rumus hitung E, F, G dan tab rekap ikut menghitungnya; rumus lama diperbarui otomatis sekali dan tidak diperbarui dua kali.
 *    Tata letak di layar (formulir sejenis berdekatan) hanya diatur di index.html, bukan di urutan kolom.
 *  - Akses global: skrip ini juga dapat melayani halaman aplikasi (doGet) dan meneruskan permintaannya ke server RS (rmcekProxy), supaya halaman
 *    dapat dibuka dari mana saja lewat alamat Apps Script. Data tetap di server RS. Aktif bila REMOTE_URL dan REMOTE_KEY di CONFIG diisi (lihat PANDUAN.md).
 *    Kiriman data dari aplikasi ke Sheets (doPost + TOKEN) tidak berubah.
 *
 * Perubahan v90 (Total Berkas per formulir):
 *  - Total Berkas = Lengkap + Tidak Lengkap pada formulir itu (ditulis sebagai rumus penjumlahan di sel). N/A dan belum diisi tidak dihitung.
 *    Hasil REAL = Berkas REAL / Total Berkas x 100%. Hasil = Berkas REAL / Lengkap x 100% (tidak berubah dari v89).
 *  - Tab "Rekap Dokter" mendapat kolom Tidak Lengkap per formulir; kolom "Jumlah Berkas (semua)" tetap berisi seluruh berkas dokter.
 *  - Penulisan berkas dari aplikasi tetap hemat (v87): dropdown bulan di tab data hanya ditulis ulang bila ada bulan baru; penyegaran penuh
 *    dan penghitungan tab rekap terjadi pada aksi writeTab, yang oleh aplikasi sudah ditunda sampai penyimpanan mereda.
 *
 * Perubahan v89 (rumus Hasil dan tab terpisah):
 *  - Hasil = Berkas REAL / Lengkap x 100% (menggantikan Lengkap / Total Berkas), untuk tiap elemen, gabungan, dan subtotal. Kosong bila belum ada yang Lengkap.
 *  - Tab baru "Rekap Dokter Spesialis" (per bidang) dan "Rekap Dokter Umum": satu baris per dokter per elemen dengan rincian Lengkap, Tidak Lengkap,
 *    Berkas REAL, Lengkap sesudah dilengkapi, N/A, dan belum diisi. Masing-masing punya dropdown bulan di sel B2.
 *  - Tab "Rekap Dokter" tetap ada sebagai gabungan.
 *
 * Perubahan v88 (rekap dokter bulanan dengan dropdown):
 *  - Tab data: sel A1 (semula judul "No") menjadi dropdown bulan menurut tanggal pulang (kolom B). Memilih bulan menyembunyikan baris bulan lain;
 *    "Semua bulan" menampilkan semuanya. Tidak ada baris yang dipindah atau dihapus, kolom tidak bergeser, dan sinkron aplikasi tetap membaca semua baris.
 *  - Tab "Rekap Dokter": dropdown bulan di sel B2. Isinya dihitung oleh skrip ini langsung dari tab data (kiriman writeTab untuk tab ini
 *    hanya dipakai sebagai tanda untuk menghitung ulang).
 *  - Berkas REAL = elemen Lengkap dan tidak pernah tercatat Tidak Lengkap (kolom riwayat CA).
 *  - Format setiap kolom ditetapkan ulang pada tiap penulisan: kolom jumlah = angka biasa, hanya kolom Hasil dan Hasil REAL = persen
 *    (sisa format persen pada kolom jumlah membuat 45 berkas tampil sebagai 4500%). Rumus persen dibatasi paling tinggi 100%.
 *  - Sesudah dipasang: jalankan fungsi siapkanBulanan sekali dari editor Apps Script, lalu buat versi deployment baru.
 *
 * Perubahan v87 (lebih cepat; isi sheet dan kolomnya TIDAK berubah):
 *  - Pemeriksaan dan penyiapan struktur kolom (ensureCols_) tidak lagi dijalankan pada setiap permintaan: paling sering sekali tiap 10 menit
 *    (dicatat di CacheService; versi kode baru otomatis memicunya sekali). Aksi list dan repair tetap memeriksa setiap kali.
 *  - Aksi writeTab (tab Rekap Dokter) tidak menyentuh tab data, jadi tidak lagi memeriksa tab data dan struktur kolomnya.
 *  - Satu berkas ditulis dengan sedikit panggilan ke Spreadsheet (format teks dalam satu panggilan, nilai per blok kolom yang berurutan),
 *    semula sekitar 35 panggilan per berkas. Kolom yang ditulis dan nilainya sama persis seperti sebelumnya.
 *  - writeTab dan penghapusan baris memakai RangeList (satu panggilan untuk banyak rentang).
 *
 * Perubahan v85 (sub spesialis):
 *  - Kolom baru CP "Sub Spesialis" (bidang spesialis, mis. Penyakit Dalam, Anak, Obstetri dan Ginekologi) di belakang CO. Diisi aplikasi dari gelar pada nama dokter
 *    (Sp.PD, Sp.A, Sp.OG, ...; koreksi admin di aplikasi ikut), kosong untuk Dokter Umum. Hanya ditulis aplikasi; boleh dipakai untuk menyaring atau mengurutkan di Sheets.
 *  - Tab "Rekap Dokter" kini bertingkat: Dokter Spesialis > tiap bidang spesialis (dengan subtotal sendiri) > Dokter Umum > tanpa nama dokter. Aksi writeTab tidak berubah.
 *  - Aksi ping menjawab sp: 1 selain kd: 1. Aplikasi lama tanpa field sp tetap diterima; kolom CP dibiarkan.
 *
 * Perubahan v84 (kelompok dokter):
 *  - Kolom baru CO "Kelompok Dokter" (Spesialis / Umum) di belakang CN. Diisi aplikasi dari nama dokter (gelar Sp. = Spesialis, selain itu Umum;
 *    koreksi admin di aplikasi ikut). Hanya ditulis aplikasi, tidak dibaca balik, boleh dipakai untuk menyaring atau mengurutkan di Sheets.
 *  - Tab baru "Rekap Dokter" dibuat dan ditulis ulang otomatis oleh aplikasi (aksi writeTab): dokter dikelompokkan Dokter Spesialis, Dokter Umum, lalu tanpa nama,
 *    dengan numerator / denumerator / hasil untuk 5 elemen fokus. Jangan diedit; tab data dan sheet Rekap tidak disentuh.
 *  - Aksi ping menjawab kd: 1 supaya aplikasi tahu Code.gs ini sudah v84. Aplikasi lama tanpa kolom kd tetap diterima.
 *
 * Perbaikan v57 (galat "Pilihan tidak dikenal - Pilih Lengkap, Tidak Lengkap, atau N/A."):
 *  Galat itu berasal dari aturan dropdown (validasi data) milik sel di spreadsheet, bukan dari jaringan atau token.
 *  Dropdown seharusnya hanya di kolom ceklis (K-AP, AS-BA, BD-BG, BJ-BS, BU-BW). Bila aturan itu ikut menutupi kolom
 *  teks (AQ-AR, BB-BC, BH-BI, BT, BX), isian teks seperti nama perawat, ruangan, dan dokter ditolak. Skrip kini
 *  membersihkan aturan di kolom teks itu secara otomatis saat penulisan ditolak, lalu mengulang. Bila masih ada sel
 *  yang menolak, pesan galat menyebut kolom, judul, dan barisnya. Bisa juga dijalankan manual dari editor
 *  Apps Script: pilih fungsi perbaikiSpreadsheet atau diagnosaValidasi lalu klik Jalankan.
 *
 * Perubahan v58:
 *  - Kolom baru BW (komponen 58, Laporan Kematian) dan BX (Ket. Penolakan Tindakan, isian manual) ditambahkan di belakang BV.
 *    Kolom lama tidak bergeser. Kiriman dari aplikasi versi lama (55 atau 57 komponen) tetap diterima dan tidak mengosongkan BW-BX.
 *  - Judul tiga kolom diselaraskan dengan nama baru di aplikasi (L, AN, AO), HANYA bila judulnya masih persis seperti nama lama.
 *    Judul yang sudah Anda ubah sendiri tidak disentuh.
 *
 * Perubahan v59:
 *  - Penilaian Lengkap / Tidak Lengkap / N/A kini berlaku untuk SEMUA kolom komponen dari K sampai BX
 *    (K-AP, AS-BA, BD-BG, BJ-BS, BU-BW). Sebelumnya dropdown, warna otomatis, dan rumus E-H hanya menutup K-AP.
 *    Kolom keterangan / nama (AQ-AR, BB-BC, BH-BI, BT, BX) tetap isian teks bebas dan tidak ikut dihitung.
 *    Perluasan berjalan otomatis pada kiriman pertama setelah Code.gs ini dipasang, atau manual lewat fungsi perluasPenilaian.
 *
 * Perubahan v82:
 *  - Dua komponen baru di kolom CJ-CK (komponen 65 Resume Medis, 66 Assesmen Medis Awal), di belakang CI agar kolom lama TIDAK bergeser.
 *    Dropdown, warna otomatis, lebar, dan judulnya dibuat otomatis pada kiriman pertama; rumus E-G ikut menghitung CJ-CK.
 *  - Tiga kolom teks di CL-CN untuk rincian butir (Formulir Tindakan 7 butir, Lembar anestesi pra sedasi 7, Lembar Edukasi 1, Assesmen Medis Awal 10):
 *    CL kode rincian (25 karakter, jangan diubah), CM kode riwayat rincian (butir yang pernah tidak lengkap), CN keterangan butir yang tidak lengkap
 *    (hanya dituliskan aplikasi, mudah dibaca). Status komponen di sheet mengikuti rincian; bila Anda mengubah status komponen langsung di sheet,
 *    aplikasi menganggap itu perubahan manual dan mengosongkan rincian komponen tersebut.
 *  - Jawaban aksi ping dan list kini memuat n = 66 (jumlah komponen). Aplikasi memakainya untuk tahu bahwa Code.gs ini sudah terpasang; sebelum itu
 *    aplikasi hanya mengirim 64 komponen. Kiriman 32 sampai 64 komponen dari aplikasi versi lama tetap diterima dan tidak mengosongkan CJ-CN.
 *
 * Perubahan v70:
 *  - Kolom baru CI "Riwayat Petugas" (di belakang CH, kolom lama tidak bergeser): ringkasan 8 entri terakhir siapa yang menyimpan
 *    berkas dan kapan, dari yang lama ke yang baru, supaya nama petugas sebelumnya tetap terlihat di spreadsheet walaupun kolom
 *    perawat (BC) tertimpa. Hanya dituliskan oleh aplikasi; tidak dibaca balik dan tidak mempengaruhi penilaian. Judul dan lebar
 *    kolom dibuat otomatis pada kiriman pertama. Kiriman dari aplikasi lama (tanpa riwayat) tidak mengosongkan CI.
 *  - v69.1: zona waktu spreadsheet yang kosong tidak lagi menggagalkan penulisan berkas yang pernah tidak lengkap (dipakai WIB).
 *
 * Perubahan v69:
 *  - Enam komponen baru (59-64: Hasil PA Luar, IC Venti Luar, Lembar Rujuk Luar, Resume Medis Luar, BKKBN, Lembar Asuransi)
 *    di kolom CB sampai CG, dan CH untuk Ket. Lembar Asuransi (isian manual: asuransi apa). Semuanya di belakang kolom riwayat CA
 *    supaya kolom lama TIDAK bergeser. Dropdown, warna otomatis, lebar kolom, dan judulnya dibuat otomatis pada kiriman pertama.
 *    Rumus E-G ikut menghitung CB-CG (rumus lama sampai BW diperluas sendiri; yang sudah Anda ubah sendiri dan tidak dikenali dibiarkan).
 *    Kode riwayat di CA kini 64 karakter (kode lama 58 karakter tetap dibaca). Kiriman dari aplikasi lama (32 sampai 58 komponen)
 *    tetap diterima dan tidak mengosongkan CB-CH.
 *  - Judul kolom V dan W diselaraskan dengan nama baru di aplikasi: "12. Persetujuan Pemberian Produk" (semula Lembar persetujuan
 *    transfusi) dan "13. Bukti Pemberian Darah Non Dropping" (semula Lembar kantong darah), HANYA bila judulnya masih persis seperti nama lama.
 */
var CONFIG = {
  TOKEN: '626d0759a230ed8c87f869c7578428fb',
  REMOTE_URL: '',                // AKSES GLOBAL (opsional): alamat https publik server RS, mis. https://ceklis.rs-anda.id (Cloudflare Tunnel). Kosong = mati
  REMOTE_KEY: '',                // kunci rahasia panjang (minimal 16 karakter), SAMA dengan "remote" > "secret" di config.json. Jangan dibagikan
  REMOTE_MAX_UPLOAD_MB: 10,      // batas ukuran satu berkas yang diunggah lewat halaman Apps Script (batas bawaan aplikasi 20 MB hanya berlaku di alamat lokal)
  SHEET_NAME: 'Data Ceklis',     // nama tab data
  SHEET_GID: 63626497,           // cadangan: dipakai bila nama tab tidak ditemukan
  FIRST_DATA_ROW: 2
};

var CODE_VERSION = 'v91';    // bagian kunci cache pemeriksaan struktur: NAIKKAN setiap kali ensureCols_ atau struktur kolom berubah, supaya versi baru memeriksa sekali
var ENSURE_TTL_ = 600;       // detik: jeda minimum antara dua pemeriksaan struktur kolom

var N_ITEMS = 32;
var COL_DATE = 2;      // B  Tgl pulang / selesai layanan
var COL_RM = 3;        // C  No. RM
var COL_NAMA = 4;      // D  Nama pasien
var COL_ITEM1 = 11;    // K  komponen 1 ... AP komponen 32, AQ ket. barcode, AR ket. lain-lain
var COL_LAST = COL_ITEM1 + N_ITEMS + 1;   // 44 = AR
var N_EXTRA = 9;                          // komponen tambahan 33-41
var COL_EXTRA1 = COL_LAST + 1;            // 45 = AS komponen 33 ... BA komponen 41
var COL_K40 = COL_EXTRA1 + N_EXTRA;       // 54 = BB ket. formulir tindakan
var COL_PERAWAT = COL_K40 + 1;            // 55 = BC nama perawat
var N_NEW = 4;                            // komponen tambahan baru 42-45
var COL_NEW1 = COL_PERAWAT + 1;           // 56 = BD komponen 42 ... BG komponen 45
var N_UPTO_PPA = N_ITEMS + N_EXTRA + N_NEW + 10;   // 55 (32 + 9 + 4 + 10 PPA): panjang isi ceklis versi sebelumnya
var N_TAIL = 2;                           // komponen 56-57: Hak dan Kewajiban, Pernyataan Pembiayaan
var N_UPTO_TAIL = N_UPTO_PPA + N_TAIL;    // 57: panjang isi ceklis versi sebelumnya (dengan Hak dan Kewajiban, Pernyataan Pembiayaan)
var N_UPTO_T58 = N_UPTO_TAIL + 1;         // 58 (komponen 58 = Laporan Kematian): panjang isi ceklis versi sebelumnya
var N_T64 = 6;                            // komponen 59-64: Hasil PA Luar, IC Venti Luar, Lembar Rujuk Luar, Resume Medis Luar, BKKBN, Lembar Asuransi
var N_UPTO_T64 = N_UPTO_T58 + N_T64;       // 64: panjang isi ceklis versi sebelumnya (v69 - v81)
var N_T66 = 2;                            // komponen 65-66: Resume Medis, Assesmen Medis Awal (CJ-CK)
var N_UPTO_T66 = N_UPTO_T64 + N_T66;       // 66: panjang isi ceklis versi sebelumnya (v82 - v90)
var N_T71 = 5;                            // komponen 67-71: Formulir PITC, Code Blue, Persetujuan Rujuk, Transfer Internal, Serah Terima Radiologi (CQ-CU)
var N_TOTAL = N_UPTO_T66 + N_T71;         // 71
var COL_NEW_END = COL_NEW1 + N_NEW - 1;   // 59 = BG
var N_INFO = 2;                           // ruangan dan dokter (dari master data)
var COL_INFO1 = COL_NEW_END + 1;          // 60 = BH ruangan, 61 = BI dokter
var COL_INFO_END = COL_INFO1 + N_INFO - 1; // 61 = BI
var N_PPA = 10;                           // komponen 46-55: Nama PPA ... Tanggal Pemberian Informasi
var COL_PPA1 = COL_INFO_END + 1;          // 62 = BJ komponen 46 ... 71 = BS komponen 55
var COL_K47 = COL_PPA1 + N_PPA;           // 72 = BT ket. Tanda Tangan PPA (isi manual)
var COL_TAIL1 = COL_K47 + 1;             // 73 = BU komponen 56, 74 = BV komponen 57 (di belakang BT agar kolom lama tidak bergeser)
var COL_T58 = COL_TAIL1 + N_TAIL;         // 75 = BW komponen 58: Laporan Kematian
var COL_K2 = COL_T58 + 1;                 // 76 = BX ket. Penolakan Tindakan (isian manual: tindakan apa yang ditolak)
var COL_RIW_N = COL_K2 + 1;               // 77 = BY jumlah komponen yang PERNAH tidak lengkap (riwayat permanen)
var COL_RIW_AT = COL_RIW_N + 1;           // 78 = BZ waktu pertama berkas tercatat tidak lengkap
var COL_RIW = COL_RIW_AT + 1;             // 79 = CA kode riwayat: 64 karakter, T = komponen itu pernah tidak lengkap, titik = belum pernah
var COL_T59 = COL_RIW + 1;                // 80 = CB komponen 59 ... 85 = CG komponen 64 (di belakang CA agar kolom lama tidak bergeser)
var COL_K64 = COL_T59 + N_T64;            // 86 = CH ket. Lembar Asuransi (isian manual: asuransi apa)
var COL_HIST = COL_K64 + 1;               // 87 = CI Riwayat Petugas (ringkasan siapa yang menyimpan dan kapan; hanya ditulis aplikasi, tidak dibaca balik)
var COL_T65 = COL_HIST + 1;                 // 88 = CJ komponen 65, 89 = CK komponen 66 (di belakang CI agar kolom lama tidak bergeser)
var COL_SB = COL_T65 + N_T66;               // 90 = CL kode rincian butir (25 karakter: L / T / N / titik)
var COL_SBRIW = COL_SB + 1;                 // 91 = CM kode riwayat rincian (T = butir itu pernah tidak lengkap)
var COL_SBT = COL_SBRIW + 1;                // 92 = CN keterangan butir yang tidak lengkap (hanya ditulis aplikasi)
var SUB_N = 25;                             // jumlah butir rincian: 7 + 7 + 1 + 10
var COL_KD = COL_SBT + 1;                   // 93 = CO kelompok dokter (Spesialis / Umum; hanya ditulis aplikasi)
var COL_SP = COL_KD + 1;                    // 94 = CP sub spesialis (bidang spesialis; hanya ditulis aplikasi)
var COL_T67 = COL_SP + 1;                   // 95 = CQ komponen 67 ... 99 = CU komponen 71 (di belakang CP agar kolom lama tidak bergeser)
var COL_END = COL_T67 + N_T71 - 1;          // 99 = CU
var LEGACY_LENGTHS = [N_ITEMS, N_ITEMS + N_EXTRA, N_ITEMS + N_EXTRA + N_NEW, N_UPTO_PPA, N_UPTO_TAIL, N_UPTO_T58, N_UPTO_T64, N_UPTO_T66];   // 32, 41, 45, 55, 57, 58, 64, 66: kiriman versi lama, dilengkapi dengan titik
var PPA_HEAD = ['Nama PPA', 'Tanda Tangan PPA', 'Simbol', 'Singkatan', 'Diagnosa', 'Prosedur', 'Form Rujukan RSBM', 'Monitoring Ambulan', 'Lembar APS', 'Tanggal Pemberian Informasi', 'Ket. Tanda Tangan PPA'];
var INFO_HEAD = ['Ruangan', 'Dokter'];
var NEW_HEAD = ['Lembar Edukasi', 'Observasi Bayi', 'BA Serah Terima Bayi', 'Lembar Resuscitate'];
var TAIL_HEAD = ['Hak dan Kewajiban', 'Pernyataan Pembiayaan'];
var T58_HEAD = ['Laporan Kematian', 'Ket. Penolakan Tindakan'];
var T64_HEAD = ['Hasil PA Luar', 'IC Venti Luar', 'Lembar Rujuk Luar', 'Resume Medis Luar', 'BKKBN', 'Lembar Asuransi', 'Ket. Lembar Asuransi'];
var HIST_HEAD = ['Riwayat Petugas'];
var T66_HEAD = ['Resume Medis', 'Assesmen Medis Awal', 'Kode Rincian (jangan diubah)', 'Kode Riwayat Rincian (jangan diubah)', 'Rincian Tidak Lengkap'];
var T71_HEAD = ['Formulir PITC', 'Formulir Code Blue', 'Formulir Persetujuan Rujuk', 'Formulir Transfer Internal', 'Formulir Serah Terima Radiologi'];
var KD_HEAD = ['Kelompok Dokter'];
var SP_HEAD = ['Sub Spesialis'];
var RIW_HEAD = ['Jml Komponen Pernah Tidak Lengkap', 'Waktu Pertama Tidak Lengkap', 'Kode Riwayat (jangan diubah)'];
// Judul kolom lama yang namanya diganti di aplikasi. Diganti hanya bila judul di sheet masih persis salah satu nama lama (tanpa membedakan huruf besar kecil).
var HEADER_RENAMES = [
  { col: COL_ITEM1 + 1, from: ['2. Persetujuan / penolakan tindakan', 'Persetujuan / penolakan tindakan'], to: '2. Penolakan Tindakan' },
  { col: COL_ITEM1 + 29, from: ['30. Laporan kematian', 'Laporan kematian', 'Laporan kematian (SKK)'], to: '30. Surat Keterangan Kematian (SKK)' },
  { col: COL_ITEM1 + 30, from: ['31. Sertifikat kematian', 'Sertifikat kematian', 'Sertifikat kematian (SMPK)'], to: '31. Sertifikat Medis Penyebab Kematian (SMPK)' },
  { col: COL_ITEM1 + 11, from: ['12. Lembar persetujuan transfusi', 'Lembar persetujuan transfusi'], to: '12. Persetujuan Pemberian Produk' },
  { col: COL_ITEM1 + 12, from: ['13. Lembar kantong darah', 'Lembar kantong darah'], to: '13. Bukti Pemberian Darah Non Dropping' }
];
var LIST_VALUES = ['Lengkap', 'Tidak Lengkap', 'N/A'];
var EXTRA_HEAD = ['Echo Luar', 'EKG Luar', 'Lembar Checklist Fibrinolitik', 'Lembar Observasi', 'EEG', 'CT Scan', 'Ekspertise CTG', 'Formulir Tindakan', 'Lembar Do Not Resuscitate', 'Ket. Formulir Tindakan', 'Nama Perawat'];
var TOKEN_PLACEHOLDER = '';
var LABEL = { L: 'Lengkap', T: 'Tidak Lengkap', N: 'N/A' };

/* =====================================================================================================================
 * AKSES GLOBAL (v91): halaman dilayani Apps Script, data tetap di server RS.
 *  - doGet: mengambil halaman aplikasi dari server RS (lewat alamat https publik) dan menampilkannya di alamat /exec ini.
 *  - rmcekProxy: dipanggil halaman (google.script.run) untuk meneruskan setiap permintaan /api/... ke server RS. Hanya alamat yang diawali /api/
 *    dan hanya ke REMOTE_URL; tidak bisa dipakai untuk menghubungi alamat lain. Server RS tetap meminta login petugas untuk semua data;
 *    REMOTE_KEY hanya membuktikan kepada server bahwa permintaan datang dari skrip ini.
 *  - Mati sepenuhnya bila REMOTE_URL atau REMOTE_KEY kosong: doGet kembali ke jawaban status biasa.
 * ===================================================================================================================== */
function remoteReady_() {
  return !!(CONFIG.REMOTE_URL && CONFIG.REMOTE_KEY && String(CONFIG.REMOTE_KEY).length >= 16 && /^https:\/\/[^\s\/]+/i.test(CONFIG.REMOTE_URL));
}
function remoteBase_() { return String(CONFIG.REMOTE_URL).replace(/\/+$/, ''); }
function remoteMaxUpload_() { return Math.max(1, Math.min(20, Number(CONFIG.REMOTE_MAX_UPLOAD_MB) || 10)) * 1048576; }

function pageError_(title, detail) {
  var esc = function (t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  return HtmlService.createHtmlOutput('<!DOCTYPE html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"></head>' +
    '<body style="font-family:system-ui,sans-serif;max-width:560px;margin:12vh auto;padding:0 20px;line-height:1.5"><h2>' + esc(title) + '</h2><p>' + esc(detail) + '</p>' +
    '<p style="color:#55636F">Pastikan komputer server RS menyala, aplikasi ceklis berjalan, dan tunnel (Cloudflare Tunnel) aktif. Lalu muat ulang halaman ini.</p></body></html>')
    .setTitle('Ceklis Rekam Medis').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doGet(e) {
  if (!remoteReady_()) return out_({ ok: true, service: 'ceklis-rm', message: 'Web app aktif. Data dikirim oleh aplikasi ceklis, bukan lewat browser. Untuk membuka halaman ceklis dari mana saja, isi REMOTE_URL dan REMOTE_KEY di CONFIG (lihat PANDUAN.md).' });
  var res;
  try {
    res = UrlFetchApp.fetch(remoteBase_() + '/', { method: 'get', headers: { 'X-Rmcek-Key': CONFIG.REMOTE_KEY }, muteHttpExceptions: true, followRedirects: false });
  } catch (err) {
    return pageError_('Server RS tidak dapat dihubungi dari Apps Script.', String(err && err.message || err));
  }
  var code = res.getResponseCode();
  if (code !== 200) {
    return pageError_(code === 403 ? 'Server RS menolak kunci akses.' : 'Server RS tidak memberi halaman (HTTP ' + code + ').',
      code === 403 ? 'REMOTE_KEY di Code.gs harus sama dengan "remote" > "secret" di config.json pada komputer server, lalu server dijalankan ulang.' : 'Periksa alamat REMOTE_URL dan tunnel.');
  }
  var html = res.getContentText('UTF-8');
  var gas = { on: true, base: ScriptApp.getService().getUrl(), open: String((e && e.parameter && e.parameter.buka) || '').slice(0, 80), maxUpload: remoteMaxUpload_() };
  var tag = '<script>window.RMCEK_GAS=' + JSON.stringify(gas).replace(/</g, '\\u003c') + ';</script>';
  html = /<head[^>]*>/i.test(html) ? html.replace(/<head[^>]*>/i, function (m) { return m + tag; }) : tag + html;
  return HtmlService.createHtmlOutput(html).setTitle('Ceklis Rekam Medis RS Bhakti Mulia')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function proxyFail_(st, msg) { return { st: st, tx: JSON.stringify({ ok: false, error: msg }) }; }

/**
 * req: { m: GET|POST|PUT|DELETE, p: '/api/...', b: teks JSON (opsional), b64: isi berkas base64 (opsional), s: token sesi (opsional), bin: true bila balasan berupa berkas }
 * Balikan: { st: kode HTTP (0 = server tidak terjangkau), tx: isi balasan (teks) atau b64: isi balasan (berkas), ct, cd, sc: token sesi baru ('' = sesi ditutup) }
 */
function rmcekProxy(req) {
  if (!remoteReady_()) return proxyFail_(503, 'Akses global belum diatur: isi REMOTE_URL dan REMOTE_KEY di CONFIG pada Code.gs.');
  req = req || {};
  var method = String(req.m || 'GET').toUpperCase(), path = String(req.p || '');
  if (['GET', 'POST', 'PUT', 'DELETE'].indexOf(method) < 0) return proxyFail_(400, 'Metode tidak dikenal.');
  if (path.indexOf('/api/') !== 0 || path.length > 2000 || /[^\x21-\x7e]/.test(path) || path.indexOf('..') > -1 || path.indexOf('\\') > -1 || path.indexOf('#') > -1) return proxyFail_(400, 'Alamat tidak valid.');
  var headers = { 'X-Rmcek-Key': CONFIG.REMOTE_KEY };
  var sess = String(req.s || '');
  if (/^[a-f0-9]{48}$/.test(sess)) headers['Cookie'] = 'rmsid=' + sess;
  var opt = { method: method.toLowerCase(), headers: headers, muteHttpExceptions: true, followRedirects: false };
  if (typeof req.b64 === 'string' && req.b64) {
    if (req.b64.length > Math.ceil(remoteMaxUpload_() * 4 / 3) + 16) return proxyFail_(413, 'Berkas melebihi batas ' + Math.round(remoteMaxUpload_() / 1048576) + ' MB untuk unggahan lewat Apps Script. Unggah dari alamat lokal RS untuk berkas yang lebih besar.');
    opt.payload = Utilities.base64Decode(req.b64);
    opt.contentType = 'application/octet-stream';
  } else if (typeof req.b === 'string' && req.b) {
    if (req.b.length > 12 * 1048576) return proxyFail_(413, 'Data terlalu besar untuk dikirim lewat Apps Script.');
    opt.payload = req.b;
    opt.contentType = 'application/json';
  }
  var r;
  try { r = UrlFetchApp.fetch(remoteBase_() + path, opt); }
  catch (err) { return proxyFail_(0, 'Server RS tidak dapat dihubungi dari Apps Script. Periksa komputer server dan tunnel-nya.'); }
  var out = { st: r.getResponseCode() }, hs = r.getAllHeaders() || {}, k;
  for (k in hs) {
    var lk = k.toLowerCase(), v = hs[k];
    if (lk === 'set-cookie') {
      v = [].concat(v).join(';');
      var m = /rmsid=([a-f0-9]{48})/.exec(v);
      if (m) out.sc = m[1]; else if (/rmsid=\s*(;|$)/.test(v)) out.sc = '';
    } else if (lk === 'content-type') out.ct = String([].concat(v)[0]);
    else if (lk === 'content-disposition') out.cd = String([].concat(v)[0]);
  }
  if (req.bin) out.b64 = Utilities.base64Encode(r.getContent());
  else out.tx = r.getContentText('UTF-8');
  return out;
}

/** Jalankan dari editor Apps Script (pilih cekAksesGlobal, lalu Jalankan) untuk memeriksa alamat dan kunci sebelum membuka halaman. */
function cekAksesGlobal() {
  if (!remoteReady_()) { Logger.log('BELUM SIAP: isi REMOTE_URL (https://...) dan REMOTE_KEY (minimal 16 karakter) di CONFIG.'); return; }
  var r = rmcekProxy({ m: 'GET', p: '/api/login-users' });
  Logger.log('HTTP ' + r.st + ': ' + String(r.tx || '').slice(0, 200));
  Logger.log(r.st === 200 ? 'OK: server RS terjangkau dan kunci diterima.' : r.st === 403 ? 'KUNCI DITOLAK: samakan REMOTE_KEY dengan "remote" > "secret" di config.json, lalu jalankan ulang server.' : 'GAGAL: periksa alamat REMOTE_URL, tunnel, dan server RS.');
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (CONFIG.TOKEN === TOKEN_PLACEHOLDER) return out_({ ok: false, error: 'TOKEN di Code.gs belum diganti.' });
    if (!req.token || req.token !== CONFIG.TOKEN) return out_({ ok: false, error: 'Token salah. Samakan dengan config.json.' });
    lock.waitLock(25000);
    locked = true;
    if (req.action === 'writeTab') return out_(writeTab_(req));                  // tab bantu: tidak menyentuh tab data, jadi tab data dan strukturnya tidak perlu diperiksa dulu
    var sheet = getSheet_();
    ensureColsCached_(sheet, req.action);
    switch (req.action) {
      case 'ping':
        return out_({ ok: true, sheet: sheet.getName(), lastRow: sheet.getLastRow(), n: N_TOTAL, kd: 1, sp: 1 });
      case 'upsertMany': {
        var up = upsertMany_(sheet, req.records || []);
        afterChange_(sheet, up.results, req.records || []);
        return out_(up);
      }
      case 'deleteMany': {
        var del = deleteMany_(sheet, req.keys || []);
        afterChange_(sheet, [], []);
        return out_(del);
      }
      case 'list':
        return out_(list_(sheet));
      case 'repair':
        return out_({ ok: true, cleared: repairValidation_(sheet) });
      default:
        return out_({ ok: false, error: 'Aksi tidak dikenal: ' + req.action });
    }
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (x) { /* abaikan */ } }
  }
}

/* ---------------------------------------------------------------- tab data */

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cands = [];
  var byName = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (byName && isDataSheet_(byName)) return byName;                              // jalur cepat: tab bernama itu valid, tidak perlu menelusuri tab lain
  if (byName) cands.push(byName);
  ss.getSheets().forEach(function (s) {
    if (s.getSheetId() === CONFIG.SHEET_GID && cands.indexOf(s) < 0) cands.push(s);
  });
  for (var i = 0; i < cands.length; i++) {
    if (isDataSheet_(cands[i])) return cands[i];
  }
  throw new Error('Tab "' + CONFIG.SHEET_NAME + '" tidak ditemukan atau judul kolomnya berbeda (kolom C harus No. RM dan D Nama Pasien).');
}

function isDataSheet_(sh) {
  if (sh.getMaxColumns() < COL_LAST) return false;
  var head = sh.getRange(1, 1, 1, COL_LAST).getValues()[0];
  return /rm/i.test(String(head[COL_RM - 1])) && /nama/i.test(String(head[COL_NAMA - 1]));
}

// Pemeriksaan struktur kolom (ensureCols_) memakai puluhan panggilan ke Spreadsheet, jadi cukup sekali tiap ENSURE_TTL_ detik (dicatat di cache skrip).
// Aksi list dan repair selalu memeriksa. Bila cache tidak tersedia, pemeriksaan dijalankan seperti sebelumnya.
function ensureColsCached_(sheet, action) {
  var cache = null, key = 'ensure-' + CODE_VERSION;
  var force = action === 'list' || action === 'repair';
  try { cache = CacheService.getScriptCache(); if (!force && cache.get(key)) return; } catch (e) { cache = null; }
  ensureCols_(sheet);
  try { if (cache) cache.put(key, '1', ENSURE_TTL_); } catch (e2) { /* abaikan: pemeriksaan berikutnya jalan lagi */ }
}

// Menambah kolom AS sampai BX (komponen 33-58, ket. formulir tindakan, nama perawat, ruangan, dokter, ket. Tanda Tangan PPA, ket. Penolakan Tindakan) beserta judulnya bila belum ada.
function ensureCols_(sheet) {
  if (sheet.getMaxColumns() < COL_END) sheet.insertColumnsAfter(sheet.getMaxColumns(), COL_END - sheet.getMaxColumns());
  var rng = sheet.getRange(1, COL_EXTRA1, 1, N_EXTRA + 2);
  if (rng.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng.setValues([EXTRA_HEAD]);
  }
  var rng2 = sheet.getRange(1, COL_NEW1, 1, N_NEW);
  if (rng2.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng2, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng2.setValues([NEW_HEAD]);
  }
  var rng3 = sheet.getRange(1, COL_INFO1, 1, N_INFO);
  if (rng3.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng3, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng3.setValues([INFO_HEAD]);
  }
  var rng4 = sheet.getRange(1, COL_PPA1, 1, N_PPA + 1);
  if (rng4.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng4, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng4.setValues([PPA_HEAD]);
  }
  var rng5 = sheet.getRange(1, COL_TAIL1, 1, N_TAIL);       // BU-BV: Hak dan Kewajiban, Pernyataan Pembiayaan
  if (rng5.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng5, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng5.setValues([TAIL_HEAD]);
    styleTail_(sheet);
  }
  var rng6 = sheet.getRange(1, COL_T58, 1, 2);              // BW: Laporan Kematian, BX: Ket. Penolakan Tindakan (dicek tersendiri: BU-BV mungkin sudah ada dari versi sebelumnya)
  if (rng6.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng6, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng6.setValues([T58_HEAD]);
    styleLast_(sheet);
  }
  var rng7 = sheet.getRange(1, COL_RIW_N, 1, 3);            // BY-CA: riwayat permanen "pernah tidak lengkap"
  if (rng7.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng7, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng7.setValues([RIW_HEAD]);
    styleRiw_(sheet);
  }
  var rng8 = sheet.getRange(1, COL_T59, 1, N_T64 + 1);      // CB-CG: komponen 59-64, CH: Ket. Lembar Asuransi (di belakang riwayat CA agar kolom lama tidak bergeser)
  if (rng8.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng8, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng8.setValues([T64_HEAD]);
    styleT64_(sheet);
  }
  var rng9 = sheet.getRange(1, COL_HIST, 1, 1);             // CI: Riwayat Petugas (di belakang CH agar kolom lama tidak bergeser)
  if (rng9.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng9, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng9.setValues([HIST_HEAD]);
    styleHist_(sheet);
  }
  var rng10 = sheet.getRange(1, COL_T65, 1, N_T66 + 3);     // CJ-CK: komponen 65-66; CL-CN: rincian butir
  if (rng10.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng10, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng10.setValues([T66_HEAD]);
    styleT66_(sheet);
  }
  var rng11 = sheet.getRange(1, COL_KD, 1, 1);               // CO: Kelompok Dokter (di belakang CN agar kolom lama tidak bergeser)
  if (rng11.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng11, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng11.setValues([KD_HEAD]);
    sheet.setColumnWidth(COL_KD, 120);
  }
  var rng12 = sheet.getRange(1, COL_SP, 1, 1);               // CP: Sub Spesialis (di belakang CO)
  if (rng12.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng12, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng12.setValues([SP_HEAD]);
    sheet.setColumnWidth(COL_SP, 190);
  }
  var rng13 = sheet.getRange(1, COL_T67, 1, N_T71);          // CQ-CU: komponen 67-71 (di belakang CP agar kolom lama tidak bergeser)
  if (rng13.getValues()[0].join('') === '') {
    sheet.getRange(1, COL_LAST).copyTo(rng13, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rng13.setValues([T71_HEAD]);
    styleT71_(sheet);
  }
  renameHeaders_(sheet);
  if (penilaianPerlu_(sheet)) perluasPenilaian_(sheet, false);
}

// CJ-CK dibuat serupa kolom ceklis terakhir (BS): format, warna bersyarat, lebar, dropdown. CL-CN serupa kolom teks BT, tanpa dropdown (CN lebih lebar).
function styleT66_(sheet) {
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var srcCol = COL_PPA1 + N_PPA - 1;                         // BS
  var src = sheet.getRange(2, srcCol, rows, 1);
  for (var t = 0; t < N_T66; t++) {
    var dst = sheet.getRange(2, COL_T65 + t, rows, 1);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_CONDITIONAL_FORMATTING, false);
    dst.setDataValidation(listRule_());
    sheet.setColumnWidth(COL_T65 + t, sheet.getColumnWidth(srcCol));
  }
  var srcT = sheet.getRange(2, COL_K47, rows, 1);
  var dstT = sheet.getRange(2, COL_SB, rows, 3);
  srcT.copyTo(dstT, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  dstT.clearDataValidations();
  sheet.setColumnWidth(COL_SB, 190);
  sheet.setColumnWidth(COL_SBRIW, 190);
  sheet.setColumnWidth(COL_SBT, 420);
}

// CQ-CU (komponen 67-71) dibuat serupa kolom ceklis terakhir (BS): format, warna bersyarat, lebar, dropdown.
function styleT71_(sheet) {
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var srcCol = COL_PPA1 + N_PPA - 1;                         // BS
  var src = sheet.getRange(2, srcCol, rows, 1);
  for (var t = 0; t < N_T71; t++) {
    var dst = sheet.getRange(2, COL_T67 + t, rows, 1);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_CONDITIONAL_FORMATTING, false);
    dst.setDataValidation(listRule_());
    sheet.setColumnWidth(COL_T67 + t, Math.max(sheet.getColumnWidth(srcCol), 150));
  }
}

// CI serupa kolom teks BT: tanpa dropdown, lebih lebar karena berisi beberapa entri.
function styleHist_(sheet) {
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var srcT = sheet.getRange(2, COL_K47, rows, 1);
  var dstT = sheet.getRange(2, COL_HIST, rows, 1);
  srcT.copyTo(dstT, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  dstT.clearDataValidations();
  sheet.setColumnWidth(COL_HIST, 360);
}

// CB-CG dibuat serupa kolom ceklis terakhir (BS): format, warna bersyarat, lebar, dropdown. CH serupa kolom teks BT, tanpa dropdown.
function styleT64_(sheet) {
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var srcCol = COL_PPA1 + N_PPA - 1;                         // BS
  var src = sheet.getRange(2, srcCol, rows, 1);
  for (var t = 0; t < N_T64; t++) {
    var dst = sheet.getRange(2, COL_T59 + t, rows, 1);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_CONDITIONAL_FORMATTING, false);
    dst.setDataValidation(listRule_());
    sheet.setColumnWidth(COL_T59 + t, sheet.getColumnWidth(srcCol));
  }
  var srcT = sheet.getRange(2, COL_K47, rows, 1);
  var dstT = sheet.getRange(2, COL_K64, rows, 1);
  srcT.copyTo(dstT, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sheet.setColumnWidth(COL_K64, sheet.getColumnWidth(COL_K47));
}

// BY-CA serupa kolom teks BT: tanpa dropdown, kode riwayat dibuat sempit.
function styleRiw_(sheet) {
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var srcT = sheet.getRange(2, COL_K47, rows, 1);
  srcT.copyTo(sheet.getRange(2, COL_RIW_N, rows, 3), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sheet.setColumnWidth(COL_RIW_N, 110);
  sheet.setColumnWidth(COL_RIW_AT, 130);
  sheet.setColumnWidth(COL_RIW, 140);
}

// BW dibuat serupa kolom ceklis terakhir (BS): format, warna bersyarat, lebar, dropdown. BX serupa kolom teks BT, tanpa dropdown.
function styleLast_(sheet) {
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var srcCol = COL_PPA1 + N_PPA - 1;                         // BS
  var src = sheet.getRange(2, srcCol, rows, 1);
  var dst = sheet.getRange(2, COL_T58, rows, 1);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_CONDITIONAL_FORMATTING, false);
  dst.setDataValidation(listRule_());
  sheet.setColumnWidth(COL_T58, sheet.getColumnWidth(srcCol));
  var srcT = sheet.getRange(2, COL_K47, rows, 1);
  var dstT = sheet.getRange(2, COL_K2, rows, 1);
  srcT.copyTo(dstT, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sheet.setColumnWidth(COL_K2, sheet.getColumnWidth(COL_K47));
}

// Hanya kosmetik: gagal mengganti judul tidak boleh menggagalkan pengiriman data.
function renameHeaders_(sheet) {
  HEADER_RENAMES.forEach(function (h) {
    try {
      var cell = sheet.getRange(1, h.col);
      var cur = String(cell.getDisplayValue() || '').trim();
      if (cur === h.to) return;
      for (var i = 0; i < h.from.length; i++) {
        if (h.from[i].toLowerCase() === cur.toLowerCase()) { cell.setValue(h.to); return; }
      }
    } catch (err) { /* abaikan */ }
  });
}

// Kolom baru BU-BV dibuat serupa dengan kolom ceklis terakhir (BS): format, warna bersyarat, lebar, dan dropdown.
function styleTail_(sheet) {
  var srcCol = COL_PPA1 + N_PPA - 1;                         // BS
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var src = sheet.getRange(2, srcCol, rows, 1);
  for (var t = 0; t < N_TAIL; t++) {
    var dst = sheet.getRange(2, COL_TAIL1 + t, rows, 1);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_CONDITIONAL_FORMATTING, false);
    dst.setDataValidation(listRule_());
    sheet.setColumnWidth(COL_TAIL1 + t, sheet.getColumnWidth(srcCol));
  }
}

function listRule_() {
  return SpreadsheetApp.newDataValidation().requireValueInList(LIST_VALUES, true).setAllowInvalid(false)
    .setHelpText('Pilih Lengkap, Tidak Lengkap, atau N/A.').build();
}

/* ------------------------------------------- penilaian K sampai BX (v59) */

// Blok kolom komponen (penilaian Lengkap / Tidak Lengkap / N/A): [kolom awal, jumlah kolom].
// Kolom di antaranya (AQ-AR, BB-BC, BH-BI, BT, BX-CA, CH) adalah isian teks dan tidak dinilai.
function compBlocks_() {
  return [[COL_ITEM1, N_ITEMS], [COL_EXTRA1, N_EXTRA], [COL_NEW1, N_NEW], [COL_PPA1, N_PPA], [COL_TAIL1, N_TAIL + 1], [COL_T59, N_T64], [COL_T65, N_T66], [COL_T67, N_T71]];   // K-AP, AS-BA, BD-BG, BJ-BS, BU-BW, CB-CG, CJ-CK, CQ-CU
}

// Rumus hitung E-H hanya boleh memakai blok komponen, bukan seluruh K:BX, supaya isian teks (mis. keterangan "Lengkap") tidak ikut terhitung.
function rangesOf_(r) {
  return compBlocks_().map(function (b) { return colLetter_(b[0]) + r + ':' + colLetter_(b[0] + b[1] - 1) + r; });
}
function countAll_(r, label) {
  return '(' + rangesOf_(r).map(function (a) { return 'COUNTIF(' + a + ',"' + label + '")'; }).join('+') + ')';
}

// Mengubah rumus lama (hanya K:AP) menjadi rumus baru. Mengembalikan null bila rumus tidak dikenali atau sudah baru.
function upgradeFormula_(col, f, r) {
  f = String(f || '');
  if (!f || f.indexOf('K' + r + ':AP' + r) < 0 && !/-E\d+-F\d+-G\d+/.test(f)) return null;
  if (col === 5 || col === 6 || col === 7) {                                          // E, F, G: jumlah Lengkap, Tidak Lengkap, N/A
    var nb = colLetter_(COL_T59) + r + ':' + colLetter_(COL_T59 + N_T64 - 1) + r;       // CBr:CGr
    var nc = colLetter_(COL_T65) + r + ':' + colLetter_(COL_T65 + N_T66 - 1) + r;       // CJr:CKr
    var nd = colLetter_(COL_T67) + r + ':' + colLetter_(COL_T67 + N_T71 - 1) + r;       // CQr:CUr
    if (f.indexOf(nd) > -1) return null;                                                // sudah memuat semua blok
    if (f.indexOf(nc) > -1) {                                                           // memuat komponen 59-66: tambahkan CQ:CU (komponen 67-71)
      var re4 = new RegExp('COUNTIF\\(' + nc + ',"([^"]*)"\\)', 'g');
      var g4 = f.replace(re4, function (m, label) { return m + '+COUNTIF(' + nd + ',"' + label + '")'; });
      return g4 === f ? null : g4;
    }
    if (f.indexOf(nb) > -1) {                                                           // sudah memuat komponen 59-64: tambahkan CJ:CK dan CQ:CU bila belum
      var re3 = new RegExp('COUNTIF\\(' + nb + ',"([^"]*)"\\)', 'g');
      var g3 = f.replace(re3, function (m, label) { return m + '+COUNTIF(' + nc + ',"' + label + '")+COUNTIF(' + nd + ',"' + label + '")'; });
      return g3 === f ? null : g3;
    }
    if (f.indexOf('BU' + r + ':BW' + r) > -1) {                                         // rumus v59 - v68 (sampai BW): tambahkan blok CB:CG, CJ:CK, dan CQ:CU
      var re2 = new RegExp('COUNTIF\\(BU' + r + ':BW' + r + ',"([^"]*)"\\)', 'g');
      var g2 = f.replace(re2, function (m, label) { return m + '+COUNTIF(' + nb + ',"' + label + '")+COUNTIF(' + nc + ',"' + label + '")+COUNTIF(' + nd + ',"' + label + '")'; });
      return g2 === f ? null : g2;
    }
    var re = new RegExp('COUNTIF\\(K' + r + ':AP' + r + ',"([^"]*)"\\)', 'g');
    var g = f.replace(re, function (m, label) { return countAll_(r, label); });
    return g === f ? null : g;
  }
  if (col === 8) {                                                                     // H: belum diisi = dari 32 komponen asli saja
    var m2 = f.match(new RegExp('-E' + r + '-F' + r + '-G' + r));
    if (!m2) return null;
    var k = 'K' + r + ':AP' + r;
    return f.replace(m2[0], '-COUNTIF(' + k + ',"Lengkap")-COUNTIF(' + k + ',"Tidak Lengkap")-COUNTIF(' + k + ',"N/A")');
  }
  return null;
}

// Apakah penilaian K-CG perlu diperluas: dropdown belum ada di blok setelah AP, atau rumus E masih lama.
function penilaianPerlu_(sheet) {
  try {
    var b = compBlocks_();
    for (var i = 1; i < b.length; i++) if (!sheet.getRange(2, b[i][0]).getDataValidation()) return true;
    var f = sheet.getRange(2, 5).getFormula();
    return !!(f && f.indexOf('K2:AP2') > -1 && (f.indexOf(colLetter_(COL_T59) + '2:' + colLetter_(COL_T59 + N_T64 - 1) + '2') < 0 || f.indexOf(colLetter_(COL_T65) + '2:' + colLetter_(COL_T65 + N_T66 - 1) + '2') < 0 || f.indexOf(colLetter_(COL_T67) + '2:' + colLetter_(COL_T67 + N_T71 - 1) + '2') < 0));
  } catch (err) { return false; }
}

// Dropdown, format, dan warna otomatis untuk blok komponen setelah AP (disalin dari kolom K), lalu rumus E-H.
// force = true (jalan manual): dropdown diterapkan ulang ke semua blok, termasuk K-AP.
function perluasPenilaian_(sheet, force) {
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var b = compBlocks_();
  var report = { blok: 0, rumus: 0, rumusDilewati: 0 };
  for (var i = (force ? 0 : 1); i < b.length; i++) {
    var n = b[i][1];
    var dst = sheet.getRange(2, b[i][0], rows, n);
    if (i > 0) {
      var src = sheet.getRange(2, COL_ITEM1, rows, n);                                 // K sampai K+n-1: kolom komponen biasa
      dropRules_(sheet, b[i][0], n);
      src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_CONDITIONAL_FORMATTING, false);
      for (var c = 0; c < n; c++) sheet.setColumnWidth(b[i][0] + c, sheet.getColumnWidth(COL_ITEM1));
    }
    dst.setDataValidation(listRule_());
    report.blok++;
  }
  var last = Math.max(sheet.getLastRow(), CONFIG.FIRST_DATA_ROW);
  var lastF = Math.max(last, rows + 1);                                                // rumus tersedia sampai baris terbawah sheet
  var nr = lastF - CONFIG.FIRST_DATA_ROW + 1;
  var area = sheet.getRange(CONFIG.FIRST_DATA_ROW, 5, nr, 4);                          // E-H
  var fs = area.getFormulas(), vs = area.getValues(), out = [], touched = 0;
  for (var q = 0; q < nr; q++) {
    var r = CONFIG.FIRST_DATA_ROW + q, line = [];
    for (var j = 0; j < 4; j++) {
      var nf = upgradeFormula_(5 + j, fs[q][j], r);
      if (nf) { line.push(nf); touched++; }
      else {
        if (j < 3 && fs[q][j] && fs[q][j].indexOf('K' + r + ':AP' + r) > -1 && fs[q][j].indexOf('CB' + r) < 0) report.rumusDilewati++;
        line.push(fs[q][j] || vs[q][j]);
      }
    }
    out.push(line);
  }
  if (touched) area.setValues(out);
  report.rumus = touched;
  SpreadsheetApp.flush();
  return report;
}

// Membuang aturan warna bersyarat yang seluruhnya berada di blok tujuan, supaya salinan baru tidak menumpuk.
function dropRules_(sheet, col, n) {
  try {
    if (!sheet.getConditionalFormatRules) return;
    var keep = sheet.getConditionalFormatRules().filter(function (rule) {
      var rg = rule.getRanges();
      return !rg.length || !rg.every(function (x) { return x.getColumn() >= col && x.getColumn() + x.getNumColumns() - 1 <= col + n - 1; });
    });
    sheet.setConditionalFormatRules(keep);
  } catch (err) { /* hanya kosmetik */ }
}

// Jalan manual dari editor Apps Script: perluas dropdown, warna, dan rumus penilaian ke seluruh kolom komponen (K sampai BW dan CB sampai CG).
function perluasPenilaian() {
  var sh = getSheet_();
  ensureCols_(sh);
  var rep = perluasPenilaian_(sh, true);
  Logger.log('Penilaian K-CK: ' + rep.blok + ' blok kolom diperbarui, ' + rep.rumus + ' rumus E-H diperbarui, ' + rep.rumusDilewati + ' rumus tidak dikenali (dibiarkan).');
}

/* ------------------------------------------------------- perbaikan validasi */

function colLetter_(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

// Kolom yang berisi teks bebas. Dropdown tidak boleh ada di sini.
function textColumns_() {
  return [[COL_LAST - 1, 2], [COL_K40, 2], [COL_INFO1, N_INFO], [COL_K47, 1], [COL_K2, 1], [COL_RIW_N, 3], [COL_K64, 1], [COL_HIST, 1], [COL_SB, 3]];   // AQ-AR, BB-BC, BH-BI, BT, BX, BY-CA, CH, CI, CL-CN
}

// Membuang aturan dropdown dari kolom teks (baris 2 ke bawah) dan dari baris judul kolom yang dikelola skrip.
// Aturan dropdown di kolom ceklis tidak diubah. Mengembalikan daftar kolom teks yang dibersihkan.
function repairValidation_(sheet) {
  var rows = Math.max(1, sheet.getMaxRows() - 1);
  var done = [];
  textColumns_().forEach(function (c) {
    sheet.getRange(2, c[0], rows, c[1]).clearDataValidations();
    for (var i = 0; i < c[1]; i++) done.push(colLetter_(c[0] + i));
  });
  sheet.getRange(1, COL_EXTRA1, 1, COL_END - COL_EXTRA1 + 1).clearDataValidations();
  SpreadsheetApp.flush();
  return done;
}

function isValidationError_(err) {
  return /pilihan tidak dikenal|validation|validasi|violates|melanggar/i.test(String((err && err.message) || err));
}

// Menulis satu baris nilai. Bila Google menolak, tulis sel demi sel supaya sel penyebabnya ketahuan,
// lalu laporkan kolom, judul, dan barisnya.
function put_(sheet, row, col, values) {
  var rng = sheet.getRange(row, col, 1, values.length);
  try { rng.setValues([values]); return; } catch (err) { /* periksa per sel di bawah */ }
  var firstBad = '';
  for (var i = 0; i < values.length; i++) {
    try { sheet.getRange(row, col + i).setValue(values[i]); }
    catch (e2) {
      if (!firstBad) firstBad = 'Sel ' + colLetter_(col + i) + row + ' (kolom "' + sheet.getRange(1, col + i).getDisplayValue() + '") menolak nilai "' + values[i] + '": ' + String((e2 && e2.message) || e2);
    }
  }
  if (firstBad) throw new Error(firstBad);
}

// Menulis ulang satu tab bantu (mis. "Rekap Dokter") dari baris yang dikirim aplikasi. Tab dibuat bila belum ada. Tab data tidak pernah disentuh,
// dan nama tab data tidak boleh dipakai. Teks yang berawalan = + - @ diberi tanda kutip supaya tidak dibaca sebagai rumus.
function writeTab_(req) {
  var name = String(req.tab || '').trim().slice(0, 60);
  var rows = req.rows || [];
  if (!name) return { ok: false, error: 'Nama tab kosong' };
  if (name.toLowerCase() === String(CONFIG.SHEET_NAME).toLowerCase()) return { ok: false, error: 'Tab data tidak boleh ditimpa' };
  if (name.toLowerCase() === REKAP_NAME.toLowerCase()) {                          // v88: Rekap Dokter dihitung per bulan dari tab data; baris kiriman aplikasi tidak dipakai
    var data = getSheet_();
    ensureColsCached_(data, 'writeTab');                                          // membaca tab data sampai kolom CP: pastikan kolomnya ada (paling sering sekali tiap 10 menit)
    refreshDataDropdown_(data, dataMonths_(data));
    return rebuildRekap_(data);
  }
  if (!rows.length || rows.length > 5000) return { ok: false, error: 'Isi tab kosong atau terlalu banyak baris' };
  var w = 1, r, c;
  for (r = 0; r < rows.length; r++) { if (!rows[r] || rows[r].length === undefined) rows[r] = []; if (rows[r].length > w) w = rows[r].length; }
  if (w > 60) return { ok: false, error: 'Terlalu banyak kolom' };
  var grid = [];
  for (r = 0; r < rows.length; r++) {
    var line = [];
    for (c = 0; c < w; c++) {
      var v = c < rows[r].length ? rows[r][c] : '';
      if (v === null || v === undefined) v = '';
      if (typeof v === 'string' && /^[=+\-@]/.test(v)) v = "'" + v;
      line.push(v);
    }
    grid.push(line);
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tab = ss.getSheetByName(name) || ss.insertSheet(name);
  tab.clear();
  if (tab.getMaxColumns() < w) tab.insertColumnsAfter(tab.getMaxColumns(), w - tab.getMaxColumns());
  if (tab.getMaxRows() < grid.length) tab.insertRowsAfter(tab.getMaxRows(), grid.length - tab.getMaxRows());
  tab.getRange(1, 1, grid.length, w).setValues(grid);
  var bold = req.bold || [], boldA1 = [];                                  // v87: satu panggilan untuk semua baris tebal dan satu untuk semua kolom persen
  for (r = 0; r < bold.length; r++) if (bold[r] >= 0 && bold[r] < grid.length) boldA1.push('A' + (bold[r] + 1) + ':' + colLetter_(w) + (bold[r] + 1));
  if (boldA1.length) tab.getRangeList(boldA1).setFontWeight('bold');
  var pct = req.pct || [], from = Number(req.pctFrom) || 0, pctA1 = [];
  if (grid.length > from) for (c = 0; c < pct.length; c++) if (pct[c] >= 0 && pct[c] < w) pctA1.push(colLetter_(pct[c] + 1) + (from + 1) + ':' + colLetter_(pct[c] + 1) + grid.length);
  if (pctA1.length) tab.getRangeList(pctA1).setNumberFormat('0.0%');
  tab.setFrozenRows(Math.min(Number(req.freeze) || 0, grid.length));
  tab.setFrozenColumns(Math.min(Number(req.freezeCols) || 0, w));
  tab.setColumnWidth(1, 130);
  if (w > 1) tab.setColumnWidth(2, 240);
  return { ok: true, tab: name, rows: grid.length, cols: w };
}

// Jalan manual dari editor Apps Script: bersihkan aturan dropdown yang salah tempat.
function perbaikiSpreadsheet() {
  var cleared = repairValidation_(getSheet_());
  Logger.log('Aturan dropdown dibersihkan dari kolom teks: ' + cleared.join(', '));
}

// Jalan manual dari editor Apps Script: daftar jenis aturan validasi di baris 2 untuk tiap kolom isian.
function diagnosaValidasi() {
  var sh = getSheet_(), out = [];
  for (var c = COL_DATE; c <= COL_END; c++) {
    var dv = sh.getRange(2, c).getDataValidation();
    out.push(colLetter_(c) + ' | ' + sh.getRange(1, c).getDisplayValue() + ' | ' + (dv ? dv.getCriteriaType() : '-'));
  }
  Logger.log(out.join('\n'));
}

/* ------------------------------------------- bulanan dengan dropdown (v88) */

var REKAP_NAME = 'Rekap Dokter';
var REKAP_SP_NAME = 'Rekap Dokter Spesialis';
var REKAP_U_NAME = 'Rekap Dokter Umum';
var REKAP_TABS = [REKAP_NAME, REKAP_SP_NAME, REKAP_U_NAME];
var ALL_MONTHS = 'Semua bulan';
var PICK_LABEL = 'Pilih Bulan';
var BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
// 5 elemen penilaian; i = nomor komponen mulai 0 (sama dengan REK_FOKUS di server.js)
var REK_FOKUS = [{ i: 39, s: 'Formulir Tindakan' }, { i: 18, s: 'Anestesi Pra Sedasi' }, { i: 64, s: 'Resume Medis' }, { i: 41, s: 'Catatan Edukasi' }, { i: 65, s: 'Assesmen Medis Awal' }];
var REK_HEAD_ROW = 5;

function itemCol_(i) {
  var b = compBlocks_();
  for (var k = 0; k < b.length; k++) { if (i < b[k][1]) return b[k][0] + i; i -= b[k][1]; }
  throw new Error('Nomor komponen di luar jangkauan');
}
function monthLabel_(key) { return key ? BULAN[Number(key.slice(5, 7)) - 1] + ' ' + key.slice(0, 4) : ALL_MONTHS; }
// Isi sel dropdown -> 'yyyy-mm'; '' berarti semua bulan.
function monthKeyOfCell_(v) {
  if (v instanceof Date) return toIso_('', v, tz_()).slice(0, 7);
  var m = String(v == null ? '' : v).trim().match(/^([A-Za-z]+)\s+(\d{4})$/);
  if (!m) return '';
  for (var i = 0; i < 12; i++) if (BULAN[i].toLowerCase() === m[1].toLowerCase()) return m[2] + '-' + pad_(i + 1);
  return '';
}
// Semua baris tab data: nomor baris, No. RM, bulan tanggal pulang, dan nilai sel.
function readData_(sheet) {
  var n = sheet.getLastRow() - CONFIG.FIRST_DATA_ROW + 1;
  if (n <= 0) return [];
  var vals = sheet.getRange(CONFIG.FIRST_DATA_ROW, 1, n, COL_END).getValues();
  var disp = sheet.getRange(CONFIG.FIRST_DATA_ROW, COL_DATE, n, 1).getDisplayValues();
  var tz = tz_();
  return vals.map(function (v, i) {
    var rm = String(v[COL_RM - 1] == null ? '' : v[COL_RM - 1]).trim();
    var real = !!rm && !/^contoh/i.test(rm);
    return { row: CONFIG.FIRST_DATA_ROW + i, rm: rm, real: real, ym: real ? toIso_(disp[i][0], v[COL_DATE - 1], tz).slice(0, 7) : '', v: v };
  });
}
function monthsOf_(rows) {                                     // terbaru dulu
  var seen = {};
  rows.forEach(function (r) { if (/^\d{4}-(0[1-9]|1[0-2])$/.test(r.ym)) seen[r.ym] = true; });
  return Object.keys(seen).sort().reverse();
}
function dataMonths_(sheet) {                                   // hanya membaca kolom B-C (cepat, dipakai pada tiap kiriman aplikasi)
  return monthsOf_(Object.keys(index_(sheet, tz_()).map).map(function (k) { return { ym: k.slice(k.lastIndexOf('|') + 1).slice(0, 7) }; }));
}
function setMonthDropdown_(cell, months, key) {
  var list = months.slice();
  if (key && list.indexOf(key) < 0) list.push(key);
  list.sort().reverse();
  cell.setNumberFormat('@');                                   // teks, supaya "Desember 2026" tidak diubah Sheets menjadi tanggal
  cell.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList([ALL_MONTHS].concat(list.map(monthLabel_)), true).setAllowInvalid(false)
    .setHelpText('Pilih bulan (menurut tanggal pulang).').build());
  cell.setValue(monthLabel_(key));
}
function refreshDataDropdown_(sheet, months) {
  var cell = sheet.getRange(1, 1);
  var key = monthKeyOfCell_(cell.getValue());
  setMonthDropdown_(cell, months, key);
  cell.setFontWeight('bold');
  cell.setNote('Pilih bulan (menurut tanggal pulang). Kolom ini tetap berisi nomor urut.');
  if (sheet.getColumnWidth(1) < 140) sheet.setColumnWidth(1, 140);
}
// Menyembunyikan baris di luar bulan terpilih. Baris kosong di bawah data terakhir tetap tampil.
function applyDataFilter_(sheet) {
  var key = monthKeyOfCell_(sheet.getRange(1, 1).getValue());
  var total = sheet.getMaxRows() - CONFIG.FIRST_DATA_ROW + 1;
  if (total > 0) sheet.showRows(CONFIG.FIRST_DATA_ROW, total);
  if (!key) return;
  var rows = readData_(sheet), last = -1, start = 0, count = 0;
  rows.forEach(function (r, i) { if (r.rm) last = i; });
  for (var i = 0; i <= last; i++) {
    if (rows[i].ym !== key) { if (!count) start = rows[i].row; count++; }
    else if (count) { sheet.hideRows(start, count); count = 0; }
  }
  if (count) sheet.hideRows(start, count);
}
// Sesudah kiriman aplikasi: tambahkan bulan baru ke dropdown, dan atur tampil / sembunyi baris yang baru ditulis.
// Hemat panggilan (v87): dropdown hanya ditulis ulang bila ada bulan baru di kiriman atau dropdown belum ada. Bulan yang sudah kosong (mis. sesudah
// penghapusan) dibuang saat tab Rekap Dokter ditulis ulang (aksi writeTab). Gagal di sini tidak boleh menggagalkan pengiriman data.
function afterChange_(sheet, results, records) {
  try {
    var cell = sheet.getRange(1, 1), dv = cell.getDataValidation();
    var have = dv && dv.getCriteriaValues ? dv.getCriteriaValues()[0] : null;
    var fresh = !Array.isArray(have);
    (records || []).forEach(function (rec) {
      var ym = String((rec && rec.date) || '').slice(0, 7);
      if (/^\d{4}-(0[1-9]|1[0-2])$/.test(ym) && !fresh && have.indexOf(monthLabel_(ym)) < 0) fresh = true;
    });
    if (fresh) refreshDataDropdown_(sheet, dataMonths_(sheet));
    var key = monthKeyOfCell_(cell.getValue());
    if (!key) return;
    (results || []).forEach(function (res, i) {
      if (!res || !res.ok) return;
      if (String(records[i].date || '').slice(0, 7) === key) sheet.showRows(res.row, 1); else sheet.hideRows(res.row, 1);
    });
  } catch (err) { console.error('Tampilan bulanan: ' + ((err && err.message) || err)); }
}

function normDok_(n) { return String(n == null ? '' : n).replace(/\s+/g, ' ').trim(); }
function autoKel_(n) {
  if (!n) return '';
  return /(^|[^A-Za-z])(?:Sp|SP)(?:\.|[A-Z]|\b)/.test(n) || /(^|[^A-Za-z])subsp/i.test(n) || /\bspesialis\b/i.test(n) ? 'S' : 'U';
}
function topKey_(votes) {
  var best = '', n = 0;
  Object.keys(votes).forEach(function (k) { if (votes[k] > n) { n = votes[k]; best = k; } });
  return best;
}
function blankGroup_() { return { n: 0, f: REK_FOKUS.map(function () { return { num: 0, real: 0, bad: 0, na: 0 }; }) }; }
function addGroup_(to, from) {
  to.n += from.n;
  from.f.forEach(function (x, k) { var y = to.f[k]; y.num += x.num; y.real += x.real; y.bad += x.bad; y.na += x.na; });
}
function sumDocs_(ds) { var t = blankGroup_(); ds.forEach(function (d) { addGroup_(t, d.g); }); return t; }
function safeText_(s) { s = String(s); return /^[=+\-@]/.test(s) ? "'" + s : s; }

// Hitungan per dokter untuk satu bulan ('' = semua bulan), urut nama. num = Lengkap, real = Berkas REAL, bad = Tidak Lengkap, na = N/A.
function collectDocs_(rows, key) {
  var docs = {};
  rows.forEach(function (r) {
    if (!r.real || (key && r.ym !== key)) return;
    var name = normDok_(r.v[COL_INFO1]), id = name.toLowerCase();
    var d = docs['#' + id] || (docs['#' + id] = { id: id, g: blankGroup_(), names: {}, kd: {}, sp: {} });
    if (name) d.names[name] = (d.names[name] || 0) + 1;
    var kd = String(r.v[COL_KD - 1] || '').trim(), sp = String(r.v[COL_SP - 1] || '').trim();
    if (kd === 'Spesialis' || kd === 'Umum') d.kd[kd] = (d.kd[kd] || 0) + 1;
    if (sp) d.sp[sp] = (d.sp[sp] || 0) + 1;
    var riw = String(r.v[COL_RIW - 1] || '').trim();
    d.g.n++;
    REK_FOKUS.forEach(function (f, k) {
      var ch = String(r.v[itemCol_(f.i) - 1] || '').trim().toLowerCase(), x = d.g.f[k];
      if (ch === 'lengkap') { x.num++; if (riw.charAt(f.i) !== 'T') x.real++; }
      else if (ch === 'tidak lengkap') x.bad++;
      else if (ch === 'n/a') x.na++;
    });
  });
  return Object.keys(docs).sort().map(function (k) {
    var d = docs[k];
    d.name = topKey_(d.names) || '(Tanpa nama dokter)';
    var kd = topKey_(d.kd);
    d.kel = !d.id ? '' : kd ? kd.charAt(0) : autoKel_(d.name);
    d.spes = d.kel === 'S' ? topKey_(d.sp) || 'Bidang belum dikenali' : '';
    return d;
  });
}
// Dokter Spesialis dikelompokkan per bidang: [[bidang, dokter-dokternya]], "Bidang belum dikenali" paling akhir.
function bySpes_(ds) {
  var by = {};
  ds.forEach(function (d) { (by[d.spes] = by[d.spes] || []).push(d); });
  return Object.keys(by).sort(function (a, b) {
    if (a === 'Bidang belum dikenali') return 1;
    if (b === 'Bidang belum dikenali') return -1;
    return a.localeCompare(b, 'id');
  }).map(function (s) { return [s, by[s]]; });
}
// Total Berkas satu formulir = Lengkap + Tidak Lengkap (kolom mulai 1).
function total_(at, cNum, cBad) { return '=' + colLetter_(cNum) + at + '+' + colLetter_(cBad) + at; }
// Dua rumus persen. Kolom (mulai 1): Berkas REAL, Lengkap, Total Berkas.
//   Hasil      = Berkas REAL / Lengkap
//   Hasil REAL = Berkas REAL / Total Berkas
function rumus_(at, cReal, cNum, cTotal) {
  function f(den) { var D = colLetter_(den) + at; return '=IF(' + D + '=0,"",MIN(1,' + colLetter_(cReal) + at + '/' + D + '))'; }
  return [f(cNum), f(cTotal)];
}
function newGrid_(title, key, head) {
  var w = head.length, grid = [];
  function blank(a) { var l = a.slice(); while (l.length < w) l.push(''); return l; }
  grid.push(blank([title]));
  grid.push(blank([PICK_LABEL, monthLabel_(key)]));
  grid.push(blank(['Hasil = Berkas REAL / Lengkap x 100%   (versi v90)']));
  grid.push(blank(['Hasil REAL = Berkas REAL / Total Berkas x 100%. Total Berkas = Lengkap + Tidak Lengkap.']));
  grid.push(head);
  return { grid: grid, bold: [1, REK_HEAD_ROW], fill: [], pct: [w - 1, w], width: w, blank: blank };
}

// Tab gabungan "Rekap Dokter": satu baris per dokter, semua elemen berjajar.
function rekapGrid_(rows, key) {
  var list = collectDocs_(rows, key);
  var head = ['Kelompok', 'Sub Spesialis', 'Nama Dokter', 'Jumlah Berkas (semua)'];
  REK_FOKUS.concat([{ s: 'Gabungan 5 elemen' }]).forEach(function (f) {
    head.push(f.s + ': Lengkap', f.s + ': Tidak Lengkap', f.s + ': Total Berkas', f.s + ': Berkas REAL', f.s + ': Hasil', f.s + ': Hasil REAL');
  });
  var t = newGrid_('Rekap per dokter: Dokter Spesialis (per bidang) dan Dokter Umum', key, head), grid = t.grid;
  t.pct = [];
  for (var e = 0; e <= REK_FOKUS.length; e++) t.pct.push(4 + e * 6 + 5, 4 + e * 6 + 6);   // nomor kolom (mulai 1) Hasil dan Hasil REAL
  t.countFrom = 4; t.freezeCols = 3; t.widths = [130, 200, 260];
  function line(kel, spes, name, g) {
    var row = [kel, safeText_(spes), safeText_(name), g.n], at = grid.length + 1, tn = 0, tb = 0, tr = 0;
    function part(num, bad, real) {
      var c = row.length + 1, p = rumus_(at, c + 3, c, c + 2);              // c = Lengkap, c+1 = Tidak Lengkap, c+2 = Total, c+3 = REAL
      row.push(num, bad, total_(at, c, c + 1), real, p[0], p[1]);
    }
    g.f.forEach(function (x) { tn += x.num; tb += x.bad; tr += x.real; part(x.num, x.bad, x.real); });
    part(tn, tb, tr);
    grid.push(row);
  }
  function sub(kel, spes, title, ds) { t.bold.push(grid.length + 1); t.fill.push(grid.length + 1); line(kel, spes, title, sumDocs_(ds)); }
  var LABELS = { S: 'Dokter Spesialis', U: 'Dokter Umum', '': 'Tanpa nama dokter' };
  ['S', 'U', ''].forEach(function (kel) {
    var ds = list.filter(function (d) { return d.kel === kel; });
    if (!ds.length) return;
    sub(LABELS[kel], '', kel ? 'SUBTOTAL (' + ds.length + ' dokter)' : 'SUBTOTAL', ds);
    if (kel === 'S') {
      bySpes_(ds).forEach(function (s) {
        sub(LABELS.S, s[0], 'SUBTOTAL ' + s[0] + ' (' + s[1].length + ' dokter)', s[1]);
        s[1].forEach(function (d) { line(LABELS.S, s[0], d.name, d.g); });
      });
    } else if (kel) ds.forEach(function (d) { line(LABELS[kel], '', d.name, d.g); });
    grid.push(t.blank([]));
  });
  if (list.length) { t.bold.push(grid.length + 1); t.fill.push(grid.length + 1); line('Semua', '', 'TOTAL SEMUA DOKTER', sumDocs_(list)); }
  else grid.push(t.blank(['Belum ada berkas pada periode ini.']));
  return t;
}

// Tab rinci satu kelompok (kel 'S' atau 'U'): satu baris per dokter per elemen, ditutup baris gabungan 5 elemen.
function detailGrid_(rows, key, kel) {
  var sp = kel === 'S', label = sp ? 'Dokter Spesialis' : 'Dokter Umum';
  var list = collectDocs_(rows, key).filter(function (d) { return d.kel === kel; });
  var lead = sp ? ['Sub Spesialis', 'Nama Dokter'] : ['Nama Dokter'];
  var head = lead.concat(['Elemen Penilaian', 'Lengkap', 'Tidak Lengkap', 'Total Berkas', 'Berkas REAL', 'Lengkap sesudah dilengkapi', 'N/A (tidak dihitung)', 'Belum diisi (tidak dihitung)', 'Hasil', 'Hasil REAL']);
  var t = newGrid_('Rekap ' + label + ' (rinci per elemen)', key, head), grid = t.grid;
  t.countFrom = lead.length + 2; t.freezeCols = lead.length + 1; t.widths = (sp ? [200, 260] : [260]).concat([200]);
  function block(spes, name, g, total) {
    var sum = { num: 0, real: 0, bad: 0, na: 0 };
    function line(elemen, n, x) {
      var at = grid.length + 1, c = lead.length + 2;                       // c = kolom Lengkap; c+1 Tidak Lengkap, c+2 Total, c+3 REAL
      var p = rumus_(at, c + 3, c, c + 2);
      grid.push((sp ? [safeText_(spes), safeText_(name)] : [safeText_(name)]).concat([elemen, x.num, x.bad, total_(at, c, c + 1), x.real, x.num - x.real, x.na, n - x.num - x.bad - x.na, p[0], p[1]]));
      if (total) t.fill.push(at);
    }
    g.f.forEach(function (x, k) { sum.num += x.num; sum.real += x.real; sum.bad += x.bad; sum.na += x.na; line(REK_FOKUS[k].s, g.n, x); });
    t.bold.push(grid.length + 1);
    line('Gabungan 5 elemen', g.n * REK_FOKUS.length, sum);
    grid.push(t.blank([]));
  }
  if (!list.length) { grid.push(t.blank(['Belum ada berkas ' + label + ' pada periode ini.'])); return t; }
  block('Semua bidang', 'TOTAL ' + label.toUpperCase() + ' (' + list.length + ' dokter)', sumDocs_(list), true);
  if (sp) {
    bySpes_(list).forEach(function (s) {
      block(s[0], 'SUBTOTAL ' + s[0] + ' (' + s[1].length + ' dokter)', sumDocs_(s[1]), true);
      s[1].forEach(function (d) { block(s[0], d.name, d.g, false); });
    });
  } else list.forEach(function (d) { block('', d.name, d.g, false); });
  return t;
}

// Menulis satu tab rekap. Pilihan bulan tiap tab disimpan sendiri di sel B2 tab itu.
function writeReport_(name, rows, months, build) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tab = ss.getSheetByName(name) || ss.insertSheet(name);
  var picked = String(tab.getRange(2, 1).getValue()) === PICK_LABEL;       // sudah ada dropdown: pertahankan pilihan; pertama kali: bulan terbaru
  var key = picked ? monthKeyOfCell_(tab.getRange(2, 2).getValue()) : (months[0] || '');
  var t = build(rows, key), h = t.grid.length, w = t.width;
  tab.clear();
  tab.getRange(1, 1, tab.getMaxRows(), tab.getMaxColumns()).clearDataValidations();
  if (tab.getMaxColumns() < w) tab.insertColumnsAfter(tab.getMaxColumns(), w - tab.getMaxColumns());
  if (tab.getMaxRows() < h) tab.insertRowsAfter(tab.getMaxRows(), h - tab.getMaxRows());
  tab.getRange(1, 1, h, w).setValues(t.grid);
  setMonthDropdown_(tab.getRange(2, 2), months, key);
  var weights = [], colors = [];
  t.grid.forEach(function (_, i) {
    var r = i + 1, bg = r === REK_HEAD_ROW ? '#d9ead3' : t.fill.indexOf(r) > -1 ? '#f3f3f3' : null;
    var line = [], tone = [];
    for (var c = 0; c < w; c++) { line.push(t.bold.indexOf(r) > -1 ? 'bold' : 'normal'); tone.push(r === 2 && c === 1 ? '#fff2cc' : bg); }
    weights.push(line); colors.push(tone);
  });
  tab.getRange(1, 1, h, w).setFontWeights(weights).setBackgrounds(colors);
  tab.getRange(REK_HEAD_ROW, 1, 1, w).setWrap(true).setVerticalAlignment('middle');
  if (h > REK_HEAD_ROW) {                                                   // format ditetapkan tegas, tidak bergantung pada format yang tertinggal di tab
    var nr = h - REK_HEAD_ROW;
    tab.getRange(REK_HEAD_ROW + 1, t.countFrom, nr, w - t.countFrom + 1).setNumberFormat('0');   // kolom jumlah: angka biasa
    t.pct.forEach(function (c) { tab.getRange(REK_HEAD_ROW + 1, c, nr, 1).setNumberFormat('0.0%'); });
  }
  tab.setFrozenRows(REK_HEAD_ROW);
  tab.setFrozenColumns(t.freezeCols);
  for (var c = 1; c <= w; c++) tab.setColumnWidth(c, t.widths[c - 1] || 105);
  return { ok: true, tab: name, rows: h, cols: w, bulan: monthLabel_(key) };
}

// Menulis ulang tab rekap. only = nama satu tab; tanpa only = ketiganya.
function rebuildRekap_(dataSheet, only) {
  var rows = readData_(dataSheet), months = monthsOf_(rows);
  var build = {};
  build[REKAP_NAME] = rekapGrid_;
  build[REKAP_SP_NAME] = function (r, key) { return detailGrid_(r, key, 'S'); };
  build[REKAP_U_NAME] = function (r, key) { return detailGrid_(r, key, 'U'); };
  var out = REKAP_TABS.filter(function (n) { return !only || n === only; }).map(function (n) { return writeReport_(n, rows, months, build[n]); });
  SpreadsheetApp.flush();
  return out[0];
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// Dipanggil Google Sheets setiap kali sel diubah dengan tangan.
function onEdit(e) {
  if (!e || !e.range) return;
  try {
    var rg = e.range, sh = rg.getSheet();
    var r1 = rg.getRow(), c1 = rg.getColumn(), r2 = r1 + rg.getNumRows() - 1, c2 = c1 + rg.getNumColumns() - 1;
    var name = sh.getName();
    if (REKAP_TABS.indexOf(name) > -1) {
      if (r1 <= 2 && r2 >= 2 && c1 <= 2 && c2 >= 2) withLock_(function () { rebuildRekap_(getSheet_(), name); });
      return;
    }
    var data = getSheet_();
    if (sh.getSheetId() !== data.getSheetId()) return;
    if (r1 === 1 && c1 === 1) { withLock_(function () { applyDataFilter_(data); }); return; }
    if (r2 < CONFIG.FIRST_DATA_ROW || !sh.getParent().getSheetByName(REKAP_NAME)) return;
    var watched = [COL_DATE, COL_RM, COL_INFO1 + 1, COL_RIW, COL_KD, COL_SP].concat(REK_FOKUS.map(function (f) { return itemCol_(f.i); }));
    if (!watched.some(function (c) { return c >= c1 && c <= c2; })) return;
    withLock_(function () { refreshDataDropdown_(data, dataMonths_(data)); rebuildRekap_(data); });
  } catch (err) {
    SpreadsheetApp.getActiveSpreadsheet().toast('Tampilan bulanan gagal diperbarui: ' + ((err && err.message) || err));
  }
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Ceklis RM')
    .addItem('Perbarui dropdown bulan dan tab Rekap Dokter', 'siapkanBulanan')
    .addToUi();
}

// Jalankan sekali sesudah memasang Code.gs ini (juga tersedia di menu "Ceklis RM").
function siapkanBulanan() {
  withLock_(function () {
    var sh = getSheet_();
    ensureCols_(sh);
    refreshDataDropdown_(sh, dataMonths_(sh));
    applyDataFilter_(sh);
    rebuildRekap_(sh);
  });
}

/* ------------------------------------------------------------------ helper */

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function pad_(n) { n = String(n); return n.length < 2 ? '0' + n : n; }

// Zona waktu untuk tanggal dan jam. Pada sebagian spreadsheet getSpreadsheetTimeZone() mengembalikan null / kosong,
// dan Utilities.formatDate lalu menolaknya ("Argumen tak valid: timeZone. Seharusnya bertipe: String").
// Bila zona waktu spreadsheet tidak ada, dipakai WIB (Asia/Jakarta).
var tzMemo_ = '';
function tz_() {
  if (tzMemo_) return tzMemo_;                                // satu panggilan per eksekusi, bukan satu per berkas
  var z = '';
  try { z = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(); } catch (e) { z = ''; }
  tzMemo_ = (typeof z === 'string' && z) ? z : 'Asia/Jakarta';
  return tzMemo_;
}
// Waktu riwayat "dd/MM/yyyy HH:mm". Bila pemformat Google tetap menolak, dihitung sendiri dalam WIB (UTC+7)
// supaya satu masalah zona waktu tidak pernah menggagalkan penulisan seluruh berkas.
function fmtRiwAt_(ms, tz) {
  try { return Utilities.formatDate(new Date(ms), tz, 'dd/MM/yyyy HH:mm'); } catch (e) { /* lanjut ke cadangan */ }
  var x = new Date(ms + 7 * 3600000);
  return pad_(x.getUTCDate()) + '/' + pad_(x.getUTCMonth() + 1) + '/' + x.getUTCFullYear() + ' ' + pad_(x.getUTCHours()) + ':' + pad_(x.getUTCMinutes());
}
function parseRiwAt_(str, tz) {
  str = String(str || '').trim();
  if (!str) return 0;
  try { var t = Utilities.parseDate(str, tz, 'dd/MM/yyyy HH:mm').getTime(); if (t > 0) return t; } catch (e) { /* lanjut ke cadangan */ }
  var m = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4}) (\d{1,2}):(\d{2})$/);
  return m ? Date.UTC(+m[3], +m[2] - 1, +m[1], +m[4] - 7, +m[5]) : 0;
}
function keyOf_(rm, iso) { return String(rm).trim().toLowerCase() + '|' + iso; }
function isoToSerial_(iso) {
  var a = iso.split('-');
  return Date.UTC(+a[0], +a[1] - 1, +a[2]) / 86400000 + 25569;
}

// Tanggal dibaca dari teks yang tampil di sel (dd/mm/yyyy atau yyyy-mm-dd) agar tidak
// terpengaruh zona waktu skrip. Bila formatnya lain, jatuh ke nilai tanggal asli.
function toIso_(display, raw, tz) {
  var s = String(display || '').trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return m[1] + '-' + pad_(m[2]) + '-' + pad_(m[3]);
  if ((m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})/))) return m[3] + '-' + pad_(m[2]) + '-' + pad_(m[1]);
  if (raw instanceof Date) {
    try { return Utilities.formatDate(raw, tz, 'yyyy-MM-dd'); } catch (e) { /* lanjut ke cadangan (WIB) */ }
    var w = new Date(raw.getTime() + 7 * 3600000);
    return w.getUTCFullYear() + '-' + pad_(w.getUTCMonth() + 1) + '-' + pad_(w.getUTCDate());
  }
  if (typeof raw === 'number' && isFinite(raw)) {
    return Utilities.formatDate(new Date(Math.round((raw - 25569) * 86400000)), 'UTC', 'yyyy-MM-dd');
  }
  return '';
}

function validate_(rec) {
  var rm = String(rec.rm == null ? '' : rec.rm).trim();
  var nama = String(rec.nama == null ? '' : rec.nama).trim();
  var date = String(rec.date || '');
  var it = String(rec.it || '');
  var full = it.length >= N_UPTO_PPA;                                                     // kiriman 55, 57, atau 58 komponen: kolom PPA boleh ditulis
  var hasTail = it.length >= N_UPTO_TAIL;                                                 // kiriman 57 atau 58 komponen: BU-BV (Hak dan Kewajiban, Pernyataan Pembiayaan) boleh ditulis
  var hasT58 = it.length >= N_UPTO_T58;                                                   // kiriman 58 atau 64 komponen: BW (Laporan Kematian) boleh ditulis
  var hasT64 = it.length >= N_UPTO_T64;                                                   // kiriman 64, 66, atau 71 komponen: CB-CG (komponen 59-64) boleh ditulis
  var hasT66 = it.length >= N_UPTO_T66;                                                   // kiriman 66 atau 71 komponen: CJ-CK (komponen 65-66) boleh ditulis
  var hasT71 = it.length === N_TOTAL;                                                     // kiriman 71 komponen: CQ-CU (komponen 67-71) boleh ditulis
  if (LEGACY_LENGTHS.indexOf(it.length) > -1) it += new Array(N_TOTAL - it.length + 1).join('.');   // kiriman lama (32, 41, 45, 55, 57, atau 58 komponen)
  if (!rm) throw new Error('No. RM kosong');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Tanggal tidak valid untuk ' + rm);
  if (!new RegExp('^[LTN.]{' + N_TOTAL + '}$').test(it)) throw new Error('Isi ceklis tidak valid untuk ' + rm);
  var hasInfo = rec.ruangan !== undefined || rec.dokter !== undefined;   // kiriman lama tanpa field ini: kolom BH dan BI dibiarkan
  var hasRiw = rec.riw !== undefined;                                    // kiriman lama tanpa riwayat: kolom BY-CA dibiarkan
  var riw = String(rec.riw || '');
  if (hasRiw && riw) {
    if (!/^[T.]+$/.test(riw) || riw.length > N_TOTAL) throw new Error('Kode riwayat tidak valid untuk ' + rm);
    riw += new Array(N_TOTAL - riw.length + 1).join('.');
  }
  var riwAt = Number(rec.riwAt) > 0 ? Number(rec.riwAt) : 0;
  var hasSb = rec.sb !== undefined, sb = String(rec.sb || '').trim();                    // rincian butir; kiriman lama tanpa field ini: CL-CN dibiarkan
  if (hasSb && sb && !new RegExp('^[LTN.]{' + SUB_N + '}$').test(sb)) throw new Error('Kode rincian tidak valid untuk ' + rm);
  var hasRiwSb = rec.riwSb !== undefined, riwSb = String(rec.riwSb || '').trim();
  if (hasRiwSb && riwSb && (!/^[T.]+$/.test(riwSb) || riwSb.length > SUB_N)) throw new Error('Kode riwayat rincian tidak valid untuk ' + rm);
  return { rm: rm, nama: nama, date: date, it: it, k24: String(rec.k24 || ''), k32: String(rec.k32 || ''), k40: String(rec.k40 || ''), perawat: String(rec.perawat || '').trim(),
           hasInfo: hasInfo, ruangan: String(rec.ruangan || '').trim(), dokter: String(rec.dokter || '').trim(),
           hasKd: rec.kd !== undefined, kd: String(rec.kd || '').trim().slice(0, 30), hasSp: rec.sp !== undefined, sp: String(rec.sp || '').trim().slice(0, 60),
           full: full, hasTail: hasTail, hasT58: hasT58, hasT64: hasT64, hasT66: hasT66, hasT71: hasT71,
           hasSb: hasSb, sb: sb, sbt: String(rec.sbt || '').slice(0, 1500), hasRiwSb: hasRiwSb, riwSb: riwSb, hasK64: rec.k64 !== undefined, k64: String(rec.k64 || '').trim(), hasK47: rec.k47 !== undefined, k47: String(rec.k47 || '').trim(),
           hasK2: rec.k2 !== undefined, k2: String(rec.k2 || '').trim(),
           hasRiw: hasRiw, riw: riw, riwAt: riwAt,
           hasHs: rec.hs !== undefined, hs: String(rec.hs || '').slice(0, 2000) };
}

// Peta baris yang sudah terisi (kunci No. RM + tanggal) dan daftar baris kosong.
// Baris dengan No. RM berawalan CONTOH dianggap kosong supaya baris contoh template terpakai.
function index_(sheet, tz) {
  var last = Math.max(sheet.getLastRow(), CONFIG.FIRST_DATA_ROW - 1);
  var n = last - CONFIG.FIRST_DATA_ROW + 1;
  var map = {}, free = [];
  if (n > 0) {
    var rng = sheet.getRange(CONFIG.FIRST_DATA_ROW, COL_DATE, n, 2);
    var vals = rng.getValues();
    var disp = rng.getDisplayValues();
    for (var i = 0; i < n; i++) {
      var row = CONFIG.FIRST_DATA_ROW + i;
      var rm = String(vals[i][1] == null ? '' : vals[i][1]).trim();
      if (!rm || /^contoh/i.test(rm)) { free.push(row); continue; }
      map[keyOf_(rm, toIso_(disp[i][0], vals[i][0], tz))] = row;
    }
  }
  return { map: map, free: free, last: last };
}

function extendRow_(sheet, r) {
  if (sheet.getMaxRows() < r) sheet.insertRowsAfter(sheet.getMaxRows(), r - sheet.getMaxRows());
  var src = sheet.getRange(CONFIG.FIRST_DATA_ROW, 1, 1, COL_END);
  var dst = sheet.getRange(r, 1, 1, COL_END);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_CONDITIONAL_FORMATTING, false);
  sheet.getRange(CONFIG.FIRST_DATA_ROW, 1).copyTo(sheet.getRange(r, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
  sheet.getRange(CONFIG.FIRST_DATA_ROW, 5, 1, 6).copyTo(sheet.getRange(r, 5, 1, 6), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
}

function allocRow_(sheet, idx) {
  if (idx.free.length) return idx.free.shift();
  var r = idx.last + 1;
  idx.last = r;
  extendRow_(sheet, r);
  return r;
}

// Satu berkas = satu baris. v87: format teks untuk semua kolom isian diterapkan dalam SATU panggilan (RangeList), lalu nilai ditulis per blok kolom
// yang berurutan (biasanya 2 sampai 4 panggilan), bukan satu panggilan per kelompok kolom (semula sekitar 35 panggilan per berkas).
// Kolom yang ditulis, nilainya, dan syarat penulisannya (hasInfo, hasKd, ...) sama persis seperti sebelumnya; kolom rumus E-J tidak pernah disentuh.
function writeRow_(sheet, row, v) {
  var fmt = [], slots = {};
  function txt(col, n) { fmt.push(colLetter_(col) + row + (n > 1 ? ':' + colLetter_(col + n - 1) + row : '')); }
  function set(col, vals) { for (var i = 0; i < vals.length; i++) slots[col + i] = vals[i]; }
  txt(COL_RM, 2);                                                              // teks: No. RM seperti 00-11-22 tidak berubah jadi tanggal
  txt(COL_LAST - 1, 2);
  var items = [];
  for (var i = 0; i < N_ITEMS; i++) items.push(LABEL[v.it.charAt(i)] || '');
  items.push(v.k24);
  items.push(v.k32);
  set(COL_ITEM1, items);
  txt(COL_K40, 2);
  var ex = [];
  for (var e = 0; e < N_EXTRA; e++) ex.push(LABEL[v.it.charAt(N_ITEMS + e)] || '');
  ex.push(v.k40);
  ex.push(v.perawat);
  set(COL_EXTRA1, ex);
  var nw = [];
  for (var q = 0; q < N_NEW; q++) nw.push(LABEL[v.it.charAt(N_ITEMS + N_EXTRA + q)] || '');
  set(COL_NEW1, nw);
  if (v.hasInfo) { txt(COL_INFO1, N_INFO); set(COL_INFO1, [v.ruangan, v.dokter]); }
  if (v.hasKd) { txt(COL_KD, 1); set(COL_KD, [v.kd]); }                        // kiriman dari aplikasi lama tanpa field kd: kolom CO dibiarkan
  if (v.hasSp) { txt(COL_SP, 1); set(COL_SP, [v.sp]); }                        // kiriman dari aplikasi v84 tanpa field sp: kolom CP dibiarkan
  if (v.full) {                                                                // kiriman versi lama tidak boleh mengosongkan kolom PPA
    var pp = [];
    for (var p = 0; p < N_PPA; p++) pp.push(LABEL[v.it.charAt(N_ITEMS + N_EXTRA + N_NEW + p)] || '');
    set(COL_PPA1, pp);
  }
  if (v.hasK47) { txt(COL_K47, 1); set(COL_K47, [v.k47]); }
  if (v.hasTail) {                                                             // kiriman 55 komponen tidak boleh mengosongkan BU-BV
    var tl = [];
    for (var t = 0; t < N_TAIL; t++) tl.push(LABEL[v.it.charAt(N_UPTO_PPA + t)] || '');
    set(COL_TAIL1, tl);
  }
  if (v.hasT58) set(COL_T58, [LABEL[v.it.charAt(N_UPTO_TAIL)] || '']);         // kiriman 55 atau 57 komponen tidak boleh mengosongkan BW
  if (v.hasT64) {                                                              // kiriman 58 komponen atau kurang tidak boleh mengosongkan CB-CG
    var t64 = [];
    for (var u = 0; u < N_T64; u++) t64.push(LABEL[v.it.charAt(N_UPTO_T58 + u)] || '');
    set(COL_T59, t64);
  }
  if (v.hasT66) {                                                              // kiriman 64 komponen atau kurang tidak boleh mengosongkan CJ-CK
    var t66 = [];
    for (var w = 0; w < N_T66; w++) t66.push(LABEL[v.it.charAt(N_UPTO_T64 + w)] || '');
    set(COL_T65, t66);
  }
  if (v.hasT71) {                                                              // kiriman 66 komponen atau kurang tidak boleh mengosongkan CQ-CU
    var t71 = [];
    for (var x = 0; x < N_T71; x++) t71.push(LABEL[v.it.charAt(N_UPTO_T66 + x)] || '');
    set(COL_T67, t71);
  }
  if (v.hasSb) {                                                               // CL rincian butir, CN keterangan butir yang tidak lengkap; kiriman lama tanpa field ini tidak mengosongkannya
    txt(COL_SB, 3);
    set(COL_SB, [v.sb]);
    set(COL_SBT, [v.sbt]);
  }
  if (v.hasRiwSb) {                                                            // CM riwayat butir; server tidak pernah mengirim riwayat yang lebih sedikit
    txt(COL_SBRIW, 1);
    set(COL_SBRIW, [v.riwSb.indexOf('T') > -1 ? v.riwSb : '']);
  }
  if (v.hasK64) { txt(COL_K64, 1); set(COL_K64, [v.k64]); }                    // kiriman lama tanpa field ini tidak boleh mengosongkan CH
  if (v.hasK2) { txt(COL_K2, 1); set(COL_K2, [v.k2]); }                        // kiriman lama tanpa field ini tidak boleh mengosongkan BX
  if (v.hasRiw) {                                                              // BY-CA: riwayat permanen; kiriman lama tanpa field ini tidak mengosongkannya
    txt(COL_RIW_AT, 2);
    set(COL_RIW_N, riwValues_(v));
  }
  if (v.hasHs) { txt(COL_HIST, 1); set(COL_HIST, [v.hs]); }                    // CI: ringkasan riwayat petugas; kiriman lama tanpa field ini tidak mengosongkannya
  sheet.getRangeList(fmt).setNumberFormat('@');
  sheet.getRange(row, COL_DATE).setNumberFormat('dd/mm/yyyy');
  put_(sheet, row, COL_DATE, [isoToSerial_(v.date), v.rm, v.nama]);            // B-D; E-J adalah rumus dan tidak disentuh
  var cols = Object.keys(slots).map(Number).sort(function (x, y) { return x - y; });
  var k = 0;
  while (k < cols.length) {                                                    // satu panggilan per rangkaian kolom yang berurutan
    var from = cols[k], vals = [slots[from]];
    while (k + 1 < cols.length && cols[k + 1] === cols[k] + 1) { k++; vals.push(slots[cols[k]]); }
    put_(sheet, row, from, vals);
    k++;
  }
}

// Riwayat "pernah tidak lengkap": jumlah komponen, waktu pertama, dan kode (BY-CA). Server tidak pernah mengirim riwayat yang lebih sedikit dari sebelumnya.
function riwValues_(v) {
  var n = 0;
  for (var i = 0; i < v.riw.length; i++) if (v.riw.charAt(i) === 'T') n++;
  var tz = tz_();
  var at = v.riwAt ? fmtRiwAt_(v.riwAt, tz) : '';
  return [n, at, n ? v.riw : ''];
}

// Menulis baris; bila Google menolak karena aturan dropdown, bersihkan aturan di kolom teks (sekali per permintaan) lalu ulangi.
function writeRowSafe_(sheet, row, v, ctx) {
  try { writeRow_(sheet, row, v); }
  catch (err) {
    if (ctx.repaired || !isValidationError_(err)) throw err;
    ctx.repaired = true;
    repairValidation_(sheet);
    writeRow_(sheet, row, v);
  }
}

function clearRow_(sheet, row) {
  function a1(col, n) { return colLetter_(col) + row + (n > 1 ? ':' + colLetter_(col + n - 1) + row : ''); }
  sheet.getRangeList([a1(COL_DATE, 3), a1(COL_ITEM1, N_ITEMS + 2), a1(COL_EXTRA1, N_EXTRA + 2), a1(COL_NEW1, N_NEW), a1(COL_INFO1, N_INFO), a1(COL_PPA1, N_PPA + 1),
    a1(COL_TAIL1, N_TAIL), a1(COL_T58, 2), a1(COL_RIW_N, 3), a1(COL_T59, N_T64 + 1), a1(COL_HIST, 1), a1(COL_T65, N_T66 + 3), a1(COL_T67, N_T71)]).clearContent();   // satu panggilan, rentang sama seperti sebelumnya
}

/* ------------------------------------------------------------------- aksi */

function upsertMany_(sheet, records) {
  var tz = tz_();
  var idx = index_(sheet, tz);
  var results = [];
  var ctx = { repaired: false };
  records.forEach(function (rec) {
    try {
      var v = validate_(rec);
      var key = keyOf_(v.rm, v.date);
      var row = idx.map[key];
      var prevKey = (rec.prev && rec.prev.rm) ? keyOf_(rec.prev.rm, rec.prev.date) : '';
      var prevRow = prevKey ? idx.map[prevKey] : undefined;
      if (row && prevRow && prevRow !== row) {              // berkas dipindah ke kunci yang sudah ada: kosongkan baris lama
        clearRow_(sheet, prevRow);
        idx.free.push(prevRow);
        idx.free.sort(function (a, b) { return a - b; });
        delete idx.map[prevKey];
      } else if (!row && prevRow) {                         // No. RM atau tanggal diubah: pakai baris yang sama
        row = prevRow;
        delete idx.map[prevKey];
      }
      var mode = row ? 'updated' : 'inserted';
      if (!row) row = allocRow_(sheet, idx);
      writeRowSafe_(sheet, row, v, ctx);
      idx.map[key] = row;
      results.push({ ok: true, row: row, mode: mode });
    } catch (err) {
      results.push({ ok: false, error: String((err && err.message) || err) });
    }
  });
  SpreadsheetApp.flush();
  return { ok: true, results: results };
}

function deleteMany_(sheet, keys) {
  var tz = tz_();
  var idx = index_(sheet, tz);
  var cleared = 0;
  keys.forEach(function (k) {
    if (!k || !k.rm) return;
    var key = keyOf_(k.rm, String(k.date || ''));
    var row = idx.map[key];
    if (!row) return;
    clearRow_(sheet, row);
    delete idx.map[key];
    cleared++;
  });
  SpreadsheetApp.flush();
  return { ok: true, cleared: cleared };
}

function list_(sheet) {
  var tz = tz_();
  var last = sheet.getLastRow();
  var n = last - CONFIG.FIRST_DATA_ROW + 1;
  var records = [];
  if (n > 0) {
    var rng = sheet.getRange(CONFIG.FIRST_DATA_ROW, 1, n, COL_END);
    var vals = rng.getValues();
    var disp = rng.getDisplayValues();
    var back = { 'lengkap': 'L', 'tidak lengkap': 'T', 'n/a': 'N' };
    for (var i = 0; i < n; i++) {
      var r = vals[i];
      var rm = String(r[COL_RM - 1] == null ? '' : r[COL_RM - 1]).trim();
      if (!rm || /^contoh/i.test(rm)) continue;
      var it = '';
      for (var j = 0; j < N_ITEMS; j++) {
        it += back[String(r[COL_ITEM1 - 1 + j] || '').trim().toLowerCase()] || '.';
      }
      for (var e = 0; e < N_EXTRA; e++) {
        it += back[String(r[COL_EXTRA1 - 1 + e] || '').trim().toLowerCase()] || '.';
      }
      for (var q = 0; q < N_NEW; q++) {
        it += back[String(r[COL_NEW1 - 1 + q] || '').trim().toLowerCase()] || '.';
      }
      for (var pq = 0; pq < N_PPA; pq++) {
        it += back[String(r[COL_PPA1 - 1 + pq] || '').trim().toLowerCase()] || '.';
      }
      for (var tq = 0; tq < N_TAIL; tq++) {
        it += back[String(r[COL_TAIL1 - 1 + tq] || '').trim().toLowerCase()] || '.';
      }
      it += back[String(r[COL_T58 - 1] || '').trim().toLowerCase()] || '.';
      for (var uq = 0; uq < N_T64; uq++) {
        it += back[String(r[COL_T59 - 1 + uq] || '').trim().toLowerCase()] || '.';
      }
      for (var vq = 0; vq < N_T66; vq++) {
        it += back[String(r[COL_T65 - 1 + vq] || '').trim().toLowerCase()] || '.';
      }
      for (var xq = 0; xq < N_T71; xq++) {
        it += back[String(r[COL_T67 - 1 + xq] || '').trim().toLowerCase()] || '.';
      }
      var riw = String(r[COL_RIW - 1] || '').trim();
      if (!/^[T.]+$/.test(riw) || riw.indexOf('T') < 0) riw = '';
      var riwAt = 0;
      if (riw) {
        riwAt = parseRiwAt_(disp[i][COL_RIW_AT - 1], tz);
      }
      records.push({
        rm: rm,
        nama: String(r[COL_NAMA - 1] || '').trim(),
        date: toIso_(disp[i][COL_DATE - 1], r[COL_DATE - 1], tz),
        it: it,
        k24: String(r[COL_ITEM1 - 1 + N_ITEMS] || '').trim(),
        k32: String(r[COL_ITEM1 + N_ITEMS] || '').trim(),
        k40: String(r[COL_K40 - 1] || '').trim(),
        perawat: String(r[COL_PERAWAT - 1] || '').trim(),
        ruangan: String(r[COL_INFO1 - 1] || '').trim(),
        dokter: String(r[COL_INFO1] || '').trim(),
        k47: String(r[COL_K47 - 1] || '').trim(),
        k2: String(r[COL_K2 - 1] || '').trim(),
        k64: String(r[COL_K64 - 1] || '').trim(),
        riw: riw,
        riwAt: riwAt,
        sb: String(r[COL_SB - 1] || '').trim(),
        riwSb: String(r[COL_SBRIW - 1] || '').trim()
      });
    }
  }
  return { ok: true, records: records, n: N_TOTAL };
}
