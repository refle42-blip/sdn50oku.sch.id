/**
 * ============================================================================
 * FILE: setup.gs
 * PROYEK: Website Resmi SD Negeri 50 OKU (Ogan Komering Ulu)
 * DESKRIPSI: Script Inisialisasi Database & Safe Migrate (Non-Destruktif)
 * CARA JALANKAN: Pilih fungsi 'setupDatabaseSDN50OKU' lalu klik 'Run'
 * ============================================================================
 */

/**
 * Fungsi utama untuk menginisialisasi seluruh struktur sheet database.
 * Menerapkan Safe Migrate:
 * - Jika sheet sudah memiliki data (> 1 baris), data TIDAK AKAN dihapus/clear().
 * - Hanya baris header (baris 1) yang disinkronkan dengan skema terbaru.
 * - Data dummy awal hanya diisi jika sheet benar-benar masih kosong.
 */
function setupDatabaseSDN50OKU() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat (bound) ke Google Spreadsheet.');
    }

    var waktuSekarang = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var tanggalHariIni = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy');
    var laporan = [];

    // 1. Inisialisasi PIN Admin aman di ScriptProperties (tidak terekspos ke publik)
    var scriptProps = PropertiesService.getScriptProperties();
    if (!scriptProps.getProperty('ADMIN_PIN')) {
      scriptProps.setProperty('ADMIN_PIN', 'SDN50OKU');
      laporan.push('ScriptProperties: PIN Admin default diinisialisasi (SDN50OKU).');
    } else {
      laporan.push('ScriptProperties: PIN Admin sudah ada (dipertahankan).');
    }

    // 2. Definisi skema 9 Sheet sesuai PRD Final
    var skemaDatabase = [
      {
        nama: 'Profil_Sekolah',
        header: ['Key', 'Judul', 'Konten', 'Sub_Info', 'Terakhir_Update'],
        kolomTeks: [1],
        dummy: [
          ['NAMA_SEKOLAH', 'Nama Resmi Sekolah', 'SD Negeri 50 OKU', 'Kabupaten Ogan Komering Ulu, Sumatera Selatan', waktuSekarang],
          ['TAGLINE', 'Slogan Sekolah', 'Cerdas, Berkarakter, Berprestasi, dan Berakhlak Mulia', 'Mewujudkan Generasi Emas Ogan Komering Ulu', waktuSekarang],
          ['NPSN', 'NPSN & Akreditasi', '10604650', 'Terakreditasi A (Unggul)', waktuSekarang],
          ['ALAMAT', 'Alamat Lengkap', 'Jl. Lintas Sumatera, Kec. Baturaja Timur, Kab. Ogan Komering Ulu, Sumatera Selatan 32111', 'Kode Pos 32111', waktuSekarang],
          ['KONTAK', 'Kontak Resmi & Jam Layanan', 'Email: sdn50oku@sekolah.belajar.id | Telp: (0735) 324050', 'Senin - Sabtu, 07.00 - 13.30 WIB', waktuSekarang],
          ['SAMBUTAN_KEPSEK', 'Sambutan Kepala Sekolah', 'Assalamualaikum Warahmatullahi Wabarakatuh. Selamat datang di portal resmi SD Negeri 50 OKU. Kehadiran website ini merupakan komitmen kami dalam menghadirkan layanan informasi pendidikan yang transparan, cepat, dan mudah diakses bagi peserta didik, orang tua, serta masyarakat Kabupaten Ogan Komering Ulu.', 'Dra. Hj. Siti Aminah, M.Pd. - Kepala Sekolah', waktuSekarang],
          ['VISI', 'Visi Sekolah', 'Terwujudnya peserta didik SD Negeri 50 OKU yang beriman, bertakwa, unggul dalam prestasi akademik maupun non-akademik, berbudaya lingkungan, serta siap menghadapi era digital.', 'Visi Jangka Panjang 2024-2029', waktuSekarang],
          ['MISI', 'Misi Sekolah', '1. Menanamkan nilai keimanan, ketakwaan, dan budi pekerti luhur dalam kehidupan sehari-hari.\n2. Melaksanakan pembelajaran aktif, kreatif, dan berbasis teknologi informasi.\n3. Mengembangkan bakat minat siswa melalui kegiatan ekstrakurikuler yang terarah.\n4. Membangun tata kelola sekolah yang transparan, akuntabel, dan bersinergi dengan wali murid.', '4 Pilar Utama Sekolah', waktuSekarang],
          ['SEJARAH', 'Sejarah Singkat', 'SD Negeri 50 OKU berdiri sebagai salah satu sekolah dasar negeri rujukan di Kabupaten Ogan Komering Ulu. Sejak awal berdirinya, sekolah ini telah meluluskan ribuan alumni berprestasi yang berkontribusi di berbagai bidang serta terus bertransformasi mengikuti Kurikulum Merdeka.', 'Berdiri Sejak 1982', waktuSekarang],
          ['FASILITAS', 'Fasilitas Sekolah', '12 Ruang Kelas Nyaman Berventilasi Baik | Perpustakaan Digital & Konvensional | Laboratorium Komputer & Chromebook | Musholla Al-Ilmu | Lapangan Upacara & Olahraga | Ruang UKS & Kantin Sehat', 'Sarana Prasarana Lengkap', waktuSekarang],
          ['STRUKTUR_ORG', 'Struktur Organisasi', 'Kepala Sekolah: Dra. Hj. Siti Aminah, M.Pd. | Komite Sekolah: H. Ahmad Fauzi | Bendahara BOS: Rina Marlina, S.Pd. | Operator Sekolah: Budi Santoso, S.Kom. | Koordinator Kurikulum: Hendra Wijaya, S.Pd.SD.', 'Tahun Pelajaran Aktif', waktuSekarang],
          ['STAT_SISWA', 'Total Siswa Aktif', '342', 'Siswa Kelas 1 sampai Kelas 6', waktuSekarang],
          ['STAT_ROMBEL', 'Rombongan Belajar', '12', 'Rombel Aktif (A & B per Tingkat)', waktuSekarang]
        ]
      },
      {
        nama: 'Direktori_GTK',
        header: ['ID_GTK', 'NIP_NUPTK', 'Nama_Lengkap', 'Jabatan', 'Kategori', 'Kelas_Mapel', 'Status'],
        kolomTeks: [1, 2],
        dummy: [
          ['GTK-0001', '196805121992032004', 'Dra. Hj. Siti Aminah, M.Pd.', 'Kepala Sekolah', 'Pimpinan', 'Manajemen Sekolah', 'PNS'],
          ['GTK-0002', '198103152006041008', 'Hendra Wijaya, S.Pd.SD.', 'Guru Kelas VI A', 'Guru Kelas', 'Kelas 6', 'PNS'],
          ['GTK-0003', '198409222009032005', 'Rina Marlina, S.Pd.', 'Guru Kelas V A', 'Guru Kelas', 'Kelas 5', 'PNS'],
          ['GTK-0004', '198711042014022001', 'Dewi Kartika, S.Pd.', 'Guru Kelas IV A', 'Guru Kelas', 'Kelas 4', 'PNS'],
          ['GTK-0005', '199002182019031003', 'Muhammad Rizky, S.Pd.I.', 'Guru PAI & Budi Pekerti', 'Guru Mapel', 'Pendidikan Agama Islam', 'PPPK'],
          ['GTK-0006', '199107252020121006', 'Agus Pratama, S.Pd.', 'Guru PJOK', 'Guru Mapel', 'Pendidikan Jasmani', 'PPPK'],
          ['GTK-0007', '199304102022212011', 'Nadia Putri Utami, S.Pd.', 'Guru Kelas I A', 'Guru Kelas', 'Kelas 1', 'PPPK'],
          ['GTK-0008', '3542768669130042', 'Budi Santoso, S.Kom.', 'Operator & Tata Usaha', 'Tenaga Kependidikan', 'Administrasi & Dapodik', 'Honorer']
        ]
      },
      {
        nama: 'Berita_Pengumuman',
        header: ['ID_Konten', 'Tanggal_Publish', 'Kategori', 'Judul', 'Ringkasan', 'Isi_Lengkap', 'Penulis'],
        kolomTeks: [1, 2],
        dummy: [
          [
            'NEWS-0001',
            waktuSekarang,
            'Pengumuman',
            'Pembukaan PPDB Online SD Negeri 50 OKU Tahun Pelajaran Baru',
            'Pendaftaran Peserta Didik Baru (PPDB) SD Negeri 50 OKU kini dapat dilakukan secara daring melalui portal resmi sekolah.',
            'SD Negeri 50 OKU resmi membuka Penerimaan Peserta Didik Baru (PPDB) secara online untuk memudahkan orang tua calon siswa di wilayah Baturaja dan sekitarnya. Orang tua cukup mengisi formulir pada menu PPDB Online, menyimpan nomor registrasi harian, dan mencetak bukti pendaftaran untuk verifikasi berkas fisik (KK, Akta Kelahiran) di ruang panitia sekolah.',
            'Panitia PPDB'
          ],
          [
            'NEWS-0002',
            waktuSekarang,
            'Berita',
            'Siswa SD Negeri 50 OKU Raih Juara 1 OSN Matematika Tingkat Kabupaten OKU',
            'Prestasi membanggakan kembali ditorehkan siswa kelas V pada ajang Olimpiade Sains Nasional tingkat kabupaten.',
            'Alhamdulillah, ananda Farhan Al-Ghifari berhasil meraih peringkat pertama pada cabang Olimpiade Sains Nasional (OSN) bidang Matematika tingkat Kabupaten Ogan Komering Ulu. Kepala Sekolah menyampaikan apresiasi tinggi kepada guru pembina serta dukungan penuh dari orang tua siswa.',
            'Tim Humas Sekolah'
          ],
          [
            'NEWS-0003',
            waktuSekarang,
            'Agenda',
            'Jadwal Pelaksanaan Asesmen Sumatif Akhir Semester & Pembagian Rapor',
            'Informasi jadwal ujian akhir semester dan pengambilan buku rapor oleh orang tua/wali murid.',
            'Diberitahukan kepada seluruh wali murid kelas I hingga kelas VI bahwa Asesmen Sumatif Akhir Semester akan dilaksanakan pada minggu kedua bulan depan. Dimohon orang tua mendampingi jadwal belajar putra-putrinya di rumah dan memastikan kehadiran siswa tepat waktu pukul 07.15 WIB.',
            'Bidang Kurikulum'
          ],
          [
            'NEWS-0004',
            waktuSekarang,
            'Berita',
            'Implementasi Pembelajaran Digital Memanfaatkan Chromebook di SD Negeri 50 OKU',
            'Optimalisasi perangkat Chromebook bantuan pemerintah guna mendukung literasi digital siswa kelas tinggi.',
            'Dalam upaya meningkatkan literasi numerasi dan teknologi, SD Negeri 50 OKU rutin mengadakan sesi pembelajaran interaktif berbasis Chromebook. Siswa diajak mengenal simulasi ANBK serta kolaborasi tugas menggunakan akun belajar.id secara aman dan terbimbing.',
            'Operator Sekolah'
          ]
        ]
      },
      {
        nama: 'Prestasi_Ekskul',
        header: ['ID_Item', 'Tipe', 'Nama_Judul', 'Kategori_Tingkat', 'Peraih_Pembina', 'Keterangan_Jadwal'],
        kolomTeks: [1],
        dummy: [
          ['PE-0001', 'Prestasi', 'Juara 1 OSN Matematika SD', 'Kabupaten OKU', 'Farhan Al-Ghifari (Kelas 5A)', 'Diraih pada ajang OSN Tingkat Dinas Pendidikan Kab. OKU'],
          ['PE-0002', 'Prestasi', 'Juara 2 FLS2N Tari Kreasi Tradisional', 'Kabupaten OKU', 'Tim Tari Melati SDN 50 OKU', 'Menampilkan Tari Kreasi Khas Sumatera Selatan'],
          ['PE-0003', 'Prestasi', 'Juara 1 Lomba Cerdas Cermat PAI', 'Kecamatan Baturaja Timur', 'Regu Cerdas SDN 50 OKU', 'Mewakili kecamatan menuju tingkat kabupaten'],
          ['PE-0004', 'Ekskul', 'Gerakan Pramuka Siaga & Penggalang', 'Wajib / Kepanduan', 'Pembina: Agus Pratama, S.Pd.', 'Setiap Sabtu, Pukul 14.30 - 16.30 WIB di Lapangan Sekolah'],
          ['PE-0005', 'Ekskul', 'Seni Tari & Paduan Suara', 'Seni & Budaya', 'Pembina: Dewi Kartika, S.Pd.', 'Setiap Kamis, Pukul 14.00 - 15.30 WIB di Aula Sekolah'],
          ['PE-0006', 'Ekskul', 'Tahfidz Al-Quran & Rohis Cilik', 'Keagamaan', 'Pembina: Muhammad Rizky, S.Pd.I.', 'Setiap Jumat, Pukul 13.30 - 15.00 WIB di Musholla Al-Ilmu']
        ]
      },
      {
        nama: 'Galeri_Kegiatan',
        header: ['ID_Galeri', 'Tanggal', 'Kategori', 'Judul_Kegiatan', 'Deskripsi', 'URL_Gambar'],
        kolomTeks: [1, 2],
        dummy: [
          [
            'GAL-0001',
            tanggalHariIni,
            'Akademik',
            'Pembelajaran Interaktif Berbasis Chromebook',
            'Siswa kelas 5 melaksanakan latihan literasi digital dan simulasi soal ANBK bersama guru kelas.',
            'https://images.unsplash.com/photo-1509062522246-3755977927d7?auto=format&fit=crop&w=900&q=80'
          ],
          [
            'GAL-0002',
            tanggalHariIni,
            'Kegiatan',
            'Upacara Bendera Hari Senin & Penyerahan Piala',
            'Suasana khidmat upacara bendera rutin sekaligus apresiasi siswa berprestasi di halaman SD Negeri 50 OKU.',
            'https://images.unsplash.com/photo-1523050854058-8df90110c9f1?auto=format&fit=crop&w=900&q=80'
          ],
          [
            'GAL-0003',
            tanggalHariIni,
            'Ekstrakurikuler',
            'Latihan Rutin Pramuka Penggalang',
            'Kegiatan tali-temali, baris-berbaris, dan permainan ketangkasan untuk melatih kemandirian siswa.',
            'https://images.unsplash.com/photo-1503676260728-1c00da094a0b?auto=format&fit=crop&w=900&q=80'
          ],
          [
            'GAL-0004',
            tanggalHariIni,
            'Lingkungan',
            'Jumat Bersih & Gerakan Sekolah Adiwiyata',
            'Kolaborasi guru dan siswa merawat taman toga sekolah untuk menciptakan lingkungan belajar yang asri.',
            'https://images.unsplash.com/photo-1577896851231-70ef18881754?auto=format&fit=crop&w=900&q=80'
          ]
        ]
      },
      {
        nama: 'Dokumen_Publik',
        header: ['ID_Dokumen', 'Tanggal_Upload', 'Kategori', 'Nama_Dokumen', 'Deskripsi', 'Ukuran_File', 'URL_Download'],
        kolomTeks: [1, 2],
        dummy: [
          ['DOC-0001', tanggalHariIni, 'Akademik', 'Kalender Pendidikan SD Negeri 50 OKU', 'Jadwal hari efektif belajar, libur nasional, dan pelaksanaan ujian semester.', '420 KB (PDF)', 'https://drive.google.com/'],
          ['DOC-0002', tanggalHariIni, 'PPDB', 'Brosur & Syarat Lengkap PPDB Online', 'Panduan alur pendaftaran, syarat usia, serta daftar berkas daftar ulang.', '850 KB (PDF)', 'https://drive.google.com/'],
          ['DOC-0003', tanggalHariIni, 'Peraturan', 'Buku Saku Tata Tertib Siswa & Seragam', 'Pedoman disiplin siswa, jadwal pemakaian seragam harian, dan etika sekolah.', '310 KB (PDF)', 'https://drive.google.com/'],
          ['DOC-0004', tanggalHariIni, 'Administrasi', 'Template Surat Izin Tidak Masuk Sekolah', 'Format surat resmi permohonan izin sakit atau keperluan keluarga untuk wali murid.', '125 KB (DOCX)', 'https://drive.google.com/']
        ]
      },
      {
        nama: 'Data_Kelulusan',
        header: ['NISN', 'Nama_Siswa', 'Tanggal_Lahir', 'Kelas', 'Tahun_Ajaran', 'Status_Kelulusan', 'Rata_Rata_Nilai', 'Catatan_Wali_Kelas'],
        kolomTeks: [1, 3, 7],
        dummy: [
          ['0145678901', 'Aisyah Ramadhani', '2014-07-15', 'VI A', '2025/2026', 'LULUS', '92.40', 'Selamat atas kelulusannya! Pertahankan semangat belajar dan akhlak mulia di jenjang SMP.'],
          ['0145678902', 'Muhammad Alif Pratama', '2014-03-22', 'VI A', '2025/2026', 'LULUS', '88.75', 'Luar biasa! Terus kembangkan bakat akademik dan olahraga di sekolah lanjutan.'],
          ['0151122334', 'Siti Rahma Azzahra', '2015-11-08', 'V A', '2025/2026', 'NAIK KELAS', '90.10', 'Selamat naik ke Kelas VI! Persiapkan diri dengan giat untuk tahun akhir di SD Negeri 50 OKU.']
        ]
      },
      {
        nama: 'Data_PPDB',
        header: ['No_Registrasi', 'Tanggal_Daftar', 'Nama_Calon_Siswa', 'NIK', 'Tempat_Tanggal_Lahir', 'Jenis_Kelamin', 'Nama_Ortu', 'No_HP_WA', 'Alamat', 'Status_Verifikasi', 'Catatan_Admin'],
        kolomTeks: [1, 2, 4, 8],
        dummy: [
          [
            'PPDB-0001',
            waktuSekarang,
            'Keysha Putri Ananda',
            '1601145205200001',
            'Baturaja, 12 Mei 2020',
            'Perempuan',
            'Andi Saputra',
            '081278901234',
            'Jl. Dr. M. Hatta No. 18, Kemalaraja, Baturaja Timur, OKU',
            'Diterima',
            'Berkas lengkap dan memenuhi syarat usia. Silakan hadir daftar ulang membawa bukti cetak ini.'
          ],
          [
            'PPDB-0002',
            waktuSekarang,
            'Raffa Aditya Nugroho',
            '1601141408190003',
            'Baturaja, 14 Agustus 2019',
            'Laki-laki',
            'Dedi Kurniawan',
            '085267894321',
            'Perumahan Griya Ogan Permai Blok C4, Baturaja Timur, OKU',
            'Menunggu Verifikasi',
            'Pendaftaran berhasil diterima sistem. Sedang dalam antrean verifikasi panitia PPDB.'
          ]
        ]
      },
      {
        nama: 'Buku_Tamu',
        header: ['ID_Pesan', 'Tanggal_Kirim', 'Nama_Pengirim', 'Kategori_Pengirim', 'No_Kontak', 'Subjek', 'Isi_Pesan', 'Status_Baca'],
        kolomTeks: [1, 2, 5],
        dummy: [
          [
            'MSG-0001',
            waktuSekarang,
            'Ibu Wulandari',
            'Wali Murid',
            '081366554433',
            'Apresiasi Layanan Website Baru',
            'Terima kasih SD Negeri 50 OKU, sekarang orang tua sangat terbantu untuk memantau pengumuman dan pendaftaran PPDB dari rumah.',
            'Belum Dibaca'
          ]
        ]
      },
      {
        nama: 'Pertumbuhan_Murid',
        header: ['Tahun_Ajaran', 'Jumlah_Laki', 'Jumlah_Perempuan', 'Total_Murid', 'Rombel', 'Keterangan'],
        kolomTeks: [1],
        dummy: [
          ['2021/2022', '142', '136', '278', '10', 'Pasca pandemi, peningkatan minat pendaftar zona Baturaja Timur'],
          ['2022/2023', '151', '144', '295', '11', 'Penambahan 1 rombongan belajar kelas rendah'],
          ['2023/2024', '160', '152', '312', '12', 'Implementasi penuh Kurikulum Merdeka & fasilitas Chromebook'],
          ['2024/2025', '168', '160', '328', '12', 'Peningkatan prestasi OSN dan FLS2N tingkat Kabupaten OKU'],
          ['2025/2026', '175', '167', '342', '12', 'Tahun ajaran berjalan dengan okupansi 12 rombel aktif']
        ]
      }
    ];

    // 3. Eksekusi Safe Migrate untuk setiap sheet
    for (var i = 0; i < skemaDatabase.length; i++) {
      var item = skemaDatabase[i];
      var hasil = safeMigrateSheet_(ss, item.nama, item.header, item.dummy, item.kolomTeks);
      laporan.push(hasil);
    }

    // 4. Pastikan seluruh perubahan langsung tersinkronisasi ke Google Sheets
    SpreadsheetApp.flush();

    var ringkasan = '=== SETUP DATABASE SD NEGERI 50 OKU SELESAI ===\n' + laporan.join('\n');
    Logger.log(ringkasan);
    return {
      success: true,
      message: 'Inisialisasi dan Safe Migrate berhasil untuk ' + skemaDatabase.length + ' sheet.',
      details: laporan
    };
  } catch (err) {
    Logger.log('ERROR setupDatabaseSDN50OKU: ' + err.message);
    return {
      success: false,
      message: 'Terjadi kesalahan saat setup database: ' + err.message
    };
  }
}

/**
 * Helper internal Safe Migrate (Non-Destruktif).
 * Memastikan sheet tersedia, header sesuai skema, format kolom teks terjaga,
 * dan DILARANG menghapus data pengguna jika baris data sudah ada.
 *
 * @param {Spreadsheet} ss - Objek Spreadsheet aktif
 * @param {string} namaSheet - Nama sheet tujuan
 * @param {Array<string>} header - Daftar judul kolom baris 1
 * @param {Array<Array<string>>} dataDummy - Baris data awal (hanya diisi jika kosong)
 * @param {Array<number>} kolomTeks - Indeks kolom berbasis 1 yang harus diformat teks ('@')
 * @return {string} Log status migrasi sheet
 */
function safeMigrateSheet_(ss, namaSheet, header, dataDummy, kolomTeks) {
  var sheet = ss.getSheetByName(namaSheet);
  var statusBaru = false;

  if (!sheet) {
    sheet = ss.insertSheet(namaSheet);
    statusBaru = true;
  }

  var lastRow = sheet.getLastRow();
  var jumlahKolom = header.length;

  // Pastikan jumlah kolom mencukupi
  if (sheet.getMaxColumns() < jumlahKolom) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), jumlahKolom - sheet.getMaxColumns());
  }

  // Update header di baris pertama secara non-destruktif (tanpa clear() data)
  var headerRange = sheet.getRange(1, 1, 1, jumlahKolom);
  headerRange.setValues([header]);
  headerRange.setBackground('#151b26');
  headerRange.setFontColor('#00ffaa');
  headerRange.setFontWeight('bold');
  headerRange.setVerticalAlignment('middle');
  sheet.setFrozenRows(1);

  // Format kolom angka penting (NIK, NISN, NIP, No HP) menjadi Teks Murni ('@')
  if (kolomTeks && kolomTeks.length > 0) {
    var maxBarisFormat = Math.max(sheet.getMaxRows(), 200);
    for (var k = 0; k < kolomTeks.length; k++) {
      var colIdx = kolomTeks[k];
      if (colIdx >= 1 && colIdx <= jumlahKolom) {
        sheet.getRange(2, colIdx, maxBarisFormat - 1, 1).setNumberFormat('@');
      }
    }
  }

  // Safe Migrate Check: JIKA data sudah ada (lastRow > 1), DILARANG menimpa atau menghapus!
  if (lastRow <= 1 && dataDummy && dataDummy.length > 0) {
    sheet.getRange(2, 1, dataDummy.length, jumlahKolom).setValues(dataDummy);
    return '[BARU/DIISI] ' + namaSheet + ': Header dipasang & ' + dataDummy.length + ' data dummy awal ditambahkan.';
  } else if (lastRow > 1) {
    return '[SAFE MIGRATE] ' + namaSheet + ': Data eksisting (' + (lastRow - 1) + ' baris) AMAN dipertahankan. Header disinkronkan.';
  } else {
    return '[SIAP] ' + namaSheet + ': Sheet ' + (statusBaru ? 'dibuat' : 'diperbarui') + ' dengan header terbaru.';
  }
}