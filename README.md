<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/klinik_medinara_banner_dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/klinik_medinara_banner_light.svg">
  <img alt="Klinik Medinara - Analitik operasional klinik dan audit kualitas data SIMRS" src="docs/klinik_medinara_banner_light.svg" width="100%">
</picture>

<br />

[![Excel Workbook](https://img.shields.io/badge/Microsoft_Excel-12_Sheets_%C2%B7_4_PivotTables-0f2537?style=flat-square)](Klinik_Medinara_Dashboard.xlsx)
[![Dataset](https://img.shields.io/badge/Dataset-16.905_Record_%C2%B7_5_Tabel-0d9488?style=flat-square)](#arsitektur-workbook)
[![Periode](https://img.shields.io/badge/Periode-Jun_2021_-_Jan_2025-1e3a5f?style=flat-square)](#ringkasan-proyek)
[![Audit SIMRS](https://img.shields.io/badge/Audit_SIMRS-10_Aturan_%C2%B7_12.753_Anomali-dc2626?style=flat-square)](#audit-kualitas-data-simrs)
[![Bahasa](https://img.shields.io/badge/Dokumentasi-Bahasa_Indonesia-334155?style=flat-square)](#cara-membuka-workbook)

[**Unduh Workbook (.xlsx)**](Klinik_Medinara_Dashboard.xlsx) | [**Ringkasan KPI**](#ringkasan-proyek) | [**Arsitektur**](#arsitektur-workbook) | [**Pratinjau 6 Lembar**](#pratinjau-dashboard) | [**Rumus Excel**](#standarisasi-tanggal-dan-rumus-inti) | [**Audit SIMRS**](#audit-kualitas-data-simrs) | [**Rekomendasi**](#rekomendasi-operasional)

</div>

---

## Ringkasan Proyek

Workbook **Klinik Medinara** menyatukan **16.905 record rekam medis** dari 5 tabel terpisah (dokter, pasien, janji temu, diagnosis ICD-10, dan resep obat) untuk periode **Juni 2021 hingga Januari 2025** ke dalam satu file Microsoft Excel mandiri tanpa memerlukan server BI tambahan.

Selain memetakan pendapatan, beban dokter, retensi pasien, dan pola jam ramai, proyek ini sekaligus membedah masalah kualitas data di hulu Sistem Informasi Manajemen Rumah Sakit (SIMRS). Sekitar **60% tanggal transaksi** awalnya tersimpan dalam format teks yang berbeda-beda, dan aturan audit lintas tabel menemukan **12.753 anomali input** mulai dari kesalahan dosis resep 500mg hingga booking di hari Minggu saat dokter tidak berpraktik.

- **Kendali interaktif tanpa menyentuh rumus:** 3 Slicer di lembar utama (Tahun, Asuransi, Status) langsung menyaring KPI dan grafik melalui `Pivot_Engine`.
- **Relasi lintas 5 tabel di Excel murni:** Penggabungan tabel pasien, dokter, janji temu, diagnosis, dan resep dibangun memakai `XLOOKUP`, `VLOOKUP`, `SUMIFS`, dan `COUNTIFS`.
- **Standarisasi tanggal otomatis:** 11.000 baris tanggal campuran (`YYYY-MM-DD`, `DD/MM/YYYY`, dan `DD-MM-YYYY`) dikonversi 100% ke tipe `DATE` ISO tanpa macro VBA.
- **Audit klinis & keselamatan pasien:** 10 aturan otomatis (`DQ-01` hingga `DQ-10`) memetakan prioritas perbaikan form input SIMRS berdasarkan tingkat risiko.

### Ringkasan KPI Utama

| Indikator | Nilai | Konteks Operasional |
| :--- | :--- | :--- |
| **Total Janji Temu** | `5.000` jadwal | `4.000` selesai (`80,0%`), `400` batal (`8,0%`), `350` no-show (`7,00%`), `250` jadwal ulang (`5,0%`) |
| **Realisasi Pendapatan** | `Rp 736,44 Jt` | Dari potensi gross `Rp 920,79 Jt`; rata-rata tarif kunjungan selesai `Rp 184.109` |
| **Potensi Hilang (Batal & No-Show)** | `Rp 135,87 Jt` | Berasal dari `750` slot dibatalkan dan pasien tidak hadir |
| **Kontribusi Penjamin Utama** | `61,1%` BPJS | `Rp 449,99 Jt` dari BPJS; sisanya Mandiri `19,2%`, Perusahaan `11,4%`, Umum `8,3%` |
| **Retensi Pasien Aktif** | `70,5%` | `1.207` pasien berulang (`>=2x`) menyumbang `87,4%` (`3.494` dari `4.000`) kunjungan selesai |
| **Pertumbuhan Tahunan (2022-2024)** | `+275,7%` | Volume penuh naik dari `679` (2022) ke `1.399` (2023) dan `2.551` kunjungan (2024) |

---

## Arsitektur Workbook

Seluruh perhitungan diletakkan terpisah dari tampilan presentasi agar file tetap rapi dan mudah dirawat. Data mentah berada di 5 lembar tabel, diperkaya kolom turunan dan flag audit, lalu diagregasi ke `Pivot_Engine` dan 6 lembar dashboard.

```mermaid
flowchart LR
    subgraph Sumber["5 Tabel Sumber (16.905 Record)"]
        D1["Data_Dokter (25)"]
        D2["Data_Pasien (2.000)"]
        D3["Data_Janji_Temu (5.000)"]
        D4["Data_Diagnosis (3.880)"]
        D5["Data_Resep (6.000)"]
    end

    subgraph Transformasi["Pembersihan & Relasi Formula"]
        T1["Standarisasi Tanggal ISO (11.000 baris)"]
        T2["Relasi XLOOKUP & VLOOKUP"]
        T3["Flag Audit SIMRS (DQ-01 s/d DQ-10)"]
    end

    subgraph Mesin["Pivot_Engine"]
        P1["4 PivotTable + 3 Slicer Interaktif"]
    end

    subgraph Dashboard["6 Lembar Dashboard Analisis"]
        S1["1. Dashboard_Utama"]
        S2["2. Beban_Kerja_Dokter"]
        S3["3. Finansial_Asuransi"]
        S4["4. Klinis_dan_Pasien"]
        S5["5. Jam_dan_Musiman"]
        S6["6. Audit_Kualitas_Data"]
    end

    D3 --> T1
    D5 --> T1
    T1 --> T2
    D1 --> T2
    D2 --> T2
    D4 --> T3
    D5 --> T3
    T2 --> T3
    T2 --> P1
    P1 --> S1
    T2 --> S2
    T2 --> S3
    T2 --> S4
    T2 --> S5
    T3 --> S6
```

### Peta 12 Sheet dalam Workbook

| Kelompok | Nama Sheet | Isi & Peran |
| :--- | :--- | :--- |
| **Dashboard** | `Dashboard_Utama` | Ringkasan eksekutif interaktif dengan 3 Slicer (Tahun, Asuransi, Status), 6 KPI, tren bulanan, distribusi 8 poli, dan status janji temu. |
| **Dashboard** | `Beban_Kerja_Dokter` | Evaluasi kapasitas 25 dokter di 8 spesialisasi, perbandingan poli penuh vs paruh waktu, serta peringkat no-show tertinggi. |
| **Dashboard** | `Finansial_Asuransi` | Kontribusi 4 segmen asuransi, matriks metode pembayaran kasir, perbandingan volume vs nilai per poli, dan kebocoran pendapatan. |
| **Dashboard** | `Klinis_dan_Pasien` | Top 15 keluhan utama, top 10 diagnosis berkode ICD-10, segmentasi retensi (`0x`, `1x`, `2-3x`, `4x+`), dan sebaran asal kota. |
| **Dashboard** | `Jam_dan_Musiman` | Trafik per jam praktik (`08:00-16:00`), heatmap kepadatan Hari x Jam, pertumbuhan 2022-2024, dan indeks musiman untuk rencana SDM. |
| **Dashboard** | `Audit_Kualitas_Data` | Rekonsiliasi 3 format tanggal (11.000 baris), rumus pembersih dinamis, dan tabel audit 10 aturan SIMRS (`DQ-01` s/d `DQ-10`). |
| **Data Master** | `Data_Dokter` | 25 dokter aktif beserta spesialisasi, hari praktik, tarif konsultasi, dan kolom agregasi beban kerja. |
| **Data Master** | `Data_Pasien` | 2.000 pasien terdaftar dengan domisili, tipe asuransi, jumlah kunjungan selesai, dan label segmen retensi. |
| **Transaksi** | `Data_Janji_Temu` | 5.000 transaksi janji temu lengkap dengan kolom `Tanggal_Bersih`, `Tipe_Asuransi`, `Usia_Saat_Kunjungan`, dan `Kesesuaian_Jadwal`. |
| **Transaksi** | `Data_Diagnosis` | 3.880 catatan diagnosis klinis beserta kode ICD-10, tingkat keparahan (`severity`), status kontrol ulang, dan flag kelengkapan kode. |
| **Transaksi** | `Data_Resep` | 6.000 baris resep obat lengkap dengan `Tanggal_Resep_Bersih` dan `Flag_Audit_Resep` untuk deteksi dosis serta bentuk sediaan. |
| **Mesin Pivot** | `Pivot_Engine` | Penampung 4 PivotTable resmi Excel yang terhubung langsung ke Slicer pada `Dashboard_Utama`. |

---

## Pratinjau Dashboard

### 1. Ringkasan Operasi (`Dashboard_Utama`)

![Ringkasan Operasi Klinik Medinara](docs/01-ringkasan-operasi.webp)

- **Filter dinamis:** Slicer Tahun (`2021-2025`), Asuransi (`BPJS`, `Mandiri`, `Perusahaan`, `Umum`), dan Status (`completed`, `cancelled`, `no_show`, `rescheduled`) memperbarui seluruh KPI dan grafik secara serentak.
- **Volume per spesialisasi:** Poli Umum mencatat volume tertinggi (`1.680` janji temu), diikuti Penyakit Dalam (`598`), Anak (`576`), Gigi (`562`), Mata (`424`), THT (`394`), Kulit (`389`), dan Kandungan (`377`).
- **Status operasional:** `4.000` kunjungan tuntas (`80%`), sementara `400` batal (`8%`), `350` no-show (`7%`), dan `250` dijadwal ulang (`5%`).

### 2. Beban Kerja & No-Show Dokter (`Beban_Kerja_Dokter`)

![Analisis Beban Kerja Spesialisasi dan No-Show Dokter](docs/02-beban-kerja-dokter.webp)

- **Ketimpangan jadwal paruh waktu:** Acuan rata-rata klinik berada di `44,2` janji temu per hari jadwal. Empat poli paruh waktu (masing-masing 2 dokter, total 6 hari praktik per minggu) menanggung kepadatan hampir 2 kali lipat dibandingkan poli penuh: **Mata (`70,7` appt/hr, status `KETETERAN`)**, **THT (`65,7`, `KETETERAN`)**, **Kulit (`64,8`, `PADAT`)**, dan **Kandungan (`62,8`, `PADAT`)**. Sebaliknya, Poli Gigi (`35,1`) dan Anak (`36,0`) berstatus `LONGGAR`.
- **Dokter dengan no-show tertinggi:** Rata-rata no-show klinik `7,00%`, tetapi beberapa dokter melampaui 9%, terutama `dr. Iwan Anggara, Sp.KK` (`10,81%`), `dr. Iwan Nugroho, Sp.THT` (`10,53%`), `dr. Maya Wijaya` (`9,85%`), `dr. Rina Lesmana, Sp.A` (`9,76%`), dan `dr. Nadia Lesmana, Sp.M` (`9,59%`).

### 3. Finansial & Asuransi (`Finansial_Asuransi`)

![Analisis Mix Asuransi Pasien dan Sumber Pendapatan Klinik](docs/03-finansial-asuransi.webp)

- **Konsentrasi penjamin:** BPJS menjadi tulang punggung arus kas dengan realisasi `Rp 449,99 Jt` (`61,1%` dari `Rp 736,44 Jt`), diikuti Asuransi Mandiri `Rp 141,26 Jt` (`19,2%`), Mitra Perusahaan `Rp 83,71 Jt` (`11,4%`), dan Pasien Umum `Rp 61,49 Jt` (`8,3%`).
- **Paradoks volume vs nilai:** Poli Umum menyumbang `33,6%` total kunjungan tetapi hanya `15,2%` pendapatan (`Rp 111,64 Jt`, rata-rata tarif `Rp 82,5rb`). Sebaliknya, **Poli Penyakit Dalam** dengan `12,0%` volume menjadi penyumbang pendapatan nomor satu sebesar `Rp 133,65 Jt` (`18,1%` share, rata-rata tarif `Rp 283,3rb`).
- **Temuan kasir:** Sebanyak `19,9%` kunjungan pasien BPJS (`601` dari `3.011` transaksi) dibayar melalui Transfer (`305`) atau Tunai (`296`), mengindikasikan layanan di luar tanggungan atau pasien datang langsung tanpa rujukan FKTP.

### 4. Keluhan Klinis & Retensi Pasien (`Klinis_dan_Pasien`)

![Analisis Keluhan Klinis Terbanyak dan Retensi Kunjungan Pasien](docs/04-keluhan-retensi.webp)

- **Basis pasien loyal:** Dari `2.000` pasien terdaftar, `1.713` aktif (`>=1` kunjungan selesai) dan `1.207` kembali berobat `>=2` kali (`930` segmen 2-3x dan `277` pasien loyal 4x+). Kelompok pasien berulang ini menghasilkan **retensi aktif `70,5%`** dan menyumbang **`87,4%` (`3.494` dari `4.000`)** seluruh kunjungan selesai.
- **Peluang reaktivasi:** Masih ada `506` pasien sekali datang (`29,5%` dari pasien aktif) serta `287` pasien yang belum pernah tuntas (`169` belum pernah booking dan `118` batal atau absen di percobaan pertama).
- **Profil klinis & domisili:** Keluhan terbanyak adalah Demam pada anak (`148`), Mual muntah (`148`), Nyeri sendi (`142`), dan Asma kambuh (`137`). Diagnosis berkode ICD-10 terbanyak ialah `J45` Asma bronkial (`114`), `E78` Dislipidemia (`112`), `K02` Karies gigi (`108`), `K05` Gingivitis (`108`), dan `J11` Influenza (`107`). Sebanyak `28,9%` diagnosis membutuhkan kontrol ulang, dengan `85,0%` pasien berasal dari Jabodetabek dan Bandung.

### 5. Utilisasi Jam Praktik & Pola Musiman (`Jam_dan_Musiman`)

![Utilisasi Jam Praktik Harian dan Pola Musiman Perencanaan Staf](docs/05-jam-musiman.webp)

- **Jam sibuk & risiko absen:** Blok `13:00-15:00` menampung `1.756` jadwal (`35,1%` trafik harian), dengan puncak booking pada pukul `15:00` (`592` jadwal). Slot pukul `14:00` mencatat tingkat no-show tertinggi sebesar **`8,76%`** (`51` pasien absen), sedangkan pukul `09:00` paling rendah (`5,20%`).
- **Pertumbuhan & musiman:** Untuk menghindari bias tahun parsial (`2021` hanya 7 bulan, `2025` hanya Januari), indeks musiman dihitung dari 3 tahun kalender penuh (`2022-2024`). Volume naik `+275,7%` dari `679` ke `2.551` kunjungan/tahun (laju bulanan `56,6` -> `116,6` -> `212,6` appt/bln). Permintaan selalu memuncak pada **September-Desember** (indeks `112%-117%`, puncak Desember `117,4%`, status `SIAGA PENUH`) dan melandai pada **Januari-Februari** (`76%-79%`, `WINDOW CUTI`).
- **Sinyal anomali di heatmap:** Kolom paling kanan pada heatmap Hari x Jam langsung menyorot `783` jadwal di hari Minggu yang seluruhnya berada di luar jadwal praktik resmi dokter.

### 6. Standarisasi Tanggal & Audit Kualitas Data (`Audit_Kualitas_Data`)

![Standarisasi 3 Format Tanggal dan Medical Data Quality Audit](docs/06-audit-kualitas-data.webp)

---

## Standarisasi Tanggal dan Rumus Inti

Sebelum grafik dan PivotTable dapat membaca tren bulanan secara akurat, `11.000` baris tanggal mentah di `Data_Janji_Temu` (`5.000`) dan `Data_Resep` (`6.000`) harus disatukan terlebih dahulu karena `60%` baris memakai format teks non-ISO.

| Pola Format Asal | Contoh Nilai | `Data_Janji_Temu` | `Data_Resep` | Hasil Konversi |
| :--- | :--- | :---: | :---: | :--- |
| **ISO (`YYYY-MM-DD`)** | `2023-10-26` | `2.000` (`40,0%`) | `2.399` (`40,0%`) | `DATE` ISO murni |
| **Slash (`DD/MM/YYYY`)** | `03/05/2023` | `1.750` (`35,0%`) | `2.116` (`35,3%`) | `DATE` ISO murni |
| **Dash (`DD-MM-YYYY`)** | `28-06-2024` | `1.250` (`25,0%`) | `1.485` (`24,8%`) | `DATE` ISO murni |
| **Total Diproses** | **3 pola campuran** | **`5.000` (`100%`)** | **`6.000` (`100%`)** | **`11.000` valid (0 error)** |

### Rumus Excel yang Digunakan di Workbook

**1. Konversi 3 format tanggal otomatis (`Data_Janji_Temu!K2` dan `Data_Resep!K2`)**

Karakter ke-5 menjadi penanda pembeda: jika tanda `-` muncul di posisi ke-5 berarti pola `YYYY-MM-DD`, selain itu diekstrak seragam dari posisi kiri (hari), tengah (bulan), dan kanan (tahun) ke tipe `DATE`.

```excel
=IF(MID(D2,5,1)="-",
  DATE(VALUE(LEFT(D2,4)),VALUE(MID(D2,6,2)),VALUE(RIGHT(D2,2))),
  DATE(VALUE(RIGHT(D2,4)),VALUE(MID(D2,4,2)),VALUE(LEFT(D2,2))))
```

**2. Penggabungan atribut pasien lintas tabel (`Data_Janji_Temu!T2`)**

```excel
=XLOOKUP(B2,Data_Pasien!$A$2:$A$2001,Data_Pasien!$K$2:$K$2001)
```

**3. Validasi hari booking terhadap jadwal praktik dokter (`Data_Janji_Temu!W2`)**

```excel
=IF(O2=7,"Luar Jadwal (Minggu)",
  IF(S2="Senin-Sabtu","Sesuai Jadwal",
  IF(AND(S2="Senin-Jumat",O2<=5),"Sesuai Jadwal",
  IF(AND(S2="Senin,Rabu,Jumat",OR(O2=1,O2=3,O2=5)),"Sesuai Jadwal",
  IF(AND(S2="Selasa,Kamis,Sabtu",OR(O2=2,O2=4,O2=6)),"Sesuai Jadwal","Luar Jadwal")))))
```

**4. Deteksi otomatis anomali dosis dan rute obat (`Data_Resep!L2`)**

```excel
=IF(AND(D2="Tetes mata",ISNUMBER(SEARCH("Oles",E2))),"Salah Rute (Tetes ditulis Oles)",
  IF(AND(RIGHT(E2,5)="500mg",ISERROR(SEARCH("500mg",D2))),"Risiko Overdosis (500mg)",
  IF(OR(
    AND(OR(D2="Oralit sachet",D2="ORS pediatric"),ISNUMBER(SEARCH("tablet",E2))),
    AND(F2="oral",D2<>"Oralit sachet",D2<>"ORS pediatric",ISNUMBER(SEARCH("sachet",E2)))
  ),"Salah Sediaan (Tablet/Sachet)","Normal")))
```

---

## Audit Kualitas Data SIMRS

Audit lintas 5 tabel medis memetakan **10 aturan kualitas data (`DQ-01` sampai `DQ-10`)** dengan total **12.753 temuan anomali** yang dikelompokkan menurut dampak keselamatan pasien, akurasi klaim, dan konsistensi master data.

| Kode | Tabel Sumber | Temuan Anomali | Jumlah | % Error | Risiko | Rekomendasi Validasi SIMRS |
| :--- | :--- | :--- | :---: | :---: | :---: | :--- |
| **DQ-01** | `prescriptions` | Dosis `2x500mg`/`3x500mg` tertulis pada obat dosis kecil (`5mg-400mg`), risiko overdosis hingga 100x (contoh: Glibenclamide 5mg) | `906` | `15,1%` | **KRITIS** | Kunci satuan dan rentang dosis berdasarkan master sediaan obat |
| **DQ-02** | `prescriptions` | Salah bentuk sediaan (obat tablet ditulis Sachet, obat tetes mata ditulis Oles) | `1.502` | `25,0%` | **KRITIS** | Validasi relasi `route` obat terhadap template aturan pakai |
| **DQ-03** | `appointments` | Booking tercatat di luar hari jadwal praktik dokter (termasuk `783` jadwal hari Minggu) | `1.832` | `36,6%` | **KRITIS** | Blokir slot kalender di luar `schedule_days` dokter pada form pendaftaran |
| **DQ-04** | `appointments` | Pasien laki-laki terdaftar masuk ke Poli Kandungan (`Sp.OG`) | `197` | `3,9%` | **TINGGI** | Aktifkan filter validasi jenis kelamin saat pendaftaran Poli Kandungan |
| **DQ-05** | `appointments` | Pasien dewasa (`>=18 tahun`) terdaftar masuk ke Poli Anak (`Sp.A`) | `437` | `8,7%` | **TINGGI** | Batasi pendaftaran otomatis Poli Anak khusus usia di bawah 18 tahun |
| **DQ-06** | `diagnoses` | Record diagnosis tidak memiliki kode standar ICD-10 (kosong) | `698` | `18,0%` | **TINGGI** | Wajibkan pengisian `icd_code` sebelum rekam medis ditutup untuk kelancaran klaim BPJS |
| **DQ-07** | `appointments` | Kunjungan berstatus `completed` tetapi tidak memiliki record diagnosis | `120` | `3,0%` | **TINGGI** | Wajibkan minimal 1 record diagnosis sebelum status diubah menjadi `completed` |
| **DQ-08** | `appointments` | Format tanggal kunjungan tidak seragam ISO (`DD/MM/YYYY` & `DD-MM-YYYY`) | `3.000` | `60,0%` | **SEDANG** | Terapkan komponen *date-picker* standar ISO `YYYY-MM-DD` di database |
| **DQ-09** | `prescriptions` | Format tanggal resep tidak seragam ISO | `3.601` | `60,0%` | **SEDANG** | Samakan tipe kolom `prescribed_date` menjadi `DATE` murni |
| **DQ-10** | `patients` | Profil pasien belum lengkap (golongan darah atau nomor telepon kosong) | `460` | `11,5%` | **SEDANG** | Jadikan nomor telepon wajib diisi saat registrasi pasien baru |

> [!NOTE]
> **Catatan audit tambahan di luar 10 aturan utama:** ditemukan `121` baris indikasi *double-booking* (dokter, tanggal, dan jam identik), `1.552` record diagnosis tanpa catatan klinis (`notes`), serta `1` pasang `nik_masked` identik pada master pasien.

---

## Rekomendasi Operasional

1. **Redistribusi jadwal poli paruh waktu:** Tambah 1 hingga 2 hari praktik pada Poli Mata (`70,7` appt/hr) dan Poli THT (`65,7` appt/hr) agar beban per hari praktik turun mendekati acuan rata-rata klinik (`44,2` appt/hr) sekaligus menekan antrean dan pembatalan.
2. **Intervensi no-show terarah untuk memulihkan `Rp 135,87 Jt`:** Kirim pengingat WhatsApp H-1 serta pengingat ulang pukul `10:00` pagi khusus pasien slot pukul `14:00` (no-show `8,76%`) dan poli dengan no-show di atas `8%` (Mata, Kulit, serta 5 dokter teratas di daftar no-show).
3. **Penjadwalan shift dan SDM berbasis musiman:** Tempatkan kuota penuh perawat dan kasir pada blok siang `13:00-15:00` dengan rotasi istirahat pukul `12:00`. Untuk tahunan, batasi cuti pada September-Desember (indeks `112%-117%`) dan jadwalkan pelatihan atau cuti staf di Januari-Februari (`76%-79%`).
4. **Validasi hulu SIMRS dan retensi pasien:** Tutup 3 celah kritis (`DQ-01` s/d `DQ-03`) dan wajibkan kode ICD-10 (`DQ-06`) agar klaim BPJS (`61,1%` pendapatan) tidak tersendat. Di sisi CRM, aktifkan pengingat pemeriksaan berkala bagi `506` pasien sekali datang dan `118` pasien yang gagal di percobaan kunjungan pertama.

---

## Cara Membuka Workbook

1. Unduh file [**`Klinik_Medinara_Dashboard.xlsx`**](Klinik_Medinara_Dashboard.xlsx) dan buka menggunakan **Microsoft Excel 2021** atau **Microsoft 365** (diperlukan agar fungsi `XLOOKUP` dan 3 Slicer berjalan optimal).
2. Mulai eksplorasi dari lembar **`Dashboard_Utama`**, lalu klik tombol Slicer **Tahun**, **Asuransi**, atau **Status** untuk menyaring KPI dan grafik secara langsung. Klik ikon *Clear Filter* di sudut kanan atas Slicer untuk mengembalikan tampilan penuh.
3. Berpindah antar analisis lewat 6 tab dashboard di bagian bawah (`Dashboard_Utama` sampai `Audit_Kualitas_Data`).
4. Jika mengubah atau menambah data pada 5 sheet sumber (`Data_*`), jalankan **Data > Refresh All** (`Ctrl + Alt + F5`) untuk memperbarui seluruh PivotTable di `Pivot_Engine`.

> [!TIP]
> Rumus di dalam workbook menggunakan format standar Excel (koma `,` pada regional US/Inggris atau titik koma `;` pada regional Indonesia). Microsoft Excel akan otomatis menyesuaikan pemisah argumen saat file dibuka sesuai pengaturan regional perangkat Anda.

---

## Struktur Repositori

```text
klinik-medinara/
├── Klinik_Medinara_Dashboard.xlsx      # Workbook lengkap (12 sheet, 4 PivotTable, 3 Slicer)
├── README.md                           # Dokumentasi analisis dan audit SIMRS
└── docs/
    ├── klinik_medinara_banner_light.svg
    ├── klinik_medinara_banner_dark.svg
    ├── 01-ringkasan-operasi.webp
    ├── 02-beban-kerja-dokter.webp
    ├── 03-finansial-asuransi.webp
    ├── 04-keluhan-retensi.webp
    ├── 05-jam-musiman.webp
    └── 06-audit-kualitas-data.webp
```

---

## Penulis

**Ravael Chessario**
[Portofolio](https://ravaelchessario.vercel.app/) | [GitHub](https://github.com/ravaelchessario24) | [LinkedIn](https://www.linkedin.com/in/ravaelchessario/)
