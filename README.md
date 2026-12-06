# Tugas Pemodelan dan Simulasi (A)

Repositori ini berisi pengerjaan lengkap **4 aktivitas tugas** mata kuliah **Pemodelan dan Simulasi (Kelas A)** Departemen Teknik Informatika, FTEIC, Institut Teknologi Sepuluh Nopember (ITS), meliputi **Aktivitas 2, Aktivitas 3, Aktivitas 4** (menggunakan simulator kejadian diskrit **JaamSim**) serta **Aktivitas 5** (menggunakan **Microsoft Excel** untuk *Random Number Generation* & *Random Variate Generation*).

---

**Azhar Abiyu Rasendriya Harun** (`5025211177`)

---

## Daftar Isi

1. [Struktur Repositori](#struktur-repositori)
2. [Aktivitas 2: Simulasi Alur Keberangkatan Penumpang Bandara](#aktivitas-2-simulasi-alur-keberangkatan-penumpang-bandara)
   - [Penjelasan Tugas](#penjelasan-tugas-aktivitas-2)
   - [Jawaban & Pembahasan](#jawaban--pembahasan-aktivitas-2)
   - [Kesimpulan](#kesimpulan-aktivitas-2)
3. [Aktivitas 3: Pemilahan Ruang Tunggu dengan Branch, DiscreteDistribution, & EntityLogger](#aktivitas-3-pemilahan-ruang-tunggu-dengan-branch-discretedistribution--entitylogger)
   - [Penjelasan Tugas](#penjelasan-tugas-aktivitas-3)
   - [Jawaban & Pembahasan](#jawaban--pembahasan-aktivitas-3)
   - [Kesimpulan](#kesimpulan-aktivitas-3)
4. [Aktivitas 4: Pemilahan Ruang Tunggu Berbasis Atribut Entitas (`kodePenumpang`)](#aktivitas-4-pemilahan-ruang-tunggu-berbasis-atribut-entitas-kodepenumpang)
   - [Penjelasan Tugas](#penjelasan-tugas-aktivitas-4)
   - [Jawaban & Pembahasan](#jawaban--pembahasan-aktivitas-4)
   - [Kesimpulan](#kesimpulan-aktivitas-4)
5. [Aktivitas 5: Random Number Generator (LCM) & Random Variate Generator (Inverse Transformation)](#aktivitas-5-random-number-generator-lcm--random-variate-generator-inverse-transformation)
   - [Penjelasan Tugas](#penjelasan-tugas-aktivitas-5)
   - [Jawaban & Pembahasan Sheet 1 (LCM)](#jawaban--pembahasan-sheet-1-linear-congruential-method-lcm)
   - [Jawaban & Pembahasan Sheet 2 (Inverse Transformation)](#jawaban--pembahasan-sheet-2-inverse-transformation-technique)
   - [Kesimpulan](#kesimpulan-aktivitas-5)

---

## Struktur Repositori

```text
tugas-pemodelan-simulasi-A/
├── Aktivitas_2/
│   └── Activity2.cfg                        # Model JaamSim Aktivitas 2
├── Aktivitas_3/
│   ├── Aktivitas3.cfg                       # Model JaamSim Aktivitas 3
│   ├── Aktivitas3-LoggerDomestik.log        # Log entitas penumpang domestik
│   └── Aktivitas3-LoggerInternasional.log   # Log entitas penumpang internasional
├── Aktivitas_4/
│   ├── Aktivitas4.cfg                       # Model JaamSim Aktivitas 4
│   ├── Aktivitas4-EntityLogger1.log         # Log kodePenumpang = 1 (Domestik)
│   └── Aktivitas4-EntityLogger2.log         # Log kodePenumpang = 2 (Internasional)
├── Aktivitas_5/
│   ├── Aktivitas5.xlsx                      # Workbook Excel RNG (LCM) & RVG (Inverse Transform)
│   └── generate_aktivitas5.py               # Skrip pembangkit & verifikasi statistik Aktivitas 5
└── README.md
```

---

## Aktivitas 2: Simulasi Alur Keberangkatan Penumpang Bandara

> **File Jawaban:** [`Aktivitas_2/Activity2.cfg`](./Aktivitas_2/Activity2.cfg)

### Penjelasan Tugas (Aktivitas 2)

Mengembangkan satu model JaamSim dari Tugas 1 yang telah dibuat anggota kelompok agar dapat memodelkan proses keberangkatan penumpang di gedung bandara sesuai redaksi soal berikut:
1. Seorang penumpang memasuki pintu masuk gedung bandara (**waktu antar-kedatangan berdistribusi eksponensial** dengan rata-rata **75 detik**).
2. Berjalan menuju loket *check-in* (**distribusi segitiga** dengan nilai minimum **100 detik**, rata-rata **160 detik**, dan maksimum **350 detik**).
3. Dilayani oleh petugas *check-in* (**distribusi normal** dengan rata-rata **240 detik** dan deviasi standar **100 detik**).
4. Berjalan menuju area pemeriksaan identitas (**distribusi segitiga** dengan nilai minimum **100 detik**, rata-rata **160 detik**, dan maksimum **350 detik**).
5. Berjalan menuju area pemeriksaan keamanan (**distribusi normal** dengan rata-rata **100 detik** dan deviasi standar **30 detik**).
6. Akhirnya berjalan menuju ruang tunggu (**distribusi segitiga** dengan nilai minimum **100 detik**, rata-rata **160 detik**, dan maksimum **350 detik**). Ketika penumpang memasuki ruang tunggu, tidak ada proses lebih lanjut yang perlu dimodelkan.

**Ketentuan Resmi & Catatan pada Soal:**
- Hanya tersedia **1 loket check-in** dengan 1 petugas *check-in*, **1 area pemeriksaan identitas** dengan 1 petugas pemeriksa identitas, dan **1 area pemeriksaan keamanan** dengan 1 petugas pemeriksa keamanan. Masing-masing hanya dapat melayani **1 penumpang dalam satu waktu**, dan penumpang lain yang datang harus mengantre.
- Menggunakan objek **Probability Distribution** yang sesuai dari panel *Model Builder* untuk setiap kedatangan atau proses yang mengandung unsur acak (*randomness*).
- Mencantumkan nama dan NIM/NRP setiap anggota kelompok beserta keterangan `"HADIR"` / `"TIDAK HADIR"` di bagian kiri atas model, serta menyimpan file dengan nama `Activity2.cfg`.

---

### Jawaban & Pembahasan (Aktivitas 2)

#### 1. Diagram Alur Model JaamSim

```mermaid
flowchart LR
    G["KedatanganPenumpang<br/>(EntityGenerator)<br/>Exp(Mean = 75 s)"] --> W1["JalanKeCheckIn<br/>(EntityConveyor)<br/>Tri(100, 160, 350 s)"]
    W1 --> Q1["AntreanCheckIn + LoketCheckIn<br/>(Queue + Server)<br/>Norm(240, 100 s)"]
    Q1 --> W2["JalanKeIdentitas<br/>(EntityConveyor)<br/>Tri(100, 160, 350 s)"]
    W2 --> Q2["AntreanIdentitas + PemeriksaanIdentitas<br/>(Queue + Server)<br/>Asumsi: 45 s*"]
    Q2 --> W3["JalanKeKeamanan<br/>(EntityConveyor)<br/>Asumsi: 60 s*"]
    W3 --> Q3["AntreanKeamanan + PemeriksaanKeamanan<br/>(Queue + Server)<br/>Norm(100, 30 s)*"]
    Q3 --> W4["JalanKeRuangTunggu<br/>(EntityConveyor)<br/>Tri(100, 160, 350 s)"]
    W4 --> S["RuangTunggu<br/>(EntitySink)"]
```
*\*Keterangan tanda bintang (`*`): lihat bagian **Ketidakjelasan Instruksi & Asumsi Sementara** pada subbab 3 di bawah.*

#### 2. Pemetaan Objek & Distribusi Probabilitas pada JaamSim

| Komponen Sistem | Objek JaamSim | Tipe Objek | Konfigurasi Input Editor | Status Ketentuan |
| :--- | :--- | :--- | :--- | :--- |
| Entitas Penumpang | `Penumpang` | `SimEntity` | Objek prototipe penumpang | Ketentuan Tugas |
| Pintu Masuk Bandara | `KedatanganPenumpang` | `EntityGenerator` | `FirstArrivalTime` & `InterArrivalTime`: `DistKedatangan` | Ketentuan Tugas |
| Distribusi Kedatangan | `DistKedatangan` | `ExponentialDistribution` | `UnitType { TimeUnit }`, `Mean { 75 s }` | Ketentuan Tugas (`75 s`) |
| Koridor ke Check-In | `JalanKeCheckIn` | `EntityConveyor` | `TravelTime { DistJalanCheckIn }` | Ketentuan Tugas |
| Distribusi Jalan 1 | `DistJalanCheckIn` | `TriangularDistribution` | `MinValue { 100 s }`, `Mode { 160 s }`, `MaxValue { 350 s }` | Ketentuan Tugas (`160 s` sbg `Mode`) |
| Loket Check-In | `LoketCheckIn` | `Server` + `Queue` (`AntreanCheckIn`) | `WaitQueue { AntreanCheckIn }`, `ServiceTime { DistCheckIn }` | Ketentuan Tugas (1 server + antrean) |
| Distribusi Check-In | `DistCheckIn` | `NormalDistribution` | `Mean { 240 s }`, `StandardDeviation { 100 s }`, `MinValue { 0 s }` | Ketentuan Tugas (`240 ± 100 s`) + batas `>= 0 s` |
| Koridor ke Pemeriksaan ID | `JalanKeIdentitas` | `EntityConveyor` | `TravelTime { DistJalanIdentitas }` | Ketentuan Tugas |
| Distribusi Jalan 2 | `DistJalanIdentitas` | `TriangularDistribution` | `MinValue { 100 s }`, `Mode { 160 s }`, `MaxValue { 350 s }` | Ketentuan Tugas (`160 s` sbg `Mode`) |
| Pemeriksaan Identitas | `PemeriksaanIdentitas` | `Server` + `Queue` (`AntreanIdentitas`) | `WaitQueue { AntreanIdentitas }`, `ServiceTime { 45 s }` | Server + antrean: Ketentuan Tugas; `45 s`: **Asumsi Sementara** |
| Koridor ke Keamanan | `JalanKeKeamanan` | `EntityConveyor` | `TravelTime { 60 s }` | **Asumsi Sementara** (lihat subbab 3) |
| Pemeriksaan Keamanan | `PemeriksaanKeamanan` | `Server` + `Queue` (`AntreanKeamanan`) | `WaitQueue { AntreanKeamanan }`, `ServiceTime { DistKeamanan }` | Server + antrean: Ketentuan Tugas; penempatan `DistKeamanan`: **Asumsi Sementara** |
| Distribusi Normal Keamanan | `DistKeamanan` | `NormalDistribution` | `Mean { 100 s }`, `StandardDeviation { 30 s }`, `MinValue { 0 s }` | Parameter `100 ± 30 s`: Ketentuan Tugas + batas `>= 0 s` |
| Koridor ke Ruang Tunggu | `JalanKeRuangTunggu` | `EntityConveyor` | `TravelTime { DistJalanRuangTunggu }` | Ketentuan Tugas |
| Distribusi Jalan 3 | `DistJalanRuangTunggu` | `TriangularDistribution` | `MinValue { 100 s }`, `Mode { 160 s }`, `MaxValue { 350 s }` | Ketentuan Tugas (`160 s` sbg `Mode`) |
| Ruang Tunggu | `RuangTunggu` | `EntitySink` | Akhir proses simulasi | Ketentuan Tugas |

#### 3. Ketidakjelasan Instruksi & Asumsi Pemodelan Sementara (Pemeriksaan Identitas & Keamanan)
Terdapat ketidakjelasan pada redaksi soal Aktivitas 2 terkait waktu proses di area pemeriksaan identitas dan area pemeriksaan keamanan:
- **Redaksi narasi soal** menyebutkan *"berjalan menuju area pemeriksaan identitas (distribusi segitiga 100, 160, 350 detik), berjalan menuju area pemeriksaan keamanan (distribusi normal dengan rata-rata 100 detik dan deviasi standar 30 detik)"*, tanpa menyebutkan angka waktu pelayanan eksplisit untuk petugas pemeriksa identitas maupun petugas pemeriksa keamanan.
- Di sisi lain, **Catatan resmi tugas** secara tegas mengharuskan adanya **1 area pemeriksaan identitas (1 petugas + antrean)** dan **1 area pemeriksaan keamanan (1 petugas + antrean)** karena model Aktivitas 2 merupakan pengembangan dari model kelompok pada **Tugas 1**.
- Oleh karena itu, perlu ditegaskan bahwa:
  1. Nilai **`ServiceTime { 45 s }`** pada `PemeriksaanIdentitas` dan **`TravelTime { 60 s }`** pada `JalanKeKeamanan` **bukan parameter resmi dari instruksi dosen**, melainkan nilai *placeholder* sementara agar objek `Server` dan `EntityConveyor` tetap berjalan sesuai struktur satu petugas dan satu antrean per area.
  2. Penempatan `DistKeamanan` (`NormalDistribution` mean `100 s`, standar deviasi `30 s`) pada `PemeriksaanKeamanan` (bukan pada `JalanKeKeamanan`) juga masih merupakan **interpretasi sementara** yang menunggu konfirmasi parameter awal Tugas 1 kelompok atau klarifikasi dosen.

#### 4. Koreksi & Penjelasan Parameter Distribusi Segitiga (`TriangularDistribution`)
- Pada redaksi soal tertulis *"distribusi segitiga dengan nilai minimum 100 detik, rata-rata 160 detik, dan maksimum 350 detik"*.
- Secara matematis, rata-rata (*mean*) dari distribusi segitiga dengan batas minimum $a$, modus $c$ ($a \le c \le b$), dan maksimum $b$ adalah:

$$
\mu = \frac{a + c + b}{3}
$$

- Untuk $a = 100\text{ detik}$ dan $b = 350\text{ detik}$, nilai rata-rata terkecil yang mungkin (saat $c = 100\text{ detik}$) adalah $\frac{100 + 100 + 350}{3} = 183,33\text{ detik}$ (agar $\mu = 160\text{ detik}$ diperlukan $c = 30\text{ detik} \lt a$, yang tidak valid).
- Selain itu, objek **`TriangularDistribution` pada JaamSim** menggunakan tiga parameter input **`MinValue`**, **`Mode`**, dan **`MaxValue`** (bukan `Mean`).
- Oleh sebab itu, angka **`160 detik`** bukan merupakan *mean* sekaligus *mode*, melainkan **diperlakukan sebagai modus (`Mode = 160 s`)** dengan konfigurasi:
  - `MinValue = 100 s`
  - `Mode = 160 s`
  - `MaxValue = 350 s`
- Dengan parameter tersebut, **mean aktual** dari distribusi segitiga yang dijalankan oleh JaamSim adalah:

$$
\mu_{\text{aktual}} = \frac{100 + 160 + 350}{3} = \frac{610}{3} \approx 203,33\text{ detik}
$$

#### 5. Pengaturan Teknis & Analisis Tambahan (Di Luar Ketentuan Eksplisit Tugas)
Bagian berikut merupakan pengaturan pengaman simulasi serta analisis antrean tambahan (bukan syarat eksplisit dari soal):
1. **Batas Bawah `MinValue { 0 s }` pada `NormalDistribution`:** Pada `DistCheckIn` ($\mu = 240\text{ s}, \sigma = 100\text{ s}$), distribusi normal murni memiliki peluang nilai negatif sebesar $P(X \lt 0) = \Phi(-2.4) \approx 0.0082$ (`0.82%`). Penambahan `MinValue { 0 s }` berfungsi mencegah *runtime error* waktu negatif di JaamSim.
2. **Durasi Simulasi (`RunDuration { 3 h }`):** Ditambahkan agar eksekusi simulasi dan perekaman file `.log` berhenti otomatis setelah `3 jam` waktu simulasi (`10.800 detik`).
3. **Analisis Antrean (*Bottleneck*):** Laju kedatangan penumpang rata-rata adalah $\lambda = \frac{1}{75}\text{ penumpang/detik}$ ($48\text{ penumpang/jam}$), sedangkan kapasitas 1 loket *check-in* adalah $\mu_1 = \frac{1}{240}\text{ penumpang/detik}$ ($15\text{ penumpang/jam}$). Karena $\rho_1 = \frac{\lambda}{\mu_1} = 3.2 \gt 1$, antrean terpanjang terbentuk pada `AntreanCheckIn`.

#### 6. Cuplikan Konfigurasi Utama (`Activity2.cfg`)
```cfg
# Distribusi Probabilitas
DistKedatangan Mean { 75  s }

DistJalanCheckIn MinValue { 100  s }
DistJalanCheckIn MaxValue { 350  s }
DistJalanCheckIn Mode { 160  s }

DistCheckIn MinValue { 0  s }
DistCheckIn Mean { 240  s }
DistCheckIn StandardDeviation { 100  s }

DistKeamanan MinValue { 0  s }
DistKeamanan Mean { 100  s }
DistKeamanan StandardDeviation { 30  s }

# Alur Proses Utama
KedatanganPenumpang NextComponent { JalanKeCheckIn }
KedatanganPenumpang InterArrivalTime { DistKedatangan }
JalanKeCheckIn NextComponent { LoketCheckIn }
LoketCheckIn WaitQueue { AntreanCheckIn }
LoketCheckIn ServiceTime { DistCheckIn }
LoketCheckIn NextComponent { JalanKeIdentitas }
JalanKeIdentitas NextComponent { PemeriksaanIdentitas }
PemeriksaanIdentitas WaitQueue { AntreanIdentitas }
PemeriksaanIdentitas NextComponent { JalanKeKeamanan }
JalanKeKeamanan NextComponent { PemeriksaanKeamanan }
PemeriksaanKeamanan WaitQueue { AntreanKeamanan }
PemeriksaanKeamanan ServiceTime { DistKeamanan }
PemeriksaanKeamanan NextComponent { JalanKeRuangTunggu }
JalanKeRuangTunggu NextComponent { RuangTunggu }
```

### Kesimpulan (Aktivitas 2)

1. Pemodelan stokastik menggunakan objek *Probability Distribution* (`ExponentialDistribution`, `TriangularDistribution`, dan `NormalDistribution`) mampu merepresentasikan variasi acak waktu antar-kedatangan, waktu berjalan penumpang, serta waktu pelayanan petugas di bandara secara lebih realistis dibandingkan model deterministik pada Tugas 1.
2. Pada `TriangularDistribution` di JaamSim (`MinValue = 100 s`, `Mode = 160 s`, `MaxValue = 350 s`), nilai `160 detik` berperan sebagai modus sehingga menghasilkan rata-rata aktual sebesar `203,33 detik`, sedangkan batas bawah `MinValue { 0 s }` pada `NormalDistribution` menjaga agar waktu proses selalu bernilai non-negatif selama simulasi.
3. Dengan ketersediaan 1 petugas dan 1 antrean pada tiap titik layanan, loket *check-in* ($\mu_1 = 1/240\text{ penumpang/detik}$) menjadi titik kemacetan utama (*bottleneck*) terhadap laju kedatangan penumpang ($\lambda = 1/75\text{ penumpang/detik}$), sehingga antrean terpanjang terakumulasi pada `AntreanCheckIn`.

---

## Aktivitas 3: Pemilahan Ruang Tunggu dengan Branch, DiscreteDistribution, & EntityLogger

> **File Jawaban:**
> - Model JaamSim: [`Aktivitas_3/Aktivitas3.cfg`](./Aktivitas_3/Aktivitas3.cfg)
> - Log Domestik: [`Aktivitas_3/Aktivitas3-LoggerDomestik.log`](./Aktivitas_3/Aktivitas3-LoggerDomestik.log)
> - Log Internasional: [`Aktivitas_3/Aktivitas3-LoggerInternasional.log`](./Aktivitas_3/Aktivitas3-LoggerInternasional.log)

### Penjelasan Tugas (Aktivitas 3)

Memodifikasi model dari Aktivitas 2 untuk memodelkan pemisahan ruang tunggu penumpang berdasarkan tujuan penerbangan:
1. **Penumpang tujuan domestik** masuk ke ruang tunggu tujuan domestik.
2. **Penumpang tujuan internasional** masuk ke ruang tunggu tujuan internasional.
3. Menggunakan objek **`Branch`** dari panel *Model Builder* untuk memilah penumpang domestik dan internasional.
4. Menggunakan objek **`DiscreteDistribution`** dari folder *Probability Distribution* untuk mengatur probabilitas **90% penumpang penerbangan domestik** dan **10% penumpang penerbangan internasional**, lalu merelasikannya pada *Input Editor* objek `Branch`.
5. Menambahkan **2 objek `EntityLogger`** sebelum masing-masing `EntitySink` (`1` untuk menyimpan data penumpang domestik dan `1` untuk menyimpan data penumpang internasional) sehingga JaamSim menghasilkan file `*.log` saat model dijalankan.

---

### Jawaban & Pembahasan (Aktivitas 3)

#### 1. Diagram Alur Percabangan Aktivitas 3

```mermaid
flowchart LR
    W4["JalanKeRuangTunggu<br/>(EntityConveyor)"] --> B{"PemilahTujuan<br/>(Branch)<br/>Choice: DistTujuan"}
    D["DistTujuan<br/>(DiscreteDistribution)<br/>ValueList: 1, 2<br/>Prob: 0.90, 0.10"] -.-> B
    B -->|"1 (90% Domestik)"| L1["LoggerDomestik<br/>(EntityLogger)"]
    B -->|"2 (10% Internasional)"| L2["LoggerInternasional<br/>(EntityLogger)"]
    L1 --> S1["RuangTungguDomestik<br/>(EntitySink)"]
    L2 --> S2["RuangTungguInternasional<br/>(EntitySink)"]
```

#### 2. Penjelasan Konfigurasi Objek Baru
1. **`DistTujuan` (`DiscreteDistribution`):**
   - `UnitType` diatur ke `DimensionlessUnit` karena nilai keluarannya berupa indeks cabang tak-berdimensi (`1` atau `2`).
   - `ValueList { 1  2 }` dan `ProbabilityList { 0.90  0.10 }` memastikan 90% entitas mendapat indeks `1` (cabang pertama) dan 10% mendapat indeks `2` (cabang kedua).
2. **`PemilahTujuan` (`Branch`):**
   - `NextComponentList { LoggerDomestik  LoggerInternasional }` mendefinisikan urutan tujuan cabang ke-1 dan cabang ke-2.
   - `Choice { DistTujuan }` menghubungkan langsung penentuan cabang ke hasil undian `DistTujuan`.
3. **`LoggerDomestik` & `LoggerInternasional` (`EntityLogger`):**
   - Dipasang tepat sebelum `RuangTungguDomestik` dan `RuangTungguInternasional` untuk mencatat waktu simulasi (`this.SimTime`), nama entitas (`this.obj`), dan total waktu entitas berada di dalam sistem bandara (`this.obj.TotalTime`).

#### 3. Cuplikan Konfigurasi (`Aktivitas3.cfg`)
```cfg
# Distribusi Diskrit Tujuan Penerbangan: 90% Domestik (1), 10% Internasional (2)
DistTujuan UnitType { DimensionlessUnit }
DistTujuan RandomSeed { 7 }
DistTujuan ValueList { 1  2 }
DistTujuan ProbabilityList { 0.90  0.10 }

# Relasi JalanKeRuangTunggu -> Branch -> EntityLogger -> EntitySink
JalanKeRuangTunggu NextComponent { PemilahTujuan }

PemilahTujuan NextComponentList { LoggerDomestik  LoggerInternasional }
PemilahTujuan Choice { DistTujuan }

LoggerDomestik NextComponent { RuangTungguDomestik }
LoggerInternasional NextComponent { RuangTungguInternasional }
```

#### 4. Ringkasan Hasil Log Simulasi (`RunDuration = 3 h`)
Dari simulasi selama `3 jam` (`10.800 detik`), tercatat **40 penumpang** yang telah menyelesaikan seluruh tahapan hingga masuk ruang tunggu:
- **Domestik (`Aktivitas3-LoggerDomestik.log`):** 33 penumpang (`82.5%`)
- **Internasional (`Aktivitas3-LoggerInternasional.log`):** 7 penumpang (`17.5%`)

Contoh cuplikan isi `Aktivitas3-LoggerDomestik.log`:
```text
this.SimTime	this.obj	this.obj.TotalTime
[s]		[s]

993.9469	Penumpang1	948.7839
1488.4469	Penumpang2	1381.7491
1630.5660	Penumpang4	1283.3807
1756.1175	Penumpang5	1355.7607
2248.0045	Penumpang6	1781.2546
```

Contoh cuplikan isi `Aktivitas3-LoggerInternasional.log`:
```text
this.SimTime	this.obj	this.obj.TotalTime
[s]		[s]

1909.4016	Penumpang3	1609.2191
4834.6627	Penumpang16	3848.1860
5660.3655	Penumpang18	4120.8616
6647.8915	Penumpang25	4866.3238
```

### Kesimpulan (Aktivitas 3)

1. Penggunaan objek `Branch` (`PemilahTujuan`) yang dihubungkan langsung ke `DiscreteDistribution` (`DistTujuan` dengan probabilitas `0.90` domestik dan `0.10` internasional) efektif memisahkan aliran entitas menuju `RuangTungguDomestik` dan `RuangTungguInternasional` secara proporsional tanpa memerlukan penyimpanan atribut pada entitas.
2. Penempatan dua objek `EntityLogger` (`LoggerDomestik` dan `LoggerInternasional`) tepat sebelum masing-masing `EntitySink` memudahkan pencatatan otomatis waktu selesai simulasi (`SimTime`) serta total waktu penumpang berada di dalam sistem (`TotalTime`) ke file `.log` terpisah untuk tiap tujuan penerbangan.

---

## Aktivitas 4: Pemilahan Ruang Tunggu Berbasis Atribut Entitas (`kodePenumpang`)

> **File Jawaban:**
> - Model JaamSim: [`Aktivitas_4/Aktivitas4.cfg`](./Aktivitas_4/Aktivitas4.cfg)
> - Log Domestik (`kodePenumpang = 1`): [`Aktivitas_4/Aktivitas4-EntityLogger1.log`](./Aktivitas_4/Aktivitas4-EntityLogger1.log)
> - Log Internasional (`kodePenumpang = 2`): [`Aktivitas_4/Aktivitas4-EntityLogger2.log`](./Aktivitas_4/Aktivitas4-EntityLogger2.log)

### Penjelasan Tugas (Aktivitas 4)

Memodifikasi model dari Aktivitas 3 dengan **tujuan bisnis yang sama namun mekanisme pemodelan berbeda**, yaitu menggunakan **atribut melekat pada entitas (`SimEntity`)**:
1. Mendefinisikan atribut `kodePenumpang` (`1` = penumpang domestik, `2` = penumpang internasional) pada objek **`SimEntity`**.
2. Menggunakan objek **`DiscreteDistribution`** (`DiscreteDistribution2`) untuk mengatur probabilitas **90% penumpang domestik** dan **10% penumpang internasional**.
3. Menggunakan objek **`Assign`** pada *Process Flow* untuk memberikan nilai acak dari `DiscreteDistribution2` ke atribut entitas dengan ekspresi:
   ```text
   this.obj.kodePenumpang = [DiscreteDistribution2].Value
   ```
4. Memodifikasi objek **`Branch`** agar memilah penumpang berdasarkan nilai atribut `this.obj.kodePenumpang`.
5. Menambahkan pencatatan atribut `this.obj.kodePenumpang` pada properti **`DataSource`** dari kedua objek **`EntityLogger`**, serta menyertakan 2 file `*.log` hasil simulasi yang berisi data.

---

### Jawaban & Pembahasan (Aktivitas 4)

#### 1. Diagram Alur Berbasis Atribut Entitas

```mermaid
flowchart LR
    G["KedatanganPenumpang<br/>(EntityGenerator)"] --> A["AssignKodePenumpang<br/>(Assign)<br/>this.obj.kodePenumpang =<br/>[DiscreteDistribution2].Value"]
    D2["DiscreteDistribution2<br/>ValueList: 1, 2<br/>Prob: 0.90, 0.10"] -.-> A
    A --> PROC["Check-In -> Identitas -><br/>Keamanan -> Koridor"]
    PROC --> B{"PemilahTujuan<br/>(Branch)<br/>Choice: this.obj.kodePenumpang"}
    B -->|"kodePenumpang == 1"| EL1["EntityLogger1<br/>DataSource:<br/>this.obj.kodePenumpang"]
    B -->|"kodePenumpang == 2"| EL2["EntityLogger2<br/>DataSource:<br/>this.obj.kodePenumpang"]
    EL1 --> S1["RuangTungguDomestik"]
    EL2 --> S2["RuangTungguInternasional"]
```

#### 2. Perbandingan Pendekatan Aktivitas 3 vs Aktivitas 4

| Aspek Pemodelan | Aktivitas 3 (Tanpa Atribut Entitas) | Aktivitas 4 (Dengan Atribut Entitas) |
| :--- | :--- | :--- |
| Kapan tujuan penumpang diketahui? | Baru diundi saat penumpang tiba di `Branch` akhir | Sejak penumpang masuk gedung bandara (di objek `Assign`) |
| Penyimpanan identitas tujuan | Tidak tersimpan pada objek `Penumpang` | Tersimpan permanen pada `Penumpang.kodePenumpang` |
| Ekspresi `Choice` pada `Branch` | `DistTujuan` | `'this.obj.kodePenumpang'` |
| Isi kolom tambahan `EntityLogger` | Hanya kolom standar (`SimTime`, `obj`, `TotalTime`) | Mencatat kolom tambahan `this.obj.kodePenumpang` (`1` atau `2`) |
| Keunggulan pemodelan | Lebih ringkas untuk percabangan sederhana | Lebih realistis jika proses tengah (misal loket check-in/imigrasi) nantinya bergantung pada jenis tiket penumpang |

#### 3. Cuplikan Konfigurasi Kunci (`Aktivitas4.cfg`)
```cfg
# 1. Definisi atribut kodePenumpang pada SimEntity Penumpang (nilai awal 0)
Penumpang AttributeDefinitionList { { kodePenumpang  0 } }

# 2. Distribusi Diskrit 90% Domestik (1), 10% Internasional (2)
DiscreteDistribution2 UnitType { DimensionlessUnit }
DiscreteDistribution2 RandomSeed { 7 }
DiscreteDistribution2 ValueList { 1  2 }
DiscreteDistribution2 ProbabilityList { 0.90  0.10 }

# 3. Objek Assign tepat setelah EntityGenerator
KedatanganPenumpang NextComponent { AssignKodePenumpang }
AssignKodePenumpang NextComponent { JalanKeCheckIn }
AssignKodePenumpang AttributeAssignmentList { { 'this.obj.kodePenumpang = [DiscreteDistribution2].Value' } }

# 4. Objek Branch memilah berdasarkan atribut entitas
PemilahTujuan NextComponentList { EntityLogger1  EntityLogger2 }
PemilahTujuan Choice { 'this.obj.kodePenumpang' }

# 5. Objek EntityLogger mencatat nilai atribut this.obj.kodePenumpang
EntityLogger1 NextComponent { RuangTungguDomestik }
EntityLogger1 DataSource { { 'this.obj.kodePenumpang' } }

EntityLogger2 NextComponent { RuangTungguInternasional }
EntityLogger2 DataSource { { 'this.obj.kodePenumpang' } }
```

#### 4. Hasil Pencatatan Log (`Aktivitas4-EntityLogger1.log` & `Aktivitas4-EntityLogger2.log`)
Pada simulasi berdurasi `3 jam` (`10.800 detik`), sebanyak **41 penumpang** tercatat masuk ruang tunggu dengan proporsi **36 penumpang domestik (`87.8%`)** dan **5 penumpang internasional (`12.2%`)**, sesuai ekspektasi probabilitas teoritis `90% : 10%`.

Cuplikan `Aktivitas4-EntityLogger1.log` (Domestik, seluruh baris bernilai `kodePenumpang = 1`):
```text
this.SimTime	this.obj	this.obj.TotalTime	this.obj.kodePenumpang
[s]		[s]	

1103.6031	Penumpang1	1083.4093	1
1266.7719	Penumpang2	1238.4118	1
1367.7511	Penumpang3	1301.5701	1
1638.9264	Penumpang5	1554.9543	1
1920.4207	Penumpang4	1841.6108	1
```
*(Catatan: `Penumpang5` tiba sedikit lebih awal dari `Penumpang4` karena variasi acak waktu berjalan pada koridor `EntityConveyor` berdistribusi segitiga).*

Isi lengkap `Aktivitas4-EntityLogger2.log` (Internasional, seluruh baris bernilai `kodePenumpang = 2`):
```text
this.SimTime	this.obj	this.obj.TotalTime	this.obj.kodePenumpang
[s]		[s]	

3033.4466	Penumpang12	2393.0709	2
3953.8103	Penumpang13	3299.2188	2
6583.9079	Penumpang26	4802.3464	2
7238.3495	Penumpang25	5463.5913	2
8282.3570	Penumpang31	6231.7392	2
```

### Kesimpulan (Aktivitas 4)

1. Pendekatan berbasis atribut entitas `kodePenumpang` pada `SimEntity` yang diisi menggunakan objek `Assign` (`this.obj.kodePenumpang = [DiscreteDistribution2].Value`) memberikan fleksibilitas pemodelan yang lebih tinggi dibandingkan percabangan langsung pada Aktivitas 3, karena informasi jenis penerbangan melekat pada masing-masing entitas sejak awal memasuki sistem hingga keluar menuju ruang tunggu.
2. Pemilahan aliran pada objek `Branch` menggunakan ekspresi `'this.obj.kodePenumpang'` serta perekaman `DataSource` pada `EntityLogger1` dan `EntityLogger2` berhasil memisahkan dan memverifikasi data penumpang domestik (`kodePenumpang = 1`, `87,8%`) dan internasional (`kodePenumpang = 2`, `12,2%`) secara konsisten terhadap proporsi teoritis `90% : 10%`.

---

## Aktivitas 5: Random Number Generator (LCM) & Random Variate Generator (Inverse Transformation)

> **File Jawaban Utama:** [`Aktivitas_5/Aktivitas5.xlsx`](./Aktivitas_5/Aktivitas5.xlsx)  
> **Skrip Alat Bantu Pembangkit & Verifikasi (Tambahan):** [`Aktivitas_5/generate_aktivitas5.py`](./Aktivitas_5/generate_aktivitas5.py)

### Penjelasan Tugas (Aktivitas 5)

Membuat satu file Microsoft Excel (`Aktivitas5.xlsx`) dengan ketentuan:
1. **Sheet 1:**
   - Membuat *Random Number Generator* (RNG) di Microsoft Excel yang mengimplementasikan teknik **Linear Congruential Method (LCM)** sesuai halaman 9 pada referensi `RNG1.pdf`.
   - Mendemonstrasikan rumus Excel tersebut untuk membangkitkan **150 bilangan acak** ($R_1, R_2, \dots, R_{150}$).
2. **Sheet 2:**
   - Memilih **dua distribusi variabel acak** (*random variates*, misalnya *Exponential, Gamma, Weibull, Uniform, Beta*, dll.).
   - Membuat *Random Variate Generator* (RVG) di Microsoft Excel menggunakan teknik **Inverse Transformation** sesuai halaman 3 s.d. 15 pada referensi `RVG1.pdf`.
   - Mendemonstrasikan rumus Excel tersebut untuk membangkitkan **150 random variates** pada masing-masing distribusi yang dipilih.
3. Mencantumkan nama, NRP, dan status kehadiran anggota kelompok mulai **sel `A1`** pada sheet Excel.

---

### Jawaban & Pembahasan Sheet 1: Linear Congruential Method (LCM)

#### 1. Dasar Teori & Pemilihan Parameter (`RNG1.pdf` Hal. 9 & Hal. 12)
Berdasarkan **halaman 9 `RNG1.pdf`**, bentuk umum metode *Linear Congruential Method* (LCM) adalah:

$$
X_{i+1} = (a X_i + c) \bmod m, \qquad i = 0, 1, 2, \dots
$$

$$
R_i = \frac{X_i}{m}, \qquad i = 1, 2, \dots
$$

dengan:
- $X_0$: nilai awal (*seed*)
- $a$: pengali (*multiplier*)
- $c$: penambah (*increment*, dengan $c \gt 0$ disebut *Mixed Congruential Generator*)
- $m$: *modulus*

Agar 150 bilangan acak tidak mengalami pengulangan siklus pendek (*short repetition cycle*), dipilih parameter yang memenuhi syarat **periode maksimum** ($P = m = 2^b$) pada **halaman 12 `RNG1.pdf`**:
1. $m = 2^b = 2^{16} = 65536$
2. $c = 13849$ (bilangan ganjil $\implies \gcd(c, m) = 1$, tidak memiliki faktor persekutuan dengan $m$)
3. $a = 25173$ (memenuhi $a = 1 + 4k$ dengan $k = 6293 \in \mathbb{Z}$)
4. $X_0 = 12345$ (*seed* awal)

Dengan parameter ini, generator memiliki panjang siklus penuh $P = 65.536 \gg 150$, sehingga **ke-150 bilangan acak yang dibangkitkan seluruhnya unik (`150/150` nilai berbeda)** dan berada pada rentang $(0, 1)$.

#### 2. Implementasi Rumus Excel pada `Sheet1_LCM`
- **Identitas (`A1`):** Mencantumkan nama dan NRP (`Azhar Abiyu Rasendriya Harun - 5025211177`) mulai sel `A1` pada `Sheet1_LCM` maupun `Sheet2_InverseTransform`.
- **Sel parameter:** `B7 = 12345` ($X_0$), `B8 = 25173` ($a$), `B9 = 13849` ($c$), `B10 = 65536` ($m$).
- **Rumus pada baris iterasi pertama (`Baris 13`, $i = 1$) hingga `Baris 162` ($i = 150$):**
  - Kolom `B` ($X_{i-1}$): `=B7` pada baris 13, lalu `=C13` pada baris 14 dst.
  - Kolom `C` ($X_i$): `=MOD($B$8*B13+$B$9,$B$10)`
  - Kolom `D` ($R_i$): `=C13/$B$10`
- *Catatan:* Tabel ringkasan statistik (`F6:H12`) dan grafik pada kedua sheet merupakan analisis pendukung tambahan di luar tabel utama 150 sampel.

#### 3. Cuplikan Hasil 150 Bilangan Acak & Verifikasi Statistik (`Sheet1_LCM`)

| Iterasi ($i$) | $X_{i-1}$ | $X_i = (25173 X_{i-1} + 13849) \bmod 65536$ | $R_i = X_i / 65536$ |
| :-: | :-: | :-: | :-: |
| 1 | 12345 | 2822 | `0.043060` |
| 2 | 2822 | 11031 | `0.168320` |
| 3 | 11031 | 21180 | `0.323181` |
| 4 | 21180 | 42629 | `0.650467` |
| 5 | 42629 | 27202 | `0.415070` |
| $\vdots$ | $\vdots$ | $\vdots$ | $\vdots$ |
| 148 | 26412 | 20405 | `0.311356` |
| 149 | 20405 | 63282 | `0.965607` |
| 150 | 63282 | 28083 | `0.428513` |

**Evaluasi Sifat Keseragaman (`RNG1.pdf` Hal. 4):**
- **Rata-rata sampel** ($\bar{R}$): `0.506435` (sangat dekat dengan nilai harapan teoritis $E(R) = \frac{1}{2} = 0.500000$)
- **Variansi sampel** ($S^2$): `0.092969` (sangat dekat dengan variansi teoritis $V(R) = \frac{1}{12} \approx 0.083333$)

---

### Jawaban & Pembahasan Sheet 2: Inverse Transformation Technique

Dua distribusi kontinu yang dipilih berdasarkan penjabaran pada **`RVG1.pdf` halaman 7-13** adalah **Distribusi Eksponensial** dan **Distribusi Weibull**, menggunakan sumber bilangan acak seragam $R_1, \dots, R_{150}$ langsung dari `Sheet1_LCM`.

#### 1. Penurunan Rumus Variate 1: Distribusi Eksponensial (`RVG1.pdf` Hal. 7-9)

Fungsi kepadatan peluang (*PDF*):

$$
f(x) = \begin{cases}
\lambda e^{-\lambda x}, & x \ge 0 \\
0, & x \lt 0
\end{cases}
$$

Fungsi distribusi kumulatif (*CDF*):

$$
F(x) = \int_0^x \lambda e^{-\lambda t} \thinspace \mathrm{d}t = 1 - e^{-\lambda x}, \qquad x \ge 0
$$

Langkah *Inverse Transformation* dengan menyamakan $F(X) = R$:

$$
1 - e^{-\lambda X} = R \implies e^{-\lambda X} = 1 - R \implies -\lambda X = \ln(1 - R) \implies X = -\frac{\ln(1 - R)}{\lambda}
$$

- **Parameter yang digunakan:** $\lambda = 0.02$ (rata-rata teoritis $\mu = \frac{1}{\lambda} = 50$).
- **Rumus Excel (`Sheet2_InverseTransform` Kolom C):**
  ```excel
  =-LN(1-B15)/$B$7
  ```

#### 2. Penurunan Rumus Variate 2: Distribusi Weibull (`RVG1.pdf` Hal. 10-13)

Fungsi kepadatan peluang (*PDF* sesuai notasi `RVG1.pdf` Hal. 10):

$$
f(x) = \begin{cases}
\dfrac{\beta}{\alpha^\beta} x^{\beta - 1} e^{-(x/\alpha)^\beta}, & x \ge 0 \\
0, & \text{lainnya}
\end{cases}
$$

Langkah *Inverse Transformation* (`RVG1.pdf` Hal. 11):
- **Step 1 (CDF):** $F(x) = 1 - e^{-(x/\alpha)^\beta}$ untuk $x \ge 0$
- **Step 2:** $1 - e^{-(X/\alpha)^\beta} = R \implies e^{-(X/\alpha)^\beta} = 1 - R \implies \left(\frac{X}{\alpha}\right)^\beta = -\ln(1 - R)$
- **Step 3:** diperoleh persamaan pembangkit variabel acak Weibull:

$$
X = \alpha \left[-\ln(1 - R)\right]^{1/\beta}
$$

- **Parameter yang digunakan:** $\alpha = 6$ (*scale parameter*) dan $\beta = 1.5$ (*shape parameter*), merujuk langsung pada contoh grafik `Weibull(1.5, 6)` di **halaman 12-13 `RVG1.pdf`** (mean teoritis $\mu = \alpha \cdot \Gamma(1 + 1/\beta) = 6 \cdot \Gamma(5/3) \approx 5.4165$).
- **Rumus Excel (`Sheet2_InverseTransform` Kolom D):**
  ```excel
  =$B$11*(-LN(1-B15))^(1/$B$12)
  ```

#### 3. Cuplikan Hasil 150 Random Variates & Verifikasi Statistik (`Sheet2_InverseTransform`)

| Iterasi ($i$) | $R_i$ (`Sheet1_LCM`) | Eksponensial ($\lambda = 0.02$) | Weibull ($\alpha = 6, \beta = 1.5$) |
| :-: | :-: | :-: | :-: |
| 1 | `0.043060` | `2.2007` | `0.7480` |
| 2 | `0.168320` | `9.2154` | `1.9432` |
| 3 | `0.323181` | `19.5176` | `3.2047` |
| 4 | `0.650467` | `52.5579` | `6.2029` |
| 5 | `0.415070` | `26.8131` | `3.9604` |
| $\vdots$ | $\vdots$ | $\vdots$ | $\vdots$ |
| 148 | `0.311356` | `18.6515` | `3.1092` |
| 149 | `0.965607` | `168.4947` | `13.4864` |
| 150 | `0.428513` | `27.9756` | `4.0740` |

**Perbandingan Statistik Sampel** ($n = 150$) **terhadap Nilai Teoritis:**

| Statistik | Eksponensial ($\lambda = 0.02$) | Weibull ($\alpha = 6, \beta = 1.5$) |
| :--- | :---: | :---: |
| Jumlah Sampel ($n$) | `150` | `150` |
| **Rata-rata Sampel** ($\bar{X}$) | **`51.6915`** | **`5.5201`** |
| **Mean Teoritis** ($E[X]$) | **`50.0000`** | **`5.4165`** |
| Simpangan Baku Sampel ($S$) | `49.3645` | `3.7709` |
| Nilai Minimum | `0.2309` | `0.1664` |
| Nilai Maksimum | `256.4675` | `17.8454` |

### Kesimpulan (Aktivitas 5)

1. Implementasi metode *Linear Congruential Method* (LCM) pada Sheet 1 dengan parameter periode penuh ($X_0 = 12345$, $a = 25173$, $c = 13849$, $m = 65536$) berhasil membangkitkan 150 bilangan acak seragam $R_i \in (0, 1)$ menggunakan formula Excel tanpa pengulangan siklus pendek, dengan rata-rata sampel `0.506435` (mendekati nilai teoritis $E(R) = 0.500000$) dan variansi sampel `0.092969` (mendekati nilai teoritis $V(R) = 1/12 \approx 0.083333$).
2. Implementasi teknik *Inverse Transformation* pada Sheet 2 dengan mengambil sumber bilangan acak langsung dari Sheet 1 berhasil menghasilkan masing-masing 150 sampel variabel acak **Distribusi Eksponensial** ($\lambda = 0.02$, rata-rata sampel `51.6915` terhadap mean teoritis `50.0000`) dan **Distribusi Weibull** ($\alpha = 6, \beta = 1.5$, rata-rata sampel `5.5201` terhadap mean teoritis `5.4165`) yang sesuai dengan karakteristik distribusi teoritisnya.
