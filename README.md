# Tugas Pemodelan dan Simulasi (A)

Repositori ini berisi pengerjaan tugas kelompok mata kuliah **Pemodelan dan Simulasi (Kelas A)** Departemen Teknik Informatika, FTEIC - Institut Teknologi Sepuluh Nopember (ITS), mencakup **Aktivitas 2, Aktivitas 3, Aktivitas 4** (JaamSim) dan **Aktivitas 5** (Microsoft Excel — *Random Number & Random Variate Generation*).

---

## Anggota Kelompok

1. **Azhar Abiyu Rasendriya Harun** (`5025211177`) — HADIR
2. **Anggota Kelompok 2** (`50252XXXXX`) — HADIR
3. **Anggota Kelompok 3** (`50252XXXXX`) — HADIR

> *Catatan:* Silakan sesuaikan nama & NRP Anggota 2 dan Anggota 3 pada objek `InfoKelompok` di file `.cfg` serta sel `A3:A4` pada `Aktivitas5.xlsx` apabila diperlukan sebelum pengumpulan ke MyITSClassroom.

---

## Struktur Repositori

```text
tugas-pemodelan-simulasi-A/
├── Aktivitas_2/
│   └── Activity2.cfg
├── Aktivitas_3/
│   ├── Aktivitas3.cfg
│   ├── Aktivitas3-LoggerDomestik.log
│   └── Aktivitas3-LoggerInternasional.log
├── Aktivitas_4/
│   ├── Aktivitas4.cfg
│   ├── Aktivitas4-EntityLogger1.log
│   └── Aktivitas4-EntityLogger2.log
├── Aktivitas_5/
│   ├── Aktivitas5.xlsx
│   └── generate_aktivitas5.py
└── README.md
```

---

## Ringkasan Pengerjaan Tiap Aktivitas

### 1. Aktivitas 2 — Simulasi Keberangkatan Penumpang Bandara (`Activity2.cfg`)
Memodelkan alur proses keberangkatan penumpang di gedung bandara menggunakan **JaamSim** dengan objek *Probability Distribution*, *EntityConveyor*, *Queue*, dan *Server* berkapasitas 1 petugas per area:

| Tahap Proses | Objek JaamSim | Distribusi / Waktu | Parameter |
| :--- | :--- | :--- | :--- |
| Kedatangan di Pintu Masuk | `KedatanganPenumpang` (`EntityGenerator`) | `ExponentialDistribution` | `Mean = 75 s` |
| Berjalan ke Loket Check-In | `JalanKeCheckIn` (`EntityConveyor`) | `TriangularDistribution` | `Min = 100 s, Mode = 160 s, Max = 350 s` |
| Pelayanan Loket Check-In | `LoketCheckIn` (`Server` + `AntreanCheckIn`) | `NormalDistribution` | `Mean = 240 s, StdDev = 100 s, Min = 0 s` |
| Berjalan ke Pemeriksaan Identitas | `JalanKeIdentitas` (`EntityConveyor`) | `TriangularDistribution` | `Min = 100 s, Mode = 160 s, Max = 350 s` |
| Pemeriksaan Identitas | `PemeriksaanIdentitas` (`Server` + `AntreanIdentitas`) | Deterministik (Tugas 1) | `ServiceTime = 45 s` |
| Berjalan ke Pemeriksaan Keamanan | `JalanKeKeamanan` (`EntityConveyor`) | Deterministik (Tugas 1) | `TravelTime = 60 s` |
| Pemeriksaan Keamanan | `PemeriksaanKeamanan` (`Server` + `AntreanKeamanan`) | `NormalDistribution` | `Mean = 100 s, StdDev = 30 s, Min = 0 s` |
| Berjalan ke Ruang Tunggu | `JalanKeRuangTunggu` (`EntityConveyor`) | `TriangularDistribution` | `Min = 100 s, Mode = 160 s, Max = 350 s` |
| Ruang Tunggu | `RuangTunggu` (`EntitySink`) | — | Akhir simulasi |

---

### 2. Aktivitas 3 — Pemilahan Tujuan dengan `Branch`, `DiscreteDistribution`, & `EntityLogger` (`Aktivitas3.cfg`)
Mengembangkan model Aktivitas 2 untuk memisahkan ruang tunggu penumpang domestik dan internasional:
- **`DistTujuan` (`DiscreteDistribution`)**: `ValueList { 1 2 }` dengan `ProbabilityList { 0.90 0.10 }` (90% Domestik, 10% Internasional).
- **`PemilahTujuan` (`Branch`)**: terhubung langsung ke `Choice { DistTujuan }` dengan `NextComponentList { LoggerDomestik LoggerInternasional }`.
- **`LoggerDomestik` & `LoggerInternasional` (`EntityLogger`)**: ditempatkan tepat sebelum `RuangTungguDomestik` dan `RuangTungguInternasional` (`EntitySink`) untuk mencatat log entitas ke file `.log`.

---

### 3. Aktivitas 4 — Pemilahan Tujuan Berbasis Atribut Entitas `kodePenumpang` (`Aktivitas4.cfg`)
Memodelkan pemilahan penumpang domestik (90%) dan internasional (10%) menggunakan atribut pada entitas:
- **Atribut Entitas (`SimEntity`)**: `Penumpang AttributeDefinitionList { { kodePenumpang 0 } }` (`1` = Domestik, `2` = Internasional).
- **`DiscreteDistribution2`**: `ValueList { 1 2 }` dan `ProbabilityList { 0.90 0.10 }`.
- **`AssignKodePenumpang` (`Assign`)**: mengisi atribut entitas dengan ekspresi:
  ```text
  this.obj.kodePenumpang = [DiscreteDistribution2].Value
  ```
- **`PemilahTujuan` (`Branch`)**: memilah aliran berdasarkan atribut entitas `Choice { 'this.obj.kodePenumpang' }`.
- **`EntityLogger1` & `EntityLogger2`**: menyimpan nilai atribut melalui `DataSource { { 'this.obj.kodePenumpang' } }`, menghasilkan file log `Aktivitas4-EntityLogger1.log` (Domestik) dan `Aktivitas4-EntityLogger2.log` (Internasional).

---

### 4. Aktivitas 5 — Random Number & Random Variate Generator (`Aktivitas5.xlsx`)
Diimplementasikan menggunakan rumus aktif Microsoft Excel sebanyak **150 bilangan/variate** sesuai referensi slide **RNG1.pdf** dan **RVG1.pdf**:

1. **Sheet 1 (`Sheet1_LCM`) — Linear Congruential Method (Ref: `RNG1.pdf` Hal. 9 & 12)**
   - Persamaan rekursif:
     $$X_{i+1} = (a X_i + c) \bmod m, \qquad R_i = \frac{X_i}{m}$$
   - Parameter *full-period Mixed LCG* ($m = 2^b$, $c$ ganjil relatif prima terhadap $m$, $a = 1 + 4k$):
     - $X_0 = 12345$, $a = 25173$, $c = 13849$, $m = 65536$
   - Menghasilkan 150 bilangan acak seragam $R_1, \dots, R_{150} \in (0, 1)$ tanpa perulangan siklus pendek ($\bar{R} = 0.5064 \approx 0.5$, $S^2 = 0.0930 \approx 1/12$).

2. **Sheet 2 (`Sheet2_InverseTransform`) — Inverse Transformation Technique (Ref: `RVG1.pdf` Hal. 3–15)**
   - **Variate 1 — Distribusi Eksponensial (`RVG1.pdf` Hal. 7–9)** dengan $\lambda = 0.02$ ($\mu = 50$):
     $$X_i = -\frac{\ln(1 - R_i)}{\lambda}$$
   - **Variate 2 — Distribusi Weibull (`RVG1.pdf` Hal. 10–13)** dengan $\alpha = 6$ (*scale*) dan $\beta = 1.5$ (*shape*):
     $$X_i = \alpha \left[-\ln(1 - R_i)\right]^{1/\beta}$$
