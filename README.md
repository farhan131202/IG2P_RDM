# IG2P-RDM: Integrated G2P Resilient Disbursement Model

Repositori reproduksibilitas (*model, dataset, serta hasil testing & evaluasi*) untuk penelitian **"Implementasi Integrated G2P Resilient Disbursement Model (IG2P-RDM) Berbasis Simulasi Kebijakan Sintetis dan Stress-Testing untuk Mitigasi Kegagalan Penyaluran Bantuan Tunai Pemerintah"** (*Studi Komparatif BSU Permenaker No. 16 Tahun 2026 dan BLT Kesra Desil 1–4 DTSEN Inpres No. 4 Tahun 2025*).

---

## Struktur Direktori

```text
IG2P_RDM/
├── README.md                                  # Panduan reproduksibilitas & ringkasan temuan untuk reviewer jurnal
├── requirements.txt                           # Versi pustaka Python terverifikasi
│
├── model/                                     # Kode model simulasi, notebook, & generator visualisasi evaluasi
│   ├── ig2p_simulation_pipeline.py            # Mesin simulasi modular (S0 Baseline, Stress-Testing S1–S3, Disagregasi)
│   ├── generate_journal_figures.py            # Generator 6 gambar evaluasi jurnal (300 DPI)
│   └── Model_Simulasi_IG2P_RDM_Penyaluran_Bantuan_2026.ipynb
│
├── dataset/                                   # Dataset kebijakan sintetis (N = 10.000, 24 variabel, seed = 2026)
│   ├── Dataset_Simulasi_IG2P_RDM_2026_10000.csv
│   └── Dataset_Simulasi_IG2P_RDM_2026_10000.xlsx
│
└── evaluation/                                # Hasil testing, uji statistik, tabel, & visualisasi 300 DPI
    ├── tables/
    │   ├── Hasil_Analisis_Lengkap_IG2P_RDM_Jurnal.xlsx
    │   ├── Tabel_Parameter_Simulasi_IG2P_RDM.csv
    │   ├── Tabel_Disagregasi_BSU_vs_BLT_Kesra.csv
    │   └── Tabel_Stress_Testing_S0_S3.csv
    └── figures/
        ├── Gambar_1_Flowchart_Simulasi.png
        ├── Gambar_2_Arsitektur_IG2P_RDM.png
        ├── Gambar_3_Evaluasi_Simulasi_IG2P_RDM.png
        ├── Gambar_4_Boxplot_Durasi_Pencairan.png
        ├── Gambar_5_Disparitas_Wilayah_Waktu_Cair.png
        └── Gambar_6_Analisis_Sensitivitas_Stress_Testing.png
```

---

## Cara Mereproduksi Hasil Simulasi & Testing

1. Pasang dependensi Python:
   ```zsh
   python3 -m venv .venv
   source .venv/bin/activate
   pip install -r requirements.txt
   ```
2. Jalankan mesin simulasi (validasi *bit-for-bit* Baseline S0, Stress-Testing S1–S3, & Disagregasi BSU vs. BLT Kesra):
   ```zsh
   python model/ig2p_simulation_pipeline.py
   ```
3. Regenerasi seluruh 6 gambar evaluasi resolusi 300 DPI ke `evaluation/figures/`:
   ```zsh
   python model/generate_journal_figures.py
   ```

---

## Ringkasan Hasil Evaluasi & *Stress-Testing* ($N = 10.000$, `seed = 2026`)

| Skenario Pengujian | Berhasil Cair Konvensional | Berhasil Cair IG2P-RDM | Keunggulan | Waktu Konvensional (*Mean*) | Waktu IG2P-RDM (*Mean*) | Reduksi Gagal Cair Relatif |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| **S0 — Baseline (Kondisi Normal)** | 67,02% (3.367/5.024) | 91,00% (4.528/4.976) | +23,98 poin % | 14,49 ± 11,11 hari | 4,08 ± 5,12 hari | 88,46% |
| **S1 — Moderate Data Shock (+25%)** | 61,62% | 90,66% | +29,03 poin % | 15,80 hari | 4,34 hari | 89,03% |
| **S2 — Severe Systemic Shock (+50% & *Unbanked* +20% Relatif)** | 59,10% | 89,51% | +30,41 poin % | 16,50 hari | 4,77 hari | 87,50% |
| **S3 — Infrastructure Friction (API 80%, SLA 5 Hari)** | 67,02% | 89,97% | +22,95 poin % | 14,49 hari | 5,04 hari | 84,48% |

- **Uji Signifikansi Baseline S0:**
  - *Chi-Square* Rasio Berhasil Cair: $\chi^2 = 863,46$ ($p < 0,001$)
  - *Mann-Whitney U* Waktu Siklus *End-to-End*: $U = 22.441.159$ ($p < 0,001$)
  - *Mann-Whitney U* Khusus Transaksi Berhasil Cair (*Successful Payouts Only*): `9,71 ± 5,48` hari vs. `3,27 ± 2,07` hari ($U = 14.091.274$, $p < 0,001$; lebih cepat `66,31%`)
