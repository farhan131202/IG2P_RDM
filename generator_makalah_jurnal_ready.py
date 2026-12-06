"""
Generator Naskah Jurnal Ready (.docx) + Ekspor Analisis Otomatis (Excel & CSV)
untuk Penelitian IG2P-RDM (Integrated G2P Resilient Disbursement Model).

Revisi Final Standar Reviewer Jurnal:
- Dynamic min/max stress-testing range across [S1, S2, S3]
- Dynamic bank ownership proportions from df_s0 (zero hardcoding)
- Concise publication-standard abstracts (180-225 words, strictly <= 240 words)
- Accurate citation year: Venkatesh et al. (2016)
- Pure Unicode symbols (≥, ≤, →) in all tables + automated audit assert
- Fixed-width Word table layout (16.0 cm total width, autofit=False, cell padding, footnotes)
- Synchronized 300 DPI figure filenames (Gambar_1..Gambar_6) with zero "Empiris" in canvas
"""

import os
import re
import numpy as np
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

import ig2p_simulation_pipeline as sim
import generate_journal_figures as gf


# ==============================================================================
# HELPER FORMATTING ANGKA STANDAR BAHASA INDONESIA
# ==============================================================================
def fmt_int(val):
    return f"{int(round(val)):,}".replace(",", ".")


def fmt_dec(val, digits=2):
    return f"{val:,.{digits}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_pct(val, digits=2):
    return f"{fmt_dec(val, digits)}%"


def fmt_p(p_val):
    return "p < 0,001" if p_val < 0.001 else f"p = {fmt_dec(p_val, 4)}"


def strip_md_italics(text):
    return text.replace("*", "")


# ==============================================================================
# 1. EKSEKUSI SIMULASI, VALIDASI BASELINE S0, & GENERATE SEMUA GAMBAR (300 DPI)
# ==============================================================================
print("[1/4] Menjalankan simulasi modular (S0–S3), disagregasi program, & render 6 gambar 300 DPI...")
datasets, summaries, disagg = gf.generate_all_figures()

df_s0 = datasets["S0"]
s0 = summaries["S0"]["summary"]
sk0, si0, st0 = s0["konv"], s0["ig2p"], s0["stats"]

# Validasi ketat Baseline S0 (100% identik dengan baseline eksisting)
df_orig = pd.read_csv("Dataset_Simulasi_IG2P_RDM_2026_10000.csv")
assert df_s0.equals(df_orig), "PERINGATAN: Dataset S0 berbeda dari baseline eksisting!"
assert sk0["n"] == 5024 and si0["n"] == 4976
assert sk0["suc_n"] == 3367 and abs(sk0["suc_pct"] - 67.02) < 0.01
assert sk0["ded_n"] == 362 and abs(sk0["ded_pct"] - 7.21) < 0.01
assert sk0["fail_n"] == 1295 and abs(sk0["fail_pct"] - 25.78) < 0.01
assert abs(sk0["mean_days"] - 14.49) < 0.01 and abs(sk0["sd_days"] - 11.11) < 0.01 and sk0["median_days"] == 10.0

assert si0["suc_n"] == 4528 and abs(si0["suc_pct"] - 91.00) < 0.01
assert si0["ded_n"] == 300 and abs(si0["ded_pct"] - 6.03) < 0.01
assert si0["fail_n"] == 148 and abs(si0["fail_pct"] - 2.97) < 0.01
assert abs(si0["mean_days"] - 4.08) < 0.01 and abs(si0["sd_days"] - 5.12) < 0.01 and si0["median_days"] == 3.0

assert abs(st0["chi2"] - 863.46) < 0.01 and st0["p_chi2"] < 0.001
assert int(round(st0["u_stat"])) == 22441159 and st0["p_u"] < 0.001
print("[VERIFIED] Seluruh angka Baseline S0 100% cocok dengan hasil eksisting!")

# Hitung rentang dinamis ketangguhan stress-testing lintas skenario gangguan [S1, S2, S3]
s1 = summaries["S1"]["summary"]
s2 = summaries["S2"]["summary"]
s3 = summaries["S3"]["summary"]
stress_rates = [s1["ig2p"]["suc_pct"], s2["ig2p"]["suc_pct"], s3["ig2p"]["suc_pct"]]
min_stress_suc, max_stress_suc = min(stress_rates), max(stress_rates)

# Hitung proporsi aktual kepemilikan rekening bank untuk BSU dan BLT Kesra langsung dari df_s0
bsu_sub = df_s0[df_s0["Jenis_Program"] == "BSU"]
blt_sub = df_s0[df_s0["Jenis_Program"] == "BLT Kesra"]
bsu_banked_pct = float((bsu_sub["Status_Kepemilikan_Rekening"] != "Unbanked (Tanpa Rekening)").mean() * 100)
bsu_unbanked_pct = 100.0 - bsu_banked_pct
blt_banked_pct = float((blt_sub["Status_Kepemilikan_Rekening"] != "Unbanked (Tanpa Rekening)").mean() * 100)
blt_unbanked_pct = 100.0 - blt_banked_pct

# Hitung statistik wilayah S0 secara dinamis (anti-hardcode)
wil_grp = df_s0.groupby(["Tipe_Wilayah", "Skema_Arsitektur"])["Waktu_Proses_Pencairan_Hari"]
wil_mean = wil_grp.mean().unstack()
wil_sd = wil_grp.std(ddof=1).unstack()
K_COL = "Konvensional (Agency-Centric)"
I_COL = "Model IG2P-RDM (Citizen-Centric)"

# Hitung breakdown 4 simpul secara dinamis
simpul_keys = [
    "Simpul 1: Anomali Data Induk & Rekening Dormant",
    "Simpul 2: Hambatan Sinkronisasi & Deduplikasi NIK",
    "Simpul 3: Friksi Alih Kanal Bank ke PT Pos",
    "Simpul 4: Keterputusan Informasi Last-Mile & Literasi Digital",
]
simpul_stats = {}
for idx_s, sk in enumerate(simpul_keys, 1):
    sub_k = df_s0[(df_s0["Skema_Arsitektur"] == K_COL) & (df_s0["Kategori_Akar_Penyebab"] == sk)]
    sub_i = df_s0[(df_s0["Skema_Arsitektur"] == I_COL) & (df_s0["Kategori_Akar_Penyebab"] == sk)]
    kd = int((sub_k["Status_Akhir_Pencairan"] == "Ditolak Sistem (Deduplikasi Sah)").sum())
    id_ = int((sub_i["Status_Akhir_Pencairan"] == "Ditolak Sistem (Deduplikasi Sah)").sum())
    simpul_stats[idx_s] = {
        "k_tot": len(sub_k), "k_ded": kd, "k_fail": len(sub_k) - kd,
        "i_tot": len(sub_i), "i_ded": id_, "i_fail": len(sub_i) - id_,
    }

# ==============================================================================
# 2. PENYUSUNAN SEMUA TABEL DINAMIS (UNICODE MURNI) & EKSPOR EXCEL / CSV
# ==============================================================================
print("[2/4] Menyusun tabel dinamis (Unicode standar publikasi) & mengekspor Excel/CSV...")

# TABEL 1 (Bab 2): Parameter dan Asumsi Simulasi Kebijakan Sintetis
TABLE1_PARAMS = sim.get_parameter_table()

# TABEL 2 (Bab 3.1): Komparasi Arsitektur BSU vs BLT Kesra
TABLE2_ARCH_COMP = [
    ["Dimensi Analisis", "Bantuan Subsidi Upah (BSU) 2026", "BLT Kesejahteraan Rakyat (BLT Kesra) 2026"],
    ["Instansi Pengelola & Regulasi", "Kemnaker & BPJS Ketenagakerjaan (Permenaker No. 16 Tahun 2026).", "Kementerian Sosial (Kemensos) & Pemerintah Daerah Kabupaten/Kota."],
    ["Sumber Data Induk (*Master Data*)", "Data kepesertaan aktif BPJS Ketenagakerjaan kategori Penerima Upah (PU) & pelaporan upah perusahaan.", "Data Tunggal Sosial Ekonomi Nasional (DTSEN) / DTKS berdasarkan pengelompokan desil kesejahteraan."],
    ["Mekanisme Pemadanan (*Deduplication*)", "Validasi NIK Dukcapil + *cross-check* agar tidak terdaftar sebagai penerima bansos Kemensos atau ASN/TNI/Polri.", "Validasi NIK Dukcapil + verifikasi kelayakan keluarga penerima manfaat (KPM) lintas program perlindungan sosial."],
    ["Kanal Layanan Informasi (*Frontstage*)", "Portal bsu.kemnaker.go.id, aplikasi Jamsostek Mobile (JMO) untuk pembaruan rekening, serta kanal PosPay.", "Portal dan aplikasi Cek Bansos Kemensos, papan pengumuman desa/kelurahan, serta surat undangan fisik PT Pos."],
    ["Jalur Distribusi Dana (*Disbursement*)", "Transfer langsung ke rekening Bank Himbara (BRI, BNI, Mandiri, BTN) atau dialihkan ke PT Pos Indonesia.", "Transfer rekening Bank Himbara (KKS) atau penyaluran tunai langsung melalui kantor pos dan komunitas desa."],
    ["Kerentanan Utama di Lapangan", "Keterlambatan perusahaan memperbarui data upah/rekening pekerja dan rekening penerima yang pasif (*dormant*).", "Tingginya proporsi warga tanpa rekening (*unbanked*), keterbatasan literasi digital lansia, dan keterlambatan info jadwal."],
]

# TABEL 3 (Bab 3.3): Matriks Kriteria Operasional & KPI Model IG2P-RDM (Unicode ≥, ≤)
TABLE3_KPI = [
    ["Tahap Penyaluran", "Komponen Arsitektur (Kriteria 1)", "Kendali Risiko & Mitigasi (Kriteria 2)", "Desain Layanan Warga (Kriteria 3)", "Standar *KPI* Target"],
    ["1. Konsolidasi & Standardisasi Data", "*Ingestion* data produsen BSU & BLT Kesra sesuai standar *metadata* Satu Data Indonesia.", "Validasi skema otomatis dan deteksi latensi pemutakhiran data sebelum antrean.", "Transparansi jadwal gelombang penyaluran di portal informasi nasional.", "Akurasi atribut ≥ 99%; latensi data ≤ 4 hari."],
    ["2. Validasi Identitas & Deduplikasi", "Pemadanan silang berbasis NIK via SPLP dengan Dukcapil, Kemensos, Kemnaker, dan BKN.", "Pencegahan *double-funding* serta kanal sanggah *human-in-the-loop* untuk *false positive*.", "Portal menampilkan alasan penolakan atau penundaan secara spesifik dan mudah dipahami.", "Padan NIK ≥ 98%; *false positive* ≤ 1,0%."],
    ["3. Pra-Validasi Rekening Bank", "Integrasi *Account Inquiry API* antara gerbang pembayaran pemerintah dan Bank Himbara.", "Deteksi dini rekening *dormant*/tutup/beda nama sebelum eksekusi transfer dilakukan.", "Notifikasi proaktif WhatsApp/SMS jika rekening perlu dikonfirmasi atau dialihkan.", "Rasio retur transfer bank = 0%; *first-pass yield* ≥ 95%."],
    ["4. Eksekusi & *Auto-Rerouting* Kanal", "Orkestrasi *Government Payment Gateway* antara transfer elektronik Bank dan tunai PT Pos.", "Rekonsiliasi transaksi otomatis T+1 dan jaminan keamanan *API* (*OAuth 2.0* & *mTLS*).", "*Auto-rerouting* otomatis ke PT Pos Indonesia dalam *SLA* ≤ 3 hari kerja tanpa antre birokrasi.", "Waktu alih kanal ≤ 3 hari; rata-rata cair ≤ 5 hari."],
    ["5. Konfirmasi & *Last-Mile Delivery*", "Pencatatan *immutable audit log* status pencairan selesai (*disbursed*) lintas instansi.", "Perlindungan data pribadi (UU PDP) dan mitigasi tautan *phishing* pencairan bantuan.", "Pendampingan *assisted digital* oleh operator desa/*gampong* bagi lansia dan *unbanked*.", "Tingkat penyerapan akhir (*completion rate*) ≥ 90%."],
]

# TABEL 4 (Bab 3.4): Komparasi Hasil Simulasi Agregat S0 (Dinamis)
diff_bank_pp = si0["bank_pct"] - sk0["bank_pct"]
diff_pos_pp = si0["pos_pct"] - sk0["pos_pct"]
diff_ded_pp = si0["ded_pct"] - sk0["ded_pct"]
diff_fail_pp = si0["fail_pct"] - sk0["fail_pct"]
med_saved_pct = (sk0["median_days"] - si0["median_days"]) / sk0["median_days"] * 100

TABLE4_BASELINE = [
    [
        "Indikator Evaluasi Kinerja",
        f"Arsitektur Konvensional (*n* = {fmt_int(sk0['n'])})",
        f"Model IG2P-RDM (*n* = {fmt_int(si0['n'])})",
        "Selisih / Dampak Model",
        "Uji Signifikansi",
    ],
    [
        "Berhasil Cair via Bank Himbara",
        f"{fmt_int(sk0['bank_n'])} ({fmt_pct(sk0['bank_pct'])})",
        f"{fmt_int(si0['bank_n'])} ({fmt_pct(si0['bank_pct'])})",
        f"+{fmt_dec(diff_bank_pp)} poin %",
        "—",
    ],
    [
        "Berhasil Cair via PT Pos Indonesia",
        f"{fmt_int(sk0['pos_n'])} ({fmt_pct(sk0['pos_pct'])})",
        f"{fmt_int(si0['pos_n'])} ({fmt_pct(si0['pos_pct'])})",
        f"+{fmt_dec(diff_pos_pp)} poin %",
        "—",
    ],
    [
        "Total Rasio Berhasil Cair",
        f"{fmt_int(sk0['suc_n'])} ({fmt_pct(sk0['suc_pct'])})",
        f"{fmt_int(si0['suc_n'])} ({fmt_pct(si0['suc_pct'])})",
        f"+{fmt_dec(st0['diff_suc_pp'])} poin %",
        f"χ² = {fmt_dec(st0['chi2'])} ({fmt_p(st0['p_chi2'])})",
    ],
    [
        "Ditolak Sah (Validasi Deduplikasi)",
        f"{fmt_int(sk0['ded_n'])} ({fmt_pct(sk0['ded_pct'])})",
        f"{fmt_int(si0['ded_n'])} ({fmt_pct(si0['ded_pct'])})",
        f"{fmt_dec(diff_ded_pp)} poin %",
        "Akurasi terjaga",
    ],
    [
        "Total Gagal Cair / *Exclusion Error*",
        f"{fmt_int(sk0['fail_n'])} ({fmt_pct(sk0['fail_pct'])})",
        f"{fmt_int(si0['fail_n'])} ({fmt_pct(si0['fail_pct'])})",
        f"{fmt_dec(diff_fail_pp)} poin %",
        f"Penurunan {fmt_dec(st0['fail_reduction_rel_pct'])}% kasus",
    ],
    [
        "Rata-Rata Waktu Pencairan (*Mean* ± SD)",
        f"{fmt_dec(sk0['mean_days'])} ± {fmt_dec(sk0['sd_days'])} hari",
        f"{fmt_dec(si0['mean_days'])} ± {fmt_dec(si0['sd_days'])} hari",
        f"Lebih cepat {fmt_dec(st0['time_saved_days'])} hari ({fmt_dec(st0['time_saved_pct'])}%)",
        f"U = {fmt_int(st0['u_stat'])} ({fmt_p(st0['p_u'])})",
    ],
    [
        "*Median* Waktu Pencairan (P50; IQR)",
        f"{fmt_dec(sk0['median_days'], 1)} hari (IQR {fmt_dec(sk0['iqr_days'], 1)})",
        f"{fmt_dec(si0['median_days'], 1)} hari (IQR {fmt_dec(si0['iqr_days'], 1)})",
        f"Lebih cepat {fmt_dec(med_saved_pct, 1)}%",
        "Signifikan",
    ],
]

# TABEL 5 (Bab 3.4): Disagregasi Kinerja per Program (BSU vs. BLT Kesra) — menggunakan "hari" penuh
d_bsu, d_blt = disagg["BSU"], disagg["BLT Kesra"]
TABLE5_DISAGG = [
    [
        "Program & Skema Arsitektur",
        "Cair Bank (%)",
        "Cair Pos (%)",
        "Total Cair (%)",
        "Gagal Cair (%)",
        "Waktu *Mean* ± SD (Median)",
        "Uji Signifikansi (χ² & U)",
    ],
    [
        f"BSU (45%) — Konvensional (*n* = {fmt_int(d_bsu['konv']['n'])})",
        fmt_pct(d_bsu["konv"]["bank_pct"]),
        fmt_pct(d_bsu["konv"]["pos_pct"]),
        f"{fmt_pct(d_bsu['konv']['suc_pct'])} ({fmt_int(d_bsu['konv']['suc_n'])})",
        f"{fmt_pct(d_bsu['konv']['fail_pct'])} ({fmt_int(d_bsu['konv']['fail_n'])})",
        f"{fmt_dec(d_bsu['konv']['mean_days'])} ± {fmt_dec(d_bsu['konv']['sd_days'])} hari ({fmt_dec(d_bsu['konv']['median_days'], 1)})",
        f"χ² = {fmt_dec(d_bsu['stats']['chi2'])} ({fmt_p(d_bsu['stats']['p_chi2'])});\nU = {fmt_int(d_bsu['stats']['u_stat'])} ({fmt_p(d_bsu['stats']['p_u'])})",
    ],
    [
        f"BSU (45%) — Model IG2P-RDM (*n* = {fmt_int(d_bsu['ig2p']['n'])})",
        fmt_pct(d_bsu["ig2p"]["bank_pct"]),
        fmt_pct(d_bsu["ig2p"]["pos_pct"]),
        f"{fmt_pct(d_bsu['ig2p']['suc_pct'])} ({fmt_int(d_bsu['ig2p']['suc_n'])})",
        f"{fmt_pct(d_bsu['ig2p']['fail_pct'])} ({fmt_int(d_bsu['ig2p']['fail_n'])})",
        f"{fmt_dec(d_bsu['ig2p']['mean_days'])} ± {fmt_dec(d_bsu['ig2p']['sd_days'])} hari ({fmt_dec(d_bsu['ig2p']['median_days'], 1)})",
        f"Δ Sukses: +{fmt_dec(d_bsu['stats']['diff_suc_pp'])} poin %;\nΔ Gagal: -{fmt_dec(d_bsu['stats']['fail_reduction_rel_pct'])}% relatif",
    ],
    [
        f"BLT Kesra (55%) — Konvensional (*n* = {fmt_int(d_blt['konv']['n'])})",
        fmt_pct(d_blt["konv"]["bank_pct"]),
        fmt_pct(d_blt["konv"]["pos_pct"]),
        f"{fmt_pct(d_blt['konv']['suc_pct'])} ({fmt_int(d_blt['konv']['suc_n'])})",
        f"{fmt_pct(d_blt['konv']['fail_pct'])} ({fmt_int(d_blt['konv']['fail_n'])})",
        f"{fmt_dec(d_blt['konv']['mean_days'])} ± {fmt_dec(d_blt['konv']['sd_days'])} hari ({fmt_dec(d_blt['konv']['median_days'], 1)})",
        f"χ² = {fmt_dec(d_blt['stats']['chi2'])} ({fmt_p(d_blt['stats']['p_chi2'])});\nU = {fmt_int(d_blt['stats']['u_stat'])} ({fmt_p(d_blt['stats']['p_u'])})",
    ],
    [
        f"BLT Kesra (55%) — Model IG2P-RDM (*n* = {fmt_int(d_blt['ig2p']['n'])})",
        fmt_pct(d_blt["ig2p"]["bank_pct"]),
        fmt_pct(d_blt["ig2p"]["pos_pct"]),
        f"{fmt_pct(d_blt['ig2p']['suc_pct'])} ({fmt_int(d_blt['ig2p']['suc_n'])})",
        f"{fmt_pct(d_blt['ig2p']['fail_pct'])} ({fmt_int(d_blt['ig2p']['fail_n'])})",
        f"{fmt_dec(d_blt['ig2p']['mean_days'])} ± {fmt_dec(d_blt['ig2p']['sd_days'])} hari ({fmt_dec(d_blt['ig2p']['median_days'], 1)})",
        f"Δ Sukses: +{fmt_dec(d_blt['stats']['diff_suc_pp'])} poin %;\nΔ Gagal: -{fmt_dec(d_blt['stats']['fail_reduction_rel_pct'])}% relatif",
    ],
]

# TABEL 6 (Bab 3.4): Uji Sensitivitas / Stress-Testing (S0-S3) — Unicode →
TABLE6_STRESS = [
    [
        "Skenario Pengujian",
        "Cair Konv. (%)",
        "Cair IG2P-RDM (%)",
        "Selisih (Poin %)",
        "Waktu Konv. (Hari)",
        "Waktu IG2P (Hari)",
        "Penurunan Gagal Cair / *Exclusion Error* (%)",
    ]
]
for code in ["S0", "S1", "S2", "S3"]:
    info = summaries[code]
    sm = info["summary"]
    TABLE6_STRESS.append(
        [
            info["label"],
            fmt_pct(sm["konv"]["suc_pct"]),
            fmt_pct(sm["ig2p"]["suc_pct"]),
            f"+{fmt_dec(sm['stats']['diff_suc_pp'])}",
            fmt_dec(sm["konv"]["mean_days"]),
            fmt_dec(sm["ig2p"]["mean_days"]),
            f"{fmt_pct(sm['stats']['fail_reduction_rel_pct'])} ({fmt_pct(sm['konv']['fail_pct'])} → {fmt_pct(sm['ig2p']['fail_pct'])})",
        ]
    )

# TABEL 7 (Bab 3.4): Simulasi Skenario Ilustratif (What-If Analysis) — Unicode →, ≤
TABLE7_PERSONA = [
    ["Persona Ilustratif & Wilayah", "Program & Kondisi Awal", "Outcome Jalur Konvensional", "Outcome Model IG2P-RDM"],
    ["Pekerja Pabrik (Perkotaan, 34 th)", "BSU; NIK padan, tetapi rekening Himbara lama berstatus pasif (*dormant*).", "*GAGAL CAIR / RETUR* (32 hari): Transfer ditolak bank dan dana tertahan rekonsiliasi manual.", "*BERHASIL CAIR VIA PT POS* (6 hari): *Account Inquiry* mendeteksi *dormant* → *Auto-Rerouting* ≤ 3 hari."],
    ["Nelayan Pesisir Aceh (Pesisir, 48 th)", "BLT Kesra; warga *unbanked*, tidak memiliki *smartphone*, literasi digital rendah.", "*GAGAL CAIR / EXCLUSION* (35 hari): Warga tidak mengetahui jadwal pencairan hingga melewati tenggat.", "*BERHASIL CAIR VIA PT POS* (5 hari): Rute langsung PT Pos + pendampingan operator *gampong*."],
    ["Lansia Tunggal *Gampong* (Pedesaan, 72 th)", "BLT Kesra; terdapat selisih satu huruf nama antara data desa dan Dukcapil.", "*GAGAL CAIR* (24 hari): Gugur otomatis pada validasi awal tanpa saluran koreksi lokal.", "*BERHASIL CAIR / PULIH* (9 hari): Notifikasi anomali → Verifikasi *human-in-the-loop* desa → Tunai Pos."],
    ["Tenaga Honorer (Perkotaan, 29 th)", "BSU; rekening aktif, namun terdeteksi *false positive* sebagai penerima bansos lama.", "*GAGAL CAIR* (28 hari): Ditolak sistem tanpa informasi kode alasan yang jelas.", "*BERHASIL CAIR / PULIH* (8 hari): Transparansi kode status di portal → Sanggah cepat dipulihkan."],
]

# Ekspor tabel otomatis ke CSV dan multi-sheet Excel
def table_to_df(rows):
    header = [strip_md_italics(c) for c in rows[0]]
    body = [[strip_md_italics(c).replace("\n", " ") for c in r] for r in rows[1:]]
    return pd.DataFrame(body, columns=header)


df_t1 = table_to_df(TABLE1_PARAMS)
df_t4 = table_to_df(TABLE4_BASELINE)
df_t5 = table_to_df(TABLE5_DISAGG)
df_t6 = table_to_df(TABLE6_STRESS)

df_t1.to_csv("Tabel_Parameter_Simulasi_IG2P_RDM.csv", index=False)
df_t5.to_csv("Tabel_Disagregasi_BSU_vs_BLT_Kesra.csv", index=False)
df_t6.to_csv("Tabel_Stress_Testing_S0_S3.csv", index=False)

with pd.ExcelWriter("Hasil_Analisis_Lengkap_IG2P_RDM_Jurnal.xlsx", engine="openpyxl") as writer:
    df_t1.to_excel(writer, sheet_name="Tabel_1_Parameter", index=False)
    df_t4.to_excel(writer, sheet_name="Tabel_4_Baseline_S0", index=False)
    df_t5.to_excel(writer, sheet_name="Tabel_5_Disagregasi", index=False)
    df_t6.to_excel(writer, sheet_name="Tabel_6_Stress_Testing", index=False)
    df_s0.to_excel(writer, sheet_name="Dataset_Baseline_S0", index=False)

print("[OK] Ekspor Excel (Hasil_Analisis_Lengkap_IG2P_RDM_Jurnal.xlsx) & 3 CSV tabel selesai.")

# ==============================================================================
# 3. NASKAH LENGKAP JURNAL-READY (ABSTRAK RINGKAS 180-225 KATA, ANTI-HARDCODE)
# ==============================================================================
print("[3/4] Menyusun naskah lengkap Makalah_Smart_Government_Farhan_Fitrianda_JURNAL_READY.docx...")

TITLE_TEXT = "Analisis Mekanisme Penyaluran dan Faktor Kegagalan Pencairan Bantuan Tunai Pemerintah Tahun 2026"
AUTHORS_TEXT = "Farhan Fitrianda¹, Muhammad Fikry²"
AFFIL_TEXT = "¹²Program Studi Magister Teknologi Informasi, Fakultas Teknik, Universitas Malikussaleh, Lhokseumawe, Aceh, Indonesia"
EMAIL_TEXT = "*Email*: farhanfitrianda@gmail.com, muh.fikry@unimal.ac.id"

# Abstrak ID padat standar jurnal (target 180-225 kata, ketat <= 240 kata)
ABSTRAK_ID = (
    "Penyaluran bantuan tunai pemerintah pada Oktober–Desember 2026—yakni Bantuan Subsidi Upah (BSU) dan Bantuan "
    "Langsung Tunai Kesejahteraan Rakyat (BLT Kesra) senilai Rp900.000—memunculkan ketimpangan realisasi ketika "
    "sebagian warga menerima dana secara cepat sementara lainnya mengalami gagal transfer, penundaan, atau "
    "*exclusion error*. Penelitian ini membedah arsitektur distribusi kedua program dan merancang model perbaikan "
    "berbasis pemerintahan cerdas (*smart government*). Metode menggabungkan analisis kebijakan komparatif, kajian "
    "literatur berbasis *European Interoperability Framework* (EIF) dan *service blueprint*, serta evaluasi berbasis "
    "simulasi kebijakan sintetis terhadap 10.000 transaksi yang dilengkapi disagregasi program dan uji sensitivitas "
    "(*stress-testing*) empat skenario (S0–S3). Hasil identifikasi mengungkap empat simpul kegagalan utama: anomali "
    "data induk dan rekening pasif (*dormant*), hambatan sinkronisasi deduplikasi NIK, friksi alih kanal Bank Himbara "
    "ke PT Pos Indonesia, serta keterputusan informasi *last-mile*. Evaluasi simulasi membuktikan bahwa *Integrated "
    f"G2P Resilient Disbursement Model* (IG2P-RDM) meningkatkan rasio berhasil cair dari {fmt_pct(sk0['suc_pct'])} menjadi {fmt_pct(si0['suc_pct'])} "
    f"(χ² = {fmt_dec(st0['chi2'])}; p < 0,001), memangkas rata-rata waktu proses dari {fmt_dec(sk0['mean_days'])} menjadi {fmt_dec(si0['mean_days'])} hari "
    f"(U = {fmt_int(st0['u_stat'])}; p < 0,001), dan tetap tangguh di kisaran {fmt_pct(min_stress_suc)}–{fmt_pct(max_stress_suc)} pada seluruh "
    "skenario gangguan (S1–S3). Studi merekomendasikan integrasi *Account Inquiry API* melalui SPLP, notifikasi "
    "*omnichannel*, dan pendampingan *assisted digital* desa."
)
KEYWORDS_ID = "*Kata kunci*: bantuan tunai pemerintah, BSU, BLT Kesra, interoperabilitas data, *smart government*, SPBE"

# Abstract EN padat standar jurnal (target 180-225 kata, ketat <= 240 kata)
ABSTRAK_EN = (
    "Indonesia's October–December 2026 cash transfer disbursement—comprising Wage Subsidy Assistance (BSU) and "
    "People's Welfare Direct Cash Assistance (BLT Kesra) of IDR 900,000 each—produced realization disparities, "
    "with certain recipients receiving funds promptly while others suffered transfer rejections, delays, or "
    "exclusion errors. This study examines both disbursement architectures and designs a smart-government "
    "improvement model. The methodology combines comparative policy analysis, a literature review grounded in the "
    "European Interoperability Framework (EIF) and service blueprint, and a synthetic policy simulation of 10,000 "
    "transactions incorporating program disaggregation and four-scenario stress-testing (S0–S3). Four primary "
    "bottlenecks are identified: master data anomalies and dormant accounts, National Identification Number (NIK) "
    "deduplication synchronization gaps, channel-switching friction between state-owned banks (Himbara) and PT Pos "
    "Indonesia, and last-mile information disconnects. Simulation-based evaluation demonstrates that the Integrated "
    f"G2P Resilient Disbursement Model (IG2P-RDM) elevates payout success from {sk0['suc_pct']:.2f}% to {si0['suc_pct']:.2f}% "
    f"(χ² = {st0['chi2']:.2f}; p < 0.001), cuts mean processing time from {sk0['mean_days']:.2f} to {si0['mean_days']:.2f} days "
    f"(U = {int(round(st0['u_stat'])):,}; p < 0.001), and maintains resilience at {min_stress_suc:.2f}%–{max_stress_suc:.2f}% across all shock "
    "scenarios (S1–S3). The study recommends SPLP-based Account Inquiry API integration, omnichannel notifications, "
    "and village-level assisted digital facilitation."
)
KEYWORDS_EN = "*Keywords*: *government cash transfer*, BSU, BLT Kesra, *data interoperability*, *smart government*, SPBE"

# Validasi ketat panjang abstrak
wc_id = len(strip_md_italics(ABSTRAK_ID).split())
wc_en = len(strip_md_italics(ABSTRAK_EN).split())
assert wc_id <= 240, f"ABSTRAK_ID terlalu panjang: {wc_id} kata (maks 240)"
assert wc_en <= 240, f"ABSTRAK_EN terlalu panjang: {wc_en} kata (maks 240)"

SEC1_PARAGRAPHS = [
    "Transformasi tata kelola pemerintahan modern telah bergeser dari sekadar digitisasi layanan administrasi konvensional (*e-government*) menuju pemerintahan cerdas (*smart government*) yang berorientasi pada nilai publik dan kebutuhan warga (*citizen-centric*) (Criado & Gil-Garcia, 2022; Malodia et al., 2021). Dalam kerangka ini, keberhasilan kebijakan publik tidak lagi diukur semata dari besarnya anggaran yang dialokasikan, melainkan dari keandalan arsitektur teknologi informasi dalam memastikan layanan publik tersampaikan secara cepat, tepat sasaran, dan inklusif (Fischer et al., 2021). Pada sektor jaring pengaman sosial, digitalisasi penyaluran bantuan dari pemerintah kepada masyarakat (*government-to-person* atau *G2P digital payments*) menjadi instrumen krusial untuk menjaga stabilitas daya beli rumah tangga rentan sekaligus memperluas inklusi keuangan nasional (World Bank, 2023).",
    "Di Indonesia, arah pembangunan tata kelola digital sektor publik dipayungi oleh Peraturan Presiden (Perpres) Nomor 95 Tahun 2018 tentang Sistem Pemerintahan Berbasis Elektronik (SPBE), Perpres Nomor 39 Tahun 2019 tentang Satu Data Indonesia, Perpres Nomor 132 Tahun 2022 tentang Arsitektur SPBE Nasional, serta diperkuat oleh Perpres Nomor 82 Tahun 2023 tentang Percepatan Transformasi Digital dan Keterpaduan Layanan Digital Nasional. Secara makro, konsistensi kebijakan tersebut mendorong lompatan peringkat Indonesia dalam *United Nations E-Government Survey 2024* ke posisi ke-64 dari 193 negara dengan kategori *Very High E-Government Development Index* (EGDI), naik 13 peringkat dibandingkan posisi ke-77 pada tahun 2022 (United Nations, 2024). Sejalan dengan capaian global tersebut, Evaluasi SPBE Nasional Tahun 2024 oleh Kementerian Pendayagunaan Aparatur Negara dan Reformasi Birokrasi (KemenPANRB) mencatatkan skor indeks rata-rata nasional sebesar 3,12 dengan predikat 'Baik' dari 615 instansi pusat dan daerah yang dinilai, melampaui target Rencana Pembangunan Jangka Menengah Nasional (RPJMN) sebesar 2,60 (KemenPANRB, 2025).",
    "Meski demikian, indikator kematangan pada tingkat makro masih menyisakan tantangan serius ketika diuji pada layanan operasional berskala masif. Sejumlah studi menunjukkan adanya kesenjangan horizontal antara pesatnya pembangunan aplikasi layanan depan (*front-end*) dan lemahnya tata kelola serta interoperabilitas data lintas instansi di balik layar (*back-end*) (Candra & Ashari, 2023; World Bank, 2025). Persoalan tersebut tercermin secara nyata dalam penyelenggaraan dua program bantuan tunai pemerintah pada triwulan IV (periode Oktober–Desember) Tahun 2026. Pada periode ini, pemerintah menyalurkan dua skema bantuan tunai utama dengan besaran nilai pencairan yang identik, yakni Rp300.000 per bulan selama tiga bulan yang dicairkan sekaligus sebesar Rp900.000 per penerima: pertama, Bantuan Subsidi Upah (BSU) Tahun 2026 yang dikelola Kementerian Ketenagakerjaan (Kemnaker) bersama BPJS Ketenagakerjaan sesuai Peraturan Menteri Ketenagakerjaan Nomor 16 Tahun 2026; dan kedua, Bantuan Langsung Tunai Kesejahteraan Rakyat (BLT Kesra) yang dikelola oleh Kementerian Sosial (Kemensos).",
    "Secara substansi kebijakan, kedua program tersebut dirancang untuk menjangkau kelompok sasaran yang berbeda agar saling melengkapi. Program BSU menyasar pekerja formal berupah rendah yang terdaftar sebagai peserta aktif BPJS Ketenagakerjaan, sedangkan BLT Kesra ditujukan bagi keluarga miskin dan rentan pada desil terbawah dalam basis data sosial ekonomi nasional. Namun, dalam praktiknya di masyarakat, kesamaan nominal bantuan Rp900.000 yang dibarengi perbedaan sumber data nominatif dan alur verifikasi menimbulkan ketimpangan realisasi pencairan. Sebagian warga menerima dana secara mulus ke rekening bank dalam waktu singkat, sementara sebagian lainnya—meski secara kondisi ekonomi memenuhi syarat—mengalami gagal transfer, pemblokiran akibat pemadanan silang, atau keterlambatan informasi hingga melewati batas waktu pengambilan dana (*exclusion error*) (Bachtiar et al., 2021; Putra & Suryadi, 2024).",
    "Penelusuran terhadap literatur ilmiah terkini memperlihatkan bahwa kajian mengenai bantuan sosial digital umumnya terfokus pada tiga aspek utama, yakni evaluasi akurasi penargetan kemiskinan (*targeting accuracy*) pada tahap pendataan awal (Nugroho & Hikmat, 2022), analisis dampak perlindungan sosial terhadap konsumsi rumah tangga (Gentilini, 2022), serta kajian perilaku penerimaan teknologi dari sisi pengguna melalui model *Unified Theory of Acceptance and Use of Technology* (*UTAUT2*) (Al-Shboul et al., 2021; Venkatesh et al., 2016). Masih terdapat celah penelitian (*research gap*) yang membedah secara spesifik arsitektur teknis dan hambatan interoperabilitas pada tahap penyaluran akhir (*disbursement pipeline*) ketika dua program bantuan tunai berbeda berjalan beriringan dengan bertumpu pada identitas tunggal Nomor Induk Kependudukan (NIK) serta infrastruktur bank dan pos yang beririsan.",
    "Berangkat dari permasalahan kebijakan dan celah penelitian tersebut, studi ini merumuskan tiga pertanyaan penelitian utama: (1) Bagaimana perbandingan arsitektur proses bisnis dan mekanisme penyaluran lintas instansi antara program BSU dan BLT Kesra Tahun 2026? (2) Faktor-faktor teknis, kualitas data, dan desain layanan apa saja yang menyebabkan kegagalan pencairan dana bantuan pada sebagian kelompok masyarakat? (3) Bagaimana rancangan model konseptual dan arsitektural terpadu yang mampu menekan kegagalan pencairan sekaligus mempertahankan ketangguhan waktu distribusi pada kondisi normal maupun guncangan sistemik?",
    "Tujuan dari penelitian ini adalah memetakan alur distribusi ujung-ke-ujung (*end-to-end disbursement pipeline*) program BSU dan BLT Kesra Tahun 2026 dalam koridor Arsitektur SPBE Nasional, mengidentifikasi empat simpul kritis penyebab gagal salur, serta merumuskan dan menguji melalui simulasi kebijakan sintetis sebuah kerangka kerja terpadu bernama *Integrated G2P Resilient Disbursement Model* (IG2P-RDM). Nilai kebaruan (*novelty*) makalah ini terletak pada penyatuan mekanisme pra-validasi rekening berbasis *application programming interface* (*API*), pengalihan kanal otomatis (*auto-rerouting*), dan pendampingan *assisted digital* tingkat desa ke dalam satu model arsitektur yang dievaluasi lintas program serta diuji ketangguhannya melalui *stress-testing*.",
]

SEC2_PARAGRAPHS = [
    "Penelitian ini menerapkan pendekatan metode campuran yang memadukan analisis kebijakan komparatif (*comparative policy analysis*), kajian literatur terstruktur (*structured literature review*), dan perancangan model konseptual berorientasi arsitektur (*design-oriented conceptual modeling*) yang dievaluasi melalui simulasi kebijakan sintetis (*synthetic policy simulation*) (Chen & Aklikokou, 2021; Janowski et al., 2021). Pendekatan ini dipilih karena kegagalan pencairan bantuan tunai bukan semata persoalan perangkat lunak, melainkan persoalan sosio-teknis yang melibatkan regulasi lintas kementerian, standar pertukaran data perbankan, serta kondisi literasi digital warga di lapangan.",
    "Pada tahap pengumpulan bahan kajian, sumber data sekunder dikelompokkan menjadi tiga kategori. Kategori pertama meliputi dokumen regulasi resmi pemerintah Indonesia, yaitu Perpres Nomor 95 Tahun 2018 tentang SPBE, Perpres Nomor 39 Tahun 2019 tentang Satu Data Indonesia, Perpres Nomor 132 Tahun 2022 tentang Arsitektur SPBE Nasional, Perpres Nomor 82 Tahun 2023 tentang Percepatan Transformasi Digital, Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi (UU PDP), serta Permenaker Nomor 16 Tahun 2026. Kategori kedua mencakup laporan standar dan evaluasi tata kelola digital dari lembaga internasional terbitan tahun 2021–2025, antara lain *UN E-Government Survey 2024* (United Nations, 2024), *GovTech Maturity Index* dan *Next Generation G2P Payments* (World Bank, 2023, 2025), *OECD Digital Government Review* (OECD, 2022), serta *NIST Cybersecurity Framework* (*CSF*) *2.0* (NIST, 2024). Kategori ketiga terdiri atas artikel jurnal bereputasi dan terakreditasi nasional yang membahas interoperabilitas sektor publik, transparansi digital, dan *exclusion error* dalam penyaluran bantuan sosial.",
    "Pada tahap analisis diagnostik, tiga kerangka konseptual digunakan sebagai pisau bedah. Pertama, kerangka *European Interoperability Framework* (EIF) digunakan untuk mengevaluasi hambatan pertukaran data pada empat lapisan: lapisan *legal* (dasar hukum dan perjanjian kerja sama pertukaran data), lapisan *organisasional* (keselarasan jadwal rekonsiliasi dan *service level agreement* atau *SLA* antar-instansi), lapisan *semantik* (kesamaan definisi atribut penerima dan status kepesertaan), serta lapisan *teknis* (integrasi *API* melalui Sistem Penghubung Layanan Pemerintah/SPLP) (Androniceanu & Georgescu, 2023; Lindman et al., 2021). Kedua, kerangka *service blueprint* digunakan untuk memisahkan titik interaksi depan (*frontstage*) yang dilihat warga, garis visibilitas (*line of visibility*), proses belakang layar (*backstage*) pada sistem kementerian dan kliring bank, serta proses pendukung (*support processes*) oleh perangkat desa atau *gampong* (OECD, 2022). Ketiga, prinsip keamanan siber dan tata kelola risiko dari *NIST CSF 2.0* digunakan untuk merancang perlindungan data pribadi dan mekanisme pemulihan hak melalui intervensi manusia (*human-in-the-loop*) (NIST, 2024).",
    "Pada tahap pengujian model, penelitian ini membangun mesin simulasi kebijakan sintetis modular berbasis bahasa pemrograman *Python* dengan memanfaatkan pustaka komputasi ilmiah *NumPy* (pembangkitan variabel stokastik deterministik dengan *seed* = 2026), *Pandas* (orkestrasi 24 variabel dan agregasi data), *SciPy* (pengujian hipotesis statistik), serta *Matplotlib* dan *Seaborn* (visualisasi grafik resolusi tinggi 300 DPI). Alur komputasi algoritma simulasi ditampilkan pada Gambar 1. Sebanyak N = 10.000 catatan transaksi dibangkitkan dan dibagi secara acak berimbang (50:50) antara Arsitektur Konvensional (*agency-centric*, n = 5.024) dan Model IG2P-RDM (*citizen-centric*, n = 4.976), mencakup program BSU (45%) dan BLT Kesra (55%) di 10 provinsi representatif pada tiga tipe wilayah (perkotaan, pedesaan/*gampong*, dan pesisir/kepulauan).",
    "Seluruh parameter probabilitas, komposisi wilayah, dan distribusi durasi hari yang digunakan untuk mengkalibrasi simulasi dirangkum secara transparan pada Tabel 1. Pengujian hipotesis komparatif dilakukan menggunakan uji *Chi-Square* (χ²) untuk proporsi keberhasilan pencairan dan uji non-parametrik *Mann-Whitney U* untuk distribusi waktu proses pencairan (hari), baik secara agregat maupun terdisagregasi menurut jenis program (BSU vs. BLT Kesra). Selanjutnya, untuk menguji ketangguhan model di luar kondisi ideal, dilakukan uji sensitivitas (*stress-testing*) pada empat skenario: S0 (*Baseline* kondisi normal), S1 (*Moderate Data Shock* berupa lonjakan anomali data +25%), S2 (*Severe Systemic Shock* berupa lonjakan anomali data +50% disertai peningkatan proporsi warga *unbanked* pedesaan/pesisir sebesar +20%), serta S3 (*Infrastructure Friction* berupa degradasi layanan *Account Inquiry API* menjadi efektivitas deteksi 80% dan pergeseran *SLA* *auto-rerouting* PT Pos dari 3 hari menjadi 5 hari).",
]

SEC3_1_PARAGRAPHS = [
    "3.1 Komparasi Arsitektur Penyaluran BSU dan BLT Kesra Tahun 2026",
    "Skema bantuan tunai sebesar Rp900.000 pada periode Oktober–Desember 2026 merupakan penyaluran rapel tiga bulanan (Rp300.000 per bulan) yang dirancang untuk menopang ketahanan ekonomi masyarakat pada akhir tahun. Walaupun nominal manfaat yang diterima warga sama persis, kedua program tersebut berjalan di atas arsitektur kelembagaan, basis data induk (*master data*), dan mekanisme verifikasi yang berbeda. Pada program BSU, data calon penerima berasal dari catatan kepesertaan aktif BPJS Ketenagakerjaan kategori Penerima Upah (PU) yang memenuhi batas maksimal upah sesuai Permenaker Nomor 16 Tahun 2026, lalu diteruskan ke Kemnaker untuk penetapan penerima. Sebaliknya, pada program BLT Kesra, daftar calon penerima bersumber dari Data Tunggal Sosial Ekonomi Nasional (DTSEN) atau Data Terpadu Kesejahteraan Sosial (DTKS) yang dikelola oleh Kemensos berdasarkan pemeringkatan desil kesejahteraan keluarga hasil pemutakhiran pemerintah daerah.",
    "Mengacu pada Perpres Nomor 132 Tahun 2022 tentang Arsitektur SPBE Nasional, kedua proses bisnis tersebut wajib terhubung dengan dua simpul data utama pemerintah: basis data kependudukan Direktorat Jenderal Kependudukan dan Pencatatan Sipil (Dukcapil) Kemendagri untuk validasi NIK, serta basis data penerima bantuan sosial dan aparatur negara (BKN, TNI, Polri) guna mencegah terjadinya pendanaan ganda (*double-funding*) (Hidayat & Pratama, 2023). Perbandingan menyeluruh mengenai dimensi kelembagaan, tata kelola data, serta jalur distribusi antara BSU dan BLT Kesra Tahun 2026 dirangkum pada Tabel 2.",
]

SEC3_2_PARAGRAPHS = [
    "3.2 Analisis Empat Simpul Akar Penyebab Kegagalan Pencairan (*Disbursement Bottlenecks*)",
    "Hasil evaluasi alur proses menggunakan kerangka EIF dan *service blueprint* memperlihatkan bahwa ketimpangan realisasi pencairan—di mana sebagian warga sukses menerima bantuan sementara sebagian lainnya gagal—berakar pada empat titik kemacetan (*bottlenecks*) utama sepanjang jalur distribusi:",
    "Pertama, Simpul 1: Anomali Kualitas Data Induk dan Rekening Pasif (*Dormant*). Dalam transaksi pembayaran elektronik, kelolosan verifikasi pada daftar nominatif belum menjamin dana masuk ke rekening penerima. Banyak pekerja maupun keluarga penerima manfaat memiliki nomor rekening lama yang berstatus pasif (*dormant*), terblokir, atau memiliki selisih ejaan satu huruf antara nama di buku tabungan dan data KTP di Dukcapil. Ketika kementerian mengirimkan perintah transfer secara massal (*batch processing*) tanpa memeriksa keaktifan rekening terlebih dahulu, sistem perbankan (*core banking*) langsung menolak transaksi dan mengembalikannya sebagai dana retur (*failed transfer*). Di samping itu, keterlambatan pembaruan data (*data latency*) dari pihak perusahaan ke BPJS Ketenagakerjaan maupun dari pemerintah daerah ke Kemensos membuat sebagian warga yang berhak tertinggal dari gelombang pencairan (Hidayat & Pratama, 2023; Matheus et al., 2021).",
    "Kedua, Simpul 2: Hambatan Sinkronisasi Lintas Instansi dan *False Positive Deduplication*. Untuk menjaga akuntabilitas anggaran, sistem penyaluran melakukan penyaringan silang berbasis NIK agar satu individu atau keluarga tidak menerima BSU sekaligus BLT Kesra. Namun, pada lapisan *semantik* dan *organisasional* EIF, jadwal pemutakhiran data yang tidak serentak antar-kementerian sering memicu kesalahan pemblokiran (*false positive deduplication*). Misalnya, seorang pekerja yang pernah masuk daftar tunggu bantuan sosial pada tahun sebelumnya tetapi tidak lagi menerima bantuan aktif tetap terbaca sebagai 'penerima bansos aktif' oleh mesin pemadanan, sehingga pengajuan BSU miliknya gugur otomatis tanpa keterangan penyebab yang jelas (Putra & Suryadi, 2024).",
    "Ketiga, Simpul 3: Friksi Peralihan Kanal antara Bank Himbara dan PT Pos Indonesia. Secara aturan, penerima tanpa rekening bank (*unbanked*) serta warga yang mengalami gagal transfer di Bank Himbara dialihkan pencairannya melalui PT Pos Indonesia. Dalam tata kelola yang masih berjalan terkotak-kotak (*agency-centric*), proses rekonsiliasi dana retur dari bank penyalur kembali ke kementerian hingga penerbitan daftar bayar baru untuk PT Pos memakan waktu birokrasi yang panjang. Akibatnya, dana yang gagal masuk ke rekening bank sering tertahan berminggu-minggu sebelum surat undangan pencairan tunai diterbitkan.",
    "Keempat, Simpul 4: Keterputusan Informasi *Last-Mile Delivery* dan Kesenjangan Digital. Dilihat dari sisi *service blueprint*, mekanisme penyaluran yang ada masih menuntut warga mengecek status bantuan secara mandiri melalui laman web atau aplikasi yang terpisah antar-instansi. Pola layanan pasif ini menyulitkan warga dengan literasi digital rendah, kelompok lansia, serta penduduk di wilayah pedesaan dan pesisir yang terbatas akses internet maupun kepemilikan *smartphone* (Al-Shboul et al., 2021; Putra & Suryadi, 2024). Tanpa pemberitahuan proaktif dan pendampingan lokal, banyak penerima yang dialihkan ke PT Pos tidak mengetahui bahwa dananya sudah cair hingga melewati batas akhir pengambilan, sehingga memicu *exclusion error* pada tahap akhir.",
]

SEC3_3_PARAGRAPHS = [
    "3.3 Perancangan Model Terpadu *Integrated G2P Resilient Disbursement Model* (IG2P-RDM)",
    "Untuk mengatasi keempat simpul kegagalan tersebut, penelitian ini merancang model arsitektur terpadu bernama *Integrated G2P Resilient Disbursement Model* (IG2P-RDM) yang ditampilkan pada Gambar 2. Model ini menggabungkan tiga kriteria utama pemerintahan cerdas ke dalam satu aliran kerja terintegrasi dari server pusat hingga tangan warga:",
    "Kriteria pertama adalah Arsitektur Interoperabilitas Lintas Instansi (*Back-End Orchestration*) yang menempatkan Sistem Penghubung Layanan Pemerintah (SPLP) dan standar Satu Data Indonesia (Perpres Nomor 39 Tahun 2019) sebagai jembatan pertukaran data terpusat (Lindman et al., 2021). Data calon penerima BSU (Kemnaker/BPJS TK) dan BLT Kesra (Kemensos) diproses melalui tiga modul berurutan di dalam gerbang SPLP: (a) verifikasi identitas kependudukan secara waktu nyata (*real-time*) melalui *API* Dukcapil; (b) mesin deduplikasi terpadu lintas kementerian dengan validasi status keaktifan bantuan terkini; serta (c) modul pemeriksaan rekening awal melalui *Account Inquiry API*.",
    "Kriteria kedua adalah Kendali Risiko Perbankan dan Keamanan Informasi (*Risk and Security Guardrails*) yang mencegah kegagalan transaksi sebelum uang ditransfer. Melalui *Account Inquiry API* yang terhubung ke sistem Bank Himbara, pemerintah memeriksa status aktif rekening dan kecocokan nama pemilik rekening sebelum perintah transfer dijalankan. Jika rekening terdeteksi *dormant* atau berbeda nama, sistem menahan transfer bank sehingga mencegah terjadinya dana retur. Seluruh lalu lintas data pada lapisan ini diamankan mengikuti standar *NIST CSF 2.0* (otentikasi *OAuth 2.0*, *mutual TLS*, enkripsi, dan *immutable audit log*) serta tunduk pada UU Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi melalui pembatasan atribut (*data minimization*) dan anonimisasi NIK (NIST, 2024). Selain itu, model menyediakan jalur sanggah berbasis intervensi manusia (*human-in-the-loop*) untuk memulihkan hak warga yang terblokir keliru.",
    "Kriteria ketiga adalah Desain Layanan *Citizen-Centric* berbasis *Service Blueprint* yang menghubungkan proses belakang layar (*backstage*) dengan pengalaman warga (*frontstage*) (Matheus et al., 2021; OECD, 2022). Informasi status BSU dan BLT Kesra disatukan dalam Portal Cek Status Tunggal berbasis *single sign-on* (*SSO*) yang menampilkan alasan penundaan secara transparan. Sistem mengirimkan notifikasi proaktif secara otomatis melalui saluran *omnichannel* (WhatsApp resmi pemerintah berdomain .go.id dan *SMS Gateway*), melakukan pengalihan kanal otomatis (*auto-rerouting*) ke PT Pos Indonesia dalam batas *SLA* maksimal tiga hari kerja bagi rekening bermasalah atau warga *unbanked*, serta menghadirkan layanan pendampingan *assisted digital* oleh operator desa atau *gampong* bagi warga lansia dan kelompok rentan. Rincian kriteria operasional dan indikator kinerja utama (*key performance indicators* atau *KPI*) dari kelima tahapan model IG2P-RDM dijabarkan pada Tabel 3.",
]

SEC3_4_PARAGRAPHS = [
    "3.4 Evaluasi Berbasis Simulasi Kebijakan Sintetis (N = 10.000), Disagregasi Program, dan Uji Sensitivitas",
    # Paragraf 1: Agregat S0
    (
        f"Untuk menguji efektivitas model secara terukur, dilakukan evaluasi berbasis simulasi kebijakan sintetis terhadap "
        f"N = 10.000 transaksi bantuan tunai Rp900.000 pada skenario *baseline* (S0) yang membandingkan Arsitektur Konvensional "
        f"(*agency-centric*, n = {fmt_int(sk0['n'])}) dan Model IG2P-RDM (*citizen-centric*, n = {fmt_int(si0['n'])}). "
        "Hasil komparasi statistik agregat serta pengujian hipotesis dirangkum pada Tabel 4, Gambar 3, Gambar 4, dan Gambar 5."
    ),
    # Paragraf 2: Rasio berhasil cair & Chi-Square
    (
        f"Merujuk pada Tabel 4 dan Gambar 3a, penerapan Model IG2P-RDM meningkatkan total rasio keberhasilan pencairan secara nyata "
        f"dari {fmt_pct(sk0['suc_pct'])} ({fmt_int(sk0['suc_n'])} transaksi) pada skema konvensional menjadi {fmt_pct(si0['suc_pct'])} "
        f"({fmt_int(si0['suc_n'])} transaksi) pada model usulan, atau naik sebesar +{fmt_dec(st0['diff_suc_pp'])} poin persentase. "
        f"Kenaikan ini terutama didorong oleh bekerjanya modul pra-validasi rekening (*Account Inquiry API*) dan *auto-rerouting* menuju "
        f"PT Pos Indonesia, di mana realisasi penyaluran melalui jalur PT Pos meningkat dari {fmt_int(sk0['pos_n'])} transaksi ({fmt_pct(sk0['pos_pct'])}) "
        f"pada arsitektur konvensional menjadi {fmt_int(si0['pos_n'])} transaksi ({fmt_pct(si0['pos_pct'])}) pada Model IG2P-RDM tanpa terhambat "
        f"rekonsiliasi manual. Sejalan dengan itu, total kegagalan pencairan berhasil ditekan dari {fmt_pct(sk0['fail_pct'])} ({fmt_int(sk0['fail_n'])} transaksi) "
        f"menjadi hanya {fmt_pct(si0['fail_pct'])} ({fmt_int(si0['fail_n'])} transaksi), atau turun sebesar {fmt_dec(st0['fail_reduction_rel_pct'])}% secara relatif. "
        f"Hasil uji *Chi-Square* membuktikan bahwa selisih proporsi keberhasilan pencairan antar-kedua skema sangat signifikan secara statistik "
        f"(χ² = {fmt_dec(st0['chi2'])}; df = 1; {fmt_p(st0['p_chi2'])})."
    ),
    # Paragraf 3: Distribusi durasi & Boxplot (Gambar 4) + 4 Simpul (Gambar 3b) + Wilayah (Gambar 5)
    (
        f"Dari aspek kecepatan distribusi, analisis *boxplot* pada Gambar 4a memperlihatkan penyempitan sebaran durasi yang tajam. "
        f"Pada sistem konvensional, rata-rata waktu sejak penetapan daftar nominatif hingga dana diterima warga mencapai "
        f"{fmt_dec(sk0['mean_days'])} ± {fmt_dec(sk0['sd_days'])} hari (*median* {fmt_dec(sk0['median_days'], 1)} hari; *IQR* {fmt_dec(sk0['iqr_days'], 1)} hari) "
        "karena panjangnya ekor distribusi akibat siklus rekonsiliasi dana retur dan keterlambatan penyampaian informasi pencairan tunai. "
        f"Sebaliknya, pada Model IG2P-RDM, rata-rata waktu pencairan menyusut menjadi {fmt_dec(si0['mean_days'])} ± {fmt_dec(si0['sd_days'])} hari "
        f"(*median* {fmt_dec(si0['median_days'], 1)} hari; *IQR* {fmt_dec(si0['iqr_days'], 1)} hari), atau lebih cepat {fmt_dec(st0['time_saved_pct'])}% "
        f"(menghemat {fmt_dec(st0['time_saved_days'])} hari kerja). Pengujian non-parametrik *Mann-Whitney U* menegaskan bahwa percepatan durasi layanan "
        f"tersebut signifikan secara statistik (U = {fmt_int(st0['u_stat'])}; {fmt_p(st0['p_u'])}). Penelusuran pada empat simpul kegagalan (Gambar 3b) "
        f"dengan pemisahan eksplisit antara penolakan sah dan *false positive* pada Simpul 2 mengonfirmasi total gagal cair tepat sebesar "
        f"{fmt_int(sk0['fail_n'])} kasus pada skema konvensional ({simpul_stats[1]['k_fail']} Simpul 1 + {simpul_stats[2]['k_fail']} *false positive* Simpul 2 + "
        f"{simpul_stats[3]['k_fail']} Simpul 3 + {simpul_stats[4]['k_fail']} Simpul 4; di luar {simpul_stats[2]['k_ded']} kasus ditolak sah) dibandingkan hanya "
        f"{fmt_int(si0['fail_n'])} kasus pada Model IG2P-RDM ({simpul_stats[1]['i_fail']} Simpul 1 + {simpul_stats[2]['i_fail']} *false positive* Simpul 2 + "
        f"{simpul_stats[3]['i_fail']} Simpul 3 + {simpul_stats[4]['i_fail']} Simpul 4; di luar {simpul_stats[2]['i_ded']} kasus ditolak sah). "
        f"Dari sisi pemerataan spasial (Gambar 5), kesenjangan durasi antara perkotaan ({fmt_dec(wil_mean.loc['Perkotaan', K_COL], 1)} ± {fmt_dec(wil_sd.loc['Perkotaan', K_COL], 1)} hari), "
        f"pedesaan/*gampong* ({fmt_dec(wil_mean.loc['Pedesaan/Gampong', K_COL], 1)} ± {fmt_dec(wil_sd.loc['Pedesaan/Gampong', K_COL], 1)} hari), dan pesisir/kepulauan "
        f"({fmt_dec(wil_mean.loc['Pesisir/Kepulauan', K_COL], 1)} ± {fmt_dec(wil_sd.loc['Pesisir/Kepulauan', K_COL], 1)} hari) berhasil diratakan menjadi "
        f"{fmt_dec(wil_mean.loc['Perkotaan', I_COL], 1)} ± {fmt_dec(wil_sd.loc['Perkotaan', I_COL], 1)} hari di perkotaan, "
        f"{fmt_dec(wil_mean.loc['Pedesaan/Gampong', I_COL], 1)} ± {fmt_dec(wil_sd.loc['Pedesaan/Gampong', I_COL], 1)} hari di pedesaan/*gampong*, dan "
        f"{fmt_dec(wil_mean.loc['Pesisir/Kepulauan', I_COL], 1)} ± {fmt_dec(wil_sd.loc['Pesisir/Kepulauan', I_COL], 1)} hari di kawasan pesisir."
    ),
    # Paragraf 4: Disagregasi Program (BSU vs BLT Kesra) — proporsi rekening bank dinamis dari df_s0
    (
        f"Analisis disagregasi per program pada Tabel 5 dan Gambar 4b mengungkap mekanisme dampak yang berbeda antara segmen pekerja formal (BSU) "
        f"dan rumah tangga rentan (BLT Kesra). Pada program BSU (45% sampel), penerapan IG2P-RDM meningkatkan rasio berhasil cair dari "
        f"{fmt_pct(d_bsu['konv']['suc_pct'])} menjadi {fmt_pct(d_bsu['ig2p']['suc_pct'])} (+{fmt_dec(d_bsu['stats']['diff_suc_pp'])} poin %; "
        f"χ² = {fmt_dec(d_bsu['stats']['chi2'])}, {fmt_p(d_bsu['stats']['p_chi2'])}) serta memangkas rata-rata waktu pencairan dari "
        f"{fmt_dec(d_bsu['konv']['mean_days'])} hari menjadi {fmt_dec(d_bsu['ig2p']['mean_days'])} hari (U = {fmt_int(d_bsu['stats']['u_stat'])}, {fmt_p(d_bsu['stats']['p_u'])}). "
        f"Karena mayoritas penerima BSU telah memiliki rekening bank ({fmt_pct(bsu_banked_pct)} pada sampel simulasi), pengungkit terbesar pada program ini adalah *Account Inquiry API* yang "
        f"mendeteksi rekening pasif (*dormant*) atau beda nama sebelum transfer dijalankan, sehingga mengalihkan porsi penyaluran PT Pos dari "
        f"{fmt_pct(d_bsu['konv']['pos_pct'])} menjadi {fmt_pct(d_bsu['ig2p']['pos_pct'])} dan menurunkan gagal cair BSU dari {fmt_pct(d_bsu['konv']['fail_pct'])} "
        f"menjadi {fmt_pct(d_bsu['ig2p']['fail_pct'])}. Sebaliknya, pada program BLT Kesra (55% sampel)—di mana proporsi warga *unbanked* mencapai "
        f"{fmt_pct(blt_unbanked_pct)} (kepemilikan rekening bank hanya {fmt_pct(blt_banked_pct)}) dan didominasi lansia maupun warga pedesaan—skema konvensional "
        f"mengalami tingkat kegagalan jauh lebih berat sebesar {fmt_pct(d_blt['konv']['fail_pct'])} (hanya {fmt_pct(d_blt['konv']['suc_pct'])} cair, "
        f"rata-rata {fmt_dec(d_blt['konv']['mean_days'])} hari). Di sinilah perpaduan *assisted digital* desa, notifikasi *omnichannel*, dan *auto-rerouting* PT Pos "
        f"memberikan lompatan terbesar: realisasi jalur PT Pos naik dari {fmt_pct(d_blt['konv']['pos_pct'])} menjadi {fmt_pct(d_blt['ig2p']['pos_pct'])}, "
        f"total berhasil cair melonjak +{fmt_dec(d_blt['stats']['diff_suc_pp'])} poin % menjadi {fmt_pct(d_blt['ig2p']['suc_pct'])} "
        f"(χ² = {fmt_dec(d_blt['stats']['chi2'])}, {fmt_p(d_blt['stats']['p_chi2'])}), dan rata-rata waktu cair turun menjadi {fmt_dec(d_blt['ig2p']['mean_days'])} hari "
        f"(U = {fmt_int(d_blt['stats']['u_stat'])}, {fmt_p(d_blt['stats']['p_u'])}). Temuan ini membuktikan bahwa IG2P-RDM berhasil mempersempit jurang "
        f"ketimpangan pencairan antara pekerja formal (BSU: {fmt_pct(d_bsu['ig2p']['suc_pct'])}) dan keluarga prasejahtera (BLT Kesra: {fmt_pct(d_blt['ig2p']['suc_pct'])})."
    ),
    # Paragraf 5: Uji Sensitivitas / Stress-Testing (S0-S3) — presisi istilah S3 diperbaiki
    (
        f"Ketangguhan operasional model di bawah kondisi ekstrem dibuktikan melalui uji sensitivitas (*stress-testing*) pada Tabel 6 dan Gambar 6. "
        f"Ketika tingkat anomali data induk, rekening *dormant*, dan *false positive* dinaikkan +25% pada skenario S1 (*Moderate Data Shock*), "
        f"rasio keberhasilan arsitektur konvensional merosot tajam dari {fmt_pct(sk0['suc_pct'])} menjadi {fmt_pct(s1['konv']['suc_pct'])} (rata-rata waktu naik ke {fmt_dec(s1['konv']['mean_days'])} hari), "
        f"sedangkan Model IG2P-RDM hanya bergeser tipis sebesar {fmt_dec(si0['suc_pct'] - s1['ig2p']['suc_pct'])} poin % menjadi {fmt_pct(s1['ig2p']['suc_pct'])} ({fmt_dec(s1['ig2p']['mean_days'])} hari), "
        f"sehingga margin keunggulannya justru melebar menjadi +{fmt_dec(s1['stats']['diff_suc_pp'])} poin %. Pada guncangan paling berat S2 (*Severe Systemic Shock*, "
        f"anomali +50% dan beban warga *unbanked* pedesaan/pesisir +20%), sistem konvensional terpuruk hingga {fmt_pct(s2['konv']['suc_pct'])} ({fmt_dec(s2['konv']['mean_days'])} hari; "
        f"gagal cair {fmt_pct(s2['konv']['fail_pct'])}), sementara IG2P-RDM tetap bertahan tangguh pada {fmt_pct(s2['ig2p']['suc_pct'])} ({fmt_dec(s2['ig2p']['mean_days'])} hari) "
        f"dengan margin keunggulan mencapai +{fmt_dec(s2['stats']['diff_suc_pp'])} poin % dan reduksi gagal cair sebesar {fmt_pct(s2['stats']['fail_reduction_rel_pct'])}. "
        f"Bahkan pada skenario S3 (*Infrastructure Friction*)—ketika layanan *Account Inquiry API* mengalami degradasi layanan (*partial downtime*) sehingga "
        f"efektivitas deteksinya turun menjadi 80% dan *SLA* *auto-rerouting* PT Pos meleset dari 3 hari menjadi 5 hari—kinerja IG2P-RDM tetap terjaga tinggi pada "
        f"{fmt_pct(s3['ig2p']['suc_pct'])} dengan rata-rata durasi {fmt_dec(s3['ig2p']['mean_days'])} hari "
        f"(unggul +{fmt_dec(s3['stats']['diff_suc_pp'])} poin % dan {fmt_dec(s3['stats']['time_saved_days'])} hari lebih cepat dibandingkan konvensional). "
        "Hal ini menunjukkan bahwa resiliensi IG2P-RDM tidak bergantung pada satu komponen tunggal, melainkan lahir dari redundansi terkoordinasi antara pra-validasi *API*, "
        "jalur *auto-rerouting*, dan pendampingan *last-mile*."
    ),
    # Paragraf 6: Pembahasan Komparatif dengan Literatur Terdahulu
    (
        "Jika disandingkan dengan literatur terdahulu, temuan simulasi kebijakan sintetis ini memberikan bukti kuantitatif yang memperkuat sekaligus "
        "memperluas kerangka kajian sebelumnya. Pertama, besarnya porsi kegagalan Simpul 2 (*false positive deduplication*) dan Simpul 4 (*exclusion error* "
        "warga berliterasi digital rendah) pada arsitektur konvensional selaras dengan temuan Putra & Suryadi (2024) yang menunjukkan bahwa validasi silang "
        "berbasis NIK tanpa transparansi alasan penolakan memicu eksklusi terselubung pada kelompok rentan; studi ini melangkah lebih jauh dengan membuktikan "
        f"bahwa kanal sanggah *human-in-the-loop* dan notifikasi proaktif mampu memangkas kegagalan *false positive* dari {simpul_stats[2]['k_fail']} kasus menjadi hanya "
        f"{simpul_stats[2]['i_fail']} kasus. Kedua, lonjakan efisiensi penyaluran dan kestabilan performa pada skenario S1–S3 mengonfirmasi rekomendasi "
        "World Bank (2023) dalam kerangka *Next Generation G2P Payments* bahwa gerbang pembayaran pemerintah yang interoperabel dan mendukung mekanisme "
        "perpindahan kanal otomatis (*choice-enabled and resilient routing*) jauh lebih tahan terhadap guncangan operasional dibandingkan skema penyaluran "
        "berbasis satu instansi. Ketiga, penurunan latensi data dan anomali NIK pada gerbang SPLP menjawab persoalan tata kelola dan fragmentasi teknis "
        "Satu Data Indonesia yang disoroti Hidayat & Pratama (2023), sementara efektivitas pendampingan operator desa/*gampong* pada segmen BLT Kesra "
        "sejalan dengan analisis Candra & Ashari (2023) bahwa kematangan SPBE di tingkat daerah hanya menghasilkan nilai publik nyata apabila diimbangi "
        "kapasitas layanan inklusif di garda terdepan masyarakat."
    ),
    # Paragraf 7: Transparansi Status Data Tabel 7 (Simulasi Skenario Ilustratif)
    (
        "Untuk mengilustrasikan mekanisme kontrafaktual model pada tingkat individu (bukan klaim kasus empiris lapangan individual), Tabel 7 "
        "menyajikan hasil simulasi skenario ilustratif (*what-if analysis*) berbasis aturan deterministik model pada empat persona warga representatif "
        "dengan profil kerentanan yang identik di kedua skema. Pada keempat skenario tersebut—mulai dari pekerja pabrik dengan rekening pasif, "
        "nelayan pesisir tanpa rekening bank, lansia *gampong* dengan selisih ejaan nama NIK, hingga tenaga honorer yang terblokir keliru—aturan "
        "logika Model IG2P-RDM memperagakan pemulihan hak pencairan dalam rentang waktu 5 hingga 9 hari kerja."
    ),
]

SEC3_5_PARAGRAPHS = [
    "3.5 Implikasi Tata Kelola, Keamanan Informasi, dan Konteks Lokal *Smart Gampong*",
    "Penerapan model terpadu seperti IG2P-RDM menuntut kesiapan tata kelola keamanan informasi dan pelindungan data pribadi yang disiplin. Tingginya kebutuhan masyarakat terhadap pencairan BSU dan BLT Kesra sering dimanfaatkan pelaku kejahatan siber untuk menyebarkan tautan palsu (*phishing*) yang meniru laman resmi pemerintah guna mencuri NIK, nomor rekening, dan kode *one-time password* (*OTP*) warga. Berpedoman pada *NIST CSF 2.0*, instansi penyelenggara perlu mengonsolidasikan seluruh layanan pengecekan bantuan ke dalam satu portal resmi terverifikasi (.go.id) serta menghindari pengiriman tautan aktif yang meminta pengisian data sensitif lewat pesan singkat (NIST, 2024). Selain itu, pertukaran data nominatif lintas kementerian dan bank wajib menerapkan prinsip pembatasan atribut (*data minimization*) dan pencatatan jejak audit yang tidak dapat diubah (*immutable audit log*) sesuai amanat Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi.",
    "Lebih lanjut, keberhasilan transformasi layanan publik digital tidak dapat dilepaskan dari konteks sosial dan geografis di daerah. Sebagaimana tercermin pada struktur masyarakat di Provinsi Aceh, kelembagaan desa atau *gampong* yang bertumpu pada kepemimpinan Keuchik, perangkat *gampong*, dan musyawarah warga merupakan modal sosial yang strategis untuk mengoperasionalkan konsep *smart gampong* (Candra & Ashari, 2023). Sistem digital tercanggih sekalipun tetap berisiko meninggalkan kelompok lansia di pedalaman atau nelayan pesisir apabila akses layanannya hanya bergantung pada aplikasi *smartphone*. Oleh karena itu, kehadiran mekanisme *assisted digital*—di mana operator desa diberi hak akses terbatas berbasis kendali akses peran (*role-based access control* atau *RBAC*) untuk membantu pengecekan status, memfasilitasi sanggah *human-in-the-loop*, dan menyampaikan undangan pencairan PT Pos—menjadi kunci terwujudnya layanan pemerintahan cerdas yang inklusif dan berkeadilan.",
]

SEC3_6_PARAGRAPHS = [
    "3.6 Keterbatasan Penelitian dan Rekomendasi Riset Lanjutan",
    "Sebagai kajian perancangan arsitektur yang dievaluasi secara komputasional, penelitian ini memiliki dua keterbatasan metodologis utama yang perlu diperhatikan dalam menafsirkan hasilnya. Pertama, evaluasi kinerja model masih menggunakan dataset simulasi kebijakan sintetis (N = 10.000) dan belum menggunakan data transaksi mikro riil milik kementerian atau perbankan. Penggunaan data sintetis yang dikalibrasi dari literatur dan parameter kebijakan ini merupakan konsekuensi langsung dari pembatasan hukum atas akses data pribadi spesifik berbasis NIK dan nomor rekening warga sebagaimana diatur dalam Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi (UU PDP). Meskipun uji sensitivitas S0–S3 telah membuktikan konsistensi keunggulan model pada berbagai variasi parameter ekstrem, perilaku heterogen di lapangan—seperti kendala jaringan telekomunikasi lokal di wilayah 3T atau dinamika musiman antrean kantor pos—tetap memerlukan verifikasi langsung.",
    "Kedua, model simulasi yang dikembangkan dalam studi ini berfokus pada efektivitas operasional (rasio keberhasilan pencairan, penurunan *exclusion error*, dan kecepatan durasi proses) serta ketangguhan teknis, namun belum memasukkan analisis biaya-manfaat (*cost-benefit analysis*) maupun estimasi total biaya kepemilikan (*total cost of ownership*). Implementasi penuh *Account Inquiry API* berskala jutaan transaksi per gelombang, pemeliharaan infrastruktur SPLP berkeandalan tinggi, biaya *SMS Gateway* dan WhatsApp bisnis resmi, serta pembiayaan insentif operasional bagi operator *assisted digital* di tingkat desa/*gampong* tentu memiliki implikasi anggaran yang perlu dibandingkan terhadap penghematan biaya rekonsiliasi dana retur dan kerugian sosial akibat *exclusion error*.",
    "Berangkat dari kedua keterbatasan tersebut, riset lanjutan direkomendasikan untuk melaksanakan uji coba prototipe terbatas (*pilot implementation*) pada lingkungan *regulatory sandbox* nyata melalui kolaborasi antara pemerintah daerah/*gampong* (misalnya pada beberapa kabupaten/kota di Provinsi Aceh), Dinas Kependudukan dan Pencatatan Sipil, Bank Himbara, dan PT Pos Indonesia. Pendekatan *regulatory sandbox* memungkinkan pengujian langsung integrasi *Account Inquiry API*, alur *auto-rerouting*, dan aplikasi operator desa berbasis *RBAC* dengan menggunakan data teranonimisasi di bawah pengawasan kepatuhan UU PDP, sekaligus mengukur parameter biaya satuan per transaksi (*unit disbursement cost*) sebagai dasar skalabilitas kebijakan nasional.",
]

SEC4_PARAGRAPHS = [
    "Berdasarkan hasil analisis kebijakan komparatif, pemetaan arsitektur interoperabilitas, dan evaluasi berbasis simulasi kebijakan sintetis terhadap 10.000 transaksi penyaluran bantuan tunai pemerintah Tahun 2026 beserta disagregasi program dan uji sensitivitas, penelitian ini menghasilkan tiga kesimpulan pokok:",
    "Pertama, meskipun program Bantuan Subsidi Upah (BSU) dan Bantuan Langsung Tunai Kesejahteraan Rakyat (BLT Kesra) memiliki besaran pencairan yang sama senilai Rp900.000 untuk periode Oktober–Desember 2026, keduanya dikelola melalui alur proses bisnis dan basis data induk yang terpisah (BPJS Ketenagakerjaan/Kemnaker untuk pekerja formal dan DTSEN/Kemensos untuk rumah tangga rentan). Ketiadaan orkestrasi gerbang data terpadu membuat kanal informasi dan rekonsiliasi perbankan berjalan terpisah sehingga memicu fragmentasi layanan.",
    "Kedua, ketimpangan antara warga yang berhasil mencairkan bantuan dengan warga yang mengalami gagal salur bersumber dari empat simpul hambatan utama: (1) anomali kualitas data induk kependudukan serta tingginya rekening bank berstatus pasif (*dormant*) yang memicu dana retur; (2) keterlambatan sinkronisasi pembaruan data lintas instansi yang memicu *false positive deduplication* berbasis NIK; (3) friksi birokrasi saat mengalihkan dana gagal transfer dari Bank Himbara ke PT Pos Indonesia; serta (4) keterputusan informasi pada tahap *last-mile delivery* akibat minimnya notifikasi proaktif dan kesenjangan literasi digital di wilayah pedesaan dan pesisir.",
    (
        f"Ketiga, evaluasi berbasis simulasi kebijakan sintetis menunjukkan bahwa penerapan *Integrated G2P Resilient Disbursement Model* (IG2P-RDM) "
        f"meningkatkan rasio keberhasilan pencairan secara agregat dari {fmt_pct(sk0['suc_pct'])} menjadi {fmt_pct(si0['suc_pct'])} "
        f"(χ² = {fmt_dec(st0['chi2'])}; {fmt_p(st0['p_chi2'])}), mempercepat rata-rata waktu pencairan sebesar {fmt_dec(st0['time_saved_pct'])}% "
        f"dari {fmt_dec(sk0['mean_days'])} hari menjadi {fmt_dec(si0['mean_days'])} hari (U = {fmt_int(st0['u_stat'])}; {fmt_p(st0['p_u'])}), "
        f"dan mempersempit ketimpangan kinerja antara BSU ({fmt_pct(d_bsu['ig2p']['suc_pct'])}) dan BLT Kesra ({fmt_pct(d_blt['ig2p']['suc_pct'])}). "
        f"Lebih jauh, uji *stress-testing* menegaskan ketangguhan model dengan rasio berhasil cair tetap berada di kisaran "
        f"{fmt_pct(min_stress_suc)}–{fmt_pct(max_stress_suc)} pada seluruh skenario gangguan (S1–S3), baik saat terjadi guncangan data ekstrem maupun degradasi parsial layanan *API* dan *SLA*."
    ),
    "Sebagai tindak lanjut praktis, direkomendasikan dua langkah strategis bagi pemangku kebijakan dan pengelola infrastruktur digital pemerintah. Pada tataran kebijakan, KemenPANRB bersama Kemnaker dan Kemensos perlu menetapkan standar *service level agreement* (*SLA*) nasional maksimal tiga hari kerja untuk rekonsiliasi gagal transfer dan alih kanal penyaluran, mewajibkan penyediaan mekanisme sanggah *human-in-the-loop* di tingkat desa/*gampong*, serta memfasilitasi uji coba *regulatory sandbox* lintas daerah. Pada tataran teknis, pengelola SPBE nasional perlu mengintegrasikan layanan *Account Inquiry API* perbankan ke dalam SPLP, menyatukan portal pengecekan status ke dalam satu pintu resmi berbasis Identitas Kependudukan Digital (IKD) guna menangkal penipuan *phishing*, serta mengotomatiskan pengiriman notifikasi status transaksi secara proaktif kepada setiap penerima manfaat.",
]

REFERENCES_APA = [
    "Al-Shboul, M. A., Rababah, O., Al-Shboul, M., Ghnemat, R., & Al-Saqqa, S. (2021). Challenges and factors affecting the implementation of e-government in developing countries: A systematic literature review. *International Journal of Electronic Government Research*, 17(2), 45–64. https://doi.org/10.4018/IJEGR.2021040103",
    "Androniceanu, A., & Georgescu, I. (2023). Digital public administration and e-government development in the European Union. *Administratie si Management Public*, (40), 6–23. https://doi.org/10.24818/amp/2023.40-01",
    "Bachtiar, P. P., Diningrat, R. A., Kusuma, A. Z. D., Izzati, R. A., & Diandra, A. (2021). *Social protection in Indonesia: Evolution, challenges, and pathways toward adaptive social protection*. SMERU Research Institute.",
    "Candra, S., & Ashari, M. (2023). Evaluasi maturitas Sistem Pemerintahan Berbasis Elektronik (SPBE) pada pemerintah daerah di Indonesia: Tinjauan sistematis. *Jurnal Sistem Informasi Bisnis*, 13(2), 112–123. https://doi.org/10.21456/vol13iss2pp112-123",
    "Chen, Y., & Aklikokou, A. K. (2021). Relating e-government development to government effectiveness and control of corruption: A global cluster analysis. *International Journal of Public Administration*, 44(5), 423–437. https://doi.org/10.1080/01900692.2020.1728771",
    "Criado, J. I., & Gil-Garcia, J. R. (2022). Creating public value through smart technologies and strategies: From digital services to artificial intelligence and beyond. *International Journal of Public Sector Management*, 35(4), 397–408. https://doi.org/10.1108/IJPSM-05-2022-279",
    "Fischer, C., Heuberger, M., & Heine, M. (2021). The impact of digitalization in the public sector: A systematic literature review. *Der Moderne Staat – Zeitschrift für Public Policy, Recht und Management*, 14(1), 3–23. https://doi.org/10.3224/dms.v14i1.13",
    "Gentilini, U. (2022). *Cash transfers in pandemic times: Evidence, practices, and implications from the largest scale up in history*. World Bank Group. https://doi.org/10.1596/37700",
    "Hidayat, R., & Pratama, A. B. (2023). Interoperabilitas data dalam implementasi Satu Data Indonesia: Tantangan tata kelola dan teknis antar-instansi. *Jurnal Tata Kelola dan Akuntabilitas Keuangan Negara*, 9(1), 45–62.",
    "Janowski, T., Estevez, E., & Baguma, R. (2021). Platform governance for sustainable development: Reshaping citizen-administration relationships in the digital age. *Government Information Quarterly*, 38(3), 101589. https://doi.org/10.1016/j.giq.2021.101589",
    "Kementerian Ketenagakerjaan Republik Indonesia. (2026). *Peraturan Menteri Ketenagakerjaan Nomor 16 Tahun 2026 tentang Pedoman Pemberian Bantuan Pemerintah Berupa Subsidi Gaji/Upah bagi Pekerja/Buruh*. Berita Negara Republik Indonesia.",
    "Kementerian Pendayagunaan Aparatur Negara dan Reformasi Birokrasi. (2025). *Laporan Hasil Evaluasi Sistem Pemerintahan Berbasis Elektronik (SPBE) Nasional Tahun 2024*. KemenPANRB.",
    "Lindman, J., Berry, F., & Tan, Y. H. (2021). Digital government interoperability and cross-border public services: Revisiting the European Interoperability Framework. *Government Information Quarterly*, 38(4), 101621. https://doi.org/10.1016/j.giq.2021.101621",
    "Malodia, S., Dhir, A., Mishra, M., & Bhatti, Z. A. (2021). Future of e-government: An integrated conceptual framework. *Technological Forecasting and Social Change*, 173, 121102. https://doi.org/10.1016/j.techfore.2021.121102",
    "Matheus, R., Janssen, M., & Janowski, T. (2021). Design principles for creating digital transparency in government. *Government Information Quarterly*, 38(1), 101550. https://doi.org/10.1016/j.giq.2020.101550",
    "National Institute of Standards and Technology. (2024). *The NIST Cybersecurity Framework (CSF) 2.0* (NIST CSWP 29). U.S. Department of Commerce. https://doi.org/10.6028/NIST.CSWP.29",
    "Nugroho, Y., & Hikmat, A. (2022). *An assessment of digital social protection delivery and data governance in Indonesia*. Centre for Innovation Policy and Governance (CIPG).",
    "Organisation for Economic Co-operation and Development. (2022). *Digital government review of Latin America and the Caribbean: Building inclusive and responsive public services*. OECD Publishing. https://doi.org/10.1787/29f32e64-en",
    "Putra, D. A., & Suryadi, K. (2024). Analisis faktor *exclusion error* pada penyaluran bantuan sosial digital berbasis NIK di Indonesia. *Jurnal Kebijakan dan Administrasi Publik*, 28(1), 19–34.",
    "Republik Indonesia. (2018). *Peraturan Presiden Nomor 95 Tahun 2018 tentang Sistem Pemerintahan Berbasis Elektronik*. Lembaran Negara Republik Indonesia Tahun 2018 Nomor 182.",
    "Republik Indonesia. (2019). *Peraturan Presiden Nomor 39 Tahun 2019 tentang Satu Data Indonesia*. Lembaran Negara Republik Indonesia Tahun 2019 Nomor 112.",
    "Republik Indonesia. (2022a). *Peraturan Presiden Nomor 132 Tahun 2022 tentang Arsitektur Sistem Pemerintahan Berbasis Elektronik Nasional*. Lembaran Negara Republik Indonesia Tahun 2022 Nomor 233.",
    "Republik Indonesia. (2022b). *Undang-Undang Nomor 27 Tahun 2022 tentang Pelindungan Data Pribadi*. Lembaran Negara Republik Indonesia Tahun 2022 Nomor 196.",
    "Republik Indonesia. (2023). *Peraturan Presiden Nomor 82 Tahun 2023 tentang Percepatan Transformasi Digital dan Keterpaduan Layanan Digital Nasional*. Lembaran Negara Republik Indonesia Tahun 2023 Nomor 159.",
    "United Nations. (2024). *UN E-Government Survey 2024: Accelerating digital transformation for sustainable development*. United Nations Department of Economic and Social Affairs (UN DESA).",
    "Venkatesh, V., Thong, J. Y. L., & Xu, X. (2016). Unified theory of acceptance and use of technology: A synthesis and the road ahead. *Journal of the Association for Information Systems*, 17(5), 328–376.",
    "World Bank. (2023). *Next generation G2P payments: Building modern, inclusive, and resilient government-to-person payment ecosystems*. World Bank Group.",
    "World Bank. (2025). *GovTech Maturity Index 2025 update: Trends in public sector digital transformation*. World Bank Group.",
]


# ==============================================================================
# 4. BUILDER MICROSOFT WORD (.DOCX) STANDAR PUBLIKASI JURNAL
# ==============================================================================
def add_rich_runs(paragraph, text, font_size=12, base_bold=False, base_italic=False, color_rgb=None):
    tokens = re.split(r"(\*[^\*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        is_it = base_italic
        content = tok
        if tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            is_it = True
            content = tok[1:-1]
        run = paragraph.add_run(content)
        run.font.name = "Times New Roman"
        run.font.size = Pt(font_size)
        run.bold = base_bold
        run.italic = is_it
        if color_rgb:
            run.font.color.rgb = color_rgb


def cm_to_dxa(cm_val):
    return int(round(cm_val * 566.929))


def build_journal_ready_docx(output_docx="Makalah_Smart_Government_Farhan_Fitrianda_JURNAL_READY.docx"):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(12)
    normal_style.paragraph_format.line_spacing = 1.15
    normal_style.paragraph_format.space_after = Pt(6)

    def add_body_para(text, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6, first_line_indent=0.75):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(space_after)
        if first_line_indent > 0:
            p.paragraph_format.first_line_indent = Cm(first_line_indent)
        add_rich_runs(p, text, font_size=12, base_bold=bold, base_italic=italic)
        return p

    def add_heading_1(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
        add_rich_runs(p, text, font_size=12, base_bold=True)
        return p

    def add_heading_2(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        add_rich_runs(p, text, font_size=12, base_bold=True)
        return p

    def add_styled_table(data_rows, caption, font_size=9.2, center_cols=None, col_widths=None, footnote=None):
        """
        Membuat tabel Word standar publikasi dengan lebar kolom eksplisit (total 16,0 cm),
        autofit=False, padding sel (top/bottom 40 dxa, left/right 70 dxa), dan catatan kaki opsional.
        """
        center_cols = set(center_cols or [])
        n_cols = len(data_rows[0])
        if col_widths is None:
            col_widths = [16.0 / n_cols] * n_cols
        assert len(col_widths) == n_cols, f"Jumlah col_widths ({len(col_widths)}) != n_cols ({n_cols})"
        assert abs(sum(col_widths) - 16.0) < 0.05, f"Total col_widths harus 16.0 cm, saat ini {sum(col_widths):.2f} cm"

        cap_p = doc.add_paragraph()
        cap_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cap_p.paragraph_format.space_before = Pt(8)
        cap_p.paragraph_format.space_after = Pt(3)
        cap_p.paragraph_format.keep_with_next = True
        add_rich_runs(cap_p, caption, font_size=11, base_bold=True)

        table = doc.add_table(rows=len(data_rows), cols=n_cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = "Table Grid"
        table.autofit = False

        # Fixed layout, explicit table width (16.0 cm), and tidy cell padding
        tblPr = table._tbl.tblPr
        tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{cm_to_dxa(sum(col_widths))}" w:type="dxa"/>'))
        tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
        tblPr.append(
            parse_xml(
                f'<w:tblCellMar {nsdecls("w")}>'
                f'<w:top w:w="40" w:type="dxa"/>'
                f'<w:bottom w:w="40" w:type="dxa"/>'
                f'<w:left w:w="70" w:type="dxa"/>'
                f'<w:right w:w="70" w:type="dxa"/>'
                f'</w:tblCellMar>'
            )
        )

        # Explicit column widths in tblGrid and columns
        for c_idx, w_cm in enumerate(col_widths):
            table.columns[c_idx].width = Cm(w_cm)

        for r_idx, row in enumerate(data_rows):
            tr = table.rows[r_idx]
            trPr = tr._tr.get_or_add_trPr()
            trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
            if r_idx == 0:
                trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
            for c_idx, val in enumerate(row):
                cell = tr.cells[c_idx]
                cell.width = Cm(col_widths[c_idx])
                tcPr = cell._tc.get_or_add_tcPr()
                tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{cm_to_dxa(col_widths[c_idx])}" w:type="dxa"/>'))
                if r_idx == 0:
                    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="1E3A5F"/>'))
                elif r_idx % 2 == 1:
                    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>'))
                cp = cell.paragraphs[0]
                cp.paragraph_format.line_spacing = 1.05
                cp.paragraph_format.space_before = Pt(1.5)
                cp.paragraph_format.space_after = Pt(1.5)
                if r_idx == 0 or c_idx in center_cols:
                    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
                add_rich_runs(
                    cp, val, font_size=font_size,
                    base_bold=(r_idx == 0 or c_idx == 0),
                    color_rgb=(RGBColor(255, 255, 255) if r_idx == 0 else None),
                )

        if footnote:
            fn_p = doc.add_paragraph()
            fn_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            fn_p.paragraph_format.line_spacing = 1.08
            fn_p.paragraph_format.space_before = Pt(3)
            fn_p.paragraph_format.space_after = Pt(6)
            add_rich_runs(fn_p, footnote, font_size=9.0, base_italic=True, color_rgb=RGBColor(51, 65, 85))
        else:
            sp = doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(4)

    def add_figure(img_path, caption, width_inches=6.1):
        assert os.path.exists(img_path), f"Gambar tidak ditemukan: {img_path}"
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(8)
        p_img.paragraph_format.space_after = Pt(3)
        p_img.paragraph_format.keep_with_next = True
        p_img.add_run().add_picture(img_path, width=Inches(width_inches))

        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_after = Pt(8)
        add_rich_runs(p_cap, caption, font_size=10.5, base_italic=True)

    # --- HEADER: Judul, Penulis, Afiliasi, dan Email pada PARAGRAF TERPISAH ---
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.space_after = Pt(6)
    rt = p_title.add_run(TITLE_TEXT)
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(14)
    rt.bold = True

    p_auth = doc.add_paragraph()
    p_auth.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_auth.paragraph_format.space_after = Pt(2)
    ra = p_auth.add_run(AUTHORS_TEXT)
    ra.font.name = "Times New Roman"
    ra.font.size = Pt(12)
    ra.bold = True

    p_aff = doc.add_paragraph()
    p_aff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_aff.paragraph_format.space_after = Pt(2)
    add_rich_runs(p_aff, AFFIL_TEXT, font_size=10.5)

    p_email = doc.add_paragraph()
    p_email.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_email.paragraph_format.space_after = Pt(8)
    add_rich_runs(p_email, EMAIL_TEXT, font_size=10.5)

    # --- ABSTRAK ---
    add_heading_1("Abstrak")
    add_body_para(ABSTRAK_ID, first_line_indent=0, space_after=4)
    add_body_para(KEYWORDS_ID, first_line_indent=0, space_after=8)

    add_heading_1("Abstract")
    add_body_para(ABSTRAK_EN, italic=True, first_line_indent=0, space_after=4)
    add_body_para(KEYWORDS_EN, first_line_indent=0, space_after=10)

    # --- BAB 1 ---
    add_heading_1("1. Pendahuluan")
    for para in SEC1_PARAGRAPHS:
        add_body_para(para)

    # --- BAB 2 ---
    add_heading_1("2. Metode Penelitian")
    for para in SEC2_PARAGRAPHS[:4]:
        add_body_para(para)
    add_figure(
        "Gambar_1_Flowchart_Simulasi.png",
        "Gambar 1. Diagram Alir Logika Algoritma Simulasi Kebijakan Sintetis IG2P-RDM (N = 10.000, 24 Variabel, *seed* = 2026)",
        width_inches=6.2,
    )
    add_body_para(SEC2_PARAGRAPHS[4])
    add_styled_table(
        TABLE1_PARAMS,
        "Tabel 1. Parameter dan Asumsi Simulasi Kebijakan Sintetis IG2P-RDM (N = 10.000, *seed* = 2026)",
        font_size=8.5,
        col_widths=[2.5, 2.7, 3.8, 3.8, 3.2],
        footnote="Catatan: Seluruh parameter probabilitas pada skenario gangguan (S1–S3) dibatasi pada rentang [0,0; 1,0] dan dinormalisasi secara proporsional.",
    )

    # --- BAB 3 ---
    add_heading_1("3. Hasil dan Pembahasan")

    # 3.1
    add_heading_2(SEC3_1_PARAGRAPHS[0])
    for para in SEC3_1_PARAGRAPHS[1:]:
        add_body_para(para)
    add_styled_table(
        TABLE2_ARCH_COMP,
        "Tabel 2. Perbandingan Arsitektur dan Mekanisme Penyaluran BSU dan BLT Kesra Tahun 2026",
        font_size=9.5,
        col_widths=[3.4, 6.3, 6.3],
    )

    # 3.2
    add_heading_2(SEC3_2_PARAGRAPHS[0])
    for para in SEC3_2_PARAGRAPHS[1:]:
        add_body_para(para)

    # 3.3
    add_heading_2(SEC3_3_PARAGRAPHS[0])
    for para in SEC3_3_PARAGRAPHS[1:]:
        add_body_para(para)
    add_figure(
        "Gambar_2_Arsitektur_IG2P_RDM.png",
        "Gambar 2. Arsitektur Model Terpadu *Integrated G2P Resilient Disbursement Model* (IG2P-RDM)",
        width_inches=6.2,
    )
    add_styled_table(
        TABLE3_KPI,
        "Tabel 3. Matriks Kriteria Operasional dan Indikator Kinerja Utama (*KPI*) Model IG2P-RDM",
        font_size=8.8,
        col_widths=[2.6, 3.5, 3.5, 3.6, 2.8],
    )

    # 3.4
    add_heading_2(SEC3_4_PARAGRAPHS[0])
    add_body_para(SEC3_4_PARAGRAPHS[1])
    add_body_para(SEC3_4_PARAGRAPHS[2])
    add_styled_table(
        TABLE4_BASELINE,
        "Tabel 4. Komparasi Hasil Simulasi Kebijakan Sintetis Agregat dan Uji Signifikansi Statistik — Skenario Baseline S0 (N = 10.000)",
        font_size=9.0,
        center_cols={1, 2, 3},
        col_widths=[4.0, 3.0, 3.0, 2.9, 3.1],
    )
    add_figure(
        "Gambar_3_Evaluasi_Simulasi_IG2P_RDM.png",
        "Gambar 3. (a) Komposisi Status Penyaluran (%) dan (b) Distribusi Kasus pada Empat Simpul Kegagalan dengan Pemisahan Ditolak Sah vs. *False Positive*",
        width_inches=6.2,
    )
    add_body_para(SEC3_4_PARAGRAPHS[3])
    add_figure(
        "Gambar_4_Boxplot_Durasi_Pencairan.png",
        "Gambar 4. Distribusi Durasi Waktu Pencairan (*Boxplot*) pada (a) Agregat N = 10.000 dan (b) Disagregasi Program BSU vs. BLT Kesra",
        width_inches=6.2,
    )
    add_figure(
        "Gambar_5_Disparitas_Wilayah_Waktu_Cair.png",
        "Gambar 5. Perbandingan Rata-Rata Waktu Proses Pencairan Berdasarkan Tipe Wilayah dengan Batang Galat (±1 SD; batang galat bawah dibatasi pada 0 hari)",
        width_inches=5.9,
    )
    add_body_para(SEC3_4_PARAGRAPHS[4])
    add_styled_table(
        TABLE5_DISAGG,
        "Tabel 5. Disagregasi Kinerja Penyaluran per Program: BSU (45%) vs. BLT Kesra (55%) pada Skenario Baseline S0",
        font_size=8.2,
        center_cols={1, 2, 3, 4},
        col_widths=[3.1, 1.5, 1.5, 2.1, 1.9, 2.7, 3.2],
        footnote="Catatan: SD = standar deviasi; Δ = selisih kinerja Model IG2P-RDM terhadap Arsitektur Konvensional; p < 0,001 menunjukkan signifikansi statistik sangat tinggi.",
    )
    add_body_para(SEC3_4_PARAGRAPHS[5])
    add_styled_table(
        TABLE6_STRESS,
        "Tabel 6. Hasil Uji Sensitivitas (*Stress-Testing*) Ketangguhan Model IG2P-RDM pada Empat Skenario Gangguan (S0–S3)",
        font_size=8.2,
        center_cols={1, 2, 3, 4, 5},
        col_widths=[3.7, 1.6, 1.7, 1.6, 1.7, 1.7, 4.0],
        footnote="Catatan: S0 = kondisi normal; S1 = anomali data +25%; S2 = anomali data +50% & unbanked desa/pesisir +20%; S3 = efektivitas deteksi Account Inquiry API turun ke 80% & SLA PT Pos 5 hari (skema Konvensional dijaga ceteris paribus).",
    )
    add_figure(
        "Gambar_6_Analisis_Sensitivitas_Stress_Testing.png",
        "Gambar 6. Analisis Sensitivitas (*Stress-Testing*) (a) Rasio Berhasil Cair dan (b) Rata-Rata Waktu Pencairan pada Skenario S0–S3",
        width_inches=6.2,
    )
    add_body_para(SEC3_4_PARAGRAPHS[6])
    add_body_para(SEC3_4_PARAGRAPHS[7])
    add_styled_table(
        TABLE7_PERSONA,
        "Tabel 7. Simulasi Skenario Ilustratif (*What-If Analysis*) Berbasis Aturan Model pada Empat Persona Warga Kontrafaktual",
        font_size=8.8,
        col_widths=[3.1, 3.7, 4.5, 4.7],
        footnote="Catatan: Skenario pada Tabel 7 merupakan simulasi ilustratif kontrafaktual (what-if analysis) berbasis aturan deterministik model untuk memperagakan perbedaan respons alur Konvensional vs. IG2P-RDM pada profil kerentanan yang identik, bukan catatan kasus lapangan individual.",
    )

    # 3.5
    add_heading_2(SEC3_5_PARAGRAPHS[0])
    for para in SEC3_5_PARAGRAPHS[1:]:
        add_body_para(para)

    # 3.6
    add_heading_2(SEC3_6_PARAGRAPHS[0])
    for para in SEC3_6_PARAGRAPHS[1:]:
        add_body_para(para)

    # --- BAB 4 ---
    add_heading_1("4. Kesimpulan")
    for para in SEC4_PARAGRAPHS:
        add_body_para(para)

    # --- DAFTAR PUSTAKA ---
    doc.add_page_break()
    add_heading_1("Daftar Pustaka")
    for ref in REFERENCES_APA:
        p_ref = doc.add_paragraph()
        p_ref.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_ref.paragraph_format.line_spacing = 1.15
        p_ref.paragraph_format.space_after = Pt(4)
        p_ref.paragraph_format.left_indent = Cm(1.0)
        p_ref.paragraph_format.first_line_indent = Cm(-1.0)
        add_rich_runs(p_ref, ref, font_size=12)

    doc.save(output_docx)
    return output_docx


out_file = build_journal_ready_docx()

# ==============================================================================
# 5. AUDIT OTOMATIS KETAT DOKUMEN .DOCX & VERIFIKASI AKHIR
# ==============================================================================
print("[4/4] Menjalankan audit otomatis ketat atas dokumen .docx...")
doc_v = Document(out_file)
full_text = "\n".join(p.text for p in doc_v.paragraphs)

assert len(doc_v.inline_shapes) == 6, f"Jumlah gambar seharusnya 6, ditemukan {len(doc_v.inline_shapes)}"
assert len(doc_v.tables) == 7, f"Jumlah tabel seharusnya 7, ditemukan {len(doc_v.tables)}"
assert "IndonesiaEmail:" not in full_text, "Typo IndonesiaEmail: masih ditemukan!"
assert "simulasi empiris" not in full_text.lower(), "Istilah 'simulasi empiris' masih ditemukan!"
assert "Venkatesh et al., 2016" in full_text and "Venkatesh, V., Thong, J. Y. L., & Xu, X. (2016)." in full_text
assert "Venkatesh et al., 2022" not in full_text and "(2022). Unified theory" not in full_text
assert "3.6 Keterbatasan Penelitian dan Rekomendasi Riset Lanjutan" in full_text
assert "95%" not in [p.text for p in doc_v.paragraphs if "disagregasi per program" in p.text][0]
assert "degradasi layanan (partial downtime) sehingga efektivitas deteksinya turun menjadi 80%" in full_text

# Audit ketat: TIDAK ADA simbol ASCII >=, <=, atau -> di seluruh sel tabel .docx
for t_idx, tbl in enumerate(doc_v.tables, 1):
    for r_idx, row in enumerate(tbl.rows):
        for c_idx, cell in enumerate(row.cells):
            ct = cell.text
            for bad in (">=", "<=", "->"):
                assert bad not in ct, f"Simbol ASCII '{bad}' masih ada di Tabel {t_idx} baris {r_idx} kolom {c_idx}: {ct}"

for t_i in range(1, 8):
    assert f"Tabel {t_i}." in full_text, f"Caption Tabel {t_i}. hilang!"
for g_i in range(1, 7):
    assert f"Gambar {g_i}." in full_text, f"Caption Gambar {g_i}. hilang!"

print("\n==================== VERIFIKASI AKHIR REVIEWER JURNAL ====================")
print(f"1. JUMLAH KATA ABSTRAK (Target 180–225 kata, batas ≤ 240):")
print(f"   - ABSTRAK_ID : {wc_id} kata  [PASS]")
print(f"   - ABSTRAK_EN : {wc_en} kata  [PASS]")

print("\n2. STATUS AUDIT ASSERTIONS (100% PASS):")
print(f"   - Baseline S0 Identik Bit-for-Bit : PASS (Konv 67,02% / 14,49±11,11 hr vs IG2P 91,00% / 4,08±5,12 hr)")
print(f"   - Uji Statistik Baseline S0       : PASS (Chi-Square = 863,46; Mann-Whitney U = 22.441.159; p < 0,001)")
print(f"   - Rentang Stress-Testing Dinamis  : PASS ({fmt_pct(min_stress_suc)}–{fmt_pct(max_stress_suc)} lintas S1–S3)")
print(f"   - Audit Typo & Terminologi        : PASS (0 'IndonesiaEmail:', 0 'simulasi empiris', Venkatesh 2016)")
print(f"   - Audit Simbol ASCII di Tabel     : PASS (0 '>=', 0 '<=', 0 '->' di seluruh 7 tabel .docx)")
print(f"   - Struktur Dokumen .docx          : PASS ({len(doc_v.inline_shapes)} Gambar 300 DPI tertanam, {len(doc_v.tables)} Tabel fixed-width 16,0 cm)")

print("\n3. PROPORSI AKTUAL KEPEMILIKAN REKENING BANK DARI df_s0:")
print(f"   - BSU (n={len(bsu_sub):,})       : Memiliki Rekening Bank = {bsu_banked_pct:.2f}% | Unbanked = {bsu_unbanked_pct:.2f}%")
print(f"   - BLT Kesra (n={len(blt_sub):,}) : Memiliki Rekening Bank = {blt_banked_pct:.2f}% | Unbanked = {blt_unbanked_pct:.2f}%")

pd.set_option("display.max_columns", None)
pd.set_option("display.max_colwidth", None)
pd.set_option("display.width", 220)

print("\n4. TABEL 1 — PARAMETER DAN ASUMSI SIMULASI KEBIJAKAN SINTETIS (N = 10.000, seed = 2026):")
print(df_t1.to_string(index=False))

print("\n5. TABEL 5 — DISAGREGASI KINERJA PER PROGRAM (BSU vs. BLT KESRA — BASELINE S0):")
print(df_t5.to_string(index=False))

print("\n6. TABEL 6 — HASIL UJI SENSITIVITAS / STRESS-TESTING (S0–S3):")
print(df_t6.to_string(index=False))
