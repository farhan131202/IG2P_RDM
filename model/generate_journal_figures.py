"""
Publication-Ready Figure Generator (300 DPI) for IG2P-RDM Journal Upgrade.
Synchronized Filenames matching manuscript figure order (Gambar 1 - Gambar 6):
  1. Gambar_1_Flowchart_Simulasi.png (Bab 2 - Logika Algoritma Simulasi)
  2. Gambar_2_Arsitektur_IG2P_RDM.png (Bab 3.3 - Arsitektur 4 Lapis IG2P-RDM)
  3. Gambar_3_Evaluasi_Simulasi_IG2P_RDM.png (Bab 3.4 - Komposisi & 4 Simpul Stacked Bar)
  4. Gambar_4_Boxplot_Durasi_Pencairan.png (Bab 3.4 - Boxplot Agregat & BSU vs BLT Kesra)
  5. Gambar_5_Disparitas_Wilayah_Waktu_Cair.png (Bab 3.4 - Rata-Rata Waktu Wilayah ±1 SD, lower >= 0)
  6. Gambar_6_Analisis_Sensitivitas_Stress_Testing.png (Bab 3.4 - Tren S0-S3)
"""

import sys
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import Polygon, FancyBboxPatch

MODEL_DIR = Path(__file__).resolve().parent
ROOT_DIR = MODEL_DIR.parent
FIG_DIR = ROOT_DIR / "evaluation" / "figures"
if str(MODEL_DIR) not in sys.path:
    sys.path.insert(0, str(MODEL_DIR))

import ig2p_simulation_pipeline as sim

# Consistent publication-ready matplotlib defaults
plt.rcParams["figure.dpi"] = 150
plt.rcParams["savefig.dpi"] = 300
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Arial", "Helvetica"]
plt.rcParams["axes.edgecolor"] = "#CBD5E1"
plt.rcParams["axes.linewidth"] = 0.8

# Consistent color palette
C_IG2P_DARK = "#134E4A"
C_IG2P_TEAL = "#0F766E"
C_IG2P_LIGHT = "#2DD4BF"
C_KONV_AMBER = "#D97706"
C_KONV_SLATE = "#64748B"
C_FAIL_RED = "#DC2626"
C_DEDUP_GRAY = "#94A3B8"
C_NAVY = "#0F172A"
C_TEXT = "#1E293B"


# ==============================================================================
# GAMBAR 1: DIAGRAM ALIR ALGORITMA SIMULASI (Gambar_1_Flowchart_Simulasi.png)
# ==============================================================================
def generate_simulation_flowchart(filename="Gambar_1_Flowchart_Simulasi.png"):
    fig, ax = plt.subplots(figsize=(14.5, 11.2))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    ax.text(
        50, 97.4,
        "DIAGRAM ALIR LOGIKA ALGORITMA SIMULASI KEBIJAKAN SINTETIS IG2P-RDM",
        ha="center", va="center", fontsize=13, fontweight="bold", color=C_NAVY,
    )
    ax.text(
        50, 94.8,
        "Alur Komputasi Reproduksibel (N = 10.000, 24 Variabel, seed = 2026) — Komparasi Konvensional vs. IG2P-RDM & Stress-Testing S0–S3",
        ha="center", va="center", fontsize=9.2, style="italic", color="#475569",
    )

    def draw_terminator(x, y, w, h, title, sub="", bg=C_IG2P_TEAL, edge=C_IG2P_DARK, tc="#FFFFFF"):
        box = FancyBboxPatch(
            (x, y), w, h, boxstyle=f"round,pad=0,rounding_size={h/2}",
            facecolor=bg, edgecolor=edge, linewidth=1.6,
        )
        ax.add_patch(box)
        if sub:
            ax.text(x + w / 2, y + h * 0.66, title, ha="center", va="center", fontsize=8.8, fontweight="bold", color=tc)
            ax.text(x + w / 2, y + h * 0.28, sub, ha="center", va="center", fontsize=7.2, color=tc)
        else:
            ax.text(x + w / 2, y + h / 2, title, ha="center", va="center", fontsize=9.0, fontweight="bold", color=tc)

    def draw_io(x, y, w, h, title, body="", bg="#EFF6FF", edge="#1D4ED8", tc="#1E3A8A", skew=2.2):
        pts = np.array([[x, y], [x + w - skew, y], [x + w, y + h], [x + skew, y + h]])
        ax.add_patch(Polygon(pts, closed=True, facecolor=bg, edgecolor=edge, linewidth=1.4))
        ax.text(x + w / 2, y + h - 0.9, title, ha="center", va="top", fontsize=8.4, fontweight="bold", color=tc)
        if body:
            ax.text(x + w / 2, y + (h - 1.2) / 2, body, ha="center", va="center", fontsize=7.4, color=C_TEXT, linespacing=1.28)

    def draw_process(x, y, w, h, title, body="", bg="#FFFFFF", edge="#1E3A5F", tc="#1E3A5F", lw=1.4, subproc=False):
        box = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.2,rounding_size=0.6", facecolor=bg, edgecolor=edge, linewidth=lw)
        ax.add_patch(box)
        if subproc:
            ax.plot([x + 1.3, x + 1.3], [y - 0.15, y + h + 0.15], color=edge, lw=1.2)
            ax.plot([x + w - 1.3, x + w - 1.3], [y - 0.15, y + h + 0.15], color=edge, lw=1.2)
        ax.text(x + w / 2, y + h - 0.85, title, ha="center", va="top", fontsize=8.3, fontweight="bold", color=tc)
        if body:
            ax.text(x + w / 2, y + (h - 1.2) / 2, body, ha="center", va="center", fontsize=7.3, color="#334155", linespacing=1.26)

    def draw_decision(x, y, w, h, title, bg="#FEF3C7", edge=C_KONV_AMBER, tc="#92400E"):
        pts = np.array([[x + w / 2, y + h], [x + w, y + h / 2], [x + w / 2, y], [x, y + h / 2]])
        ax.add_patch(Polygon(pts, closed=True, facecolor=bg, edgecolor=edge, linewidth=1.5))
        ax.text(x + w / 2, y + h / 2, title, ha="center", va="center", fontsize=7.9, fontweight="bold", color=tc, linespacing=1.2)

    def arrow(x1, y1, x2, y2, color="#334155", lw=1.4):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1), arrowprops=dict(arrowstyle="-|>", lw=lw, color=color, mutation_scale=11))

    def badge(x, y, text, bg="#F8FAFC", edge="#475569", color="#0F172A"):
        ax.text(
            x, y, text, ha="center", va="center", fontsize=7.2, fontweight="bold", color=color,
            bbox=dict(boxstyle="round,pad=0.22", facecolor=bg, edgecolor=edge, lw=0.8),
        )

    lane_konv = FancyBboxPatch(
        (2.5, 22.5), 44.5, 45.8, boxstyle="round,pad=0.4,rounding_size=1.2",
        facecolor="#FFFBEB", edgecolor="#F59E0B", linewidth=1.1, linestyle="--", alpha=0.65,
    )
    ax.add_patch(lane_konv)
    ax.text(3.2, 69.7, "JALUR A: KONVENSIONAL (Agency-Centric, n = 5.024)",
            ha="left", va="center", fontsize=7.8, fontweight="bold", color="#92400E")

    lane_ig2p = FancyBboxPatch(
        (53.0, 22.5), 44.5, 45.8, boxstyle="round,pad=0.4,rounding_size=1.2",
        facecolor="#F0FDFA", edgecolor=C_IG2P_TEAL, linewidth=1.2, linestyle="--", alpha=0.75,
    )
    ax.add_patch(lane_ig2p)
    ax.text(96.8, 69.7, "JALUR B: MODEL IG2P-RDM (Citizen-Centric, n = 4.976)",
            ha="right", va="center", fontsize=7.8, fontweight="bold", color=C_IG2P_DARK)

    draw_terminator(35, 88.2, 30, 4.3, "MULAI: Inisialisasi Simulasi", "Python (NumPy, Pandas, SciPy) | seed = 2026")
    arrow(50, 88.2, 50, 85.4)

    draw_io(
        18, 78.6, 64, 6.6,
        "TAHAP 1 — Pembangkitan Data Sintetis Populasi (N = 10.000, 24 Variabel)",
        "• 10 Provinsi (termasuk Aceh 14%), 3 Tipe Wilayah (Kota, Desa/Gampong, Pesisir), Program BSU (45%) & BLT Kesra (55%)\n"
        "• Atribut Sosio-Demografi: Usia, Literasi Digital, Kepemilikan Smartphone, Status Rekening Awal & Parameter Skenario S0–S3",
        bg="#EFF6FF", edge="#1D4ED8", tc="#1E3A8A",
    )
    arrow(50, 78.6, 50, 76.2)

    draw_decision(37, 70.0, 26, 6.0, "Split Acak 50 : 50\nAlokasi Skema Arsitektur")

    arrow(42.0, 71.85, 42.0, 67.3, color=C_KONV_AMBER, lw=1.6)
    badge(34.5, 73.2, "50% Konvensional", bg="#FEF3C7", edge=C_KONV_AMBER, color="#92400E")

    arrow(58.0, 71.85, 58.0, 67.3, color=C_IG2P_TEAL, lw=1.6)
    badge(65.5, 73.2, "50% IG2P-RDM", bg="#CCFBF1", edge=C_IG2P_TEAL, color=C_IG2P_DARK)

    draw_process(
        5.0, 58.6, 39.5, 8.2,
        "TAHAP 2A — Validasi Dukcapil & Deduplikasi Parsial",
        "• Anomali NIK 6,5% (buntu, sanggah 0%), Latensi 5–21 hari\n"
        "• Deduplikasi batch: Ganda Sah 8,0% | False Positive 4,0% (gagal)\n"
        "• Tidak ada pemulihan human-in-the-loop",
        bg="#FFFFFF", edge="#B45309", tc="#92400E",
    )
    arrow(24.75, 58.4, 24.75, 55.6, color="#92400E")

    draw_process(
        5.0, 47.2, 39.5, 8.0,
        "TAHAP 3A — Transfer Batch Langsung (Tanpa Pra-Validasi API)",
        "• Tidak ada Account Inquiry API sebelum transfer\n"
        "• Rekening Aktif: Transfer Bank (4–11 hari)\n"
        "• Dormant / Beda Nama: Langsung dikirim → Retur Bank",
        bg="#FFFFFF", edge="#B45309", tc="#92400E",
    )
    arrow(24.75, 47.0, 24.75, 44.2, color="#92400E")

    draw_process(
        5.0, 35.8, 39.5, 8.0,
        "TAHAP 4A — Alih Kanal Manual (Bank → PT Pos)",
        "• Hanya 28% retur berhasil dialihkan lambat (18–34 hari)\n"
        "• 72% retur tertahan → Gagal Cair Simpul 1 (65%) & Simpul 3 (35%)\n"
        "• Unbanked: Langsung PT Pos (10–21 hari)",
        bg="#FFFFFF", edge="#B45309", tc="#92400E",
    )
    arrow(24.75, 35.6, 24.75, 32.8, color="#92400E")

    draw_process(
        5.0, 24.5, 39.5, 7.9,
        "TAHAP 5A — Last-Mile Pasif (Cek Portal Mandiri)",
        "• Tanpa notifikasi proaktif; pendampingan desa hanya 25%\n"
        "• Probabilitas pengambilan PT Pos rendah (62%–76%)\n"
        "• Risiko tinggi Exclusion Error / terlewat tenggat (Simpul 4)",
        bg="#FFFFFF", edge="#B45309", tc="#92400E",
    )

    draw_process(
        55.5, 58.6, 39.5, 8.2,
        "TAHAP 2B — Orkestrasi SPLP: Dukcapil & Deduplikasi Real-Time",
        "• Anomali NIK ditekan jadi 1,8% (Latensi 1–4 hari)\n"
        "• Deduplikasi SPLP: Ganda Sah 6,5% | False Positive 1,0%\n"
        "• Kanal Sanggah Human-in-the-Loop pulihkan 45% NIK & 75% FP",
        bg="#FFFFFF", edge=C_IG2P_TEAL, tc=C_IG2P_DARK,
    )
    arrow(75.25, 58.4, 75.25, 55.6, color=C_IG2P_TEAL)

    draw_process(
        55.5, 47.2, 39.5, 8.0,
        "TAHAP 3B — Sub-Proses: Account Inquiry API (Pra-Validasi)",
        "• Cek aktif/dormant/nama rekening sebelum eksekusi transfer\n"
        "• Efektivitas deteksi: 100% (S0–S2) / 80% pada S3 Degradasi\n"
        "• Rekening Aktif → Transfer Himbara cepat (1–3 hari)",
        bg="#EFF6FF", edge="#1D4ED8", tc="#1E3A8A", subproc=True,
    )
    arrow(75.25, 47.0, 75.25, 44.2, color=C_IG2P_TEAL)

    draw_process(
        55.5, 35.8, 39.5, 8.0,
        "TAHAP 4B — Routing Kanal & Auto-Rerouting PT Pos",
        "• Dormant / Beda Nama terdeteksi → Auto-Rerouting otomatis\n"
        "• SLA Alih Kanal ≤ 3 hari kerja (S3: 5 hari); Simpul 3 = 0 kasus\n"
        "• Unbanked → Jalur langsung PT Pos (3–7 hari)",
        bg="#FFFFFF", edge=C_IG2P_TEAL, tc=C_IG2P_DARK,
    )
    arrow(75.25, 35.6, 75.25, 32.8, color=C_IG2P_TEAL)

    draw_process(
        55.5, 24.5, 39.5, 7.9,
        "TAHAP 5B — Last-Mile Omnichannel & Assisted Digital Desa",
        "• Notifikasi proaktif WA/SMS resmi (.go.id) & info Keuchik/Desa\n"
        "• Pendampingan kelompok rentan/lansia naik jadi 88%\n"
        "• Probabilitas pengambilan tunai PT Pos tinggi (94%–96%)",
        bg="#FFFFFF", edge=C_IG2P_TEAL, tc=C_IG2P_DARK,
    )

    ax.plot([24.75, 24.75, 42.0], [24.3, 20.5, 20.5], color="#334155", lw=1.4)
    arrow(42.0, 20.5, 42.0, 18.6, color="#334155", lw=1.4)
    ax.plot([75.25, 75.25, 58.0], [24.3, 20.5, 20.5], color="#334155", lw=1.4)
    arrow(58.0, 20.5, 58.0, 18.6, color="#334155", lw=1.4)

    draw_io(
        14, 11.4, 72, 7.0,
        "TAHAP 6 — Output Status Transaksi, Evaluasi Statistik, & Stress-Testing",
        "• Klasifikasi Akhir: Berhasil Cair (Bank / PT Pos) | Ditolak Sah (Deduplikasi) | Gagal Cair (Simpul 1–4) + Waktu Proses (Hari)\n"
        "• Uji Hipotesis: Chi-Square (Proporsi Sukses) & Mann-Whitney U (Durasi) | Disagregasi BSU vs. BLT Kesra | Uji Sensitivitas S0–S3",
        bg="#ECFDF5", edge=C_IG2P_TEAL, tc=C_IG2P_DARK,
    )
    arrow(50, 11.4, 50, 8.7)

    draw_terminator(36, 4.3, 28, 4.2, "SELESAI: Ekspor Otomatis", "Excel/CSV, Grafik 300 DPI, & Naskah .docx")

    leg_x, leg_y = 2.5, 4.3
    ax.add_patch(FancyBboxPatch((leg_x, leg_y), 30.5, 5.2, boxstyle="round,pad=0.2,rounding_size=0.5",
                                facecolor="#FFFFFF", edgecolor="#CBD5E1", lw=0.9))
    ax.text(leg_x + 1.0, leg_y + 4.3, "Notasi Flowchart:", fontsize=7.0, fontweight="bold", color=C_NAVY)
    ax.add_patch(FancyBboxPatch((leg_x + 1.0, leg_y + 2.4), 2.8, 1.1, boxstyle="round,pad=0,rounding_size=0.55", facecolor=C_IG2P_TEAL, edgecolor=C_IG2P_DARK, lw=0.8))
    ax.text(leg_x + 4.4, leg_y + 2.95, "Mulai / Selesai", fontsize=6.5, va="center", color=C_TEXT)
    ax.add_patch(Polygon(np.array([[leg_x + 1.0, leg_y + 0.7], [leg_x + 3.4, leg_y + 0.7], [leg_x + 3.8, leg_y + 1.8], [leg_x + 1.4, leg_y + 1.8]]), closed=True, facecolor="#EFF6FF", edgecolor="#1D4ED8", lw=0.8))
    ax.text(leg_x + 4.4, leg_y + 1.25, "Input / Output Data", fontsize=6.5, va="center", color=C_TEXT)
    ax.add_patch(FancyBboxPatch((leg_x + 15.8, leg_y + 2.4), 2.8, 1.1, boxstyle="square,pad=0", facecolor="#FFFFFF", edgecolor="#1E3A5F", lw=0.8))
    ax.text(leg_x + 19.2, leg_y + 2.95, "Proses / Modul", fontsize=6.5, va="center", color=C_TEXT)
    ax.add_patch(Polygon(np.array([[leg_x + 17.2, leg_y + 1.85], [leg_x + 18.6, leg_y + 1.25], [leg_x + 17.2, leg_y + 0.65], [leg_x + 15.8, leg_y + 1.25]]), closed=True, facecolor="#FEF3C7", edgecolor=C_KONV_AMBER, lw=0.8))
    ax.text(leg_x + 19.2, leg_y + 1.25, "Keputusan / Split", fontsize=6.5, va="center", color=C_TEXT)

    ax.add_patch(FancyBboxPatch((67.0, 4.3), 30.5, 5.2, boxstyle="round,pad=0.2,rounding_size=0.5",
                                facecolor="#F8FAFC", edgecolor="#94A3B8", lw=0.9))
    ax.text(68.2, 8.5, "Skenario Uji Sensitivitas (Stress-Testing):", fontsize=7.0, fontweight="bold", color=C_NAVY)
    ax.text(68.2, 6.0, "S0: Baseline | S1: Data Shock +25%\nS2: Severe Shock +50% & Unbanked +20% Rel.\nS3: Degradasi API 80% & SLA Pos 5 Hari",
            fontsize=6.5, va="center", color="#334155", linespacing=1.25)

    plt.tight_layout()
    plt.savefig(filename, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"[OK] Saved {filename}")


# ==============================================================================
# GAMBAR 2: ARSITEKTUR MODEL TERPADU (Gambar_2_Arsitektur_IG2P_RDM.png)
# ==============================================================================
def generate_architecture_diagram(filename="Gambar_2_Arsitektur_IG2P_RDM.png"):
    fig, ax = plt.subplots(figsize=(14, 9.5))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    ax.text(50, 97, "ARSITEKTUR MODEL TERPADU: INTEGRATED G2P RESILIENT DISBURSEMENT MODEL (IG2P-RDM)",
            ha="center", va="center", fontsize=12.5, fontweight="bold", color=C_NAVY)
    ax.text(50, 94.3, "Integrasi Interoperabilitas Data (SPLP), Kendali Risiko Perbankan, dan Service Blueprint Citizen-Centric",
            ha="center", va="center", fontsize=9.5, style="italic", color="#475569")

    def draw_box(x, y, w, h, title, body, bg="#FFFFFF", edge=C_IG2P_DARK, title_color=C_IG2P_DARK, lw=1.4):
        box = mpatches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.6,rounding_size=1.2",
                                      facecolor=bg, edgecolor=edge, linewidth=lw)
        ax.add_patch(box)
        ax.text(x + w / 2, y + h - 2.3, title, ha="center", va="top", fontsize=8.8, fontweight="bold", color=title_color)
        ax.text(x + w / 2, y + h / 2 - 1.2, body, ha="center", va="center", fontsize=7.8, color=C_TEXT, linespacing=1.35)

    layer1 = mpatches.FancyBboxPatch((2, 73), 96, 18.5, boxstyle="round,pad=0.5,rounding_size=1.5",
                                     facecolor="#F0FDFA", edgecolor=C_IG2P_TEAL, linewidth=1.2)
    ax.add_patch(layer1)
    ax.text(4, 89.8, "LAPISAN 1: FRONTSTAGE & CITIZEN TOUCHPOINTS (Kriteria 3 — Layanan Berpusat pada Warga)",
            ha="left", va="center", fontsize=8.5, fontweight="bold", color=C_IG2P_DARK)

    draw_box(4, 74.5, 28, 12.5, "Portal Cek Status Tunggal (SSO)",
             "• Satu pintu cek BSU & BLT Kesra\n• Transparansi kode alasan gagal\n• Pelacakan real-time berbasis NIK", bg="#FFFFFF", edge=C_IG2P_TEAL)
    draw_box(36, 74.5, 28, 12.5, "Notifikasi Proaktif Omnichannel",
             "• WhatsApp Resmi (.go.id) & SMS\n• Info pencairan & jadwal PT Pos\n• Peringatan dini validasi rekening", bg="#FFFFFF", edge=C_IG2P_TEAL)
    draw_box(68, 74.5, 28, 12.5, "Loket Assisted Digital Desa/Gampong",
             "• Pendampingan operator desa/keuchik\n• Solusi lansia, pesisir & unbanked\n• Distribusi undangan QR/fisik", bg="#FFFFFF", edge=C_IG2P_TEAL)

    ax.plot([2, 98], [70.2, 70.2], linestyle="--", color=C_FAIL_RED, linewidth=1.5)
    ax.text(50, 70.2, "  LINE OF INTERACTION & VISIBILITY (Titik Friksi Informasi & Kanal Sanggah Warga)  ",
            ha="center", va="center", fontsize=7.8, fontweight="bold", color=C_FAIL_RED,
            bbox=dict(boxstyle="round,pad=0.25", facecolor="#FEF2F2", edgecolor=C_FAIL_RED, lw=0.8))

    layer2 = mpatches.FancyBboxPatch((2, 41.5), 96, 26, boxstyle="round,pad=0.5,rounding_size=1.5",
                                     facecolor="#F8FAFC", edgecolor="#1E3A5F", linewidth=1.2)
    ax.add_patch(layer2)
    ax.text(4, 65.8, "LAPISAN 2: BACKSTAGE ORCHESTRATION & SPLP GATEWAY (Kriteria 1 — Interoperabilitas Lintas Instansi)",
            ha="left", va="center", fontsize=8.5, fontweight="bold", color="#1E3A5F")

    draw_box(6, 55.5, 40, 8.2, "Produsen Data BSU (Kemnaker & BPJS TK)",
             "Daftar pekerja formal aktif, batas upah, & nomor rekening awal", bg="#EFF6FF", edge="#1D4ED8", title_color="#1E3A8A")
    draw_box(54, 55.5, 40, 8.2, "Produsen Data BLT Kesra (Kemensos / DTSEN)",
             "Daftar keluarga prasejahtera/rentan (Desil 1–4) lintas daerah", bg="#EFF6FF", edge="#1D4ED8", title_color="#1E3A8A")

    gw = mpatches.FancyBboxPatch((6, 43), 88, 9.8, boxstyle="round,pad=0.4,rounding_size=1.0",
                                 facecolor="#FFFFFF", edgecolor="#1E3A5F", linewidth=1.3)
    ax.add_patch(gw)
    ax.text(50, 51.3, "GERBANG INTEROPERABILITAS SPLP & SATU DATA INDONESIA (Perpres 39/2019 & Perpres 132/2022)",
            ha="center", va="center", fontsize=8.3, fontweight="bold", color="#1E3A5F")
    ax.text(20, 46.2, "[1] API Dukcapil\nPadan NIK & Status Hidup", ha="center", va="center", fontsize=7.7,
            bbox=dict(boxstyle="round,pad=0.35", facecolor="#F1F5F9", edgecolor="#64748B"))
    ax.text(50, 46.2, "[2] Mesin Deduplikasi\nCross-Check BSU vs Bansos vs ASN", ha="center", va="center", fontsize=7.7,
            bbox=dict(boxstyle="round,pad=0.35", facecolor="#F1F5F9", edgecolor="#64748B"))
    ax.text(80, 46.2, "[3] Account Inquiry API\nDeteksi Aktif vs Dormant Sebelum Transfer", ha="center", va="center", fontsize=7.7,
            bbox=dict(boxstyle="round,pad=0.35", facecolor="#FEF3C7", edgecolor=C_KONV_AMBER))

    ax.annotate("", xy=(26, 53), xytext=(26, 55.3), arrowprops=dict(arrowstyle="->", lw=1.3, color="#1E3A5F"))
    ax.annotate("", xy=(74, 53), xytext=(74, 55.3), arrowprops=dict(arrowstyle="->", lw=1.3, color="#1E3A5F"))

    draw_box(4, 21.5, 41, 14.5, "KANAL UTAMA: BANK HIMBARA (BRI, BNI, Mandiri, BTN)",
             "• Transfer elektronik langsung (First-Pass Yield ≥ 95%)\n• Khusus penerima dengan rekening tervalidasi aktif\n• Rekonsiliasi status transaksi otomatis T+1",
             bg="#FFFFFF", edge=C_IG2P_TEAL, title_color=C_IG2P_DARK)
    draw_box(55, 21.5, 41, 14.5, "KANAL CADANGAN: PT POS INDONESIA / POSPAY",
             "• Menampung warga Unbanked & limpahan Auto-Rerouting\n• Penerbitan undangan QR & verifikasi biometrik/KTP\n• Penyaluran komunitas langsung ke desa/gampong",
             bg="#FFFFFF", edge=C_KONV_AMBER, title_color="#92400E")

    ax.annotate("", xy=(24.5, 36.6), xytext=(24.5, 42.8), arrowprops=dict(arrowstyle="->", lw=1.5, color=C_IG2P_TEAL))
    ax.text(14.5, 39.6, "Rekening Aktif Valid", fontsize=7.5, fontweight="bold", color=C_IG2P_TEAL)
    ax.annotate("", xy=(75.5, 36.6), xytext=(75.5, 42.8), arrowprops=dict(arrowstyle="->", lw=1.5, color=C_KONV_AMBER))
    ax.text(77, 39.6, "Unbanked / Dormant", fontsize=7.5, fontweight="bold", color="#B45309")
    ax.annotate("", xy=(54.5, 28.5), xytext=(45.5, 28.5),
                arrowprops=dict(arrowstyle="->", lw=1.8, color=C_FAIL_RED, connectionstyle="arc3,rad=-0.15"))
    ax.text(50, 31.8, "Auto-Rerouting\n(SLA ≤ 3 Hari)", ha="center", va="center", fontsize=7.3, fontweight="bold", color=C_FAIL_RED)

    ax.annotate("", xy=(18, 74.2), xytext=(18, 67.8), arrowprops=dict(arrowstyle="<->", lw=1.3, color=C_IG2P_TEAL))
    ax.annotate("", xy=(50, 74.2), xytext=(50, 67.8), arrowprops=dict(arrowstyle="->", lw=1.3, color=C_IG2P_TEAL))
    ax.annotate("", xy=(82, 74.2), xytext=(82, 67.8), arrowprops=dict(arrowstyle="<->", lw=1.3, color=C_IG2P_TEAL))

    layer4 = mpatches.FancyBboxPatch((2, 3), 96, 14.5, boxstyle="round,pad=0.5,rounding_size=1.5",
                                     facecolor=C_TEXT, edgecolor=C_NAVY, linewidth=1.4)
    ax.add_patch(layer4)
    ax.text(50, 15.6, "LAPISAN 4: FONDASI KENDALI RISIKO, KEAMANAN, & TATA KELOLA (Kriteria 2 — Guardrails Lintas Lapisan)",
            ha="center", va="center", fontsize=8.5, fontweight="bold", color="#FFFFFF")

    pillars = [
        ("EIF Legal & Privasi", "PKS Lintas Instansi &\nUU 27/2022 Pelindungan Data"),
        ("EIF Semantik & SLA", "Standar Satu Data &\nRekonsiliasi Retur T+1"),
        ("Keamanan Siber (NIST)", "OAuth 2.0, mTLS, Enkripsi,\n& Immutable Audit Log"),
        ("Human-in-the-Loop", "Kanal Sanggah Desa untuk\nPemulihan False Exclusion"),
    ]
    for idx, (ptitle, pbody) in enumerate(pillars):
        px = 4.5 + idx * 23.2
        pbox = mpatches.FancyBboxPatch((px, 4.5), 21.2, 8.8, boxstyle="round,pad=0.3,rounding_size=0.8",
                                       facecolor="#334155", edgecolor="#64748B", linewidth=1.0)
        ax.add_patch(pbox)
        ax.text(px + 10.6, 11.4, ptitle, ha="center", va="center", fontsize=7.8, fontweight="bold", color="#5EEAD4")
        ax.text(px + 10.6, 7.3, pbody, ha="center", va="center", fontsize=7.2, color="#F1F5F9", linespacing=1.3)

    plt.tight_layout()
    plt.savefig(filename, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"[OK] Saved {filename}")


# ==============================================================================
# GAMBAR 3: KOMPOSISI & 4 SIMPUL STACKED BAR (Gambar_3_Evaluasi_Simulasi_IG2P_RDM.png)
# ==============================================================================
def generate_evaluation_simpul_chart(df_s0, filename="Gambar_3_Evaluasi_Simulasi_IG2P_RDM.png"):
    fig, axes = plt.subplots(1, 2, figsize=(14.2, 5.8), gridspec_kw={"width_ratios": [1.0, 1.25]})

    skema_order = ["Konvensional (Agency-Centric)", "Model IG2P-RDM (Citizen-Centric)"]
    short_labels = ["Konvensional\n(Agency-Centric)", "Model IG2P-RDM\n(Citizen-Centric)"]

    ct_chan = pd.crosstab(df_s0["Skema_Arsitektur"], df_s0["Status_Akhir_Pencairan"])
    bank_vals = [ct_chan.loc[s, "Berhasil Cair (Transfer Bank)"] / ct_chan.loc[s].sum() * 100 for s in skema_order]
    pos_vals = [ct_chan.loc[s, "Berhasil Cair (Tunai PT Pos)"] / ct_chan.loc[s].sum() * 100 for s in skema_order]
    dedup_vals = [ct_chan.loc[s, "Ditolak Sistem (Deduplikasi Sah)"] / ct_chan.loc[s].sum() * 100 for s in skema_order]
    fail_vals = [100 - (b + p + d) for b, p, d in zip(bank_vals, pos_vals, dedup_vals)]

    x = np.arange(len(short_labels))
    w = 0.48
    axes[0].bar(x, bank_vals, w, label="Berhasil Cair (Bank Himbara)", color=C_IG2P_TEAL)
    axes[0].bar(x, pos_vals, w, bottom=bank_vals, label="Berhasil Cair (PT Pos / Auto-Rerouting)", color=C_IG2P_LIGHT)
    axes[0].bar(x, dedup_vals, w, bottom=np.array(bank_vals) + np.array(pos_vals), label="Ditolak Sah (Deduplikasi)", color=C_DEDUP_GRAY)
    axes[0].bar(x, fail_vals, w, bottom=np.array(bank_vals) + np.array(pos_vals) + np.array(dedup_vals), label="Gagal Cair / Retur / Exclusion Error", color=C_FAIL_RED)

    for idx in range(len(x)):
        tot_suc = bank_vals[idx] + pos_vals[idx]
        axes[0].text(x[idx], tot_suc / 2, f"Total Sukses:\n{tot_suc:.2f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9.2)
        if fail_vals[idx] >= 5:
            axes[0].text(x[idx], 100 - fail_vals[idx] / 2, f"{fail_vals[idx]:.2f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=8.5)
        else:
            axes[0].annotate(
                f"Gagal: {fail_vals[idx]:.2f}%",
                xy=(x[idx], 100 - fail_vals[idx] / 2), xytext=(x[idx], 105.0),
                ha="center", va="center", fontsize=8.4, fontweight="bold", color=C_FAIL_RED,
                arrowprops=dict(arrowstyle="->", color=C_FAIL_RED, lw=1.1),
            )

    axes[0].set_title("(a) Komposisi Status & Kanal Penyaluran (%)", fontweight="bold", fontsize=11, color=C_NAVY, pad=10)
    axes[0].set_xticks(x)
    axes[0].set_xticklabels(short_labels, fontweight="bold", fontsize=9.2)
    axes[0].set_ylabel("Persentase Transaksi (%)", fontweight="bold")
    axes[0].set_ylim(0, 109)
    axes[0].legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=8.2)
    axes[0].grid(axis="y", linestyle=":", alpha=0.6)

    simpul_keys = [
        "Simpul 1: Anomali Data Induk & Rekening Dormant",
        "Simpul 2: Hambatan Sinkronisasi & Deduplikasi NIK",
        "Simpul 3: Friksi Alih Kanal Bank ke PT Pos",
        "Simpul 4: Keterputusan Informasi Last-Mile & Literasi Digital",
    ]
    simpul_labels = [
        "Simpul 1:\nAnomali Data &\nRekening Dormant",
        "Simpul 2:\nSinkronisasi &\nDeduplikasi NIK",
        "Simpul 3:\nFriksi Alih Kanal\nBank → PT Pos",
        "Simpul 4:\nKeterputusan Info\nLast-Mile",
    ]

    konv_fail_counts, konv_dedup_counts = [], []
    ig2p_fail_counts, ig2p_dedup_counts = [], []

    for sk in simpul_keys:
        sub_k = df_s0[(df_s0["Skema_Arsitektur"] == skema_order[0]) & (df_s0["Kategori_Akar_Penyebab"] == sk)]
        sub_i = df_s0[(df_s0["Skema_Arsitektur"] == skema_order[1]) & (df_s0["Kategori_Akar_Penyebab"] == sk)]

        k_ded = int((sub_k["Status_Akhir_Pencairan"] == "Ditolak Sistem (Deduplikasi Sah)").sum())
        k_fail = len(sub_k) - k_ded
        i_ded = int((sub_i["Status_Akhir_Pencairan"] == "Ditolak Sistem (Deduplikasi Sah)").sum())
        i_fail = len(sub_i) - i_ded

        konv_fail_counts.append(k_fail)
        konv_dedup_counts.append(k_ded)
        ig2p_fail_counts.append(i_fail)
        ig2p_dedup_counts.append(i_ded)

    assert sum(konv_fail_counts) == 1295, f"Konv gagal mismatch: {sum(konv_fail_counts)}"
    assert sum(ig2p_fail_counts) == 148, f"IG2P gagal mismatch: {sum(ig2p_fail_counts)}"
    assert konv_dedup_counts[1] == 362 and konv_fail_counts[1] == 190
    assert ig2p_dedup_counts[1] == 300 and ig2p_fail_counts[1] == 14

    y = np.arange(len(simpul_labels))
    h = 0.36

    axes[1].barh(y - h / 2, konv_fail_counts, h, label="Konvensional — Gagal Cair / False Positive", color=C_KONV_AMBER, edgecolor="#92400E", lw=0.6)
    axes[1].barh(y + h / 2, ig2p_fail_counts, h, label="Model IG2P-RDM — Gagal Cair / False Positive", color=C_IG2P_DARK, edgecolor="#064E3B", lw=0.6)
    axes[1].barh(
        y - h / 2, konv_dedup_counts, h, left=konv_fail_counts,
        label="Ditolak Sah (Deduplikasi Valid — Bukan Gagal)",
        color="#CBD5E1", edgecolor="#475569", hatch="///", lw=0.7,
    )
    axes[1].barh(
        y + h / 2, ig2p_dedup_counts, h, left=ig2p_fail_counts,
        color="#CBD5E1", edgecolor="#475569", hatch="///", lw=0.7,
    )

    for idx in range(len(simpul_labels)):
        kf, kd = konv_fail_counts[idx], konv_dedup_counts[idx]
        if_, id_ = ig2p_fail_counts[idx], ig2p_dedup_counts[idx]

        if kd > 0:
            axes[1].text(kf + kd + 12, y[idx] - h / 2, f"{kf} Gagal + {kd} Sah (Tot: {kf+kd})",
                         va="center", fontsize=7.8, color="#92400E", fontweight="bold")
        else:
            axes[1].text(kf + 12, y[idx] - h / 2, f"{kf:,} Gagal".replace(",", "."), va="center", fontsize=8.2, color="#92400E", fontweight="bold")

        if id_ > 0:
            axes[1].text(if_ + id_ + 12, y[idx] + h / 2, f"{if_} Gagal + {id_} Sah (Tot: {if_+id_})",
                         va="center", fontsize=7.8, color=C_IG2P_DARK, fontweight="bold")
        else:
            axes[1].text(if_ + 12, y[idx] + h / 2, f"{if_:,} Gagal".replace(",", "."), va="center", fontsize=8.2, color=C_IG2P_DARK, fontweight="bold")

    tot_k_str = f"{sum(konv_fail_counts):,}".replace(",", ".")
    tot_i_str = f"{sum(ig2p_fail_counts):,}".replace(",", ".")
    axes[1].text(
        0.98, 0.04,
        "Rekonsiliasi Total Gagal Cair (Excl. Ditolak Sah):\n"
        f"• Konvensional : {' + '.join(map(str, konv_fail_counts))} = {tot_k_str} kasus (25,78%)\n"
        f"• IG2P-RDM     : {' + '.join(map(str, ig2p_fail_counts))} = {tot_i_str} kasus (2,97%)",
        transform=axes[1].transAxes, ha="right", va="bottom", fontsize=7.4, color=C_NAVY,
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#F8FAFC", edgecolor="#94A3B8", lw=0.9, alpha=0.95),
    )

    axes[1].set_title("(b) Distribusi Kasus pada 4 Simpul (Pemisahan Gagal vs. Ditolak Sah)", fontweight="bold", fontsize=10.8, color=C_NAVY, pad=10)
    axes[1].set_yticks(y)
    axes[1].set_yticklabels(simpul_labels, fontsize=8.6, fontweight="bold")
    axes[1].invert_yaxis()
    axes[1].set_xlabel("Jumlah Kasus Transaksi", fontweight="bold")
    axes[1].set_xlim(0, 860)
    axes[1].legend(loc="upper center", bbox_to_anchor=(0.48, -0.14), ncol=1, frameon=False, fontsize=8.2)
    axes[1].grid(axis="x", linestyle=":", alpha=0.6)

    plt.tight_layout()
    plt.savefig(filename, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"[OK] Saved {filename}")


# ==============================================================================
# GAMBAR 4: BOXPLOT DISTRIBUSI WAKTU PENCAIRAN (Gambar_4_Boxplot_Durasi_Pencairan.png)
# ==============================================================================
def generate_duration_boxplot(df_s0, summary_s0, disagg, filename="Gambar_4_Boxplot_Durasi_Pencairan.png"):
    konv_lbl = "Konvensional (Agency-Centric)"
    ig2p_lbl = "Model IG2P-RDM (Citizen-Centric)"

    fig, axes = plt.subplots(1, 2, figsize=(13.8, 5.8), gridspec_kw={"width_ratios": [1.0, 1.35]})

    t_konv = df_s0[df_s0["Skema_Arsitektur"] == konv_lbl]["Waktu_Proses_Pencairan_Hari"].values
    t_ig2p = df_s0[df_s0["Skema_Arsitektur"] == ig2p_lbl]["Waktu_Proses_Pencairan_Hari"].values

    parts = axes[0].violinplot([t_konv, t_ig2p], positions=[0, 1], widths=0.58, showmeans=False, showmedians=False, showextrema=False)
    for idx, pc in enumerate(parts["bodies"]):
        pc.set_facecolor(C_KONV_AMBER if idx == 0 else C_IG2P_TEAL)
        pc.set_alpha(0.20)
        pc.set_edgecolor("none")

    bp = axes[0].boxplot(
        [t_konv, t_ig2p], positions=[0, 1], widths=0.28, patch_artist=True,
        showmeans=True,
        meanprops=dict(marker="D", markerfacecolor="#DC2626", markeredgecolor="#FFFFFF", markersize=6.5),
        medianprops=dict(color="#0F172A", linewidth=2.0),
        flierprops=dict(marker="o", markersize=2.5, alpha=0.25, markeredgecolor="#64748B"),
    )
    for idx, box in enumerate(bp["boxes"]):
        box.set_facecolor("#FDE68A" if idx == 0 else "#99F6E4")
        box.set_edgecolor("#B45309" if idx == 0 else C_IG2P_DARK)
        box.set_linewidth(1.4)

    sk = summary_s0["konv"]
    si = summary_s0["ig2p"]
    st = summary_s0["stats"]

    axes[0].text(
        0, 39.5,
        f"Mean: {sk['mean_days']:.2f} ± {sk['sd_days']:.2f} hari\n"
        f"Median: {sk['median_days']:.1f} hari\n"
        f"IQR: {sk['iqr_days']:.1f} hari ({sk['q25_days']:.0f}–{sk['q75_days']:.0f})",
        ha="center", va="top", fontsize=7.8, color="#78350F", zorder=9,
        bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFFBEB", edgecolor="#F59E0B", lw=0.9),
    )
    axes[0].text(
        1, 39.5,
        f"Mean: {si['mean_days']:.2f} ± {si['sd_days']:.2f} hari\n"
        f"Median: {si['median_days']:.1f} hari\n"
        f"IQR: {si['iqr_days']:.1f} hari ({si['q25_days']:.0f}–{si['q75_days']:.0f})",
        ha="center", va="top", fontsize=7.8, color=C_IG2P_DARK, zorder=9,
        bbox=dict(boxstyle="round,pad=0.3", facecolor="#F0FDFA", edgecolor=C_IG2P_TEAL, lw=0.9),
    )
    u_str_all = f"{st['u_stat']:,.0f}".replace(",", ".")
    axes[0].text(
        0.5, 47.0,
        f"Mann-Whitney U = {u_str_all} (p < 0,001)",
        ha="center", va="center", fontsize=8.4, fontweight="bold", color=C_NAVY, zorder=10,
        bbox=dict(boxstyle="round,pad=0.28", facecolor="#F1F5F9", edgecolor="#64748B", lw=0.9),
    )

    axes[0].set_title("(a) Distribusi Durasi Agregat (N = 10.000)", fontweight="bold", fontsize=11, color=C_NAVY, pad=10)
    axes[0].set_xticks([0, 1])
    axes[0].set_xticklabels(["Konvensional\n(n = 5.024)", "Model IG2P-RDM\n(n = 4.976)"], fontsize=9.0, fontweight="bold")
    axes[0].set_ylabel("Waktu Proses Pencairan (Hari)", fontsize=9.5, fontweight="bold")
    axes[0].set_ylim(-1, 50.5)
    axes[0].grid(axis="y", linestyle=":", alpha=0.6)

    groups = [
        df_s0[(df_s0["Jenis_Program"] == "BSU") & (df_s0["Skema_Arsitektur"] == konv_lbl)]["Waktu_Proses_Pencairan_Hari"].values,
        df_s0[(df_s0["Jenis_Program"] == "BSU") & (df_s0["Skema_Arsitektur"] == ig2p_lbl)]["Waktu_Proses_Pencairan_Hari"].values,
        df_s0[(df_s0["Jenis_Program"] == "BLT Kesra") & (df_s0["Skema_Arsitektur"] == konv_lbl)]["Waktu_Proses_Pencairan_Hari"].values,
        df_s0[(df_s0["Jenis_Program"] == "BLT Kesra") & (df_s0["Skema_Arsitektur"] == ig2p_lbl)]["Waktu_Proses_Pencairan_Hari"].values,
    ]
    positions = [0, 0.85, 2.2, 3.05]

    bp2 = axes[1].boxplot(
        groups, positions=positions, widths=0.45, patch_artist=True,
        showmeans=True,
        meanprops=dict(marker="D", markerfacecolor="#DC2626", markeredgecolor="#FFFFFF", markersize=6.0),
        medianprops=dict(color="#0F172A", linewidth=2.0),
        flierprops=dict(marker="o", markersize=2.3, alpha=0.22, markeredgecolor="#64748B"),
    )
    for idx, box in enumerate(bp2["boxes"]):
        is_konv = idx % 2 == 0
        box.set_facecolor("#FDE68A" if is_konv else "#99F6E4")
        box.set_edgecolor("#B45309" if is_konv else C_IG2P_DARK)
        box.set_linewidth(1.4)

    prog_meta = [
        ("BSU", "konv", 0),
        ("BSU", "ig2p", 0.85),
        ("BLT Kesra", "konv", 2.2),
        ("BLT Kesra", "ig2p", 3.05),
    ]
    for prog, key, xpos in prog_meta:
        m = disagg[prog][key]
        col = "#78350F" if key == "konv" else C_IG2P_DARK
        bgc = "#FFFBEB" if key == "konv" else "#F0FDFA"
        edc = "#F59E0B" if key == "konv" else C_IG2P_TEAL
        axes[1].text(
            xpos, 40.5 if key == "konv" else 31.5,
            f"Mean: {m['mean_days']:.2f} hari\nMed: {m['median_days']:.1f} | IQR: {m['iqr_days']:.1f}",
            ha="center", va="top", fontsize=7.3, color=col, zorder=9,
            bbox=dict(boxstyle="round,pad=0.22", facecolor=bgc, edgecolor=edc, lw=0.8),
        )

    u_str_bsu = f"{disagg['BSU']['stats']['u_stat']:,.0f}".replace(",", ".")
    u_str_blt = f"{disagg['BLT Kesra']['stats']['u_stat']:,.0f}".replace(",", ".")
    axes[1].text(
        0.425, 47.0,
        f"BSU: U = {u_str_bsu} (p < 0,001)",
        ha="center", va="center", fontsize=7.8, fontweight="bold", color=C_NAVY, zorder=10,
        bbox=dict(boxstyle="round,pad=0.22", facecolor="#F1F5F9", edgecolor="#94A3B8", lw=0.8),
    )
    axes[1].text(
        2.625, 47.0,
        f"BLT Kesra: U = {u_str_blt} (p < 0,001)",
        ha="center", va="center", fontsize=7.8, fontweight="bold", color=C_NAVY, zorder=10,
        bbox=dict(boxstyle="round,pad=0.22", facecolor="#F1F5F9", edgecolor="#94A3B8", lw=0.8),
    )

    axes[1].axvline(1.525, color="#CBD5E1", linestyle="--", lw=1.0)
    axes[1].set_title("(b) Disagregasi Distribusi Durasi per Program (BSU vs. BLT Kesra)", fontweight="bold", fontsize=11, color=C_NAVY, pad=10)
    axes[1].set_xticks(positions)
    axes[1].set_xticklabels(
        ["BSU\nKonv.", "BSU\nIG2P-RDM", "BLT Kesra\nKonv.", "BLT Kesra\nIG2P-RDM"],
        fontsize=8.6, fontweight="bold",
    )
    axes[1].set_ylabel("Waktu Proses Pencairan (Hari)", fontsize=9.5, fontweight="bold")
    axes[1].set_ylim(-1, 50.5)
    axes[1].grid(axis="y", linestyle=":", alpha=0.6)

    mean_handle = plt.Line2D([0], [0], marker="D", color="w", label="Mean (Rata-Rata)", markerfacecolor="#DC2626", markersize=7)
    med_handle = plt.Line2D([0], [0], color="#0F172A", lw=2.0, label="Median (P50)")
    konv_patch = mpatches.Patch(facecolor="#FDE68A", edgecolor="#B45309", label="Konvensional (Agency-Centric)")
    ig2p_patch = mpatches.Patch(facecolor="#99F6E4", edgecolor=C_IG2P_DARK, label="Model IG2P-RDM (Citizen-Centric)")
    fig.legend(
        handles=[konv_patch, ig2p_patch, med_handle, mean_handle],
        loc="lower center", bbox_to_anchor=(0.5, -0.05), ncol=4, frameon=False, fontsize=8.8,
    )

    plt.tight_layout()
    plt.savefig(filename, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"[OK] Saved {filename}")


# ==============================================================================
# GAMBAR 5: DISPARITAS WILAYAH + ASYMMETRIC ERROR BARS (Gambar_5_Disparitas_Wilayah_Waktu_Cair.png)
# ==============================================================================
def generate_regional_disparity_chart(df_s0, filename="Gambar_5_Disparitas_Wilayah_Waktu_Cair.png"):
    skema_order = ["Konvensional (Agency-Centric)", "Model IG2P-RDM (Citizen-Centric)"]
    wilayah_order = ["Perkotaan", "Pedesaan/Gampong", "Pesisir/Kepulauan"]

    grp = df_s0.groupby(["Tipe_Wilayah", "Skema_Arsitektur"])["Waktu_Proses_Pencairan_Hari"]
    mean_time = grp.mean().unstack()[skema_order].loc[wilayah_order]
    sd_time = grp.std(ddof=1).unstack()[skema_order].loc[wilayah_order]

    konv_m = mean_time[skema_order[0]].values
    konv_sd = sd_time[skema_order[0]].values
    ig2p_m = mean_time[skema_order[1]].values
    ig2p_sd = sd_time[skema_order[1]].values

    # Asymmetric error bars [lower_clipped, upper_sd] so lower bar strictly >= 0 hari
    konv_err = np.vstack([np.minimum(konv_m, konv_sd), konv_sd])
    ig2p_err = np.vstack([np.minimum(ig2p_m, ig2p_sd), ig2p_sd])
    assert np.all(konv_m - konv_err[0] >= -1e-9) and np.all(ig2p_m - ig2p_err[0] >= -1e-9)

    fig, ax = plt.subplots(figsize=(10.2, 5.4))
    x_w = np.arange(len(wilayah_order))
    w = 0.36

    b1 = ax.bar(
        x_w - w / 2 - 0.02, konv_m, w, yerr=konv_err, capsize=5,
        error_kw=dict(ecolor="#78350F", lw=1.3, capthick=1.3),
        label="Konvensional (Agency-Centric)", color=C_KONV_AMBER, edgecolor="#92400E", lw=0.7,
    )
    b2 = ax.bar(
        x_w + w / 2 + 0.02, ig2p_m, w, yerr=ig2p_err, capsize=5,
        error_kw=dict(ecolor="#064E3B", lw=1.3, capthick=1.3),
        label="Model IG2P-RDM (Citizen-Centric)", color=C_IG2P_DARK, edgecolor="#042F2E", lw=0.7,
    )

    for idx in range(len(wilayah_order)):
        ax.text(
            b1[idx].get_x() + b1[idx].get_width() / 2,
            konv_m[idx] + konv_sd[idx] + 0.65,
            f"{konv_m[idx]:.1f} ± {konv_sd[idx]:.1f} hari",
            ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#92400E",
        )
        ax.text(
            b2[idx].get_x() + b2[idx].get_width() / 2,
            ig2p_m[idx] + ig2p_sd[idx] + 0.65,
            f"{ig2p_m[idx]:.1f} ± {ig2p_sd[idx]:.1f} hari",
            ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=C_IG2P_DARK,
        )

    ax.set_title(
        "Perbandingan Rata-Rata Waktu Proses Pencairan Berdasarkan Tipe Wilayah (N = 10.000, Mean ± 1 SD)",
        fontweight="bold", fontsize=11.0, color=C_NAVY, pad=12,
    )
    ax.set_xticks(x_w)
    ax.set_xticklabels(wilayah_order, fontweight="bold", fontsize=10)
    ax.set_ylabel("Waktu Proses Pencairan (Hari)", fontweight="bold", fontsize=9.5)
    ax.set_ylim(0, 31.5)
    ax.legend(loc="upper right", frameon=True, facecolor="#FFFFFF", edgecolor="#E2E8F0", fontsize=9.0)
    ax.grid(axis="y", linestyle=":", alpha=0.6)

    fig.text(
        0.5, -0.02,
        "Catatan: Batang galat (error bars) menunjukkan ±1 standar deviasi (SD); batang galat bawah dibatasi pada 0 hari (tidak bernilai negatif).",
        ha="center", va="center", fontsize=8.2, style="italic", color="#475569",
    )

    plt.tight_layout()
    plt.savefig(filename, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"[OK] Saved {filename}")


# ==============================================================================
# GAMBAR 6: ANALISIS SENSITIVITAS S0-S3 (Gambar_6_Analisis_Sensitivitas_Stress_Testing.png)
# ==============================================================================
def generate_sensitivity_chart(summaries, filename="Gambar_6_Analisis_Sensitivitas_Stress_Testing.png"):
    codes = ["S0", "S1", "S2", "S3"]
    x_labels = [
        "S0: Baseline\n(Normal)",
        "S1: Data Shock\n(+25%)",
        "S2: Severe Shock\n(+50%, Unb +20%)",
        "S3: Infra Friction\n(API 80%, SLA 5h)",
    ]
    x = np.arange(len(codes))

    konv_suc = [summaries[c]["summary"]["konv"]["suc_pct"] for c in codes]
    ig2p_suc = [summaries[c]["summary"]["ig2p"]["suc_pct"] for c in codes]
    konv_time = [summaries[c]["summary"]["konv"]["mean_days"] for c in codes]
    ig2p_time = [summaries[c]["summary"]["ig2p"]["mean_days"] for c in codes]

    fig, axes = plt.subplots(1, 2, figsize=(13.5, 5.4))

    axes[0].plot(x, ig2p_suc, marker="o", markersize=8, lw=2.6, color=C_IG2P_DARK, label="Model IG2P-RDM (Citizen-Centric)")
    axes[0].plot(x, konv_suc, marker="s", markersize=7.5, lw=2.4, linestyle="--", color=C_KONV_AMBER, label="Konvensional (Agency-Centric)")
    axes[0].fill_between(x, konv_suc, ig2p_suc, color=C_IG2P_LIGHT, alpha=0.14, label="Margin Keunggulan IG2P-RDM")

    for i in range(len(x)):
        axes[0].annotate(
            f"{ig2p_suc[i]:.2f}%", (x[i], ig2p_suc[i]),
            textcoords="offset points", xytext=(0, 10), ha="center",
            fontsize=8.8, fontweight="bold", color=C_IG2P_DARK,
        )
        axes[0].annotate(
            f"{konv_suc[i]:.2f}%", (x[i], konv_suc[i]),
            textcoords="offset points", xytext=(0, -16), ha="center",
            fontsize=8.8, fontweight="bold", color="#92400E",
        )
        mid_y = (ig2p_suc[i] + konv_suc[i]) / 2
        gap = ig2p_suc[i] - konv_suc[i]
        axes[0].text(
            x[i], mid_y, f"+{gap:.1f} pp", ha="center", va="center",
            fontsize=7.8, fontweight="bold", color=C_IG2P_TEAL,
            bbox=dict(boxstyle="round,pad=0.18", facecolor="#FFFFFF", edgecolor="#99F6E4", lw=0.8, alpha=0.9),
        )

    axes[0].set_title("(a) Ketangguhan Rasio Berhasil Cair (%)", fontweight="bold", fontsize=11.2, color=C_NAVY, pad=10)
    axes[0].set_xticks(x)
    axes[0].set_xticklabels(x_labels, fontsize=8.5, fontweight="bold")
    axes[0].set_ylabel("Rasio Berhasil Cair (%)", fontsize=9.5, fontweight="bold")
    axes[0].set_xlim(-0.38, 3.38)
    axes[0].set_ylim(48, 100)
    axes[0].grid(True, linestyle=":", alpha=0.65)
    axes[0].legend(loc="lower left", frameon=True, facecolor="#FFFFFF", edgecolor="#E2E8F0", fontsize=8.2)

    axes[1].plot(x, konv_time, marker="s", markersize=7.5, lw=2.4, linestyle="--", color=C_KONV_AMBER, label="Konvensional (Agency-Centric)")
    axes[1].plot(x, ig2p_time, marker="o", markersize=8, lw=2.6, color=C_IG2P_DARK, label="Model IG2P-RDM (Citizen-Centric)")
    axes[1].fill_between(x, ig2p_time, konv_time, color="#FDE68A", alpha=0.22, label="Penghematan Waktu Proses")

    for i in range(len(x)):
        axes[1].annotate(
            f"{konv_time[i]:.2f} hari", (x[i], konv_time[i]),
            textcoords="offset points", xytext=(0, 10), ha="center",
            fontsize=8.6, fontweight="bold", color="#92400E",
        )
        axes[1].annotate(
            f"{ig2p_time[i]:.2f} hari", (x[i], ig2p_time[i]),
            textcoords="offset points", xytext=(0, -16), ha="center",
            fontsize=8.6, fontweight="bold", color=C_IG2P_DARK,
        )
        mid_t = (konv_time[i] + ig2p_time[i]) / 2
        saved = konv_time[i] - ig2p_time[i]
        axes[1].text(
            x[i], mid_t, f"-{saved:.1f} hari", ha="center", va="center",
            fontsize=7.6, fontweight="bold", color="#B45309",
            bbox=dict(boxstyle="round,pad=0.18", facecolor="#FFFFFF", edgecolor="#FDE68A", lw=0.8, alpha=0.9),
        )

    axes[1].set_title("(b) Tren Rata-Rata Waktu Pencairan (Hari)", fontweight="bold", fontsize=11.2, color=C_NAVY, pad=10)
    axes[1].set_xticks(x)
    axes[1].set_xticklabels(x_labels, fontsize=8.5, fontweight="bold")
    axes[1].set_ylabel("Rata-Rata Waktu Pencairan (Hari)", fontsize=9.5, fontweight="bold")
    axes[1].set_xlim(-0.38, 3.38)
    axes[1].set_ylim(0, 20.5)
    axes[1].grid(True, linestyle=":", alpha=0.65)
    axes[1].legend(loc="upper left", frameon=True, facecolor="#FFFFFF", edgecolor="#E2E8F0", fontsize=8.2)

    fig.suptitle(
        "Analisis Sensitivitas (Stress-Testing) Ketangguhan Model IG2P-RDM pada Skenario S0–S3 (N = 10.000/Skenario)",
        fontsize=12, fontweight="bold", color=C_NAVY, y=1.02,
    )
    plt.tight_layout()
    plt.savefig(filename, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"[OK] Saved {filename}")


def generate_all_figures(datasets=None, summaries=None, disagg=None, output_dir=None):
    if datasets is None or summaries is None or disagg is None:
        datasets, summaries, disagg = sim.run_all_scenarios()

    out_dir = Path(output_dir) if output_dir is not None else FIG_DIR
    out_dir.mkdir(parents=True, exist_ok=True)

    df_s0 = datasets["S0"]
    summary_s0 = summaries["S0"]["summary"]

    generate_simulation_flowchart(str(out_dir / "Gambar_1_Flowchart_Simulasi.png"))
    generate_architecture_diagram(str(out_dir / "Gambar_2_Arsitektur_IG2P_RDM.png"))
    generate_evaluation_simpul_chart(df_s0, str(out_dir / "Gambar_3_Evaluasi_Simulasi_IG2P_RDM.png"))
    generate_duration_boxplot(df_s0, summary_s0, disagg, str(out_dir / "Gambar_4_Boxplot_Durasi_Pencairan.png"))
    generate_regional_disparity_chart(df_s0, str(out_dir / "Gambar_5_Disparitas_Wilayah_Waktu_Cair.png"))
    generate_sensitivity_chart(summaries, str(out_dir / "Gambar_6_Analisis_Sensitivitas_Stress_Testing.png"))
    return datasets, summaries, disagg


if __name__ == "__main__":
    generate_all_figures()
