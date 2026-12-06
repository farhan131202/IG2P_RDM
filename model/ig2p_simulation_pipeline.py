"""
Modular Simulation Pipeline for Integrated G2P Resilient Disbursement Model (IG2P-RDM).
Supports Baseline (S0), Stress-Testing Scenarios (S1-S3), Program Disaggregation (BSU vs. BLT Kesra),
and Automatic Parameter & Results Export.
"""

from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats

ROOT_DIR = Path(__file__).resolve().parent.parent
DATASET_DIR = ROOT_DIR / "dataset"


def run_simulation(
    n_samples=10000,
    seed=2026,
    anomaly_multiplier=1.0,
    unbanked_rural_boost=0.0,
    api_effectiveness=None,
    sla_pos_days=None,
):
    """
    Menjalankan simulasi kebijakan sintetis IG2P-RDM vs. Arsitektur Konvensional.

    Catatan Reproduksibilitas:
    Saat dipanggil dengan parameter default (S0 Baseline: n_samples=10000, seed=2026,
    anomaly_multiplier=1.0, unbanked_rural_boost=0.0, api_effectiveness=None, sla_pos_days=None),
    urutan konsumsi PRNG 100% identik dengan fungsi baseline eksisting.
    """
    np.random.seed(seed)
    N = n_samples

    id_transaksi = [f"TXN-2026-{i:05d}" for i in range(1, N + 1)]
    provinces = [
        ("Aceh", "11", 0.14),
        ("Sumatera Utara", "12", 0.10),
        ("DKI Jakarta", "31", 0.08),
        ("Jawa Barat", "32", 0.18),
        ("Jawa Tengah", "33", 0.15),
        ("Jawa Timur", "35", 0.15),
        ("Sulawesi Selatan", "73", 0.07),
        ("Kalimantan Timur", "64", 0.05),
        ("Nusa Tenggara Timur", "53", 0.04),
        ("Papua", "91", 0.04),
    ]
    prov_names = [p[0] for p in provinces]
    prov_codes = {p[0]: p[1] for p in provinces}
    prov_probs = [p[2] for p in provinces]

    provinsi = np.random.choice(prov_names, size=N, p=prov_probs)
    nik_hash = [
        f"{prov_codes[p]}{np.random.randint(10, 99)}********{np.random.randint(1000, 9999)}"
        for p in provinsi
    ]
    skema_arsitektur = np.random.choice(
        ["Konvensional (Agency-Centric)", "Model IG2P-RDM (Citizen-Centric)"],
        size=N,
        p=[0.50, 0.50],
    )
    jenis_program = np.random.choice(["BSU", "BLT Kesra"], size=N, p=[0.45, 0.55])
    nominal_bantuan = np.full(N, 900000)

    tipe_wilayah = []
    for p in provinsi:
        if p == "DKI Jakarta":
            tipe_wilayah.append("Perkotaan")
        elif p in ["Aceh", "Nusa Tenggara Timur", "Papua"]:
            tipe_wilayah.append(
                np.random.choice(
                    ["Perkotaan", "Pedesaan/Gampong", "Pesisir/Kepulauan"],
                    p=[0.25, 0.50, 0.25],
                )
            )
        else:
            tipe_wilayah.append(
                np.random.choice(
                    ["Perkotaan", "Pedesaan/Gampong", "Pesisir/Kepulauan"],
                    p=[0.45, 0.40, 0.15],
                )
            )
    tipe_wilayah = np.array(tipe_wilayah)

    kelompok_penerima, usia = [], []
    for prog in jenis_program:
        if prog == "BSU":
            grp = np.random.choice(
                [
                    "Pekerja Manufaktur",
                    "Pekerja Ritel & Jasa",
                    "Buruh Perkebunan/Agro",
                    "Tenaga Honorer/Kontrak Swasta",
                ],
                p=[0.35, 0.30, 0.20, 0.15],
            )
            age = int(np.clip(np.random.normal(34, 8), 20, 56))
        else:
            grp = np.random.choice(
                [
                    "Keluarga Prasejahtera (Desil 1)",
                    "Keluarga Rentan (Desil 2)",
                    "Nelayan/Petani Kecil",
                    "Lansia Tunggal",
                ],
                p=[0.35, 0.30, 0.20, 0.15],
            )
            age = (
                int(np.random.randint(60, 79))
                if grp == "Lansia Tunggal"
                else int(np.clip(np.random.normal(44, 11), 22, 68))
            )
        kelompok_penerima.append(grp)
        usia.append(age)

    literasi_digital, smartphone = [], []
    for age, wil in zip(usia, tipe_wilayah):
        if age >= 60:
            lit = np.random.choice(["Rendah", "Sedang", "Tinggi"], p=[0.72, 0.23, 0.05])
        elif wil in ["Pedesaan/Gampong", "Pesisir/Kepulauan"]:
            lit = np.random.choice(["Rendah", "Sedang", "Tinggi"], p=[0.42, 0.43, 0.15])
        else:
            lit = np.random.choice(["Rendah", "Sedang", "Tinggi"], p=[0.18, 0.47, 0.35])
        literasi_digital.append(lit)
        if lit == "Rendah":
            smartphone.append(np.random.choice(["Ya", "Tidak"], p=[0.48, 0.52]))
        elif lit == "Sedang":
            smartphone.append(np.random.choice(["Ya", "Tidak"], p=[0.88, 0.12]))
        else:
            smartphone.append(np.random.choice(["Ya", "Tidak"], p=[0.98, 0.02]))

    status_dukcapil, latensi_data, hasil_deduplikasi = [], [], []
    status_rekening, pra_validasi_api, kanal_awal = [], [], []
    status_rerouting, notif_proaktif, assisted_digital = [], [], []
    kanal_sanggah, waktu_proses, status_akhir, akar_penyebab = [], [], [], []
    banks = ["Bank BRI", "Bank BNI", "Bank Mandiri", "Bank BTN"]
    bank_probs = [0.42, 0.25, 0.23, 0.10]

    # Pre-compute scaled probabilities for anomaly_multiplier (strictly clipped to [0.0, 1.0])
    p_duk_anom_ig2p = float(np.clip(0.018 * anomaly_multiplier, 0.0, 1.0))
    p_duk_anom_konv = float(np.clip(0.065 * anomaly_multiplier, 0.0, 1.0))
    p_duk_ig2p = [float(np.clip(1.0 - p_duk_anom_ig2p, 0.0, 1.0)), p_duk_anom_ig2p]
    p_duk_konv = [float(np.clip(1.0 - p_duk_anom_konv, 0.0, 1.0)), p_duk_anom_konv]

    lat_max_ig2p = max(5, int(round(5 * anomaly_multiplier)))
    lat_max_konv = max(22, int(round(22 * anomaly_multiplier)))

    if anomaly_multiplier == 1.0:
        p_dedup_ig2p = [0.925, 0.065, 0.010]
        p_dedup_konv = [0.880, 0.080, 0.040]
    else:
        p_fp_ig2p = float(np.clip(0.010 * anomaly_multiplier, 0.0, 1.0))
        p_fp_konv = float(np.clip(0.040 * anomaly_multiplier, 0.0, 1.0))
        raw_i = np.clip(np.array([1.0 - 0.065 - p_fp_ig2p, 0.065, p_fp_ig2p]), 0.0, 1.0)
        raw_k = np.clip(np.array([1.0 - 0.080 - p_fp_konv, 0.080, p_fp_konv]), 0.0, 1.0)
        p_dedup_ig2p = (raw_i / raw_i.sum()).tolist()
        p_dedup_konv = (raw_k / raw_k.sum()).tolist()

    # Helper to compute account status probabilities with anomaly scaling and rural unbanked boost
    def get_rek_probs(prog, wil):
        if prog == "BSU":
            base_dorm, base_beda, base_unb = 0.11, 0.06, 0.05
        elif wil == "Perkotaan":
            base_dorm, base_beda, base_unb = 0.10, 0.05, 0.23
        else:
            base_dorm, base_beda, base_unb = 0.09, 0.05, 0.40

        if anomaly_multiplier == 1.0 and unbanked_rural_boost == 0.0:
            base_aktif = round(1.0 - base_dorm - base_beda - base_unb, 10)
            return [base_aktif, base_dorm, base_beda, base_unb]

        dorm = float(np.clip(base_dorm * anomaly_multiplier, 0.0, 1.0))
        beda = float(np.clip(base_beda * anomaly_multiplier, 0.0, 1.0))
        unb = base_unb
        if unbanked_rural_boost > 0.0 and wil in ["Pedesaan/Gampong", "Pesisir/Kepulauan"]:
            # Proportional +20% boost on rural/coastal unbanked proportion, clipped to [0.0, 1.0]
            unb = float(np.clip(base_unb * (1.0 + unbanked_rural_boost), 0.0, 1.0))
        aktif = float(np.clip(1.0 - dorm - beda - unb, 0.0, 1.0))
        arr = np.clip(np.array([aktif, dorm, beda, unb], dtype=float), 0.0, 1.0)
        return (arr / arr.sum()).tolist()

    # SLA shift for PT Pos auto-rerouting when sla_pos_days is overridden (baseline SLA = 3 days)
    sla_delay = 0 if sla_pos_days is None else max(0, int(sla_pos_days) - 3)
    # Dedicated RNG stream for API degradation so Konvensional rows remain strictly ceteris paribus in S3
    api_rng = np.random.RandomState(seed + 777)

    for i in range(N):
        is_ig2p = skema_arsitektur[i] == "Model IG2P-RDM (Citizen-Centric)"
        prog, wil, lit, hp = (
            jenis_program[i],
            tipe_wilayah[i],
            literasi_digital[i],
            smartphone[i],
        )

        # 1. Validasi Dukcapil & Latensi Data
        if is_ig2p:
            duk = np.random.choice(
                ["Padan", "Tidak Padan (Anomali NIK/Nama)"],
                p=p_duk_ig2p,
            )
            lat = int(np.random.randint(1, lat_max_ig2p))
        else:
            duk = np.random.choice(
                ["Padan", "Tidak Padan (Anomali NIK/Nama)"],
                p=p_duk_konv,
            )
            lat = int(np.random.randint(5, lat_max_konv))
        status_dukcapil.append(duk)
        latensi_data.append(lat)

        # 2. Deduplikasi Lintas Instansi via SPLP
        if duk != "Padan":
            dedup = "Tidak Diproses (NIK Belum Padan)"
        else:
            if is_ig2p:
                dedup = np.random.choice(
                    [
                        "Lolos (Tunggal)",
                        "Terindikasi Ganda (Bansos Lain/ASN)",
                        "False Positive Deduplikasi",
                    ],
                    p=p_dedup_ig2p,
                )
            else:
                dedup = np.random.choice(
                    [
                        "Lolos (Tunggal)",
                        "Terindikasi Ganda (Bansos Lain/ASN)",
                        "False Positive Deduplikasi",
                    ],
                    p=p_dedup_konv,
                )
        hasil_deduplikasi.append(dedup)

        # 3. Status Rekening Perbankan
        rek_probs = get_rek_probs(prog, wil)
        rek = np.random.choice(
            [
                "Rekening Himbara Aktif",
                "Rekening Pasif (Dormant)",
                "Nama Rekening Tidak Sesuai KTP",
                "Unbanked (Tanpa Rekening)",
            ],
            p=rek_probs,
        )
        status_rekening.append(rek)

        ch = (
            "PT Pos Indonesia"
            if rek == "Unbanked (Tanpa Rekening)"
            else np.random.choice(banks, p=bank_probs)
        )
        kanal_awal.append(ch)

        # 4. Pra-Validasi Account Inquiry API
        api_detected = True
        if is_ig2p:
            if rek == "Unbanked (Tanpa Rekening)":
                pra_val = "Langsung Jalur Tunai PT Pos"
            elif rek == "Rekening Himbara Aktif":
                pra_val = "Berhasil (Rekening Valid)"
            else:
                if api_effectiveness is not None:
                    api_detected = api_rng.rand() < api_effectiveness
                if api_detected:
                    pra_val = "Terdeteksi Bermasalah Sebelum Transfer"
                else:
                    pra_val = "Gagal Deteksi API (Downtime Parsial)"
        else:
            pra_val = "Tidak Diterapkan (Batch Langsung)"
        pra_validasi_api.append(pra_val)

        # 5. Notifikasi Proaktif & Assisted Digital
        if is_ig2p:
            notif = (
                "Terkirim (WhatsApp/SMS Resmi)"
                if hp == "Ya"
                else "SMS Gateway & Info Perangkat Desa"
            )
            assist = (
                np.random.choice(
                    ["Didampingi Petugas Desa/Gampong", "Tidak Terjangkau Pendampingan"],
                    p=[0.88, 0.12],
                )
                if (lit == "Rendah" or hp == "Tidak")
                else "Mandiri Digital"
            )
        else:
            notif = "Tidak Ada (Cek Mandiri Portal)"
            assist = (
                np.random.choice(
                    ["Didampingi Petugas Desa/Gampong", "Tidak Terjangkau Pendampingan"],
                    p=[0.25, 0.75],
                )
                if (lit == "Rendah" or hp == "Tidak")
                else "Mandiri Digital"
            )
        notif_proaktif.append(notif)
        assisted_digital.append(assist)

        # 6. Evaluasi Outcome Penyaluran
        if duk != "Padan":
            sanggah = (
                "Diajukan & Dipulihkan (Human-in-the-Loop)"
                if (is_ig2p and np.random.rand() < 0.45)
                else "Tidak Diajukan / Buntu"
            )
            if sanggah == "Diajukan & Dipulihkan (Human-in-the-Loop)":
                status_akhir.append("Berhasil Cair (Tunai PT Pos)")
                akar_penyebab.append("N/A - Pencairan Sukses (Dipulihkan Sanggah)")
                waktu_proses.append(int(np.random.randint(7, 13)) + sla_delay)
            else:
                status_akhir.append("Gagal Cair (Anomali Data Induk)")
                akar_penyebab.append("Simpul 1: Anomali Data Induk & Rekening Dormant")
                waktu_proses.append(int(np.random.randint(14, 30)))
            status_rerouting.append("Tidak Diproses")
            kanal_sanggah.append(sanggah)
            continue

        if dedup == "Terindikasi Ganda (Bansos Lain/ASN)":
            status_rerouting.append("Tidak Diproses")
            kanal_sanggah.append("Tidak Perlu (Validasi Duplikasi)")
            status_akhir.append("Ditolak Sistem (Deduplikasi Sah)")
            akar_penyebab.append("Simpul 2: Hambatan Sinkronisasi & Deduplikasi NIK")
            waktu_proses.append(int(np.random.randint(2, 6)))
            continue

        if dedup == "False Positive Deduplikasi":
            if is_ig2p and np.random.rand() < 0.75:
                status_rerouting.append("Langsung PT Pos / Bank Tervalidasi")
                kanal_sanggah.append("Diajukan & Dipulihkan (Human-in-the-Loop)")
                status_akhir.append(
                    "Berhasil Cair (Transfer Bank)"
                    if rek == "Rekening Himbara Aktif"
                    else "Berhasil Cair (Tunai PT Pos)"
                )
                akar_penyebab.append("N/A - Pencairan Sukses (Dipulihkan Sanggah)")
                waktu_proses.append(
                    int(np.random.randint(6, 11))
                    + (0 if rek == "Rekening Himbara Aktif" else sla_delay)
                )
            else:
                status_rerouting.append("Tidak Diproses")
                kanal_sanggah.append("Diajukan Namun Terlambat/Buntu")
                status_akhir.append("Gagal Cair (False Positive Deduplikasi)")
                akar_penyebab.append("Simpul 2: Hambatan Sinkronisasi & Deduplikasi NIK")
                waktu_proses.append(int(np.random.randint(15, 32)))
            continue

        kanal_sanggah.append("Tidak Perlu")
        if rek == "Rekening Himbara Aktif":
            status_rerouting.append("Tidak Perlu (Langsung Bank)")
            status_akhir.append("Berhasil Cair (Transfer Bank)")
            akar_penyebab.append("N/A - Pencairan Sukses")
            waktu_proses.append(
                int(np.random.randint(1, 4)) if is_ig2p else int(np.random.randint(4, 12))
            )
        elif rek == "Unbanked (Tanpa Rekening)":
            status_rerouting.append("Langsung PT Pos (Unbanked)")
            pickup_prob = (
                0.96
                if (is_ig2p and (assist == "Didampingi Petugas Desa/Gampong" or hp == "Ya"))
                else (0.76 if assist == "Didampingi Petugas Desa/Gampong" else 0.62)
            )
            if np.random.rand() < pickup_prob:
                status_akhir.append("Berhasil Cair (Tunai PT Pos)")
                akar_penyebab.append("N/A - Pencairan Sukses")
                waktu_proses.append(
                    int(np.random.randint(3, 8)) + sla_delay
                    if is_ig2p
                    else int(np.random.randint(10, 22))
                )
            else:
                status_akhir.append("Gagal Cair (Exclusion Error / Terlewat Tenggat)")
                akar_penyebab.append(
                    "Simpul 4: Keterputusan Informasi Last-Mile & Literasi Digital"
                )
                waktu_proses.append(int(np.random.randint(25, 45)))
        else:
            # Rekening Pasif (Dormant) atau Nama Tidak Sesuai KTP
            if is_ig2p:
                if api_detected:
                    status_rerouting.append("Auto-Rerouting ke PT Pos (IG2P-RDM)")
                    pickup_prob = (
                        0.94
                        if (assist == "Didampingi Petugas Desa/Gampong" or hp == "Ya")
                        else 0.80
                    )
                    if np.random.rand() < pickup_prob:
                        status_akhir.append("Berhasil Cair (Tunai PT Pos)")
                        akar_penyebab.append("N/A - Pencairan Sukses")
                        waktu_proses.append(int(np.random.randint(4, 9)) + sla_delay)
                    else:
                        status_akhir.append(
                            "Gagal Cair (Exclusion Error / Terlewat Tenggat)"
                        )
                        akar_penyebab.append(
                            "Simpul 4: Keterputusan Informasi Last-Mile & Literasi Digital"
                        )
                        waktu_proses.append(int(np.random.randint(25, 40)))
                else:
                    # Degradasi API (S3): transfer sempat gagal/retur -> sebagian pulih lewat rekonsiliasi lambat
                    # Sinkronisasi persis PRNG stream agar row Konvensional 100% identik (ceteris paribus)
                    _p_pick = 0.94 if (assist == "Didampingi Petugas Desa/Gampong" or hp == "Ya") else 0.80
                    if np.random.rand() < _p_pick:
                        _ = np.random.randint(4, 9)
                    else:
                        _ = np.random.randint(25, 40)
                    if api_rng.rand() < 0.55:
                        status_rerouting.append("Rerouting Tertunda Pasca-Retur (Degradasi API)")
                        status_akhir.append("Berhasil Cair (Tunai PT Pos)")
                        akar_penyebab.append("N/A - Pencairan Sukses")
                        waktu_proses.append(
                            int(api_rng.randint(10 + sla_delay, 18 + sla_delay))
                        )
                    else:
                        status_rerouting.append("Retur Tertahan (Degradasi API)")
                        if api_rng.rand() < 0.65:
                            status_akhir.append("Gagal Cair (Retur Rekening Dormant/Anomali)")
                            akar_penyebab.append(
                                "Simpul 1: Anomali Data Induk & Rekening Dormant"
                            )
                        else:
                            status_akhir.append(
                                "Gagal Cair (Tertahan Rekonsiliasi Alih Kanal)"
                            )
                            akar_penyebab.append(
                                "Simpul 3: Friksi Alih Kanal Bank ke PT Pos"
                            )
                        waktu_proses.append(int(api_rng.randint(22, 38)))
            else:
                if np.random.rand() < 0.28:
                    status_rerouting.append("Dialihkan Lambat ke PT Pos")
                    status_akhir.append("Berhasil Cair (Tunai PT Pos)")
                    akar_penyebab.append("N/A - Pencairan Sukses")
                    waktu_proses.append(int(np.random.randint(18, 35)))
                else:
                    status_rerouting.append("Retur Manual Tertahan (Konvensional)")
                    if np.random.rand() < 0.65:
                        status_akhir.append("Gagal Cair (Retur Rekening Dormant/Anomali)")
                        akar_penyebab.append(
                            "Simpul 1: Anomali Data Induk & Rekening Dormant"
                        )
                    else:
                        status_akhir.append(
                            "Gagal Cair (Tertahan Rekonsiliasi Alih Kanal)"
                        )
                        akar_penyebab.append("Simpul 3: Friksi Alih Kanal Bank ke PT Pos")
                    waktu_proses.append(int(np.random.randint(28, 45)))

    return pd.DataFrame(
        {
            "ID_Transaksi": id_transaksi,
            "NIK_Hash": nik_hash,
            "Jenis_Program": jenis_program,
            "Nominal_Bantuan_IDR": nominal_bantuan,
            "Skema_Arsitektur": skema_arsitektur,
            "Provinsi": provinsi,
            "Tipe_Wilayah": tipe_wilayah,
            "Kelompok_Penerima": kelompok_penerima,
            "Usia": usia,
            "Tingkat_Literasi_Digital": literasi_digital,
            "Kepemilikan_Smartphone": smartphone,
            "Status_Padan_Dukcapil": status_dukcapil,
            "Latensi_Update_Data_Hari": latensi_data,
            "Hasil_Deduplikasi_SPLP": hasil_deduplikasi,
            "Status_Kepemilikan_Rekening": status_rekening,
            "Pra_Validasi_Account_Inquiry": pra_validasi_api,
            "Kanal_Penyaluran_Awal": kanal_awal,
            "Status_Auto_Rerouting_Pos": status_rerouting,
            "Notifikasi_Proaktif_Omnichannel": notif_proaktif,
            "Pendampingan_Assisted_Digital": assisted_digital,
            "Penggunaan_Kanal_Sanggah": kanal_sanggah,
            "Waktu_Proses_Pencairan_Hari": waktu_proses,
            "Status_Akhir_Pencairan": status_akhir,
            "Kategori_Akar_Penyebab": akar_penyebab,
        }
    )


def summarize_dataset(df):
    """Menghitung seluruh metrik agregat & uji signifikansi statistik untuk satu dataset simulasi."""
    konv_label = "Konvensional (Agency-Centric)"
    ig2p_label = "Model IG2P-RDM (Citizen-Centric)"
    suc_statuses = [
        "Berhasil Cair (Transfer Bank)",
        "Berhasil Cair (Tunai PT Pos)",
    ]

    res = {}
    t_suc_map = {}
    for key, label in [("konv", konv_label), ("ig2p", ig2p_label)]:
        sub = df[df["Skema_Arsitektur"] == label]
        n = len(sub)
        bank = int((sub["Status_Akhir_Pencairan"] == "Berhasil Cair (Transfer Bank)").sum())
        pos = int((sub["Status_Akhir_Pencairan"] == "Berhasil Cair (Tunai PT Pos)").sum())
        suc = bank + pos
        ded = int((sub["Status_Akhir_Pencairan"] == "Ditolak Sistem (Deduplikasi Sah)").sum())
        fail = n - suc - ded
        t = sub["Waktu_Proses_Pencairan_Hari"]
        q25, q50, q75 = np.percentile(t, [25, 50, 75])

        # Statistik waktu khusus transaksi berhasil cair (Successful Payouts Only)
        t_suc = sub[sub["Status_Akhir_Pencairan"].isin(suc_statuses)]["Waktu_Proses_Pencairan_Hari"]
        t_suc_map[key] = t_suc
        sq25, sq50, sq75 = np.percentile(t_suc, [25, 50, 75])

        res[key] = {
            "n": n,
            "bank_n": bank,
            "bank_pct": bank / n * 100,
            "pos_n": pos,
            "pos_pct": pos / n * 100,
            "suc_n": suc,
            "suc_pct": suc / n * 100,
            "ded_n": ded,
            "ded_pct": ded / n * 100,
            "fail_n": fail,
            "fail_pct": fail / n * 100,
            "mean_days": float(t.mean()),
            "sd_days": float(t.std(ddof=1)),
            "median_days": float(q50),
            "q25_days": float(q25),
            "q75_days": float(q75),
            "iqr_days": float(q75 - q25),
            # Metrik khusus transaksi berhasil cair (Successful Payouts Only)
            "suc_mean_days": float(t_suc.mean()),
            "suc_sd_days": float(t_suc.std(ddof=1)),
            "suc_median_days": float(sq50),
            "suc_q25_days": float(sq25),
            "suc_q75_days": float(sq75),
            "suc_iqr_days": float(sq75 - sq25),
        }

    # Chi-Square test (Berhasil Cair vs Tidak Berhasil Cair)
    cont_table = [
        [res["konv"]["suc_n"], res["konv"]["n"] - res["konv"]["suc_n"]],
        [res["ig2p"]["suc_n"], res["ig2p"]["n"] - res["ig2p"]["suc_n"]],
    ]
    chi2, p_chi2, dof, _ = stats.chi2_contingency(cont_table)

    # Mann-Whitney U test (Waktu Siklus Penyelesaian Keseluruhan)
    t_konv = df[df["Skema_Arsitektur"] == konv_label]["Waktu_Proses_Pencairan_Hari"]
    t_ig2p = df[df["Skema_Arsitektur"] == ig2p_label]["Waktu_Proses_Pencairan_Hari"]
    u_stat, p_u = stats.mannwhitneyu(t_konv, t_ig2p, alternative="two-sided")

    # Mann-Whitney U test khusus transaksi berhasil cair (Successful Payouts Only)
    u_stat_suc, p_u_suc = stats.mannwhitneyu(t_suc_map["konv"], t_suc_map["ig2p"], alternative="two-sided")

    res["stats"] = {
        "chi2": float(chi2),
        "p_chi2": float(p_chi2),
        "dof": int(dof),
        "u_stat": float(u_stat),
        "p_u": float(p_u),
        "u_stat_suc": float(u_stat_suc),
        "p_u_suc": float(p_u_suc),
        "diff_suc_pp": res["ig2p"]["suc_pct"] - res["konv"]["suc_pct"],
        "fail_reduction_rel_pct": (
            (res["konv"]["fail_pct"] - res["ig2p"]["fail_pct"]) / res["konv"]["fail_pct"] * 100
            if res["konv"]["fail_pct"] > 0
            else 0.0
        ),
        "time_saved_days": res["konv"]["mean_days"] - res["ig2p"]["mean_days"],
        "time_saved_pct": (
            (res["konv"]["mean_days"] - res["ig2p"]["mean_days"]) / res["konv"]["mean_days"] * 100
        ),
        "suc_time_saved_days": res["konv"]["suc_mean_days"] - res["ig2p"]["suc_mean_days"],
        "suc_time_saved_pct": (
            (res["konv"]["suc_mean_days"] - res["ig2p"]["suc_mean_days"]) / res["konv"]["suc_mean_days"] * 100
        ),
    }
    return res


def get_parameter_table():
    """Mengembalikan Tabel Parameter dan Asumsi Simulasi Kebijakan Sintetis (N=10.000, seed=2026)."""
    return [
        [
            "Kategori Variabel",
            "Parameter / Variabel",
            "Skema Konvensional (*Agency-Centric*)",
            "Model IG2P-RDM (*Citizen-Centric*)",
            "Dasar Kalibrasi / Asumsi",
        ],
        [
            "Populasi & Demografi",
            "Ukuran Sampel, *Seed*, & Alokasi Skema",
            "N = 10.000 (*seed* = 2026); pembagian 50:50 (*n* = 5.024)",
            "N = 10.000 (*seed* = 2026); pembagian 50:50 (*n* = 4.976)",
            "Pembangkitan deterministik berimbang untuk validitas komparatif.",
        ],
        [
            "Populasi & Demografi",
            "Proporsi Program & Nominal Bantuan",
            "BSU 45%, BLT Kesra 55%; Rp900.000 (rapel 3 bulan)",
            "BSU 45%, BLT Kesra 55%; Rp900.000 (rapel 3 bulan)",
            "Permenaker No. 16 Tahun 2026 & skema rapel BLT Kesra Desil 1–4 DTSEN (Inpres No. 4/2025).",
        ],
        [
            "Populasi & Demografi",
            "Sebaran 10 Provinsi & Tipe Wilayah",
            "10 provinsi (Aceh 14%, Jabar 18%, Jateng/Jatim 15%, dll.); DKI 100% Kota; Aceh/NTT/Papua 25% Kota, 50% Desa/*Gampong*, 25% Pesisir; lainnya 45%/40%/15%",
            "Identik (sumber populasi acak yang sama)",
            "Representasi keragaman spasial perkotaan, *gampong*, & 3T/pesisir.",
        ],
        [
            "Populasi & Demografi",
            "Usia, Literasi Digital, & Kepemilikan *Smartphone*",
            "Usia BSU N(34,8) [20–56], BLT N(44,11) / Lansia 60–78; Literasi Rendah: Lansia 72%, Desa/Pesisir 42%, Kota 18%; *Smartphone* (Ya): Rendah 48%, Sedang 88%, Tinggi 98%",
            "Identik (sumber populasi acak yang sama)",
            "Profil kesenjangan literasi digital & akses perangkat nasional.",
        ],
        [
            "Simpul 1: Kualitas Data & Rekening",
            "Probabilitas Anomali Padan NIK & Latensi Data Hulu",
            "Tidak Padan: 6,5% (Padan: 93,5%); Latensi pembaruan data hulu: 5–21 hari",
            "Tidak Padan: 1,8% (Padan: 98,2%); Latensi pembaruan data hulu: 1–4 hari",
            "Integrasi *API* Dukcapil *real-time* via SPLP menekan anomali & latensi hulu.",
        ],
        [
            "Simpul 1: Kualitas Data & Rekening",
            "Distribusi Status Rekening Awal (Himbara & *Unbanked*)",
            "BSU: Aktif 78%, *Dormant* 11%, Beda Nama 6%, *Unbanked* 5%; BLT Kota: 62%/10%/5%/23%; BLT Desa/Pesisir: 46%/9%/5%/40%; Bank: BRI 42%, BNI 25%, Mandiri 23%, BTN 10%",
            "Identik pada kondisi awal (sebelum pra-validasi)",
            "Karakteristik inklusi keuangan pekerja formal vs. keluarga rentan.",
        ],
        [
            "Simpul 1: Kualitas Data & Rekening",
            "Pra-Validasi *Account Inquiry API* & Sanggah NIK",
            "Tidak diterapkan (*batch* langsung); Sanggah NIK = 0% (buntu)",
            "Deteksi pra-transfer 100% (S0) / 80% (S3); Pemulihan sanggah NIK *human-in-the-loop* = 45%",
            "Kendali risiko perbankan pra-transfer & loket verifikasi desa/*gampong*.",
        ],
        [
            "Simpul 2: Deduplikasi NIK",
            "Duplikasi Sah & *False Positive Deduplication*",
            "Lolos 88,0%; Ganda Sah 8,0%; *False Positive* 4,0%; Pemulihan sanggah = 0%",
            "Lolos 92,5%; Ganda Sah 6,5%; *False Positive* 1,0%; Pemulihan sanggah = 75%",
            "Selisih ganda sah 1,5% mencerminkan *upstream pre-cleansing* yang menyaring *stale duplicate records* sebelum masuk SPLP.",
        ],
        [
            "Simpul 3: Alih Kanal Bank → Pos",
            "Penanganan Rekening *Dormant* / Beda Nama (Retur Bank)",
            "Dialihkan lambat ke PT Pos: 28%; Retur tertahan: 72% (65% gagal retur Simpul 1, 35% gagal alih kanal Simpul 3)",
            "*Auto-rerouting* otomatis ke PT Pos (*SLA* ≤ 3 hari; S3: 5 hari); Rasio gagal Simpul 3 = 0% (S0)",
            "Otomatisasi gerbang pembayaran & penghapusan rekonsiliasi manual.",
        ],
        [
            "Simpul 4: *Last-Mile Delivery*",
            "Notifikasi Proaktif, *Assisted Digital*, & Pengambilan PT Pos",
            "Notifikasi: Pasif; Pendampingan rentan: 25%; Probabilitas ambil *unbanked*: 76% (didampingi) / 62% (tanpa pendampingan)",
            "Notifikasi: WA/SMS resmi & info desa; Pendampingan rentan: 88%; Probabilitas ambil: 96% (*unbanked*) / 94% (*auto-rerouting*) / 80% (tak terjangkau)",
            "Penerapan *service blueprint* *omnichannel* & peran operator *gampong*.",
        ],
        [
            "Durasi Proses (Hari)",
            "Distribusi Waktu Penyelesaian (*Uniform* Diskrit)",
            "Bank: 4–11 hari; Pos *Unbanked*: 10–21 hari; Pos Alih Lambat: 18–34 hari; Ditolak Sah: 2–5 hari; Gagal Cair: 14–44 hari",
            "Bank: 1–3 hari; Pos *Unbanked*: 3–7 hari; Pos *Auto-Rerouting*: 4–8 hari; Pulih Sanggah: 6–12 hari; Ditolak Sah: 2–5 hari; Gagal: 14–44 hari",
            "Kalibrasi siklus kliring T+1, *SLA* alih kanal 3 hari, & retensi gagal (terpisah dari latensi hulu).",
        ],
    ]


def run_all_scenarios(n_samples=10000, seed=2026):
    """Menjalankan 4 skenario Stress-Testing (S0-S3) dan disagregasi program BSU vs BLT Kesra."""
    scenarios = [
        (
            "S0",
            "S0 — Baseline (Kondisi Normal)",
            dict(
                n_samples=n_samples,
                seed=seed,
                anomaly_multiplier=1.0,
                unbanked_rural_boost=0.0,
                api_effectiveness=None,
                sla_pos_days=None,
            ),
        ),
        (
            "S1",
            "S1 — Moderate Data Shock (+25%)",
            dict(
                n_samples=n_samples,
                seed=seed,
                anomaly_multiplier=1.25,
                unbanked_rural_boost=0.0,
                api_effectiveness=None,
                sla_pos_days=None,
            ),
        ),
        (
            "S2",
            "S2 — Severe Systemic Shock (+50% & *Unbanked* +20% Relatif)",
            dict(
                n_samples=n_samples,
                seed=seed,
                anomaly_multiplier=1.50,
                unbanked_rural_boost=0.20,
                api_effectiveness=None,
                sla_pos_days=None,
            ),
        ),
        (
            "S3",
            "S3 — Infrastructure Friction (API 80%, SLA 5 Hari)",
            dict(
                n_samples=n_samples,
                seed=seed,
                anomaly_multiplier=1.0,
                unbanked_rural_boost=0.0,
                api_effectiveness=0.80,
                sla_pos_days=5,
            ),
        ),
    ]

    datasets = {}
    summaries = {}
    for code, label, kwargs in scenarios:
        df_sc = run_simulation(**kwargs)
        datasets[code] = df_sc
        summaries[code] = {"label": label, "summary": summarize_dataset(df_sc)}

    # Disagregasi Program (BSU vs BLT Kesra) pada S0 Baseline
    df_s0 = datasets["S0"]
    disagg = {}
    for prog in ["BSU", "BLT Kesra"]:
        disagg[prog] = summarize_dataset(df_s0[df_s0["Jenis_Program"] == prog])

    return datasets, summaries, disagg


if __name__ == "__main__":
    datasets, summaries, disagg = run_all_scenarios()

    # Validasi Baseline S0 terhadap CSV eksisting
    df_orig = pd.read_csv(DATASET_DIR / "Dataset_Simulasi_IG2P_RDM_2026_10000.csv")
    assert datasets["S0"].equals(df_orig), "PERINGATAN: Dataset S0 berbeda dari baseline eksisting!"
    print("[VERIFIED] Dataset S0 100% BIT-FOR-BIT IDENTIK dengan Dataset Baseline Eksisting!\n")

    print("=== HASIL STRESS-TESTING (S0 - S3) ===")
    for code in ["S0", "S1", "S2", "S3"]:
        info = summaries[code]
        s = info["summary"]
        print(
            f"{info['label']:52s} | Konv: {s['konv']['suc_pct']:5.2f}% ({s['konv']['mean_days']:5.2f} hr) "
            f"| IG2P: {s['ig2p']['suc_pct']:5.2f}% ({s['ig2p']['mean_days']:4.2f} hr) "
            f"| Diff: +{s['stats']['diff_suc_pp']:5.2f} pp | Red. Gagal: {s['stats']['fail_reduction_rel_pct']:5.2f}%"
        )

    print("\n=== HASIL DISAGREGASI PROGRAM (BSU vs. BLT KESRA — BASELINE S0) ===")
    for prog in ["BSU", "BLT Kesra"]:
        d = disagg[prog]
        print(f"\nProgram: {prog}")
        for k, nm in [("konv", "Konvensional"), ("ig2p", "IG2P-RDM")]:
            v = d[k]
            print(
                f"  {nm:14s} (n={v['n']}): Bank={v['bank_pct']:5.2f}%, Pos={v['pos_pct']:5.2f}%, "
                f"Total Sukses={v['suc_pct']:5.2f}%, Dedup Sah={v['ded_pct']:5.2f}%, Gagal={v['fail_pct']:5.2f}%, "
                f"Mean={v['mean_days']:.2f}±{v['sd_days']:.2f} hr, Med={v['median_days']:.1f} hr (IQR {v['iqr_days']:.1f})"
            )
        st = d["stats"]
        print(f"  Chi2 = {st['chi2']:.2f} (p={st['p_chi2']:.2e}) | Mann-Whitney U = {st['u_stat']:,.0f} (p={st['p_u']:.2e})")
