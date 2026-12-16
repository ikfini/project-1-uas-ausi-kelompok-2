"""Modul 202453029 - Ikfini Khaula Khakiki.
Form audit COBIT 5 untuk PT FinTech Digital Nusantara (dompet digital dan P2P lending).

Data pertanyaan dan perhitungan skor diambil dari kode asli. Antarmuka ipywidgets diganti Streamlit
agar bisa dibuka dari menu utama."""
import base64
import html
import io
from datetime import date

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st

from .util import ambil_store, input_teks, pilih_satu, pilih_skor, tampil_html

# --- KONFIGURASI & DATA PROSES COBIT 5 ---
proses_cobit5 = [
    ('EDM', 'EDM01', 'Evaluasi dan Pengarahan Tata Kelola TI', [
        'Apakah perusahaan memiliki struktur dan komite tata kelola TI dengan tugas serta wewenang yang ditetapkan secara tertulis?',
        'Apakah tujuan strategis TI ditinjau berkala agar tetap selaras dengan target bisnis layanan dompet digital dan P2P lending?',
        'Apakah direksi menerima laporan rutin tentang kinerja TI dan memakainya untuk mengambil keputusan?'
    ]),
    ('EDM', 'EDM02', 'Evaluasi Penyampaian Nilai Investasi TI', [
        'Apakah setiap usulan investasi TI dilengkapi studi kelayakan dan analisis manfaat sebelum disetujui?',
        'Apakah realisasi manfaat investasi TI dibandingkan dengan target yang ditetapkan di awal?',
        'Apakah ada mekanisme untuk menghentikan atau mengubah investasi TI yang tidak memberi nilai sesuai rencana?'
    ]),
    ('EDM', 'EDM03', 'Evaluasi dan Pengarahan Manajemen Risiko TI', [
        'Apakah selera risiko (risk appetite) dan batas toleransi risiko TI sudah ditetapkan dan disetujui manajemen?',
        'Apakah risiko TI terkait data nasabah, seperti kebocoran data dan penipuan transaksi, diidentifikasi dan dicatat dalam register risiko?',
        'Apakah hasil penilaian risiko beserta rencana mitigasinya ditinjau berkala oleh direksi?'
    ]),
    ('EDM', 'EDM04', 'Pengarahan Optimasi Sumber Daya TI', [
        'Apakah kebutuhan infrastruktur, aplikasi, dan SDM TI dihitung berdasarkan proyeksi pertumbuhan pengguna dan volume transaksi?',
        'Apakah penggunaan kapasitas server dan jaringan dipantau agar tidak terjadi kekurangan atau pemborosan sumber daya?',
        'Apakah ada kebijakan alokasi sumber daya yang mendahulukan layanan kritis, seperti pemrosesan transaksi?'
    ]),
    ('EDM', 'EDM05', 'Evaluasi Transparansi dan Pelaporan Kinerja', [
        'Apakah laporan kinerja TI disampaikan berkala kepada pemangku kepentingan internal dan regulator?',
        'Apakah laporan memuat indikator yang terukur, misalnya tingkat ketersediaan layanan dan jumlah insiden keamanan?',
        'Apakah ada pihak yang ditunjuk bertanggung jawab atas keakuratan laporan dan tindak lanjut masukan pemangku kepentingan?'
    ]),
    ('APO', 'APO01', 'Pendefinisian Kebijakan dan Prosedur TI', [
        'Apakah kebijakan dan prosedur TI, termasuk kebijakan keamanan informasi, sudah didokumentasikan dan disahkan manajemen?',
        'Apakah kebijakan tersebut telah disosialisasikan dan mudah diakses seluruh karyawan?',
        'Apakah kebijakan ditinjau dan diperbarui secara berkala atau saat ada perubahan regulasi?'
    ]),
    ('APO', 'APO02', 'Perencanaan Strategi TI', [
        'Apakah perusahaan memiliki rencana strategis TI (roadmap) yang sejalan dengan rencana bisnis jangka panjang?',
        'Apakah rencana strategis diturunkan menjadi rencana taktis dengan target, jadwal, dan penanggung jawab yang jelas?',
        'Apakah capaian rencana strategis TI dievaluasi dan disesuaikan ketika kondisi bisnis atau teknologi berubah?'
    ]),
    ('APO', 'APO03', 'Pengelolaan Arsitektur Sistem Informasi', [
        'Apakah ada dokumen arsitektur yang menggambarkan hubungan antara aplikasi dompet digital, sistem pinjaman, dan basis data nasabah?',
        'Apakah standar teknologi dan integrasi antar sistem (misalnya melalui API) ditetapkan dan dipatuhi?',
        'Apakah dokumen arsitektur dijaga agar tetap sesuai dengan kondisi sistem yang berjalan?'
    ]),
    ('APO', 'APO05', 'Perencanaan Portofolio Investasi TI', [
        'Apakah seluruh program dan proyek TI terdaftar dalam satu portofolio beserta anggarannya?',
        'Apakah prioritas proyek ditentukan dengan kriteria yang jelas, seperti nilai bisnis, risiko, dan kebutuhan kepatuhan?',
        'Apakah portofolio ditinjau berkala untuk menyesuaikan prioritas dengan anggaran yang tersedia?'
    ]),
    ('APO', 'APO07', 'Pengelolaan Sumber Daya Manusia TI', [
        'Apakah kebutuhan jumlah dan kompetensi staf TI direncanakan, termasuk untuk fungsi keamanan informasi?',
        'Apakah tersedia program pelatihan dan sertifikasi berkelanjutan bagi staf TI?',
        'Apakah kinerja staf TI dinilai berkala dan ada rencana pengganti untuk posisi kunci?'
    ]),
    ('BAI', 'BAI01', 'Pengelolaan Proyek Sistem Informasi', [
        'Apakah proyek pengembangan sistem memiliki rencana tertulis yang mencakup ruang lingkup, jadwal, anggaran, dan penanggung jawab?',
        'Apakah kemajuan proyek dipantau dan dilaporkan rutin kepada pemangku kepentingan?',
        'Apakah risiko proyek dikelola dan dilakukan evaluasi setelah proyek selesai?'
    ]),
    ('BAI', 'BAI02', 'Identifikasi Kebutuhan Bisnis', [
        'Apakah kebutuhan bisnis dan kebutuhan pengguna dicatat serta disetujui sebelum pengembangan dimulai?',
        'Apakah kebutuhan keamanan dan kepatuhan regulasi dimasukkan sebagai persyaratan sistem?',
        'Apakah setiap kebutuhan dapat ditelusuri sampai ke hasil pengujiannya?'
    ]),
    ('BAI', 'BAI03', 'Pembangunan dan Pengujian Solusi TI', [
        'Apakah pengembangan solusi mengikuti metodologi dan standar pengodean yang ditetapkan, termasuk pengodean yang aman?',
        'Apakah pengujian dilakukan bertahap (unit, integrasi, UAT, dan uji keamanan) sebelum rilis?',
        'Apakah hasil pengujian didokumentasikan dan temuan diperbaiki sebelum sistem digunakan?'
    ]),
    ('BAI', 'BAI06', 'Pengendalian Perubahan Sistem', [
        'Apakah setiap perubahan pada sistem produksi diajukan melalui permintaan perubahan resmi dan disetujui pihak berwenang?',
        'Apakah perubahan diuji lebih dulu dan memiliki rencana pembatalan (rollback)?',
        'Apakah perubahan darurat dicatat dan ditinjau setelah dilaksanakan?'
    ]),
    ('BAI', 'BAI07', 'Pelaksanaan Transisi dan Pelatihan Pengguna', [
        'Apakah ada rencana transisi dan peluncuran sistem baru, termasuk kriteria kesiapan go-live?',
        'Apakah pengguna dan staf operasional mendapat pelatihan serta panduan sebelum sistem diluncurkan?',
        'Apakah dilakukan peninjauan setelah peluncuran untuk memastikan sistem berjalan sesuai harapan?'
    ]),
    ('DSS', 'DSS01', 'Pengelolaan Operasi Harian Sistem', [
        'Apakah prosedur operasional harian (pencadangan, penjadwalan proses, pemantauan sistem) terdokumentasi dan dijalankan?',
        'Apakah ketersediaan layanan 24/7 dipantau dengan alat pemantau dan peringatan otomatis?',
        'Apakah lingkungan fisik pusat data dikelola dengan baik, misalnya listrik cadangan, pendingin, dan kontrol akses ruangan?'
    ]),
    ('DSS', 'DSS02', 'Penanganan Insiden dan Permintaan Layanan', [
        'Apakah insiden dan permintaan layanan dicatat serta diklasifikasikan berdasarkan tingkat prioritas?',
        'Apakah target waktu respons dan penyelesaian insiden ditetapkan dan dipenuhi?',
        'Apakah insiden keamanan data dieskalasi dan dilaporkan sesuai prosedur?'
    ]),
    ('DSS', 'DSS03', 'Analisis dan Penyelesaian Masalah (Root Cause)', [
        'Apakah masalah yang berulang diidentifikasi dan dicari akar penyebabnya?',
        'Apakah solusi permanen dicatat dalam basis pengetahuan (known error database)?',
        'Apakah efektivitas perbaikan ditinjau untuk memastikan masalah yang sama tidak muncul lagi?'
    ]),
    ('DSS', 'DSS04', 'Pengelolaan Rencana Pemulihan Bencana', [
        'Apakah ada rencana kelangsungan bisnis dan pemulihan bencana (BCP/DRP) yang disahkan, lengkap dengan target RTO dan RPO?',
        'Apakah pencadangan data dilakukan berkala, disimpan di lokasi terpisah, dan pemulihannya diuji?',
        'Apakah simulasi pemulihan bencana dilakukan berkala dan hasilnya ditindaklanjuti?'
    ]),
    ('DSS', 'DSS05', 'Penerapan Kontrol Keamanan Jaringan dan Data', [
        'Apakah hak akses pengguna diberikan sesuai prinsip hak akses minimum, dengan otentikasi berlapis untuk sistem kritis?',
        'Apakah data nasabah dan transaksi dienkripsi saat disimpan maupun saat dikirim?',
        'Apakah jaringan dilindungi firewall dan deteksi intrusi, serta diuji kerentanannya secara rutin?'
    ]),
    ('MEA', 'MEA01', 'Pemantauan dan Evaluasi Kinerja TI', [
        'Apakah indikator kinerja TI (KPI) sudah ditetapkan dan diukur berkala?',
        'Apakah hasil pengukuran dianalisis dan dibandingkan dengan target?',
        'Apakah hasil pemantauan dipakai sebagai dasar perbaikan layanan TI?'
    ]),
    ('MEA', 'MEA02', 'Penilaian Efektivitas Kontrol Internal', [
        'Apakah kontrol internal TI dipetakan terhadap risiko yang ada dan diuji berkala?',
        'Apakah kelemahan kontrol dicatat dan dilaporkan kepada manajemen?',
        'Apakah ada pemisahan tugas antara pihak yang mengembangkan sistem, mengoperasikannya, dan menyetujui transaksi?'
    ]),
    ('MEA', 'MEA03', 'Evaluasi Kepatuhan Terhadap Regulasi Eksternal', [
        'Apakah perusahaan mengidentifikasi regulasi yang berlaku, seperti ketentuan OJK dan UU Pelindungan Data Pribadi?',
        'Apakah kepatuhan terhadap regulasi dinilai berkala dan hasilnya didokumentasikan?',
        'Apakah pelaporan ke regulator dilakukan tepat waktu dan ketidaksesuaian yang ditemukan segera ditangani?'
    ]),
    ('MEA', 'MEA04*', 'Pelaksanaan Audit Independen', [
        'Apakah audit TI independen dijadwalkan dan dilakukan oleh pihak yang tidak terlibat dalam operasional?',
        'Apakah ruang lingkup audit mencakup sistem kritis seperti pemrosesan transaksi dan data nasabah?',
        'Apakah hasil audit dilaporkan secara tertulis kepada direksi?'
    ]),
    ('MEA', 'MEA05*', 'Tindak Lanjut Rekomendasi Audit', [
        'Apakah temuan dan rekomendasi audit dicatat dalam daftar tindak lanjut dengan penanggung jawab dan tenggat waktu?',
        'Apakah progres tindak lanjut dipantau dan dilaporkan berkala?',
        'Apakah temuan yang belum selesai dieskalasi kepada manajemen?'
    ])
]

daftar_pertanyaan = []
for domain, kode, nama, pertanyaan in proses_cobit5:
    for idx, teks in enumerate(pertanyaan, start=1):
        daftar_pertanyaan.append({
            "domain": domain,
            "kode": kode,
            "nama": nama,
            "nomor": idx,
            "pertanyaan": teks
        })


# --- FUNGSI BANTUAN LAPORAN AUDIT ---
def klasifikasi_prioritas(skor_aktual, target):
    gap = max(0.0, round(target - skor_aktual, 2))
    if gap <= 0:
        return "Memenuhi Target", "Sesuai"
    if skor_aktual < 2.5 or gap >= 1.5:
        return "High", "Perlu Perbaikan Segera"
    if skor_aktual < 3.5 or gap >= 0.75:
        return "Medium", "Perlu Perbaikan Terjadwal"
    return "Low", "Perlu Peningkatan"

def interpretasi_skor(skor, target):
    if skor >= target:
        return "Memenuhi Target (Baik & Terkendali)"
    elif skor >= 3.0:
        return "Cukup (Perlu Penyempurnaan Kontrol)"
    elif skor >= 2.0:
        return "Kurang (Penerapan Belum Konsisten)"
    else:
        return "Kritis (Belum Ada Penerapan/Dokumentasi)"

def target_waktu_prioritas(prioritas):
    return {
        "High": "0-30 hari",
        "Medium": "1-6 bulan",
        "Low": "6-12 bulan",
    }.get(prioritas, "-")

def pic_domain(domain):
    return {
        "EDM": "Direksi & Komite Tata Kelola TI",
        "APO": "Manajer Perencanaan & Strategi TI",
        "BAI": "Manajer Pengembangan & Proyek TI",
        "DSS": "Manajer Operasional & Keamanan TI",
        "MEA": "Tim Kepatuhan & Audit Internal TI",
    }.get(domain, "Manajemen TI")

def buat_laporan_html(identitas, rata_domain, df_temuan, exec_summary, kesimpulan_teks, img_base64):
    rows_domain = "".join(
        f"<tr><td><b>{html.escape(str(r['Domain']))}</b></td><td>{r['Rata-rata Skor']:.2f}</td>"
        f"<td>{r['Target']:.2f}</td><td>{r['Gap']:.2f}</td><td>{html.escape(str(r['Keterangan']))}</td></tr>"
        for _, r in rata_domain.iterrows()
    )

    if df_temuan.empty:
        temuan_html = "<p style='color: green;'><b>Seluruh proses TI telah memenuhi target. Tidak ada temuan kritis.</b></p>"
    else:
        temuan_html = ""
        for _, t in df_temuan.iterrows():
            temuan_html += f"""
            <div class="finding">
                <h4>{html.escape(t['Kode Proses'])} — {html.escape(t['Nama Proses'])}
                <span class="badge badge-{t['Prioritas'].lower()}">Prioritas {html.escape(t['Prioritas'])} (Skor {t['Skor Aktual']:.2f})</span></h4>
                <p><b>Masalah &amp; Risiko:</b> {html.escape(t['Ringkasan Masalah'])}</p>
                <p><b>Saran Perbaikan:</b> {html.escape(t['Rekomendasi'])} <i>(PIC: {html.escape(t['PIC'])} | Tenggat: {html.escape(t['Target Waktu'])})</i></p>
            </div>
            """

    return f"""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="UTF-8">
<title>Ringkasan Laporan Audit TI - {html.escape(identitas['organisasi'])}</title>
<style>
    body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 36px; color: #222; line-height: 1.55; max-width: 850px; }}
    h1, h2, h3 {{ color: #1B365D; }}
    table {{ border-collapse: collapse; width: 100%; margin: 12px 0 22px 0; font-size: 13.5px; }}
    th, td {{ border: 1px solid #cbd5e1; padding: 9px 10px; text-align: left; }}
    th {{ background-color: #f1f5f9; }}
    .meta {{ background: #f8fafc; border-left: 4px solid #1B365D; padding: 12px 16px; margin-bottom: 20px; }}
    .finding {{ border: 1px solid #cbd5e1; padding: 12px 16px; border-radius: 6px; margin-bottom: 12px; background: #fff; }}
    .finding h4 {{ margin: 0 0 6px 0; }}
    .finding p {{ margin: 4px 0; font-size: 14px; }}
    .badge {{ padding: 2px 8px; border-radius: 4px; color: #fff; font-size: 12px; margin-left: 6px; }}
    .badge-high {{ background: #d9534f; }}
    .badge-medium {{ background: #f0ad4e; }}
    .badge-low {{ background: #5cb85c; }}
</style>
</head>
<body>
    <h1>RINGKASAN LAPORAN AUDIT TI (COBIT 5)</h1>
    <div class="meta">
        <b>Organisasi:</b> {html.escape(identitas['organisasi'])} | <b>Sistem:</b> {html.escape(identitas['unit'])}<br>
        <b>Auditor:</b> {html.escape(identitas['auditor'])} | <b>Periode:</b> {html.escape(identitas['periode'])} ({html.escape(identitas['tanggal'])})
    </div>

    <h2>1. Ringkasan Eksekutif</h2>
    <p>{html.escape(exec_summary)}</p>

    <h2>2. Capaian per Domain COBIT 5</h2>
    <img src="data:image/png;base64,{img_base64}" style="max-width: 100%; margin-bottom: 14px;" />
    <table>
        <tr><th>Domain</th><th>Skor Aktual</th><th>Target</th><th>Gap</th><th>Penjelasan Status</th></tr>
        {rows_domain}
    </table>

    <h2>3. Sorotan Temuan &amp; Rekomendasi Utama</h2>
    {temuan_html}

    <h2>4. Kesimpulan</h2>
    <p>{html.escape(kesimpulan_teks)}</p>
</body>
</html>"""



def susun_hasil(hasil_evaluasi, identitas):
    """Menghitung semua tabel, narasi, dan grafik laporan (isi diambil dari tampilkan_pertanyaan di kode asli)."""
    target_skor = identitas["target"]
    df_detail = pd.DataFrame(hasil_evaluasi)

    # 1. Ringkasan per Domain
    rata_domain = df_detail.groupby("domain", sort=False)["skor"].mean().reset_index()
    rata_domain.columns = ["Domain", "Rata-rata Skor"]
    rata_domain["Rata-rata Skor"] = rata_domain["Rata-rata Skor"].round(2)
    rata_domain["Target"] = target_skor
    rata_domain["Gap"] = (rata_domain["Target"] - rata_domain["Rata-rata Skor"]).clip(lower=0).round(2)
    rata_domain["Keterangan"] = rata_domain["Rata-rata Skor"].apply(lambda x: interpretasi_skor(x, target_skor))

    # 2. Ringkasan per Proses
    rata_proses = df_detail.groupby(["domain", "kode", "nama"], sort=False)["skor"].mean().reset_index()
    rata_proses.columns = ["Domain", "Kode Proses", "Nama Proses", "Rata-rata Skor"]
    rata_proses["Rata-rata Skor"] = rata_proses["Rata-rata Skor"].round(2)
    rata_proses["Target"] = target_skor
    rata_proses["Gap"] = (rata_proses["Target"] - rata_proses["Rata-rata Skor"]).clip(lower=0).round(2)
    rata_proses[["Prioritas", "Status"]] = rata_proses["Rata-rata Skor"].apply(
        lambda x: pd.Series(klasifikasi_prioritas(x, target_skor))
    )

    # 3. Temuan Ringkas & Mudah Dijelaskan
    temuan_list = []
    urutan_prioritas = {"High": 1, "Medium": 2, "Low": 3}
    proses_bermasalah = rata_proses[rata_proses["Gap"] > 0].copy()
    proses_bermasalah["_rank"] = proses_bermasalah["Prioritas"].map(urutan_prioritas)
    proses_bermasalah = proses_bermasalah.sort_values(by=["_rank", "Gap"], ascending=[True, False])

    for idx_t, (_, row) in enumerate(proses_bermasalah.iterrows(), start=1):
        kode_p = row["Kode Proses"]
        item_rendah = df_detail[(df_detail["kode"] == kode_p) & (df_detail["skor"] < target_skor)]
        nomor_lemah = ", ".join(f"Q{int(r['nomor'])}" for _, r in item_rendah.iterrows())

        temuan_list.append({
            "ID Temuan": f"TM-{idx_t:02d}",
            "Domain": row["Domain"],
            "Kode Proses": kode_p,
            "Nama Proses": row["Nama Proses"],
            "Skor Aktual": round(row["Rata-rata Skor"], 2),
            "Target": target_skor,
            "Gap": round(row["Gap"], 2),
            "Prioritas": row["Prioritas"],
            "Ringkasan Masalah": (
                f"Capaian proses ini masih di bawah target ({row['Rata-rata Skor']:.2f} dari {target_skor:.2f}), "
                f"khususnya pada butir {nomor_lemah}. Hal ini berisiko menimbulkan ketidakkonsistenan kontrol dan potensi gangguan layanan."
            ),
            "Rekomendasi": f"Lengkapi dokumentasi SOP, tunjuk penanggung jawab, dan lakukan evaluasi rutin pada {row['Nama Proses']}.",
            "PIC": pic_domain(row["Domain"]),
            "Target Waktu": target_waktu_prioritas(row["Prioritas"]),
        })

    df_temuan = pd.DataFrame(temuan_list)

    # 4. Narasi Ringkasan Eksekutif & Kesimpulan
    skor_total = round(df_detail["skor"].mean(), 2)
    jml_memenuhi = int((rata_proses["Gap"] <= 0).sum())
    jml_temuan = len(df_temuan)
    jml_high = int((df_temuan["Prioritas"] == "High").sum()) if not df_temuan.empty else 0

    dom_tertinggi = rata_domain.loc[rata_domain["Rata-rata Skor"].idxmax()]
    dom_terendah = rata_domain.loc[rata_domain["Rata-rata Skor"].idxmin()]

    exec_summary_text = (
        f"Secara keseluruhan, tata kelola dan manajemen TI pada {identitas['unit']} ({identitas['organisasi']}) "
        f"memperoleh skor rata-rata {skor_total:.2f} dari target {target_skor:.2f}. "
        f"Dari 25 proses yang diaudit, sebanyak {jml_memenuhi} proses sudah memenuhi target, sedangkan {jml_temuan} proses lainnya masih perlu perbaikan. "
        f"Aspek terkuat berada pada domain {dom_tertinggi['Domain']} ({dom_tertinggi['Rata-rata Skor']:.2f}), "
        f"sementara perhatian utama perlu diarahkan ke domain {dom_terendah['Domain']} ({dom_terendah['Rata-rata Skor']:.2f})."
    )

    if df_temuan.empty:
        kesimpulan_teks = (
            f"Seluruh proses TI pada {identitas['unit']} telah berjalan sesuai standar target ({target_skor:.2f}). "
            f"Manajemen cukup mempertahankan konsistensi kontrol dan melakukan pemantauan berkala."
        )
    else:
        top_3 = ", ".join(df_temuan.head(3)["Kode Proses"].tolist())
        kesimpulan_teks = (
            f"Tata kelola TI perusahaan sudah berjalan cukup baik pada beberapa area, namun masih memiliki {jml_temuan} titik lemah "
            f"({jml_high} di antaranya berprioritas tinggi). Manajemen disarankan segera menindaklanjuti perbaikan pada proses {top_3} "
            f"sesuai jadwal yang direkomendasikan agar risiko operasional dan keamanan data dapat ditekan."
        )

    # 5. Grafik Batang
    plt.ioff()
    fig, ax = plt.subplots(figsize=(7.5, 3.6))
    bars = ax.bar(rata_domain["Domain"], rata_domain["Rata-rata Skor"], color='#3B82F6', edgecolor='#1E3A8A', label='Skor Aktual')
    ax.axhline(target_skor, color='#EF4444', linestyle='--', linewidth=1.8, label=f'Target ({target_skor:.2f})')
    ax.set_ylim(0, 5.3)
    ax.set_ylabel('Skor Rata-rata')
    ax.set_title('Perbandingan Skor Aktual vs Target per Domain', fontweight='bold')
    ax.grid(axis='y', linestyle='--', alpha=0.6)
    ax.legend()
    for bar in bars:
        yval = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, yval + 0.08, f"{yval:.2f}", ha='center', va='bottom', fontweight='bold')

    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight')
    plt.close(fig)
    buf.seek(0)
    img_base64 = base64.b64encode(buf.read()).decode('utf-8')
    grafik_html = f'<img src="data:image/png;base64,{img_base64}" style="max-width: 100%; margin: 10px 0;"/>'

    # Simpan ke cache untuk ekspor
    laporan_html_str = buat_laporan_html(identitas, rata_domain, df_temuan, exec_summary_text, kesimpulan_teks, img_base64)
    data_laporan_cache = {
        "rata_domain": rata_domain,
        "rata_proses": rata_proses,
        "df_temuan": df_temuan,
        "df_detail": df_detail,
        "laporan_html": laporan_html_str
    }
    return {
        "target_skor": target_skor, "skor_total": skor_total, "jml_memenuhi": jml_memenuhi,
        "jml_temuan": jml_temuan, "jml_high": jml_high, "exec_summary_text": exec_summary_text,
        "kesimpulan_teks": kesimpulan_teks, "grafik_html": grafik_html, "rata_domain": rata_domain,
        "df_temuan": df_temuan, "cache": data_laporan_cache,
    }


def buat_rekap_html(identitas, h):
    """Tampilan ringkas laporan (blok rekap_html di kode asli)."""
    target_skor, skor_total = h["target_skor"], h["skor_total"]
    jml_memenuhi, jml_temuan, jml_high = h["jml_memenuhi"], h["jml_temuan"], h["jml_high"]
    exec_summary_text, kesimpulan_teks = h["exec_summary_text"], h["kesimpulan_teks"]
    grafik_html, rata_domain, df_temuan = h["grafik_html"], h["rata_domain"], h["df_temuan"]
    rekap_html = f"""
    <div style="max-width: 850px; font-family: sans-serif; line-height: 1.55;">
        <h2 style="color: #1B365D; margin-bottom: 4px;">RINGKASAN LAPORAN AUDIT TI (COBIT 5)</h2>
        <div class="audit-box">
            <b>Organisasi:</b> {html.escape(identitas['organisasi'])} | <b>Sistem:</b> {html.escape(identitas['unit'])}<br>
            <b>Auditor:</b> {html.escape(identitas['auditor'])} | <b>Periode:</b> {html.escape(identitas['periode'])} ({html.escape(identitas['tanggal'])})
        </div>

        <h3 style="color: #1B365D;">1. Ringkasan Eksekutif</h3>
        <table border='1' style='border-collapse: collapse; width: 100%; text-align: center; margin-bottom: 10px; background: #f8fafc;'>
            <tr>
                <th style='padding: 8px;'>Skor Keseluruhan</th>
                <th style='padding: 8px;'>Proses Sesuai Target</th>
                <th style='padding: 8px;'>Temuan Perlu Perbaikan</th>
            </tr>
            <tr>
                <td style='padding: 8px; font-size: 16px;'><b>{skor_total:.2f} / 5.00</b> (Target {target_skor:.2f})</td>
                <td style='padding: 8px; font-size: 16px;'><b>{jml_memenuhi} dari 25 Proses</b></td>
                <td style='padding: 8px; font-size: 16px;'><b>{jml_temuan} Proses</b> ({jml_high} Prioritas Tinggi)</td>
            </tr>
        </table>
        <p>{html.escape(exec_summary_text)}</p>

        <h3 style="color: #1B365D;">2. Capaian per Domain COBIT 5</h3>
        {grafik_html}
        <table border='1' style='border-collapse: collapse; width: 100%; text-align: left; margin-bottom: 18px;'>
            <tr style='background-color: #f1f5f9;'>
                <th style='padding: 8px;'>Domain</th>
                <th style='padding: 8px;'>Skor</th>
                <th style='padding: 8px;'>Target</th>
                <th style='padding: 8px;'>Gap</th>
                <th style='padding: 8px;'>Penjelasan Status</th>
            </tr>
    """
    for _, r in rata_domain.iterrows():
        rekap_html += f"""
        <tr>
            <td style='padding: 8px;'><b>{html.escape(str(r['Domain']))}</b></td>
            <td style='padding: 8px;'><b>{r['Rata-rata Skor']:.2f}</b></td>
            <td style='padding: 8px;'>{r['Target']:.2f}</td>
            <td style='padding: 8px;'>{r['Gap']:.2f}</td>
            <td style='padding: 8px;'>{html.escape(str(r['Keterangan']))}</td>
        </tr>
        """
    rekap_html += "</table>"

    rekap_html += "<h3 style='color: #1B365D;'>3. Sorotan Temuan &amp; Rencana Perbaikan</h3>"
    if df_temuan.empty:
        rekap_html += "<p style='color: green;'><b>Seluruh proses sudah memenuhi target. Tidak ada temuan perbaikan.</b></p>"
    else:
        tampil_temuan = df_temuan.head(5)
        for _, t in tampil_temuan.iterrows():
            warna = "#d9534f" if t["Prioritas"] == "High" else ("#f0ad4e" if t["Prioritas"] == "Medium" else "#5cb85c")
            rekap_html += f"""
            <div class='finding-card'>
                <h4 style='margin: 0 0 6px 0;'>{html.escape(t['Kode Proses'])} — {html.escape(t['Nama Proses'])}
                <span style='background: {warna}; color: #fff; padding: 2px 8px; border-radius: 4px; font-size: 12px; margin-left: 6px;'>Prioritas {html.escape(t['Prioritas'])}</span></h4>
                <p style='margin: 4px 0;'><b>Masalah &amp; Risiko:</b> {html.escape(t['Ringkasan Masalah'])}</p>
                <p style='margin: 4px 0;'><b>Saran Perbaikan:</b> {html.escape(t['Rekomendasi'])} <i>(PIC: {html.escape(t['PIC'])} | Tenggat: {html.escape(t['Target Waktu'])})</i></p>
            </div>
            """
        if len(df_temuan) > 5:
            rekap_html += f"<p><i>*Menampilkan 5 temuan paling prioritas dari total {len(df_temuan)} temuan. Daftar lengkap tersedia pada file unduhan Excel/HTML.</i></p>"

    rekap_html += f"""
        <h3 style="color: #1B365D;">4. Kesimpulan</h3>
        <p>{html.escape(kesimpulan_teks)}</p>
        <h3 style="color: #1B365D;">5. Unduh Dokumen Lengkap</h3>
    </div>
    """
    return rekap_html

GAYA_REKAP = """<style>
    .audit-box { background: #f8fafc; border-left: 4px solid #1B365D; padding: 12px 15px; margin-bottom: 14px; }
    .finding-card { border: 1px solid #cbd5e1; padding: 10px 14px; border-radius: 6px; margin-bottom: 10px; background: #fff; }
</style>"""


def excel_bytes(cache):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        cache["rata_domain"].to_excel(writer, sheet_name="Rekap Domain", index=False)
        cache["rata_proses"].to_excel(writer, sheet_name="Analisis Gap Proses", index=False)
        if not cache["df_temuan"].empty:
            cache["df_temuan"].to_excel(writer, sheet_name="Temuan & Rencana Aksi", index=False)
        cache["df_detail"].to_excel(writer, sheet_name="Detail Jawaban", index=False)
    return buf.getvalue()


# ============================ ANTARMUKA STREAMLIT ============================
AWALAN = "m029"
SKALA = {1: "Sangat Buruk", 2: "Buruk", 3: "Cukup", 4: "Baik", 5: "Sangat Baik"}
KETERANGAN_SKALA = {
    1: "Tidak ada penerapan atau dokumentasi",
    2: "Penerapan tidak konsisten dan tidak terdokumentasi",
    3: "Terdapat beberapa penerapan, namun belum menyeluruh",
    4: "Sudah diterapkan secara konsisten dan terdokumentasi",
    5: "Penerapan menyeluruh, terdokumentasi, dan terus dievaluasi",
}
DOMAIN_URUT = list(dict.fromkeys(d for d, _, _, _ in proses_cobit5))


def render():
    S = ambil_store(AWALAN, jawaban={}, ident={})
    ident = S["ident"]
    samping = st.sidebar.container()

    st.title("Form Audit Sistem Informasi")
    st.caption("COBIT 5 · 25 proses, 75 pertanyaan · 202453029 Ikfini Khaula Khakiki")

    tab_ident, tab_form, tab_hasil = st.tabs(["Identitas dan target", "Form penilaian", "Hasil audit"])

    with tab_ident:
        c1, c2 = st.columns(2)
        with c1:
            input_teks(AWALAN, ident, "organisasi", "Organisasi", "PT FinTech Digital Nusantara")
            input_teks(AWALAN, ident, "auditor", "Auditor", "Ikfini Khaula Khakiki (202453029)")
            pilih_satu(AWALAN, ident, "klasifikasi", "Klasifikasi", ["Internal", "Rahasia", "Terbatas"], "Internal")
        with c2:
            input_teks(AWALAN, ident, "unit", "Unit/Sistem", "Layanan Dompet Digital & P2P Lending")
            input_teks(AWALAN, ident, "periode", "Periode", "Januari - Juni 2026")
            ident["target"] = st.slider("Target skor", 3.0, 5.0, float(ident.get("target", 4.0)), 0.5, key=f"{AWALAN}_w_target")

    with tab_form:
        tabs_domain = st.tabs(DOMAIN_URUT)
        for dom, tab in zip(DOMAIN_URUT, tabs_domain):
            with tab:
                for domain, kode, nama, pertanyaan in proses_cobit5:
                    if domain != dom:
                        continue
                    with st.container(border=True):
                        st.markdown(f"**{kode}: {nama}**")
                        for nomor, teks in enumerate(pertanyaan, start=1):
                            pilih_skor(AWALAN, S["jawaban"], f"{kode}_{nomor}", f"{nomor}. {teks}")

    with tab_hasil:
        tampil_hasil(S, ident)

    # Bilah samping diisi paling akhir supaya hitungan jawaban sudah memuat klik terbaru.
    with samping:
        st.markdown("**Skala Likert**")
        for k, v in SKALA.items():
            st.markdown(f"{k}. {v}")
            st.caption(KETERANGAN_SKALA[k])
        n_jawab = sum(1 for v in S["jawaban"].values() if v is not None)
        st.progress(n_jawab / len(daftar_pertanyaan))
        st.caption(f"{n_jawab} dari {len(daftar_pertanyaan)} pertanyaan terjawab")


def tampil_hasil(S, ident):
    belum = [q for q in daftar_pertanyaan if S["jawaban"].get(f"{q['kode']}_{q['nomor']}") is None]
    if belum:
        st.info(f"Laporan muncul setelah semua pertanyaan dijawab. Masih ada {len(belum)} pertanyaan yang kosong; "
                f"pertanyaan pertama yang kosong ada di proses {belum[0]['kode']}.")
        return
    hasil_evaluasi = [
        {"domain": q["domain"], "kode": q["kode"], "nama": q["nama"], "nomor": q["nomor"],
         "pertanyaan": q["pertanyaan"], "skor": S["jawaban"][f"{q['kode']}_{q['nomor']}"]}
        for q in daftar_pertanyaan
    ]
    identitas = {
        "organisasi": ident.get("organisasi", "PT FinTech Digital Nusantara"),
        "unit": ident.get("unit", "Layanan Dompet Digital & P2P Lending"),
        "auditor": ident.get("auditor", "Ikfini Khaula Khakiki (202453029)"),
        "periode": ident.get("periode", "Januari - Juni 2026"),
        "klasifikasi": ident.get("klasifikasi", "Internal"),
        "target": float(ident.get("target", 4.0)),
        "tanggal": date.today().strftime("%d %B %Y"),
    }
    h = susun_hasil(hasil_evaluasi, identitas)
    tampil_html(GAYA_REKAP + buat_rekap_html(identitas, h), 1500)
    d1, d2, _ = st.columns([1, 1, 2])
    d1.download_button("Unduh Excel (.xlsx)", data=excel_bytes(h["cache"]), file_name="Laporan_Audit_COBIT5_029.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    d2.download_button("Unduh laporan (.html)", data=h["cache"]["laporan_html"].encode("utf-8"),
                       file_name="Laporan_Audit_COBIT5_029.html", mime="text/html")
