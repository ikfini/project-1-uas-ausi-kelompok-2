"""Modul 202453082 - Audit COBIT 5 (Streamlit).

Dibungkus dari kode asli mahasiswa. Logika perhitungan dan pembuat laporan tidak diubah;
bagian antarmuka dipindah ke fungsi render() agar bisa dipanggil dari menu utama."""

import io
from datetime import date

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

SKALA = {1: "Sangat Buruk", 2: "Buruk", 3: "Cukup", 4: "Baik", 5: "Sangat Baik"}
SKALA_DESKRIPSI = {
    1: "Proses tidak ada atau tidak dilaksanakan",
    2: "Proses dilakukan tidak teratur dan tanpa dokumentasi",
    3: "Proses terdefinisi tetapi penerapan belum konsisten",
    4: "Proses diterapkan konsisten, terdokumentasi, dan dipantau",
    5: "Proses terukur, dioptimalkan, dan terus ditingkatkan"
}
INTERPRETASI = [(1.00, 1.80, "Sangat Buruk"), (1.81, 2.60, "Buruk"), (2.61, 3.40, "Cukup"), (3.41, 4.20, "Baik"), (4.21, 5.00, "Sangat Baik")]
BATAS_KATEGORI = [(1.80, "Sangat Buruk"), (2.60, "Buruk"), (3.40, "Cukup"), (4.20, "Baik")]


def kategori(skor):
    if skor is None:
        return "Belum dinilai"
    for batas, kat in BATAS_KATEGORI:
        if skor <= batas:
            return kat
    return "Sangat Baik"


KUISIONER = {
    "EDM": {"nama": "Evaluate, Direct and Monitor", "butir": [
        {"kode": "EDM01", "judul": "Kerangka Tata Kelola", "tanya": "Apakah perusahaan memiliki kerangka tata kelola TI yang jelas?", "indikator": ["1.1 Kebijakan tertulis & disahkan", "1.2 Peran & tanggung jawab jelas", "1.3 Selaras strategi bisnis", "1.4 Disosialisasikan", "1.5 Ditinjau berkala"]},
        {"kode": "EDM02", "judul": "Realisasi Manfaat", "tanya": "Apakah investasi TI dinilai manfaatnya?", "indikator": ["2.1 Manfaat ditetapkan awal", "2.2 Metode penilaian baku", "2.3 Prioritas investasi", "2.4 Pemantauan rutin", "2.5 Dasar keputusan berikutnya"]},
        {"kode": "EDM03", "judul": "Optimalisasi Risiko", "tanya": "Apakah selera risiko TI ditetapkan?", "indikator": ["3.1 Risk appetite tertulis", "3.2 Batas risiko disetujui", "3.3 Risiko utama terdaftar", "3.4 Eksposur dipantau", "3.5 Eskalasi risiko"]},
        {"kode": "EDM04", "judul": "Optimalisasi Sumber Daya", "tanya": "Apakah SDM & infrastruktur TI cukup?", "indikator": ["4.1 Kebutuhan direncanakan", "4.2 Kompetensi dievaluasi", "4.3 Anggaran disetujui", "4.4 Efisiensi dipantau", "4.5 Pemborosan ditindaklanjuti"]},
        {"kode": "EDM05", "judul": "Transparansi Stakeholder", "tanya": "Apakah laporan TI transparan?", "indikator": ["5.1 Stakeholder teridentifikasi", "5.2 Format & jadwal baku", "5.3 Informasi akurat", "5.4 Verifikasi laporan", "5.5 Tanggapan ditindaklanjuti"]}
    ]},
    "APO": {"nama": "Align, Plan and Organise", "butir": [
        {"kode": "APO01", "judul": "Kerangka Manajemen TI", "tanya": "Apakah kebijakan & struktur TI terdefinisi?", "indikator": ["6.1 Kebijakan tersedia", "6.2 Struktur formal", "6.3 Uraian tugas jelas", "6.4 Pemisahan tugas", "6.5 Tinjauan berkala"]},
        {"kode": "APO02", "judul": "Strategi TI", "tanya": "Apakah strategi TI selaras bisnis?", "indikator": ["7.1 Rencana tertulis", "7.2 Pemetaan tujuan", "7.3 Roadmap & anggaran", "7.4 Pantauan berkala", "7.5 Tinjauan ulang"]},
        {"kode": "APO03", "judul": "SDM TI", "tanya": "Apakah SDM TI kompeten?", "indikator": ["8.1 Peta kompetensi", "8.2 Rekrutmen tepat", "8.3 Pelatihan tahunan", "8.4 Evaluasi kinerja", "8.5 Kelola ketergantungan"]},
        {"kode": "APO04", "judul": "Manajemen Risiko", "tanya": "Apakah risiko TI dikelola sistematis?", "indikator": ["9.1 Prosedur identifikasi", "9.2 Penilaian baku", "9.3 Risk register", "9.4 Rencana penanganan", "9.5 Pantauan efektivitas"]},
        {"kode": "APO05", "judul": "Keamanan Informasi", "tanya": "Apakah sistem keamanan diterapkan?", "indikator": ["10.1 Kebijakan keamanan", "10.2 Klasifikasi data", "10.3 Hak akses formal", "10.4 Kesadaran keamanan", "10.5 Audit keamanan"]}
    ]},
    "BAI": {"nama": "Build, Acquire and Implement", "butir": [
        {"kode": "BAI01", "judul": "Program & Proyek", "tanya": "Apakah proyek TI dikendalikan?", "indikator": ["11.1 Rencana proyek", "11.2 Persetujuan formal", "11.3 Pantauan progres", "11.4 Kendali perubahan", "11.5 Evaluasi pasca"]},
        {"kode": "BAI02", "judul": "Definisi Kebutuhan", "tanya": "Apakah kebutuhan disetujui sebelum dibangun?", "indikator": ["12.1 Pengumpulan terstruktur", "12.2 Dokumentasi jelas", "12.3 Validasi pengguna", "12.4 Persetujuan tertulis", "12.5 Kelola perubahan"]},
        {"kode": "BAI03", "judul": "Pembangunan Solusi", "tanya": "Apakah pengembangan melalui desain & uji?", "indikator": ["13.1 Standar metodologi", "13.2 Desain ditinjau", "13.3 Seleksi vendor", "13.4 Pengujian lengkap", "13.5 Persetujuan go-live"]},
        {"kode": "BAI04", "judul": "Manajemen Perubahan", "tanya": "Apakah perubahan sistem dikendalikan?", "indikator": ["14.1 Prosedur change request", "14.2 Penilaian risiko", "14.3 Persetujuan berwenang", "14.4 Uji & rollback", "14.5 Dokumentasi update"]},
        {"kode": "BAI05", "judul": "Manajemen Konfigurasi", "tanya": "Apakah aset TI tercatat akurat?", "indikator": ["15.1 Inventaris lengkap", "15.2 Atribut konfigurasi", "15.3 Update inventaris", "15.4 Verifikasi berkala", "15.5 Terhubung insiden"]}
    ]},
    "DSS": {"nama": "Deliver, Service and Support", "butir": [
        {"kode": "DSS01", "judul": "Operasional TI", "tanya": "Apakah operasional harian sesuai SOP?", "indikator": ["16.1 SOP tertulis", "16.2 Jadwal dijalankan", "16.3 Pantauan kinerja", "16.4 Uji backup", "16.5 Catat penyimpangan"]},
        {"kode": "DSS02", "judul": "Insiden & Layanan", "tanya": "Apakah insiden ditangani sesuai SLA?", "indikator": ["17.1 Prosedur insiden", "17.2 Helpdesk/Tiket", "17.3 Klasifikasi prioritas", "17.4 Target SLA", "17.5 Konfirmasi penutupan"]},
        {"kode": "DSS03", "judul": "Manajemen Masalah", "tanya": "Apakah akar masalah diperbaiki permanen?", "indikator": ["18.1 Prosedur problem mgmt", "18.2 Identifikasi berulang", "18.3 Analisis akar masalah", "18.4 Solusi permanen", "18.5 Known error DB"]},
        {"kode": "DSS04", "judul": "Keberlangsungan Bisnis", "tanya": "Apakah BCP/DRP tersedia & diuji?", "indikator": ["19.1 BCP tertulis", "19.2 DRP tersedia", "19.3 RTO/RPO ditetapkan", "19.4 Uji berkala", "19.5 Update rencana"]},
        {"kode": "DSS05", "judul": "Layanan Keamanan", "tanya": "Apakah kontrol keamanan efektif?", "indikator": ["20.1 Least privilege", "20.2 Tinjauan hak akses", "20.3 Firewall/Antivirus", "20.4 Pantauan log", "20.5 Uji penetrasi"]}
    ]},
    "MEA": {"nama": "Monitor, Evaluate and Assess", "butir": [
        {"kode": "MEA01", "judul": "Pendekatan Pemantauan", "tanya": "Apakah KPI TI ditetapkan?", "indikator": ["21.1 KPI tertulis", "21.2 Selaras tujuan", "21.3 Definisi & target", "21.4 Disepakati stakeholder", "21.5 Tinjauan KPI"]},
        {"kode": "MEA02", "judul": "Analisis Kinerja", "tanya": "Apakah kinerja TI dilaporkan?", "indikator": ["22.1 Pengumpulan data", "22.2 Validasi data", "22.3 Analisis target", "22.4 Laporan tepat waktu", "22.5 Rekomendasi ditindaklanjuti"]},
        {"kode": "MEA03", "judul": "Pengendalian Internal", "tanya": "Apakah pengendalian TI dievaluasi?", "indikator": ["23.1 Kontrol terdokumentasi", "23.2 Jadwal pemantauan", "23.3 Pihak independen", "23.4 Dokumentasi hasil", "23.5 Perbaikan kontrol"]},
        {"kode": "MEA04", "judul": "Kelemahan Kontrol", "tanya": "Apakah kelemahan ditindaklanjuti tuntas?", "indikator": ["24.1 Catat kelemahan", "24.2 Klasifikasi keparahan", "24.3 Laporan manajemen", "24.4 Rencana tindak lanjut", "24.5 Verifikasi tuntas"]},
        {"kode": "MEA05", "judul": "Kepatuhan Eksternal", "tanya": "Apakah regulasi TI dipatuhi?", "indikator": ["25.1 Daftar regulasi", "25.2 Penanggung jawab", "25.3 Terjemahan kebijakan", "25.4 Penilaian kepatuhan", "25.5 Pantauan perubahan"]}
    ]}
}


BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]

DAMPAK_DOMAIN = {
    "EDM": "arah, pengawasan, serta pengelolaan risiko dan sumber daya TI belum selaras dengan tujuan bisnis sehingga keputusan investasi TI berpotensi kurang optimal",
    "APO": "perencanaan, organisasi, pengelolaan risiko, dan keamanan TI belum terstruktur sehingga strategi TI berpotensi tidak selaras dengan kebutuhan bisnis",
    "BAI": "proyek, kebutuhan, perubahan, dan konfigurasi TI belum terkendali sehingga solusi yang diimplementasikan berpotensi tidak sesuai kebutuhan atau memicu gangguan layanan",
    "DSS": "operasional, penanganan insiden, keberlangsungan layanan, dan keamanan belum konsisten sehingga gangguan layanan atau akses tidak sah berpotensi terlambat terdeteksi dan tertangani",
    "MEA": "pemantauan, evaluasi kinerja, dan kepatuhan belum memadai sehingga kelemahan kontrol atau ketidakpatuhan regulasi berpotensi terlambat diketahui",
}
WAKTU_PRIORITAS = {"High": "0–30 hari", "Medium": "1–6 bulan", "Low": "6–12 bulan"}
WARNA_PRIORITAS = {"High": "F4B6B6", "Medium": "FFE699", "Low": "C6E0B4"}
ROADMAP = [
    ("0–3 bulan", "Quick wins", "Penunjukan PIC, inventarisasi akun/aset, penutupan akses berisiko, perbaikan dokumentasi kritis."),
    ("3–6 bulan", "Standardisasi", "Standardisasi SOP, jadwal review, matriks tanggung jawab, indikator kinerja kontrol."),
    ("6–12 bulan", "Integrasi", "Integrasi monitoring, ticketing, manajemen aset, dan pelaporan risiko."),
    ("12–24 bulan", "Optimasi", "Otomasi kontrol, pengukuran kinerja, evaluasi efektivitas, dan perbaikan berkelanjutan."),
]
PLACEHOLDER_SEBAB = "Belum dianalisis. Akar penyebab perlu dikonfirmasi melalui wawancara dan diskusi klarifikasi dengan pemilik proses (diisi auditor)."


# ============================ LOGIKA PERHITUNGAN ============================
def fmt(x, d=2):
    return "-" if x is None else f"{x:.{d}f}".replace(".", ",")


def tgl_indo(d):
    return f"{d.day} {BULAN[d.month - 1]} {d.year}"


def prioritas(gap):
    if gap is None:
        return "Belum dinilai"
    if gap <= 0:
        return "Memenuhi target"
    if gap >= 2:
        return "High"
    if gap >= 1:
        return "Medium"
    return "Low"


def hitung_hasil(jawaban, target_domain):
    butir_all, domain_all, n_terjawab = [], [], 0
    for dk, dd in KUISIONER.items():
        skor_butir = []
        for b in dd["butir"]:
            ind = [(t, jawaban.get(f"{b['kode']}_{i}")) for i, t in enumerate(b["indikator"])]
            nilai = [v for _, v in ind if v is not None]
            n_terjawab += len(nilai)
            skor = round(sum(nilai) / len(nilai), 2) if nilai else None
            target = target_domain[dk]
            gap = round(target - skor, 2) if skor is not None else None
            butir_all.append({
                "domain": dk, "kode": b["kode"], "judul": b["judul"], "tanya": b["tanya"],
                "indikator": ind, "terjawab": len(nilai), "skor": skor, "target": target,
                "gap": gap, "prioritas": prioritas(gap), "kategori": kategori(skor),
            })
            if skor is not None:
                skor_butir.append(skor)
        rata = round(sum(skor_butir) / len(skor_butir), 2) if skor_butir else None
        domain_all.append({
            "domain": dk, "nama": dd["nama"], "n_proses": len(skor_butir),
            "total": round(sum(skor_butir), 2), "rata": rata,
            "target": target_domain[dk], "kategori": kategori(rata),
        })
    rata_dom = [d["rata"] for d in domain_all if d["rata"] is not None]
    keseluruhan = round(sum(rata_dom) / len(rata_dom), 2) if rata_dom else None
    target_rata = round(sum(target_domain.values()) / len(target_domain), 2)
    temuan = sorted([b for b in butir_all if b["gap"] is not None and b["gap"] > 0], key=lambda x: -x["gap"])
    for i, t in enumerate(temuan, 1):
        t["id"] = f"T-{i:02d}"
    return {
        "butir": butir_all, "domain": domain_all, "keseluruhan": keseluruhan,
        "target_rata": target_rata, "n_terjawab": n_terjawab, "n_total": 125,
        "n_proses_dinilai": sum(1 for b in butir_all if b["skor"] is not None),
        "temuan": temuan,
    }


def jml_prioritas(h, p):
    return sum(1 for t in h["temuan"] if t["prioritas"] == p)


def indikator_rendah(t, maks=3):
    rendah = [(x, v) for x, v in t["indikator"] if v is not None and v < t["target"]]
    return sorted(rendah, key=lambda z: z[1])[:maks], len([1 for _, v in t["indikator"] if v is not None and v < t["target"]])


def teks_kondisi(t):
    rendah, n_rendah = indikator_rendah(t)
    s = (f"Skor rata-rata proses {t['kode']} ({t['judul']}) adalah {fmt(t['skor'])} ({t['kategori']}) pada skala 1–5, "
         f"{t['terjawab']} dari 5 indikator terjawab. {n_rendah} indikator bernilai di bawah target {fmt(t['target'], 1)}")
    if rendah:
        s += ", terendah: " + "; ".join(f"{x} (skor {v})" for x, v in rendah)
    return s + "."


def teks_kriteria(t):
    return (f"Praktik {t['kode']} – {t['judul']} pada COBIT 5 dengan pertanyaan kontrol: \"{t['tanya']}\" "
            f"Target kondisi yang diharapkan: {fmt(t['target'], 1)}.")


def teks_dampak(t):
    return f"Jika tidak diperbaiki, {DAMPAK_DOMAIN[t['domain']]} (dampak potensial, bukan kejadian yang telah terbukti)."


def teks_rekom_default(t, pic):
    rendah, _ = indikator_rendah(t)
    fokus = "; ".join(x for x, _ in rendah) if rendah else "indikator yang berada di bawah target"
    return (f"{pic} bersama pemilik proses {t['kode']} menetapkan dan melaksanakan rencana perbaikan untuk: {fokus}. "
            f"Rencana mencakup PIC, tenggat, keluaran yang diharapkan (misalnya SOP disahkan atau bukti pelaksanaan tersedia), "
            f"dan bukti penyelesaian yang dapat diverifikasi pada audit tindak lanjut.")


def ambil(meta, kunci, default):
    v = meta.get(kunci)
    return v if (v is not None and str(v).strip() != "") else default


def susun_ringkasan(meta, h):
    org = ambil(meta, "organisasi", "organisasi yang diaudit")
    unit = ambil(meta, "unit", "unit TI")
    periode = ambil(meta, "periode", "periode pemeriksaan")
    pic = ambil(meta, "pic", "pimpinan unit TI")
    dom = [d for d in h["domain"] if d["rata"] is not None]
    p = []
    p.append(f"Audit ini dilaksanakan untuk menilai penerapan tata kelola dan manajemen teknologi informasi (TI) pada {unit}, {org}, "
             f"dengan acuan kerangka COBIT 5 yang mencakup lima domain: EDM, APO, BAI, DSS, dan MEA.")
    p.append(f"Audit mencakup periode {periode}. Penilaian dilakukan melalui kuesioner terstruktur terhadap {h['n_proses_dinilai']} dari 25 proses COBIT 5 "
             f"({h['n_terjawab']} dari {h['n_total']} indikator terjawab) dengan skala 1–5. Skor proses dihitung dari rata-rata indikator, "
             f"kemudian dibandingkan dengan target untuk memperoleh gap.")
    if h["keseluruhan"] is None:
        p.append("Kesimpulan umum belum dapat disusun karena belum ada indikator yang dijawab.")
    else:
        tinggi = max(dom, key=lambda d: d["rata"])
        rendah = min(dom, key=lambda d: d["rata"])
        p.append(f"Secara umum, skor rata-rata keseluruhan adalah {fmt(h['keseluruhan'])} ({kategori(h['keseluruhan'])}) dibandingkan target rata-rata {fmt(h['target_rata'])}. "
                 f"Domain dengan skor tertinggi adalah {tinggi['domain']} ({fmt(tinggi['rata'])}) dan terendah adalah {rendah['domain']} ({fmt(rendah['rata'])}). "
                 f"Karena penilaian berbasis kuesioner dan belum diuji dengan sampel bukti primer, tingkat keyakinan atas kesimpulan ini bersifat terbatas.")
    tm = h["temuan"]
    if not tm:
        p.append("Pada data yang dinilai tidak terdapat proses di bawah target. Hal ini tidak berarti tidak ada risiko; kesimpulan terbatas pada ruang lingkup dan bukti yang tersedia.")
    else:
        top = tm[:3]
        daftar = "; ".join(f"{t['kode']} {t['judul']} (gap {fmt(t['gap'])})" for t in top)
        p.append(f"Terdapat {len(tm)} proses di bawah target: {jml_prioritas(h, 'High')} High, {jml_prioritas(h, 'Medium')} Medium, dan {jml_prioritas(h, 'Low')} Low. "
                 f"Gap terbesar terdapat pada {daftar}. Pada proses {tm[0]['kode']}, {DAMPAK_DOMAIN[tm[0]['domain']]}. Akar masalah masih perlu dikonfirmasi melalui klarifikasi dengan auditee.")
    a, b, c = jml_prioritas(h, "High"), jml_prioritas(h, "Medium"), jml_prioritas(h, "Low")
    p.append(f"Prioritas tindak lanjut: {a} proses High diusulkan ditangani dalam {WAKTU_PRIORITAS['High']}, {b} proses Medium dalam {WAKTU_PRIORITAS['Medium']}, "
             f"dan {c} proses Low dalam {WAKTU_PRIORITAS['Low']}. Penanggung jawab utama: {pic}. "
             f"Setiap tindakan memerlukan PIC, tenggat, dan bukti penyelesaian yang dapat diverifikasi pada audit tindak lanjut.")
    return p


def susun_kesimpulan(meta, h):
    unit = ambil(meta, "unit", "unit TI")
    pic = ambil(meta, "pic", "pimpinan unit TI")
    p = []
    if h["keseluruhan"] is None:
        return ["Kesimpulan belum dapat disusun karena belum ada indikator yang dijawab."]
    p.append(f"Berdasarkan penilaian terhadap {h['n_proses_dinilai']} dari 25 proses COBIT 5, tata kelola dan manajemen TI pada {unit} memperoleh skor rata-rata "
             f"{fmt(h['keseluruhan'])} ({kategori(h['keseluruhan'])}) dari skala 5, dengan target rata-rata {fmt(h['target_rata'])}.")
    ok = [b["kode"] for b in h["butir"] if b["gap"] is not None and b["gap"] <= 0]
    tm = h["temuan"]
    kalimat = ("Proses yang telah memenuhi target: " + ", ".join(ok) + ". ") if ok else "Belum ada proses yang mencapai target pada penilaian ini. "
    if tm:
        kalimat += "Proses yang masih memerlukan perbaikan terutama " + ", ".join(t["kode"] for t in tm[:5]) + (", dan lainnya." if len(tm) > 5 else ".")
    p.append(kalimat)
    if tm:
        doms = []
        for t in tm:
            if t["domain"] not in doms:
                doms.append(t["domain"])
        p.append("Kondisi tersebut meningkatkan risiko bahwa " + "; ".join(DAMPAK_DOMAIN[d] for d in doms[:2]) + ".")
        high = [t["kode"] for t in tm if t["prioritas"] == "High"]
        med = [t["kode"] for t in tm if t["prioritas"] == "Medium"]
        s = "Organisasi perlu memprioritaskan "
        s += (", ".join(high) + " (High)") if high else "proses dengan gap terbesar"
        if med:
            s += ", kemudian " + ", ".join(med) + " (Medium)"
        s += f", disusul standardisasi proses dan evaluasi berkala. Pemantauan tindak lanjut dilakukan melalui Rencana Aksi Manajemen di bawah koordinasi {pic}."
        p.append(s)
    p.append("Kesimpulan ini terbatas pada ruang lingkup, data kuesioner, dan target yang ditetapkan dalam laporan ini; narasi final perlu disesuaikan dengan bukti pemeriksaan aktual dan hasil klarifikasi auditee.")
    return p


# ============================ PEMBUAT DOKUMEN WORD ============================
NAVY = "D9D9D9"   # abu-abu muda untuk header tabel (teks tetap hitam)
HITAM = "000000"
FONT = "Times New Roman"


def shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_)
    tcPr.append(shd)


def para(doc, teks, bold=False, italic=False, size=None, align=None, after=6, style=None):
    p = doc.add_paragraph(style=style)
    r = p.add_run(teks)
    r.bold, r.italic = bold, italic
    if size:
        r.font.size = Pt(size)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(after)
    return p


def isi_sel(cell, teks, bold=False, size=9, warna=None, italic=False):
    cell.text = ""
    r = cell.paragraphs[0].add_run(str(teks))
    r.bold, r.italic = bold, italic
    r.font.size = Pt(size)
    if warna:
        r.font.color.rgb = RGBColor.from_string(warna)


def atur_lebar(t, lebar):
    """Set lebar kolom di tblGrid, tblW, dan tiap sel agar konsisten di Word & LibreOffice."""
    tbl = t._tbl
    tblPr = tbl.tblPr
    for el in tblPr.findall(qn("w:tblW")):
        tblPr.remove(el)
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), str(int(sum(lebar) * 567)))
    tw.set(qn("w:type"), "dxa")
    tblPr.append(tw)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    grid = tbl.tblGrid
    for gc, w in zip(grid.findall(qn("w:gridCol")), lebar):
        gc.set(qn("w:w"), str(int(w * 567)))
    for r in t.rows:
        for i, w in enumerate(lebar):
            r.cells[i].width = Cm(w)


def tabel(doc, header, rows, lebar, size=9):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.autofit = False
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        isi_sel(c, h, bold=True, size=size, warna=HITAM)
        shade(c, NAVY)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            isi_sel(cells[i], v, size=size)
            if str(v) in WARNA_PRIORITAS:
                shade(cells[i], WARNA_PRIORITAS[str(v)])
    atur_lebar(t, lebar)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return t


def tabel_kv(doc, pasangan, lebar=(4.0, 12.0), size=10):
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    t.autofit = False
    for k, v in pasangan:
        c = t.add_row().cells
        isi_sel(c[0], k, bold=True, size=size)
        shade(c[0], "F2F2F2")
        isi_sel(c[1], v, size=size)
        if str(v) in WARNA_PRIORITAS:
            shade(c[1], WARNA_PRIORITAS[str(v)])
    atur_lebar(t, lebar)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def nomor_halaman(paragraph):
    run = paragraph.add_run()
    for tipe in ("begin", "instr", "end"):
        if tipe == "instr":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = " PAGE "
        else:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tipe)
        run._r.append(el)


def atur_orientasi(sec, landscape):
    p, l = (WD_ORIENT.PORTRAIT, WD_ORIENT.LANDSCAPE)
    w, hh = sec.page_width, sec.page_height
    if landscape and w < hh or (not landscape and w > hh):
        sec.page_width, sec.page_height = hh, w
    sec.orientation = l if landscape else p


def buat_laporan(meta, h):
    pic = ambil(meta, "pic", "Pimpinan unit TI")
    org = ambil(meta, "organisasi", "(Nama organisasi)")
    unit = ambil(meta, "unit", "(Unit yang diaudit)")
    periode = ambil(meta, "periode", "(Periode pemeriksaan)")
    judul = ambil(meta, "judul", "Audit Tata Kelola TI Berbasis COBIT 5")
    tanggal = meta.get("tanggal") or date.today()
    doc = Document()
    def set_font(style, size=None, bold=None):
        style.font.name = FONT
        if size:
            style.font.size = Pt(size)
        if bold is not None:
            style.font.bold = bold
        style.font.color.rgb = RGBColor.from_string(HITAM)
        rf = style.element.get_or_add_rPr().get_or_add_rFonts()
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rf.get(qn(a)) is not None:
                del rf.attrib[qn(a)]
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rf.set(qn(a), FONT)

    set_font(doc.styles["Normal"], 12)
    for nama in ("List Bullet", "Table Grid", "Footer"):
        try:
            set_font(doc.styles[nama])
        except Exception:
            pass
    for lvl, sz in ((1, 14), (2, 13), (3, 12)):
        set_font(doc.styles[f"Heading {lvl}"], sz, True)
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2.54)
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rr = fp.add_run(f"Laporan Audit SI – {unit} – {ambil(meta, 'klasifikasi', 'Internal')} – Halaman ")
    rr.font.size = Pt(9)
    rr.font.name = FONT
    nomor_halaman(fp)

    J = WD_ALIGN_PARAGRAPH.JUSTIFY
    C = WD_ALIGN_PARAGRAPH.CENTER

    # ---------- Halaman judul ----------
    for _ in range(4):
        doc.add_paragraph()
    para(doc, "LAPORAN AUDIT SISTEM INFORMASI", bold=True, size=24, align=C, after=10)
    para(doc, judul, bold=True, size=16, align=C, after=4)
    para(doc, org, size=14, align=C, after=30)
    tabel_kv(doc, [
        ("Unit/sistem yang diaudit", unit),
        ("Periode pemeriksaan", periode),
        ("Tanggal laporan", tgl_indo(tanggal)),
        ("Tim audit", ambil(meta, "tim", "(Nama tim audit)")),
        ("Klasifikasi dokumen", ambil(meta, "klasifikasi", "Internal")),
        ("Penerima laporan", ambil(meta, "penerima", "Pimpinan organisasi dan pimpinan unit TI")),
        ("Penanggung jawab tindak lanjut", pic),
        ("Versi / status", f"{ambil(meta, 'versi', '1.0')} / {ambil(meta, 'status', 'Draft untuk klarifikasi')}"),
    ])
    para(doc, "Riwayat revisi: versi 1.0 – penyusunan awal laporan (dibuat otomatis dari aplikasi Audit COBIT 5).", italic=True, size=9, align=C)
    doc.add_page_break()

    # ---------- Daftar isi ----------
    doc.add_heading("Daftar Isi", 1)
    for s in ["1. Executive Summary", "2. Pendahuluan (Latar Belakang, Tujuan, Ruang Lingkup, Kriteria, Metodologi, Keterbatasan)",
              "3. Hasil Audit (Rekapitulasi, Analisis Gap COBIT, Temuan Audit)", "4. Rekomendasi, Prioritas, dan Roadmap",
              "5. Rencana Aksi Manajemen", "6. Kesimpulan dan Tanggapan Auditee",
              "Lampiran A – Detail Skor per Indikator", "Lampiran B – Skala dan Interpretasi Penilaian", "Lampiran C – Daftar Bukti"]:
        para(doc, s, after=2)
    doc.add_page_break()

    # ---------- 1. Executive Summary ----------
    doc.add_heading("1. Executive Summary", 1)
    tabel(doc, ["Indikator utama", "Nilai", "Definisi"], [
        ["Skor rata-rata keseluruhan", fmt(h["keseluruhan"]), "Rata-rata skor 5 domain (skala 1–5)"],
        ["Target rata-rata", fmt(h["target_rata"]), "Rata-rata target per domain"],
        ["Proses di bawah target", len(h["temuan"]), f"Dari {h['n_proses_dinilai']} proses yang dinilai"],
        ["Temuan High / Medium / Low", f"{jml_prioritas(h, 'High')} / {jml_prioritas(h, 'Medium')} / {jml_prioritas(h, 'Low')}", "Prioritas berdasarkan besar gap"],
    ], [5.5, 3.0, 7.5], size=10)
    for t in susun_ringkasan(meta, h):
        para(doc, t, align=J)

    # ---------- 2. Pendahuluan ----------
    doc.add_heading("2. Pendahuluan", 1)
    doc.add_heading("2.1 Latar Belakang", 2)
    para(doc, ambil(meta, "latar", f"Tata kelola TI yang efektif diperlukan agar layanan dan investasi TI mendukung tujuan {org}. Audit ini dilakukan untuk mengetahui kondisi penerapan proses tata kelola dan manajemen TI pada {unit} serta merumuskan perbaikan yang dapat ditindaklanjuti."), align=J)
    doc.add_heading("2.2 Tujuan Audit", 2)
    para(doc, f"Menilai tingkat penerapan proses COBIT 5 pada {unit}, mengidentifikasi kesenjangan (gap) antara kondisi aktual dan target, serta merumuskan rekomendasi dan prioritas tindak lanjut.", align=J)
    doc.add_heading("2.3 Ruang Lingkup", 2)
    para(doc, f"Periode pemeriksaan: {periode}. Ruang lingkup mencakup lima domain COBIT 5 dengan 25 proses:", align=J)
    tabel(doc, ["Domain", "Nama Domain", "Proses yang dinilai"], [
        [dk, dd["nama"], "; ".join(f"{b['kode']} {b['judul']}" for b in dd["butir"])] for dk, dd in KUISIONER.items()
    ], [1.8, 4.2, 10.0], size=9)
    doc.add_heading("2.4 Kriteria", 2)
    para(doc, "Kriteria evaluasi adalah praktik proses pada kerangka COBIT 5 sebagaimana dituangkan dalam 125 indikator kuesioner, serta target kondisi yang diharapkan per domain:", align=J)
    tabel(doc, ["Domain", "Target skor"], [[d["domain"], fmt(d["target"], 1)] for d in h["domain"]], [3.0, 3.0], size=9)
    para(doc, "Alasan penetapan target: " + ambil(meta, "alasan_target", "Target ditetapkan pada kategori Baik (proses diterapkan konsisten, terdokumentasi, dan dipantau) sebagai kondisi yang diharapkan. Target dapat disesuaikan dengan kesepakatan manajemen."), align=J)
    doc.add_heading("2.5 Metodologi dan Dasar Bukti", 2)
    for t in [
        "Pengumpulan data menggunakan kuesioner terstruktur: 5 domain, 25 proses, masing-masing 5 indikator, dinilai pada skala 1–5 (lihat Lampiran B).",
        "Skor proses = rata-rata indikator yang terjawab; skor domain = rata-rata skor proses; skor keseluruhan = rata-rata skor domain.",
        "Gap = target − skor aktual. Prioritas tindak lanjut: High bila gap ≥ 2,0; Medium bila gap ≥ 1,0; Low bila gap > 0.",
        "Dasar bukti: " + ambil(meta, "bukti", "hasil pengisian kuesioner oleh responden. Bukti primer pendukung (dokumen, log, konfigurasi, tiket) dicatat pada Lampiran C."),
    ]:
        para(doc, t, style="List Bullet", align=J, after=2)
    doc.add_heading("2.6 Keterbatasan", 2)
    ket = [
        "Penilaian bersifat persepsi/self-assessment melalui kuesioner dan belum diuji dengan sampel bukti primer; kondisi seluruh populasi tidak dapat disimpulkan hanya dari hasil ini.",
        "Skala 1–5 pada kuesioner ini adalah skala penilaian internal aplikasi dan tidak setara dengan capability level proses COBIT 2019 (0–5) maupun maturity level area fokus.",
        f"Kelengkapan data: {h['n_terjawab']} dari {h['n_total']} indikator terjawab; {h['n_total'] - h['n_terjawab']} indikator belum dijawab tidak dihitung dalam skor.",
    ]
    if meta.get("keterbatasan"):
        ket.append(meta["keterbatasan"])
    for t in ket:
        para(doc, t, style="List Bullet", align=J, after=2)

    # ---------- 3. Hasil Audit ----------
    doc.add_page_break()
    doc.add_heading("3. Hasil Audit", 1)
    doc.add_heading("3.1 Rekapitulasi Skor per Domain", 2)
    tabel(doc, ["Domain", "Nama Domain", "Proses dinilai", "Total skor", "Rata-rata", "Target", "Gap", "Kategori"], [
        [d["domain"], d["nama"], f"{d['n_proses']}/5", fmt(d["total"]), fmt(d["rata"]), fmt(d["target"], 1),
         fmt(round(d["target"] - d["rata"], 2)) if d["rata"] is not None else "-", d["kategori"]] for d in h["domain"]
    ] + [["", "Keseluruhan", "", "", fmt(h["keseluruhan"]), fmt(h["target_rata"]),
          fmt(round(h["target_rata"] - h["keseluruhan"], 2)) if h["keseluruhan"] is not None else "-", kategori(h["keseluruhan"])]],
        [1.6, 4.2, 1.8, 1.7, 1.8, 1.5, 1.4, 2.4], size=8.5)

    doc.add_heading("3.2 Analisis Gap COBIT per Proses", 2)
    rows = []
    for b in h["butir"]:
        rendah, _ = indikator_rendah(b, 1)
        bukti = f"{b['terjawab']}/5 indikator terjawab" + (f"; terendah: {rendah[0][0]} ({rendah[0][1]})" if rendah else "")
        rows.append([b["kode"], b["judul"], fmt(b["skor"]), fmt(b["target"], 1), fmt(b["gap"]) if b["gap"] is not None else "-", b["prioritas"], bukti])
    tabel(doc, ["Kode", "Proses", "Aktual", "Target", "Gap", "Prioritas", "Ringkasan bukti"], rows, [1.5, 3.6, 1.3, 1.3, 1.2, 2.2, 5.0], size=8)
    para(doc, "Catatan metodologi: satu skor tidak otomatis membuktikan kontrol gagal; interpretasi perlu didukung bukti dan konteks penilaian. Angka gap dihitung dari data kuesioner.", italic=True, size=9, align=J)

    doc.add_heading("3.3 Temuan Audit", 2)
    if not h["temuan"]:
        para(doc, "Tidak terdapat proses dengan gap positif terhadap target pada data yang dinilai.", align=J)
    else:
        para(doc, "Setiap temuan disusun dengan struktur Kondisi → Kriteria → Sebab → Dampak/Risiko → Rekomendasi dan diurutkan dari gap terbesar. Setiap proses COBIT yang dinilai di bawah target menjadi satu temuan.", align=J)
    for t in h["temuan"]:
        doc.add_heading(f"{t['id']} · {t['kode']} {t['judul']}", 3)
        tabel_kv(doc, [
            ("Kondisi", teks_kondisi(t)),
            ("Kriteria", teks_kriteria(t)),
            ("Sebab", ambil(meta, f"sebab_{t['kode']}", PLACEHOLDER_SEBAB)),
            ("Dampak/Risiko", teks_dampak(t)),
            ("Rekomendasi", ambil(meta, f"rekom_{t['kode']}", teks_rekom_default(t, pic))),
            ("Mapping COBIT", f"{t['kode']} – {t['judul']} (domain {t['domain']}: {KUISIONER[t['domain']]['nama']})"),
            ("Prioritas", t["prioritas"]),
        ], lebar=(3.4, 12.6), size=9)

    # ---------- 4. Rekomendasi ----------
    doc.add_page_break()
    doc.add_heading("4. Rekomendasi, Prioritas, dan Roadmap", 1)
    doc.add_heading("4.1 Prioritas Implementasi Kontrol (High–Medium–Low)", 2)
    para(doc, "High: risiko besar atau gap sangat besar, kontrol kritis belum berjalan. Medium: kelemahan signifikan yang dapat dikelola sementara dengan kontrol kompensasi. Low: perbaikan peningkatan dengan dampak risiko relatif lebih rendah. "
              "Klasifikasi ini adalah prioritas tindak lanjut berdasarkan besar gap pada laporan ini, bukan pengganti penilaian risiko formal; rentang waktu adalah usulan dan dapat disesuaikan dengan metodologi risiko organisasi.", align=J)
    tabel(doc, ["ID", "Proses", "Gap", "Prioritas", "Usulan waktu"], [
        [t["id"], f"{t['kode']} {t['judul']}", fmt(t["gap"]), t["prioritas"], WAKTU_PRIORITAS[t["prioritas"]]] for t in h["temuan"]
    ] or [["-", "Tidak ada temuan", "-", "-", "-"]], [1.5, 7.0, 1.5, 2.5, 3.5], size=9)
    doc.add_heading("4.2 Roadmap Implementasi Tata Kelola TI", 2)
    tabel(doc, ["Fase", "Fokus", "Kegiatan utama"], [list(r) for r in ROADMAP], [2.5, 3.0, 10.5], size=9)
    para(doc, "Roadmap perlu disesuaikan dengan tingkat risiko, kapasitas, anggaran, dan dependensi organisasi. Setiap fase menghasilkan deliverable, pemilik, anggaran, indikator, dan mekanisme monitoring.", italic=True, size=9, align=J)

    # ---------- 5. Rencana aksi (portrait) ----------
    doc.add_page_break()
    doc.add_heading("5. Rencana Aksi Manajemen (Management Action Plan)", 1)
    para(doc, "Kolom PIC, tanggal mulai, bukti, dan risiko residual diisi manajemen setelah diskusi klarifikasi. Perubahan tenggat atau penerimaan risiko harus disetujui sesuai tata kelola organisasi. "
              "Status: Belum dimulai • Dalam proses • Menunggu verifikasi • Selesai • Risiko diterima (dengan persetujuan).", size=9, align=J)
    tabel(doc, ["ID temuan", "Tindakan", "PIC", "Tgl mulai", "Tenggat", "Status", "Bukti penyelesaian", "Risiko residual"], [
        [t["id"] + f" ({t['kode']})", ambil(meta, f"rekom_{t['kode']}", teks_rekom_default(t, pic)), pic, "", WAKTU_PRIORITAS[t["prioritas"]] + " sejak laporan final", "Belum dimulai", "", ""]
        for t in h["temuan"]
    ] or [["-", "-", "-", "-", "-", "-", "-", "-"]], [1.6, 4.9, 1.7, 1.5, 1.7, 1.5, 1.5, 1.5], size=7.5)

    # ---------- 6. Kesimpulan (portrait) ----------
    doc.add_page_break()
    doc.add_heading("6. Kesimpulan dan Tanggapan Auditee", 1)
    doc.add_heading("6.1 Kesimpulan Audit", 2)
    for t in susun_kesimpulan(meta, h):
        para(doc, t, align=J)
    doc.add_heading("6.2 Tanggapan Auditee", 2)
    para(doc, ambil(meta, "tanggapan", "(Belum ada tanggapan auditee. Bagian ini diisi setelah diskusi klarifikasi.)"), align=J)

    # ---------- Lampiran ----------
    doc.add_page_break()
    doc.add_heading("Lampiran A – Detail Skor per Indikator", 1)
    rows = []
    for b in h["butir"]:
        for x, v in b["indikator"]:
            rows.append([b["kode"], x, v if v is not None else "-", SKALA.get(v, "Belum dijawab")])
    tabel(doc, ["Proses", "Indikator", "Skor", "Kategori"], rows, [2.0, 8.5, 1.5, 3.5], size=8)
    doc.add_heading("Lampiran B – Skala dan Interpretasi Penilaian", 1)
    tabel(doc, ["Skor", "Kategori", "Deskripsi"], [[k, SKALA[k], SKALA_DESKRIPSI[k]] for k in SKALA], [1.5, 3.0, 11.5], size=9)
    tabel(doc, ["Rentang rata-rata", "Interpretasi"], [[f"{fmt(lo)} – {fmt(hi)}", kat] for lo, hi, kat in INTERPRETASI], [5.0, 5.0], size=9)
    doc.add_heading("Lampiran C – Daftar Bukti", 1)
    para(doc, "Diisi auditor: bukti primer (log, konfigurasi, tiket, dokumen) dengan tanggal pengambilan, sumber, dan pemilik data.", italic=True, size=9)
    tabel(doc, ["No", "Bukti", "Sumber", "Tanggal pengambilan", "Pemilik data"], [[str(i), "", "", "", ""] for i in range(1, 6)], [1.0, 6.0, 3.5, 3.0, 2.5], size=9)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ============================ UI STREAMLIT ============================
def render():
    if "m082_jawaban" not in st.session_state: st.session_state.m082_jawaban = {}
    if "m082_halaman" not in st.session_state: st.session_state.m082_halaman = "Form"
    if "m082_domain_aktif" not in st.session_state: st.session_state.m082_domain_aktif = "EDM"
    if "m082_meta" not in st.session_state: st.session_state.m082_meta = {}


    def input_teks(label, kunci, default="", area=False, **kw):
        meta = st.session_state.m082_meta
        fn = st.text_area if area else st.text_input
        v = fn(label, value=meta.get(kunci, default), key=f"m082_w_{kunci}", **kw)
        meta[kunci] = v
        return v


    with st.sidebar:
        st.title("Audit COBIT 5")
        st.divider()
        halaman = st.radio("Navigasi", ["Form", "Rekapitulasi"], index=0 if st.session_state.m082_halaman == "Form" else 1)
        st.session_state.m082_halaman = halaman
        st.divider()
        st.subheader("Skala Penilaian")
        for k, v in SKALA.items():
            st.markdown(f"**{k}** = {v}")
            st.caption(f"_{SKALA_DESKRIPSI[k]}_")

    if st.session_state.m082_halaman == "Form":
        st.title("Form Audit COBIT 5")

        domains = list(KUISIONER.keys())
        current_idx = domains.index(st.session_state.m082_domain_aktif)
        current_domain = st.session_state.m082_domain_aktif
        dd = KUISIONER[current_domain]

        st.info(f"**Domain {current_idx + 1} dari {len(domains)}: {current_domain}** — {dd['nama']}")

        for butir in dd["butir"]:
            with st.expander(f"**{butir['kode']}** · {butir['judul']}", expanded=True):
                st.write(f"**{butir['tanya']}**")
                for idx, ind in enumerate(butir["indikator"]):
                    kunci_jawaban = f"{butir['kode']}_{idx}"
                    nilai_awal = st.session_state.m082_jawaban.get(kunci_jawaban)

                    def simpan_jawaban(k=kunci_jawaban):
                        st.session_state.m082_jawaban[k] = st.session_state[f"m082_rad_{k}"]

                    st.radio(
                        label=ind,
                        options=[1, 2, 3, 4, 5],
                        index=[1, 2, 3, 4, 5].index(nilai_awal) if nilai_awal else None,
                        horizontal=True,
                        key=f"m082_rad_{kunci_jawaban}",
                        on_change=simpan_jawaban
                    )

        st.divider()

        col1, col2 = st.columns([1, 1])
        with col1:
            if current_idx > 0:
                if st.button("Sebelumnya", use_container_width=True):
                    st.session_state.m082_domain_aktif = domains[current_idx - 1]
                    st.rerun()
        with col2:
            if current_idx < len(domains) - 1:
                if st.button("Selanjutnya ", type="primary", use_container_width=True):
                    st.session_state.m082_domain_aktif = domains[current_idx + 1]
                    st.rerun()
            else:
                if st.button("Selesai & Lihat Rekap", type="primary", use_container_width=True):
                    st.session_state.m082_halaman = "Rekapitulasi"
                    st.rerun()

    elif st.session_state.m082_halaman == "Rekapitulasi":
        st.title("Rekapitulasi Hasil Audit")
        meta = st.session_state.m082_meta

        # ---- Pengaturan laporan (dibaca sebelum perhitungan gap) ----
        with st.expander("Pengaturan Laporan: identitas audit & target", expanded=False):
            c1, c2 = st.columns(2)
            with c1:
                input_teks("Nama organisasi", "organisasi")
                input_teks("Judul audit", "judul", "Audit Tata Kelola TI Berbasis COBIT 5")
                input_teks("Unit/sistem yang diaudit", "unit")
                input_teks("Periode pemeriksaan", "periode", placeholder="contoh: Januari–Juni 2026")
                input_teks("Tim audit", "tim")
            with c2:
                meta["tanggal"] = st.date_input("Tanggal laporan", value=meta.get("tanggal", date.today()), key="m082_w_tanggal")
                opsi_kl = ["Internal", "Rahasia", "Terbatas", "Publik"]
                meta["klasifikasi"] = st.selectbox("Klasifikasi dokumen", opsi_kl, index=opsi_kl.index(meta.get("klasifikasi", "Internal")), key="m082_w_klasifikasi")
                input_teks("Penerima laporan", "penerima", "Pimpinan organisasi dan pimpinan unit TI")
                input_teks("Penanggung jawab tindak lanjut (PIC)", "pic", "Kepala unit TI")
                opsi_st = ["Draft untuk klarifikasi", "Final"]
                meta["status"] = st.selectbox("Status dokumen", opsi_st, index=opsi_st.index(meta.get("status", "Draft untuk klarifikasi")), key="m082_w_status")
                input_teks("Versi", "versi", "1.0")
            input_teks("Latar belakang (kosongkan untuk teks standar)", "latar", area=True)
            input_teks("Dasar bukti (kosongkan untuk teks standar)", "bukti", area=True)
            input_teks("Keterbatasan tambahan", "keterbatasan", area=True)
            input_teks("Alasan penetapan target (kosongkan untuk teks standar)", "alasan_target", area=True)
            input_teks("Tanggapan auditee (isi setelah klarifikasi)", "tanggapan", area=True)
            st.markdown("**Target skor per domain** (skala 1–5)")
            cols = st.columns(5)
            for col, dk in zip(cols, KUISIONER.keys()):
                with col:
                    meta[f"target_{dk}"] = st.number_input(dk, min_value=1.0, max_value=5.0, step=0.1,
                                                          value=float(meta.get(f"target_{dk}", 4.0)), key=f"m082_w_target_{dk}")

        target_domain = {dk: float(meta.get(f"target_{dk}", 4.0)) for dk in KUISIONER}
        h = hitung_hasil(st.session_state.m082_jawaban, target_domain)

        if h["n_terjawab"] < h["n_total"]:
            st.warning(f"{h['n_total'] - h['n_terjawab']} dari {h['n_total']} indikator belum dijawab. Indikator kosong tidak dihitung dalam skor.")

        data = []
        for d in h["domain"]:
            data.append({"Domain": d["domain"], "Nama Domain": d["nama"], "Total Skor": d["total"], "Rata-rata": d["rata"],
                         "Target": d["target"], "Gap": round(d["target"] - d["rata"], 2) if d["rata"] is not None else None,
                         "Kategori": d["kategori"]})
        df_rekap = pd.DataFrame(data)

        detail_data = []
        for b in h["butir"]:
            detail_data.append({"Kode": b["kode"], "Judul Butir": b["judul"], "Skor": b["skor"] if b["skor"] is not None else 0,
                                "Terjawab": f"{b['terjawab']}/5", "Target": b["target"], "Gap": b["gap"], "Prioritas": b["prioritas"]})
        df_detail = pd.DataFrame(detail_data)

        tab1, tab2, tab3, tab4 = st.tabs(["Tabel Rekapitulasi", "Grafik Rata-rata", "Detail Skor per Butir", "Laporan Audit (Word)"])

        with tab1:
            st.subheader("Tabel Hasil Audit")
            st.dataframe(df_rekap, hide_index=True)
            if h["keseluruhan"] is not None:
                st.success(f"**Rata-rata Keseluruhan:** {h['keseluruhan']} ({kategori(h['keseluruhan'])})")
            else:
                st.info("Belum ada jawaban yang diisi.")
            st.download_button("Download Rekap (CSV)", data=df_rekap.to_csv(index=False).encode("utf-8-sig"),
                               file_name="rekap_audit_cobit5.csv", mime="text/csv")

        with tab2:
            st.subheader("Grafik Rata-rata per Domain")
            st.bar_chart(df_rekap.set_index("Domain")["Rata-rata"])

        with tab3:
            st.subheader("Rincian Jawaban per Butir")
            st.dataframe(df_detail, hide_index=True)
            st.download_button("Download Detail (CSV)", data=df_detail.to_csv(index=False).encode("utf-8-sig"),
                               file_name="detail_audit_cobit5.csv", mime="text/csv")

        with tab4:
            st.subheader("Laporan Hasil Audit SI (format Word)")
            st.caption("Struktur laporan: halaman judul & identitas → executive summary → pendahuluan → hasil audit (rekap, gap COBIT, temuan) → rekomendasi & prioritas → rencana aksi → kesimpulan → lampiran.")
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Skor keseluruhan", fmt(h["keseluruhan"]))
            c2.metric("Temuan High", jml_prioritas(h, "High"))
            c3.metric("Temuan Medium", jml_prioritas(h, "Medium"))
            c4.metric("Temuan Low", jml_prioritas(h, "Low"))

            with st.expander("Pratinjau Executive Summary", expanded=True):
                for t in susun_ringkasan(meta, h):
                    st.write(t)

            if h["temuan"]:
                st.markdown("**Lengkapi analisis temuan** (opsional). Sebab sebaiknya diisi berdasarkan wawancara/analisis, bukan dugaan.")
                pic_default = ambil(meta, "pic", "Kepala unit TI")
                for t in h["temuan"]:
                    with st.expander(f"{t['id']} · {t['kode']} {t['judul']} — gap {fmt(t['gap'])} ({t['prioritas']})"):
                        st.caption("Kondisi: " + teks_kondisi(t))
                        input_teks("Sebab (akar masalah)", f"sebab_{t['kode']}", area=True)
                        input_teks("Rekomendasi (kosongkan untuk rekomendasi standar)", f"rekom_{t['kode']}", area=True,
                                   placeholder=teks_rekom_default(t, pic_default))

            if h["n_terjawab"] == 0:
                st.info("Isi minimal satu jawaban pada halaman Form untuk membuat laporan.")
            else:
                docx_bytes = buat_laporan(meta, h)
                nama_file = f"Laporan_Audit_COBIT5_{date.today().isoformat()}.docx"
                st.download_button("Download Laporan Audit (Word .docx)", data=docx_bytes, file_name=nama_file,
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary")
