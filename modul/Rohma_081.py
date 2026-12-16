"""Modul 202453081 - Audit COBIT 5 (Streamlit).

Dibungkus dari kode asli mahasiswa. Logika perhitungan dan pembuat laporan tidak diubah;
bagian antarmuka dipindah ke fungsi render() agar bisa dipanggil dari menu utama."""

import io
from datetime import date
from html import escape

import altair as alt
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
    1: "Proses/kontrol tidak ada atau tidak dijalankan sama sekali",
    2: "Proses ada secara informal, tidak konsisten, dan tidak terdokumentasi",
    3: "Proses sudah terdokumentasi dan dijalankan, tetapi belum konsisten atau belum dipantau",
    4: "Proses berjalan konsisten, terdokumentasi, dan dipantau secara berkala",
    5: "Proses berjalan optimal, terukur, dievaluasi, dan terus diperbaiki"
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
        {"kode": "EDM-1", "judul": "Kerangka tata kelola TI", "acuan": "EDM01",
         "tanya": "Apakah direksi menetapkan dan memelihara kerangka tata kelola TI yang jelas (kebijakan, peran, dan tanggung jawab)?",
         "skala": [
             "Tidak ada kerangka atau kebijakan tata kelola TI sama sekali",
             "Ada arahan lisan dari manajemen, tetapi tidak tertulis dan peran TI tidak jelas",
             "Kebijakan tata kelola TI tertulis, tetapi belum disosialisasikan atau belum diperbarui",
             "Kebijakan tata kelola disahkan direksi, disosialisasikan, dan ditinjau tahunan",
             "Kerangka tata kelola terintegrasi dengan strategi bisnis, dievaluasi rutin, dan diperbaiki berkelanjutan",
         ],
         "indikator": [
             "Apakah kebijakan tata kelola TI tertulis dan disahkan oleh direksi?",
             "Apakah peran dan tanggung jawab TI di tingkat manajemen ditetapkan dengan jelas?",
             "Apakah kebijakan tata kelola TI ditinjau dan diperbarui secara berkala?",
             "Apakah kebijakan tata kelola TI mudah diakses oleh seluruh pegawai?",
             "Apakah kepatuhan terhadap kebijakan tata kelola TI dipantau?",
         ]},
        {"kode": "EDM-2", "judul": "Pengiriman manfaat TI", "acuan": "EDM02",
         "tanya": "Apakah investasi TI dievaluasi manfaatnya bagi bisnis (efisiensi, biaya, kepuasan pelanggan)?",
         "skala": [
             "Investasi TI dilakukan tanpa analisis manfaat",
             "Manfaat dibahas sesekali tanpa ukuran yang jelas",
             "Ada analisis manfaat saat pengajuan investasi, tetapi tidak dicek setelah implementasi",
             "Manfaat investasi diukur dan dilaporkan ke manajemen setiap periode",
             "Manfaat diukur dengan indikator bisnis, dibandingkan target, dan hasilnya dipakai untuk keputusan investasi berikutnya",
         ],
         "indikator": [
             "Apakah ada analisis manfaat sebelum investasi TI disetujui?",
             "Apakah manfaat investasi TI diukur setelah sistem berjalan?",
             "Apakah hasil pengukuran manfaat dipakai untuk keputusan investasi berikutnya?",
             "Apakah indikator manfaat (efisiensi, biaya, kepuasan pelanggan) sudah ditetapkan?",
             "Apakah hasil evaluasi manfaat dilaporkan kepada direksi?",
         ]},
        {"kode": "EDM-3", "judul": "Optimalisasi risiko TI", "acuan": "EDM03",
         "tanya": "Apakah direksi menetapkan tingkat risiko TI yang dapat diterima dan memastikan risiko dikelola?",
         "skala": [
             "Risiko TI tidak pernah dibahas di tingkat manajemen",
             "Risiko dibahas hanya setelah terjadi insiden",
             "Ada daftar risiko TI, tetapi batas toleransi risiko belum ditetapkan",
             "Batas toleransi risiko ditetapkan dan laporan risiko dibahas berkala oleh manajemen",
             "Risiko TI menjadi bagian manajemen risiko perusahaan dan dipantau dengan indikator risiko utama",
         ],
         "indikator": [
             "Apakah daftar risiko TI diketahui dan ditinjau oleh direksi?",
             "Apakah batas toleransi risiko TI sudah ditetapkan?",
             "Apakah laporan risiko TI dibahas rutin oleh manajemen?",
             "Apakah risiko TI dikaitkan dengan risiko bisnis perusahaan?",
             "Apakah ada pihak yang bertanggung jawab memantau risiko TI?",
         ]},
        {"kode": "EDM-4", "judul": "Optimalisasi sumber daya TI", "acuan": "EDM04",
         "tanya": "Apakah sumber daya TI (anggaran, SDM, infrastruktur) dialokasikan sesuai kebutuhan bisnis?",
         "skala": [
             "Tidak ada perencanaan anggaran maupun SDM TI",
             "Anggaran TI ditentukan seadanya dan sering kekurangan",
             "Anggaran dan SDM direncanakan tahunan, tetapi sering tidak sesuai kebutuhan",
             "Alokasi sumber daya sesuai prioritas bisnis dan ditinjau berkala",
             "Sumber daya dioptimalkan lewat analisis kapasitas dan kinerja, dengan penyesuaian proaktif",
         ],
         "indikator": [
             "Apakah anggaran TI direncanakan setiap tahun?",
             "Apakah jumlah dan kompetensi SDM TI memadai untuk kebutuhan bisnis?",
             "Apakah kapasitas infrastruktur TI ditinjau sesuai pertumbuhan layanan?",
             "Apakah prioritas investasi TI ditetapkan berdasarkan kebutuhan bisnis?",
             "Apakah penggunaan anggaran TI dipantau dan dilaporkan?",
         ]},
        {"kode": "EDM-5", "judul": "Transparansi pemangku kepentingan", "acuan": "EDM05",
         "tanya": "Apakah pelaporan kinerja dan kondisi TI disampaikan secara terbuka kepada pemangku kepentingan?",
         "skala": [
             "Tidak ada laporan TI kepada manajemen atau pemangku kepentingan",
             "Laporan hanya dibuat jika diminta dan formatnya tidak baku",
             "Laporan TI dibuat berkala, tetapi isinya belum mencakup kinerja dan risiko",
             "Laporan baku mencakup kinerja, risiko, dan kepatuhan, disampaikan tepat waktu",
             "Laporan akurat, real-time/dasbor, dan umpan balik pemangku kepentingan ditindaklanjuti",
         ],
         "indikator": [
             "Apakah laporan TI disampaikan berkala kepada manajemen?",
             "Apakah laporan mencakup kinerja, risiko, dan kepatuhan?",
             "Apakah masukan pemangku kepentingan ditindaklanjuti?",
             "Apakah laporan TI mudah dipahami oleh pemangku kepentingan non-teknis?",
             "Apakah ada saluran komunikasi resmi antara unit TI dan pengguna?",
         ]}
    ]},
    "APO": {"nama": "Align, Plan and Organise", "butir": [
        {"kode": "APO-1", "judul": "Kerangka manajemen TI", "acuan": "APO01",
         "tanya": "Apakah terdapat kebijakan, prosedur, dan struktur organisasi TI yang jelas?",
         "skala": [
             "Tidak ada kebijakan, prosedur, maupun struktur organisasi TI",
             "Struktur ada, tetapi pembagian tugas tidak jelas dan prosedur tidak tertulis",
             "Kebijakan dan prosedur tertulis, tetapi belum diterapkan merata",
             "Kebijakan dan prosedur diterapkan, tugas jelas, dan dievaluasi berkala",
             "Kerangka manajemen TI terdokumentasi lengkap, diaudit, dan diperbarui mengikuti perubahan bisnis",
         ],
         "indikator": [
             "Apakah kebijakan dan prosedur TI tertulis?",
             "Apakah struktur organisasi dan pembagian tugas TI jelas?",
             "Apakah prosedur TI disosialisasikan dan dijalankan oleh seluruh staf terkait?",
             "Apakah kebijakan dan prosedur TI ditinjau dan diperbarui secara berkala?",
             "Apakah ada pemisahan tugas antara pengembang, operator, dan pengguna sistem?",
         ]},
        {"kode": "APO-2", "judul": "Strategi TI", "acuan": "APO02",
         "tanya": "Apakah ada rencana strategis TI yang selaras dengan tujuan bisnis perusahaan?",
         "skala": [
             "Tidak ada rencana strategis TI",
             "Rencana hanya berupa daftar kebutuhan jangka pendek",
             "Ada rencana strategis TI, tetapi kaitannya dengan tujuan bisnis lemah",
             "Rencana strategis TI selaras dengan tujuan bisnis dan ditinjau tahunan",
             "Strategi TI menjadi bagian strategi bisnis, punya target terukur, dan disesuaikan secara berkala",
         ],
         "indikator": [
             "Apakah ada rencana strategis TI tertulis?",
             "Apakah rencana strategis TI selaras dengan tujuan bisnis perusahaan?",
             "Apakah rencana ditinjau tahunan dan memiliki target yang terukur?",
             "Apakah rencana strategis TI disetujui oleh direksi?",
             "Apakah ada peta jalan (roadmap) pengembangan sistem informasi?",
         ]},
        {"kode": "APO-3", "judul": "Manajemen sumber daya manusia TI", "acuan": "APO07",
         "tanya": "Apakah kompetensi, jumlah, dan pengembangan SDM TI dikelola dengan baik?",
         "skala": [
             "Tidak ada pemetaan kompetensi dan tidak ada pelatihan",
             "Pelatihan hanya sesekali dan tanpa perencanaan",
             "Ada uraian jabatan dan pelatihan, tetapi belum berdasarkan analisis kebutuhan",
             "Kompetensi dipetakan, pelatihan terencana, dan ada rencana pengganti staf kunci",
             "Pengembangan SDM berkelanjutan, kinerja diukur, dan ketergantungan pada individu tertentu rendah",
         ],
         "indikator": [
             "Apakah uraian jabatan staf TI jelas?",
             "Apakah pelatihan staf TI berdasarkan analisis kebutuhan kompetensi?",
             "Apakah ada rencana pengganti untuk staf TI yang memegang peran kunci?",
             "Apakah kinerja staf TI dinilai secara berkala?",
             "Apakah ada proses serah terima tugas saat staf TI berpindah atau berhenti?",
         ]},
        {"kode": "APO-4", "judul": "Manajemen risiko", "acuan": "APO12",
         "tanya": "Apakah risiko TI diidentifikasi, dinilai, dan ditangani secara sistematis?",
         "skala": [
             "Tidak ada identifikasi risiko TI",
             "Risiko dikenali secara informal dan tidak dicatat",
             "Risiko dicatat, tetapi penilaian dan rencana penanganan belum lengkap",
             "Risiko dinilai (kemungkinan dan dampak), ada penanggung jawab dan rencana mitigasi",
             "Risk register diperbarui rutin, mitigasi dipantau, dan risiko baru diantisipasi sejak dini",
         ],
         "indikator": [
             "Apakah risiko TI diidentifikasi secara berkala?",
             "Apakah setiap risiko dinilai kemungkinan dan dampaknya?",
             "Apakah ada rencana mitigasi dan penanggung jawab untuk setiap risiko?",
             "Apakah status penanganan risiko dipantau secara berkala?",
             "Apakah hasil penilaian risiko dilaporkan kepada manajemen?",
         ]},
        {"kode": "APO-5", "judul": "Manajemen keamanan informasi", "acuan": "APO13",
         "tanya": "Apakah perusahaan memiliki kebijakan dan sistem manajemen keamanan informasi?",
         "skala": [
             "Tidak ada kebijakan keamanan informasi",
             "Keamanan hanya mengandalkan kebiasaan staf, tanpa aturan tertulis",
             "Kebijakan keamanan ada, tetapi kesadaran staf dan penerapannya terbatas",
             "Kebijakan diterapkan, ada pengaturan hak akses, dan staf mendapat pelatihan keamanan",
             "Sistem keamanan informasi terstandar (misalnya ISO 27001), diuji berkala, dan terus ditingkatkan",
         ],
         "indikator": [
             "Apakah kebijakan keamanan informasi tertulis?",
             "Apakah hak akses pengguna diatur sesuai peran?",
             "Apakah staf mendapat pelatihan kesadaran keamanan secara rutin?",
             "Apakah kata sandi dan otentikasi pengguna diatur dengan standar yang jelas?",
             "Apakah insiden keamanan informasi dicatat dan ditangani?",
         ]}
    ]},
    "BAI": {"nama": "Build, Acquire and Implement", "butir": [
        {"kode": "BAI-1", "judul": "Manajemen program dan proyek TI", "acuan": "BAI01",
         "tanya": "Apakah proyek TI dikelola dengan rencana, jadwal, anggaran, dan pelaporan yang jelas?",
         "skala": [
             "Proyek berjalan tanpa rencana atau penanggung jawab",
             "Ada rencana kasar, tetapi sering molor dan melebihi anggaran tanpa kendali",
             "Ada rencana proyek dan jadwal, tetapi pemantauan tidak rutin",
             "Proyek dikelola dengan metodologi baku, dipantau, dan dilaporkan berkala",
             "Proyek selesai sesuai target mutu, waktu, dan biaya, serta ada evaluasi pascaproyek",
         ],
         "indikator": [
             "Apakah setiap proyek TI memiliki rencana, jadwal, dan anggaran tertulis?",
             "Apakah kemajuan proyek dipantau secara rutin?",
             "Apakah dilakukan evaluasi setelah proyek selesai?",
             "Apakah ada penanggung jawab (manajer proyek) untuk setiap proyek TI?",
             "Apakah risiko proyek TI diidentifikasi dan dikelola?",
         ]},
        {"kode": "BAI-2", "judul": "Definisi kebutuhan sistem", "acuan": "BAI02",
         "tanya": "Apakah kebutuhan pengguna dan bisnis diidentifikasi serta disetujui sebelum sistem dibangun atau dibeli?",
         "skala": [
             "Kebutuhan tidak didefinisikan sebelum pengembangan atau pembelian",
             "Kebutuhan dikumpulkan lisan dan sering berubah tanpa catatan",
             "Kebutuhan didokumentasikan, tetapi persetujuan pengguna tidak selalu ada",
             "Kebutuhan didokumentasikan, disetujui pengguna, dan dipakai sebagai dasar uji penerimaan",
             "Kebutuhan dilacak sampai implementasi dan dievaluasi kesesuaiannya setelah sistem berjalan",
         ],
         "indikator": [
             "Apakah kebutuhan pengguna didokumentasikan sebelum sistem dibangun atau dibeli?",
             "Apakah kebutuhan tersebut disetujui oleh pengguna?",
             "Apakah kebutuhan dipakai sebagai dasar uji penerimaan sistem?",
             "Apakah perubahan kebutuhan dicatat dan disetujui?",
             "Apakah pilihan solusi (membeli atau membangun) dibandingkan sebelum diputuskan?",
         ]},
        {"kode": "BAI-3", "judul": "Manajemen perubahan", "acuan": "BAI06",
         "tanya": "Apakah perubahan pada sistem (pembaruan, konfigurasi, patch) dikendalikan melalui prosedur resmi?",
         "skala": [
             "Perubahan dilakukan langsung tanpa izin atau catatan",
             "Perubahan dicatat sebagian dan sering menimbulkan gangguan",
             "Ada formulir permintaan perubahan, tetapi pengujian dan persetujuan belum konsisten",
             "Perubahan melalui permintaan, pengujian, persetujuan, dan rencana pembatalan (rollback)",
             "Perubahan terotomasi dan terpantau, dampaknya dianalisis, serta jarang menimbulkan gangguan",
         ],
         "indikator": [
             "Apakah ada prosedur dan formulir permintaan perubahan sistem?",
             "Apakah perubahan diuji dan disetujui sebelum diterapkan?",
             "Apakah ada rencana pembatalan (rollback) jika perubahan gagal?",
             "Apakah perubahan darurat memiliki prosedur khusus dan dicatat?",
             "Apakah pengguna diberi tahu sebelum perubahan diterapkan?",
         ]},
        {"kode": "BAI-4", "judul": "Manajemen aset TI", "acuan": "BAI09",
         "tanya": "Apakah aset TI (perangkat keras, perangkat lunak, lisensi) tercatat dan dikelola sepanjang siklus hidupnya?",
         "skala": [
             "Tidak ada pencatatan aset TI",
             "Pencatatan tidak lengkap dan tidak diperbarui",
             "Ada daftar aset dan lisensi, tetapi pemeriksaan fisik jarang dilakukan",
             "Daftar aset akurat, diperiksa berkala, dan lisensi terpantau",
             "Aset dikelola dengan sistem terintegrasi, mencakup pengadaan hingga penghapusan, dan dioptimalkan biayanya",
         ],
         "indikator": [
             "Apakah semua aset TI tercatat dalam daftar aset?",
             "Apakah aset diperiksa secara fisik secara berkala?",
             "Apakah masa berlaku lisensi perangkat lunak dipantau?",
             "Apakah aset yang rusak atau tidak terpakai dihapus sesuai prosedur?",
             "Apakah setiap aset TI memiliki penanggung jawab?",
         ]},
        {"kode": "BAI-5", "judul": "Manajemen konfigurasi", "acuan": "BAI10",
         "tanya": "Apakah konfigurasi sistem, server, dan jaringan didokumentasikan dan dijaga integritasnya?",
         "skala": [
             "Konfigurasi tidak didokumentasikan",
             "Konfigurasi hanya diketahui oleh satu atau dua staf",
             "Konfigurasi dokumentasi dasar ada, tetapi tidak selalu diperbarui setelah perubahan",
             "Konfigurasi terdokumentasi, diperbarui, dan dicadangkan secara berkala",
             "Konfigurasi dikelola dalam basis data konfigurasi (CMDB), diverifikasi otomatis, dan penyimpangan segera terdeteksi",
         ],
         "indikator": [
             "Apakah konfigurasi server, jaringan, dan aplikasi didokumentasikan?",
             "Apakah dokumentasi konfigurasi diperbarui setelah ada perubahan?",
             "Apakah konfigurasi dicadangkan secara berkala?",
             "Apakah perubahan konfigurasi tercatat dalam riwayat perubahan?",
             "Apakah konfigurasi diverifikasi secara berkala terhadap kondisi sebenarnya?",
         ]}
    ]},
    "DSS": {"nama": "Deliver, Service and Support", "butir": [
        {"kode": "DSS-1", "judul": "Manajemen operasional TI", "acuan": "DSS01",
         "tanya": "Apakah operasional harian TI (pemantauan sistem, pencadangan data, jadwal proses) berjalan sesuai prosedur?",
         "skala": [
             "Tidak ada prosedur operasional dan tidak ada pencadangan data",
             "Operasional dilakukan seadanya dan pencadangan tidak teratur",
             "Prosedur operasional dan pencadangan ada, tetapi pengujian pemulihan jarang dilakukan",
             "Operasional dan pencadangan terjadwal, dipantau, dan diuji pemulihannya",
             "Operasional terotomasi dengan pemantauan real-time dan ketersediaan sistem sesuai target",
         ],
         "indikator": [
             "Apakah prosedur operasional harian TI tertulis?",
             "Apakah pencadangan data (backup) dijadwalkan dan dijalankan?",
             "Apakah pemulihan data dari cadangan pernah diuji?",
             "Apakah kinerja server dan jaringan dipantau?",
             "Apakah jadwal pemeliharaan perangkat dijalankan secara rutin?",
         ]},
        {"kode": "DSS-2", "judul": "Manajemen permintaan layanan dan insiden", "acuan": "DSS02",
         "tanya": "Apakah keluhan, permintaan, dan insiden pengguna dicatat, ditangani, dan diselesaikan tepat waktu?",
         "skala": [
             "Tidak ada mekanisme pelaporan insiden",
             "Insiden dilaporkan lisan dan penanganannya tergantung individu",
             "Ada pencatatan insiden, tetapi target waktu penyelesaian belum ditetapkan",
             "Insiden dicatat, diprioritaskan, dan diselesaikan sesuai target (SLA)",
             "Sistem helpdesk terintegrasi, kepuasan pengguna diukur, dan insiden berulang terus menurun",
         ],
         "indikator": [
             "Apakah semua insiden dan keluhan pengguna dicatat?",
             "Apakah target waktu penyelesaian insiden (SLA) sudah ditetapkan?",
             "Apakah pengguna mendapat informasi status penanganan insiden?",
             "Apakah insiden diprioritaskan menurut dampaknya pada layanan?",
             "Apakah ada helpdesk atau titik kontak tunggal bagi pengguna?",
         ]},
        {"kode": "DSS-3", "judul": "Manajemen masalah", "acuan": "DSS03",
         "tanya": "Apakah akar penyebab insiden berulang dianalisis dan diselesaikan secara permanen?",
         "skala": [
             "Tidak pernah ada analisis penyebab insiden",
             "Insiden hanya diperbaiki sementara dan terus berulang",
             "Analisis akar masalah dilakukan untuk insiden besar saja",
             "Analisis akar masalah dilakukan rutin dan solusi permanen didokumentasikan",
             "Tren insiden dianalisis proaktif untuk mencegah masalah sebelum terjadi, dan basis pengetahuan dimanfaatkan",
         ],
         "indikator": [
             "Apakah akar penyebab insiden dianalisis?",
             "Apakah solusi permanen didokumentasikan?",
             "Apakah tren insiden berulang dianalisis untuk pencegahan?",
             "Apakah masalah berulang dicatat dalam basis pengetahuan?",
             "Apakah ada penanggung jawab penyelesaian masalah?",
         ]},
        {"kode": "DSS-4", "judul": "Manajemen kelangsungan layanan", "acuan": "DSS04",
         "tanya": "Apakah ada rencana kelangsungan bisnis (BCP) dan pemulihan bencana (DRP) untuk sistem kritis?",
         "skala": [
             "Tidak ada rencana kelangsungan atau pemulihan bencana",
             "Rencana hanya berupa gagasan dan tidak tertulis",
             "BCP/DRP tertulis, tetapi belum pernah diuji",
             "BCP/DRP diuji secara berkala dan hasilnya didokumentasikan",
             "BCP/DRP diuji rutin, waktu pemulihan memenuhi target, dan diperbarui berdasarkan hasil uji",
         ],
         "indikator": [
             "Apakah ada rencana kelangsungan bisnis dan pemulihan bencana (BCP/DRP)?",
             "Apakah rencana tersebut diuji secara berkala?",
             "Apakah waktu pemulihan sistem memenuhi target yang ditetapkan?",
             "Apakah pegawai mengetahui peran mereka saat terjadi gangguan besar?",
             "Apakah tersedia sistem atau lokasi cadangan untuk layanan kritis?",
         ]},
        {"kode": "DSS-5", "judul": "Manajemen layanan keamanan", "acuan": "DSS05",
         "tanya": "Apakah pengendalian keamanan (hak akses, antivirus, firewall, pengelolaan kata sandi) diterapkan dan dipantau?",
         "skala": [
             "Tidak ada pembatasan hak akses dan tidak ada perlindungan dasar",
             "Perlindungan dasar ada, tetapi akun bersama dan kata sandi lemah masih umum",
             "Hak akses dan perlindungan dasar ada, tetapi peninjauan hak akses jarang dilakukan",
             "Hak akses sesuai peran, ditinjau berkala, dan log keamanan dipantau",
             "Keamanan berlapis, pengujian kerentanan rutin, dan deteksi ancaman dilakukan secara proaktif",
         ],
         "indikator": [
             "Apakah hak akses pengguna ditinjau secara berkala?",
             "Apakah antivirus dan firewall aktif serta selalu diperbarui?",
             "Apakah log keamanan sistem dipantau?",
             "Apakah akun pegawai yang berhenti dinonaktifkan tepat waktu?",
             "Apakah dilakukan pengujian kerentanan (vulnerability test) secara berkala?",
         ]}
    ]},
    "MEA": {"nama": "Monitor, Evaluate and Assess", "butir": [
        {"kode": "MEA-1", "judul": "Pemantauan kinerja TI", "acuan": "MEA01",
         "tanya": "Apakah kinerja proses dan layanan TI diukur dengan indikator yang jelas?",
         "skala": [
             "Tidak ada indikator kinerja TI",
             "Pengukuran dilakukan tidak teratur dan tanpa target",
             "Indikator ada, tetapi pengumpulan datanya belum rutin",
             "Indikator dan target ditetapkan, data dikumpulkan rutin, dan dianalisis",
             "Kinerja dipantau real-time, dibandingkan dengan standar industri, dan dipakai untuk perbaikan",
         ],
         "indikator": [
             "Apakah indikator kinerja layanan TI sudah ditetapkan?",
             "Apakah data kinerja dikumpulkan secara rutin?",
             "Apakah hasil kinerja dianalisis dan dibandingkan dengan target?",
             "Apakah indikator kinerja disetujui oleh manajemen?",
             "Apakah hasil pengukuran kinerja disimpan sebagai arsip?",
         ]},
        {"kode": "MEA-2", "judul": "Pelaporan dan tindak lanjut hasil pemantauan", "acuan": "MEA01",
         "tanya": "Apakah hasil pemantauan dilaporkan kepada manajemen dan ditindaklanjuti?",
         "skala": [
             "Hasil pemantauan tidak dilaporkan",
             "Laporan dibuat tidak teratur dan jarang ditindaklanjuti",
             "Laporan rutin dibuat, tetapi tindak lanjutnya tidak dicatat",
             "Laporan rutin, tindak lanjut dicatat, dan penanggung jawab jelas",
             "Tindak lanjut dipantau sampai tuntas dan efektivitasnya dievaluasi",
         ],
         "indikator": [
             "Apakah hasil pemantauan dilaporkan rutin kepada manajemen?",
             "Apakah tindak lanjut atas laporan dicatat?",
             "Apakah penanggung jawab tindak lanjut ditentukan?",
             "Apakah laporan pemantauan disampaikan tepat waktu?",
             "Apakah efektivitas tindak lanjut dievaluasi?",
         ]},
        {"kode": "MEA-3", "judul": "Pemantauan pengendalian internal", "acuan": "MEA02",
         "tanya": "Apakah efektivitas pengendalian internal sistem informasi dipantau dan dievaluasi?",
         "skala": [
             "Tidak ada evaluasi pengendalian internal",
             "Evaluasi hanya dilakukan ketika terjadi masalah",
             "Evaluasi dilakukan sesekali tanpa jadwal dan metode baku",
             "Evaluasi terjadwal oleh unit independen dan kelemahan dicatat",
             "Evaluasi terjadwal, kelemahan segera diperbaiki, dan pengendalian terus disempurnakan",
         ],
         "indikator": [
             "Apakah evaluasi pengendalian internal TI dijadwalkan?",
             "Apakah evaluasi dilakukan oleh pihak independen (misalnya audit internal)?",
             "Apakah kelemahan pengendalian dicatat dan diperbaiki?",
             "Apakah ada standar atau daftar periksa (checklist) evaluasi pengendalian?",
             "Apakah hasil evaluasi dilaporkan kepada direksi?",
         ]},
        {"kode": "MEA-4", "judul": "Kepatuhan terhadap regulasi", "acuan": "MEA03",
         "tanya": "Apakah sistem informasi memenuhi peraturan yang berlaku (misalnya UU Pelindungan Data Pribadi dan regulasi perpajakan)?",
         "skala": [
             "Perusahaan tidak mengetahui regulasi yang berlaku bagi sistem informasinya",
             "Regulasi diketahui, tetapi belum diterapkan",
             "Sebagian regulasi diterapkan, tetapi belum ada pemeriksaan kepatuhan",
             "Regulasi diidentifikasi, diterapkan, dan kepatuhannya diperiksa berkala",
             "Kepatuhan dipantau terus-menerus, perubahan regulasi cepat diantisipasi, dan tidak ada temuan pelanggaran",
         ],
         "indikator": [
             "Apakah regulasi yang berlaku bagi sistem informasi sudah diidentifikasi?",
             "Apakah regulasi tersebut sudah diterapkan dalam sistem dan prosedur?",
             "Apakah kepatuhan diperiksa secara berkala?",
             "Apakah ada penanggung jawab kepatuhan regulasi?",
             "Apakah perubahan regulasi dipantau dan diikuti?",
         ]},
        {"kode": "MEA-5", "judul": "Tindak lanjut temuan audit", "acuan": "MEA02/MEA03",
         "tanya": "Apakah temuan audit sebelumnya (internal maupun eksternal) diperbaiki sesuai rekomendasi?",
         "skala": [
             "Temuan audit diabaikan",
             "Hanya sebagian kecil temuan diperbaiki dan tanpa batas waktu",
             "Perbaikan direncanakan, tetapi banyak yang melewati batas waktu",
             "Sebagian besar temuan diperbaiki sesuai batas waktu dan dipantau",
             "Seluruh temuan diselesaikan tepat waktu, diverifikasi auditor, dan pelajaran dipakai untuk pencegahan",
         ],
         "indikator": [
             "Apakah temuan audit sebelumnya didokumentasikan?",
             "Apakah setiap perbaikan memiliki batas waktu?",
             "Apakah perbaikan selesai tepat waktu?",
             "Apakah status perbaikan temuan dilaporkan kepada manajemen?",
             "Apakah efektivitas perbaikan diverifikasi?",
         ]}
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
                "domain": dk, "kode": b["kode"], "judul": b["judul"], "tanya": b["tanya"], "acuan": b["acuan"], "skala": b["skala"],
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
         f"{t['terjawab']} dari 5 pertanyaan terjawab. {n_rendah} pertanyaan bernilai di bawah target {fmt(t['target'], 1)}")
    if rendah:
        s += ", terendah: " + "; ".join(f"{x} (skor {v})" for x, v in rendah)
    return s + "."


def teks_kriteria(t):
    return (f"Praktik {t['kode']} – {t['judul']} (acuan COBIT {t['acuan']}) dengan pertanyaan kontrol: \"{t['tanya']}\" "
            f"Target kondisi yang diharapkan: {fmt(t['target'], 1)}.")


def teks_dampak(t):
    return f"Jika tidak diperbaiki, {DAMPAK_DOMAIN[t['domain']]} (dampak potensial, bukan kejadian yang telah terbukti)."


def teks_rekom_default(t, pic):
    rendah, _ = indikator_rendah(t)
    fokus = "; ".join(x for x, _ in rendah) if rendah else "pertanyaan yang berada di bawah target"
    return (f"{pic} bersama pemilik proses {t['kode']} menetapkan dan melaksanakan rencana perbaikan agar pertanyaan berikut mencapai target: {fokus} "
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
             f"({h['n_terjawab']} dari {h['n_total']} pertanyaan terjawab) dengan skala 1–5. Skor proses dihitung dari rata-rata skor kelima pertanyaannya, "
             f"kemudian dibandingkan dengan target untuk memperoleh gap.")
    if h["keseluruhan"] is None:
        p.append("Kesimpulan umum belum dapat disusun karena belum ada pertanyaan yang dijawab.")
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
        return ["Kesimpulan belum dapat disusun karena belum ada pertanyaan yang dijawab."]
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
NAVY = "0F2B4C"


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
        isi_sel(c, h, bold=True, size=size, warna="FFFFFF")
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
        shade(c[0], "E8EEF5")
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
    n = doc.styles["Normal"]
    n.font.name, n.font.size = "Calibri", Pt(11)
    n.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    for lvl, sz in ((1, 16), (2, 13), (3, 11)):
        s = doc.styles[f"Heading {lvl}"]
        s.font.name, s.font.size, s.font.bold = "Calibri", Pt(sz), True
        s.font.color.rgb = RGBColor.from_string(NAVY)
        s.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2.54)
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rr = fp.add_run(f"Laporan Audit SI – {unit} – {ambil(meta, 'klasifikasi', 'Internal')} – Halaman ")
    rr.font.size = Pt(9)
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
              "Lampiran A – Detail Skor per Pertanyaan", "Lampiran B – Skala dan Interpretasi Penilaian", "Lampiran C – Daftar Bukti"]:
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
    para(doc, "Kriteria evaluasi adalah praktik proses pada kerangka COBIT 5 sebagaimana dituangkan dalam 125 pertanyaan kuesioner (25 keterangan × 5 pertanyaan), serta target kondisi yang diharapkan per domain:", align=J)
    tabel(doc, ["Domain", "Target skor"], [[d["domain"], fmt(d["target"], 1)] for d in h["domain"]], [3.0, 3.0], size=9)
    para(doc, "Alasan penetapan target: " + ambil(meta, "alasan_target", "Target ditetapkan pada kategori Baik (proses diterapkan konsisten, terdokumentasi, dan dipantau) sebagai kondisi yang diharapkan. Target dapat disesuaikan dengan kesepakatan manajemen."), align=J)
    doc.add_heading("2.5 Metodologi dan Dasar Bukti", 2)
    for t in [
        "Pengumpulan data menggunakan kuesioner terstruktur: 5 domain, 25 proses, masing-masing 5 pertanyaan, dinilai pada skala 1–5 (lihat Lampiran A dan B).",
        "Skor proses = rata-rata skor pertanyaan yang terjawab (setara jumlah skor ÷ 5); skor domain = rata-rata skor proses; skor keseluruhan = rata-rata skor domain.",
        "Gap = target − skor aktual. Prioritas tindak lanjut: High bila gap ≥ 2,0; Medium bila gap ≥ 1,0; Low bila gap > 0.",
        "Dasar bukti: " + ambil(meta, "bukti", "hasil pengisian kuesioner oleh responden. Bukti primer pendukung (dokumen, log, konfigurasi, tiket) dicatat pada Lampiran C."),
    ]:
        para(doc, t, style="List Bullet", align=J, after=2)
    doc.add_heading("2.6 Keterbatasan", 2)
    ket = [
        "Penilaian bersifat persepsi/self-assessment melalui kuesioner dan belum diuji dengan sampel bukti primer; kondisi seluruh populasi tidak dapat disimpulkan hanya dari hasil ini.",
        "Skala 1–5 pada kuesioner ini adalah skala penilaian internal aplikasi dan tidak setara dengan capability level proses COBIT 2019 (0–5) maupun maturity level area fokus.",
        f"Kelengkapan data: {h['n_terjawab']} dari {h['n_total']} pertanyaan terjawab; {h['n_total'] - h['n_terjawab']} pertanyaan belum dijawab tidak dihitung dalam skor.",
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
        bukti = f"{b['terjawab']}/5 pertanyaan terjawab" + (f"; terendah: {rendah[0][0]} ({rendah[0][1]})" if rendah else "")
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
            ("Mapping COBIT", f"{t['kode']} – {t['judul']} (acuan COBIT {t['acuan']}; domain {t['domain']}: {KUISIONER[t['domain']]['nama']})"),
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

    # ---------- 5. Rencana aksi (landscape) ----------
    s2 = doc.add_section(WD_SECTION.NEW_PAGE)
    atur_orientasi(s2, True)
    doc.add_heading("5. Rencana Aksi Manajemen (Management Action Plan)", 1)
    para(doc, "Kolom PIC, tanggal mulai, bukti, dan risiko residual diisi manajemen setelah diskusi klarifikasi. Perubahan tenggat atau penerimaan risiko harus disetujui sesuai tata kelola organisasi. "
              "Status: Belum dimulai • Dalam proses • Menunggu verifikasi • Selesai • Risiko diterima (dengan persetujuan).", size=9, align=J)
    tabel(doc, ["ID temuan", "Tindakan", "PIC", "Tgl mulai", "Tenggat", "Status", "Bukti penyelesaian", "Risiko residual"], [
        [t["id"] + f" ({t['kode']})", ambil(meta, f"rekom_{t['kode']}", teks_rekom_default(t, pic)), pic, "", WAKTU_PRIORITAS[t["prioritas"]] + " sejak laporan final", "Belum dimulai", "", ""]
        for t in h["temuan"]
    ] or [["-", "-", "-", "-", "-", "-", "-", "-"]], [2.2, 8.0, 2.6, 1.9, 2.8, 2.2, 3.2, 2.5], size=8)

    # ---------- 6. Kesimpulan (portrait) ----------
    s3 = doc.add_section(WD_SECTION.NEW_PAGE)
    atur_orientasi(s3, False)
    doc.add_heading("6. Kesimpulan dan Tanggapan Auditee", 1)
    doc.add_heading("6.1 Kesimpulan Audit", 2)
    for t in susun_kesimpulan(meta, h):
        para(doc, t, align=J)
    doc.add_heading("6.2 Tanggapan Auditee", 2)
    para(doc, ambil(meta, "tanggapan", "(Belum ada tanggapan auditee. Bagian ini diisi setelah diskusi klarifikasi.)"), align=J)

    # ---------- Lampiran ----------
    doc.add_page_break()
    doc.add_heading("Lampiran A – Detail Skor per Pertanyaan", 1)
    rows = []
    for b in h["butir"]:
        for x, v in b["indikator"]:
            rows.append([b["kode"], x, v if v is not None else "-", SKALA.get(v, "Belum dijawab")])
    tabel(doc, ["Proses", "Pertanyaan", "Skor", "Kategori"], rows, [2.0, 8.5, 1.5, 3.5], size=8)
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
    KATEGORI_WARNA = {
        "Sangat Buruk": ("#FBE3E1", "#8C1D18"), "Buruk": ("#FDE8D7", "#9A3E0B"), "Cukup": ("#FFF3CC", "#7A5A00"),
        "Baik": ("#E1F0E3", "#1F5C28"), "Sangat Baik": ("#D5EBF7", "#0B4F73"), "Belum dinilai": ("#EEF1F5", "#5B6B7F"),
    }
    PRIORITAS_WARNA = {
        "High": ("#FBE3E1", "#8C1D18"), "Medium": ("#FFF3CC", "#7A5A00"), "Low": ("#E1F0E3", "#1F5C28"),
        "Memenuhi target": ("#D5EBF7", "#0B4F73"), "Belum dinilai": ("#EEF1F5", "#5B6B7F"),
    }

    CSS = """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600&display=swap');
    :root { --navy:#0F2B4C; --blue:#1F5FA8; --ink:#1A2433; --muted:#5B6B7F; --line:#D9E0E8; --panel:#F3F6FA; }
    html, body { font-family: 'IBM Plex Sans', 'Segoe UI', Arial, sans-serif; }
    .hero, .brand, .step, .kartu, .tabel-skala, .badge, .butir-head, .dom-title { font-family: 'IBM Plex Sans', 'Segoe UI', Arial, sans-serif; }
    .block-container { padding-top: 3.8rem; padding-bottom: 3rem; max-width: 1180px; }
    footer, #MainMenu { visibility: hidden; }
    .hero { background: var(--navy); color: #fff; padding: 20px 26px; border-radius: 6px; margin-bottom: 18px; }
    .hero-title { font-size: 1.5rem; font-weight: 600; line-height: 1.3; color: #fff; }
    .hero-sub { margin-top: 4px; font-size: .95rem; color: #C9D6E6; }
    .brand { font-size: 1.15rem; font-weight: 600; color: var(--navy); line-height: 1.3; padding-bottom: 6px; }
    .brand span { display: block; font-size: .8rem; font-weight: 400; color: var(--muted); }
    .steps { display: flex; gap: 8px; margin: 2px 0 16px; flex-wrap: wrap; }
    .step { flex: 1; min-width: 150px; border: 1px solid var(--line); border-radius: 6px; padding: 9px 12px; background: #fff; }
    .step b { display: block; font-size: .92rem; color: var(--navy); }
    .step span { font-size: .78rem; color: var(--muted); }
    .step.aktif { border-color: var(--blue); box-shadow: inset 0 -3px 0 var(--blue); }
    .step.selesai { background: #EEF6F0; border-color: #B7D4BE; }
    .dom-title { font-size: 1.2rem; font-weight: 600; color: var(--navy); margin: 4px 0 10px; }
    .butir-head { display: flex; justify-content: space-between; align-items: center; gap: 12px; margin-bottom: 4px; }
    .butir-kode { font-weight: 600; color: var(--navy); font-size: 1.02rem; }
    .butir-acuan { font-size: .8rem; color: var(--muted); margin-bottom: 8px; }
    .badge { display: inline-block; padding: 2px 10px; border-radius: 999px; font-size: .78rem; font-weight: 500; white-space: nowrap; }
    .tabel-skala { width: 100%; border-collapse: collapse; font-size: .86rem; margin: 6px 0 14px; }
    .tabel-skala th { background: var(--panel); color: var(--navy); text-align: left; font-weight: 600; }
    .tabel-skala th, .tabel-skala td { border: 1px solid var(--line); padding: 6px 10px; vertical-align: top; }
    .tabel-skala td:first-child { width: 150px; white-space: nowrap; color: var(--navy); font-weight: 500; }
    .kartu { border: 1px solid var(--line); border-top: 3px solid var(--blue); border-radius: 6px; padding: 12px 16px; background: #fff; height: 100%; }
    .kartu.high { border-top-color: #B3261E; } .kartu.medium { border-top-color: #C77700; } .kartu.low { border-top-color: #2E7D32; }
    .kartu-label { font-size: .82rem; color: var(--muted); }
    .kartu-nilai { font-size: 1.65rem; font-weight: 600; color: var(--navy); line-height: 1.25; }
    .kartu-ket { font-size: .8rem; color: var(--muted); min-height: 1.2em; }
    .skala-item { margin-bottom: 8px; }
    .skala-item small { display: block; color: var(--muted); font-size: .76rem; margin-top: 2px; line-height: 1.35; }
    div[data-testid="stVerticalBlockBorderWrapper"] { border-color: var(--line); }
    div[data-testid="stTabs"] button { font-weight: 500; }
    @media (max-width: 700px) { .hero-title { font-size: 1.2rem; } .tabel-skala td:first-child { width: auto; white-space: normal; } }
    </style>
    """
    st.markdown(CSS, unsafe_allow_html=True)


    def badge(teks, palet, kunci=None):
        bg, fg = palet.get(kunci if kunci is not None else teks, ("#EEF1F5", "#5B6B7F"))
        return f'<span class="badge" style="background:{bg};color:{fg}">{escape(str(teks))}</span>'


    def hero(judul, sub):
        st.markdown(f'<div class="hero"><div class="hero-title">{escape(judul)}</div><div class="hero-sub">{escape(sub)}</div></div>', unsafe_allow_html=True)


    def kartu(label, nilai, ket="", warna=""):
        return f'<div class="kartu {warna}"><div class="kartu-label">{label}</div><div class="kartu-nilai">{nilai}</div><div class="kartu-ket">{ket}</div></div>'


    def tabel_skala_html(skala):
        baris = "".join(f"<tr><td>{i} – {SKALA[i]}</td><td>{escape(t)}</td></tr>" for i, t in enumerate(skala, 1))
        return f'<table class="tabel-skala"><thead><tr><th>Skala</th><th>Penjelasan</th></tr></thead><tbody>{baris}</tbody></table>'


    def n_terjawab_butir(b):
        return sum(1 for i in range(len(b["indikator"])) if st.session_state.m081_jawaban.get(f"{b['kode']}_{i}") is not None)


    def style_rekap(df, kolom_warna, palet, fmt_map):
        sty = df.style.format(fmt_map, na_rep="-")
        pewarna = lambda v: "background-color: %s; color: %s; font-weight: 500" % palet.get(v, ("#FFFFFF", "#1A2433"))
        return (sty.map if hasattr(sty, "map") else sty.applymap)(pewarna, subset=[kolom_warna])


    if "m081_jawaban" not in st.session_state: st.session_state.m081_jawaban = {}
    if "m081_halaman" not in st.session_state: st.session_state.m081_halaman = "Form"
    if "m081_domain_aktif" not in st.session_state: st.session_state.m081_domain_aktif = "EDM"
    if "m081_meta" not in st.session_state: st.session_state.m081_meta = {}

    TOTAL_PERTANYAAN = sum(len(b["indikator"]) for d in KUISIONER.values() for b in d["butir"])


    def input_teks(label, kunci, default="", area=False, **kw):
        meta = st.session_state.m081_meta
        fn = st.text_area if area else st.text_input
        v = fn(label, value=meta.get(kunci, default), key=f"m081_w_{kunci}", **kw)
        meta[kunci] = v
        return v


    with st.sidebar:
        st.markdown('<div class="brand">Audit Sistem Informasi<span>COBIT 5 · Tata kelola dan manajemen TI</span></div>', unsafe_allow_html=True)
        halaman = st.radio("Navigasi", ["Form", "Rekapitulasi"], index=0 if st.session_state.m081_halaman == "Form" else 1,
                           format_func=lambda x: "Form penilaian" if x == "Form" else "Rekapitulasi dan laporan")
        st.session_state.m081_halaman = halaman
        st.divider()
        n_jawab = sum(1 for v in st.session_state.m081_jawaban.values() if v is not None)
        st.progress(n_jawab / TOTAL_PERTANYAAN)
        st.caption(f"{n_jawab} dari {TOTAL_PERTANYAAN} pertanyaan terjawab")
        st.divider()
        st.markdown("**Skala penilaian**")
        st.markdown("".join(f'<div class="skala-item">{badge(f"{k} – {v}", KATEGORI_WARNA, v)}<small>{escape(SKALA_DESKRIPSI[k])}</small></div>'
                            for k, v in SKALA.items()), unsafe_allow_html=True)

    if st.session_state.m081_halaman == "Form":
        hero("Form Penilaian Audit", "Pilih skala 1–5 untuk setiap pertanyaan berdasarkan wawancara, dokumen, dan bukti yang diperiksa.")

        domains = list(KUISIONER.keys())
        current_idx = domains.index(st.session_state.m081_domain_aktif)
        current_domain = st.session_state.m081_domain_aktif
        dd = KUISIONER[current_domain]

        langkah = []
        for i, dk in enumerate(domains):
            n_ok = sum(n_terjawab_butir(b) for b in KUISIONER[dk]["butir"])
            n_all = sum(len(b["indikator"]) for b in KUISIONER[dk]["butir"])
            kelas = "aktif" if dk == current_domain else ("selesai" if n_ok == n_all else "")
            langkah.append(f'<div class="step {kelas}"><b>{i + 1}. {dk}</b><span>{n_ok} dari {n_all} terjawab</span></div>')
        st.markdown(f'<div class="steps">{"".join(langkah)}</div>', unsafe_allow_html=True)

        st.markdown(f'<div class="dom-title">Domain {current_domain} – {escape(dd["nama"])}</div>', unsafe_allow_html=True)

        for butir in dd["butir"]:
            n_ok = n_terjawab_butir(butir)
            status = badge(f"{n_ok} dari {len(butir['indikator'])} terjawab", {"x": ("#E1F0E3", "#1F5C28")} if n_ok == len(butir["indikator"]) else {"x": ("#EEF1F5", "#5B6B7F")}, "x")
            with st.container(border=True):
                st.markdown(f'<div class="butir-head"><span class="butir-kode">{butir["kode"]} · {escape(butir["judul"])}</span>{status}</div>'
                            f'<div class="butir-acuan">Acuan COBIT {escape(butir["acuan"])}</div>', unsafe_allow_html=True)
                st.markdown(f"**{butir['tanya']}**")
                st.markdown(tabel_skala_html(butir["skala"]), unsafe_allow_html=True)
                st.caption("Jika kondisi berada di antara dua skala, pilih skala yang lebih rendah kecuali bukti mendukung skala yang lebih tinggi.")
                for idx, ind in enumerate(butir["indikator"]):
                    kunci_jawaban = f"{butir['kode']}_{idx}"
                    nilai_awal = st.session_state.m081_jawaban.get(kunci_jawaban)

                    def simpan_jawaban(k=kunci_jawaban):
                        st.session_state.m081_jawaban[k] = st.session_state[f"m081_rad_{k}"]

                    st.radio(
                        label=f"{idx + 1}. {ind}",
                        options=[1, 2, 3, 4, 5],
                        index=[1, 2, 3, 4, 5].index(nilai_awal) if nilai_awal else None,
                        horizontal=True,
                        key=f"m081_rad_{kunci_jawaban}",
                        on_change=simpan_jawaban
                    )

        st.divider()
        col1, col2, _ = st.columns([1, 1.4, 3])
        with col1:
            if current_idx > 0:
                if st.button("Sebelumnya"):
                    st.session_state.m081_domain_aktif = domains[current_idx - 1]
                    st.rerun()
        with col2:
            if current_idx < len(domains) - 1:
                if st.button("Selanjutnya", type="primary"):
                    st.session_state.m081_domain_aktif = domains[current_idx + 1]
                    st.rerun()
            else:
                if st.button("Selesai dan lihat rekapitulasi", type="primary"):
                    st.session_state.m081_halaman = "Rekapitulasi"
                    st.rerun()

    elif st.session_state.m081_halaman == "Rekapitulasi":
        hero("Rekapitulasi Hasil Audit", "Ringkasan skor per domain, analisis gap terhadap target, dan penyusunan laporan audit.")
        meta = st.session_state.m081_meta

        # ---- Pengaturan laporan (dibaca sebelum perhitungan gap) ----
        with st.expander("Pengaturan laporan: identitas audit dan target", expanded=False):
            c1, c2 = st.columns(2)
            with c1:
                input_teks("Nama organisasi", "organisasi")
                input_teks("Judul audit", "judul", "Audit Tata Kelola TI Berbasis COBIT 5")
                input_teks("Unit/sistem yang diaudit", "unit")
                input_teks("Periode pemeriksaan", "periode", placeholder="contoh: Januari–Juni 2026")
                input_teks("Tim audit", "tim")
            with c2:
                meta["tanggal"] = st.date_input("Tanggal laporan", value=meta.get("tanggal", date.today()), key="m081_w_tanggal")
                opsi_kl = ["Internal", "Rahasia", "Terbatas", "Publik"]
                meta["klasifikasi"] = st.selectbox("Klasifikasi dokumen", opsi_kl, index=opsi_kl.index(meta.get("klasifikasi", "Internal")), key="m081_w_klasifikasi")
                input_teks("Penerima laporan", "penerima", "Pimpinan organisasi dan pimpinan unit TI")
                input_teks("Penanggung jawab tindak lanjut (PIC)", "pic", "Kepala unit TI")
                opsi_st = ["Draft untuk klarifikasi", "Final"]
                meta["status"] = st.selectbox("Status dokumen", opsi_st, index=opsi_st.index(meta.get("status", "Draft untuk klarifikasi")), key="m081_w_status")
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
                                                          value=float(meta.get(f"target_{dk}", 4.0)), key=f"m081_w_target_{dk}")

        target_domain = {dk: float(meta.get(f"target_{dk}", 4.0)) for dk in KUISIONER}
        h = hitung_hasil(st.session_state.m081_jawaban, target_domain)

        if h["n_terjawab"] < h["n_total"]:
            st.warning(f"{h['n_total'] - h['n_terjawab']} dari {h['n_total']} pertanyaan belum dijawab. Pertanyaan kosong tidak dihitung dalam skor.")

        kat_all = kategori(h["keseluruhan"])
        cs = st.columns(5)
        cs[0].markdown(kartu("Skor keseluruhan", fmt(h["keseluruhan"]), badge(kat_all, KATEGORI_WARNA) if h["keseluruhan"] is not None else "Belum ada jawaban"), unsafe_allow_html=True)
        cs[1].markdown(kartu("Target rata-rata", fmt(h["target_rata"]), "Rata-rata target 5 domain"), unsafe_allow_html=True)
        cs[2].markdown(kartu("Temuan High", jml_prioritas(h, "High"), "Gap 2,0 atau lebih", "high"), unsafe_allow_html=True)
        cs[3].markdown(kartu("Temuan Medium", jml_prioritas(h, "Medium"), "Gap 1,0 sampai 1,99", "medium"), unsafe_allow_html=True)
        cs[4].markdown(kartu("Temuan Low", jml_prioritas(h, "Low"), "Gap di bawah 1,0", "low"), unsafe_allow_html=True)
        st.write("")

        data = []
        for d in h["domain"]:
            data.append({"Domain": d["domain"], "Nama Domain": d["nama"], "Total Skor": d["total"], "Rata-rata": d["rata"],
                         "Target": d["target"], "Gap": round(d["target"] - d["rata"], 2) if d["rata"] is not None else None,
                         "Kategori": d["kategori"]})
        df_rekap = pd.DataFrame(data)

        detail_data = []
        for b in h["butir"]:
            detail_data.append({"Kode": b["kode"], "Judul Butir": b["judul"], "Skor": b["skor"],
                                "Terjawab": f"{b['terjawab']}/5", "Target": b["target"], "Gap": b["gap"], "Prioritas": b["prioritas"]})
        df_detail = pd.DataFrame(detail_data)

        tab1, tab2, tab3, tab4 = st.tabs(["Tabel rekapitulasi", "Grafik rata-rata", "Detail per keterangan", "Laporan audit (Word)"])

        with tab1:
            st.subheader("Hasil audit per domain")
            st.dataframe(style_rekap(df_rekap, "Kategori", KATEGORI_WARNA, {"Total Skor": "{:.2f}", "Rata-rata": "{:.2f}", "Target": "{:.1f}", "Gap": "{:.2f}"}), hide_index=True)
            if h["keseluruhan"] is None:
                st.info("Belum ada jawaban yang diisi.")
            st.download_button("Unduh rekapitulasi (CSV)", data=df_rekap.to_csv(index=False).encode("utf-8-sig"),
                               file_name="rekap_audit_cobit5.csv", mime="text/csv")

        with tab2:
            st.subheader("Skor rata-rata per domain")
            dfc = df_rekap.dropna(subset=["Rata-rata"])
            if dfc.empty:
                st.info("Belum ada jawaban yang diisi.")
            else:
                sumbu_x = alt.X("Domain:N", sort=None, title=None, axis=alt.Axis(labelAngle=0, labelFontSize=13))
                batang = alt.Chart(dfc).mark_bar(color="#1F5FA8", size=48).encode(
                    x=sumbu_x, y=alt.Y("Rata-rata:Q", scale=alt.Scale(domain=[0, 5]), title="Skor rata-rata (skala 1–5)"),
                    tooltip=["Domain", "Nama Domain", alt.Tooltip("Rata-rata:Q", format=".2f"), alt.Tooltip("Target:Q", format=".1f"), "Kategori"])
                label = alt.Chart(dfc).mark_text(dy=-9, fontWeight="bold", color="#0F2B4C").encode(x=sumbu_x, y="Rata-rata:Q", text=alt.Text("Rata-rata:Q", format=".2f"))
                garis = alt.Chart(dfc).mark_tick(orient="horizontal", color="#B3261E", thickness=3, size=70).encode(x=sumbu_x, y="Target:Q")
                st.altair_chart((batang + label + garis).properties(height=340))
                st.caption("Batang biru menunjukkan skor rata-rata domain; garis merah menunjukkan target domain.")

        with tab3:
            st.subheader("Rincian skor per keterangan")
            st.dataframe(style_rekap(df_detail, "Prioritas", PRIORITAS_WARNA, {"Skor": "{:.2f}", "Target": "{:.1f}", "Gap": "{:.2f}"}), hide_index=True)
            st.download_button("Unduh detail (CSV)", data=df_detail.to_csv(index=False).encode("utf-8-sig"),
                               file_name="detail_audit_cobit5.csv", mime="text/csv")

        with tab4:
            st.subheader("Laporan hasil audit SI (format Word)")
            st.caption("Struktur laporan: halaman judul dan identitas, executive summary, pendahuluan, hasil audit (rekapitulasi, gap COBIT, temuan), rekomendasi dan prioritas, rencana aksi, kesimpulan, lampiran.")

            with st.expander("Pratinjau executive summary", expanded=True):
                for t in susun_ringkasan(meta, h):
                    st.write(t)

            if h["temuan"]:
                st.markdown("**Lengkapi analisis temuan** (opsional). Sebab sebaiknya diisi berdasarkan wawancara atau analisis, bukan dugaan.")
                pic_default = ambil(meta, "pic", "Kepala unit TI")
                for t in h["temuan"]:
                    with st.expander(f"{t['id']} · {t['kode']} {t['judul']} — gap {fmt(t['gap'])} ({t['prioritas']})"):
                        st.caption("Kondisi: " + teks_kondisi(t))
                        input_teks("Sebab (akar masalah)", f"sebab_{t['kode']}", area=True)
                        input_teks("Rekomendasi (kosongkan untuk rekomendasi standar)", f"rekom_{t['kode']}", area=True,
                                   placeholder=teks_rekom_default(t, pic_default))

            if h["n_terjawab"] == 0:
                st.info("Isi minimal satu jawaban pada halaman Form penilaian untuk membuat laporan.")
            else:
                docx_bytes = buat_laporan(meta, h)
                nama_file = f"Laporan_Audit_COBIT5_{date.today().isoformat()}.docx"
                st.download_button("Unduh laporan audit (Word .docx)", data=docx_bytes, file_name=nama_file,
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", type="primary")