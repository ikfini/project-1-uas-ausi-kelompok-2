"""Modul 202453035 - Rina Dewi Anggreini.
Audit SIMRS (Rumah Sakit Rawat Inap Sehat Sentosa) berbasis COBIT 5.

DATA, RISIKO, rumus skor, dan pembuat laporan diambil dari kode asli. Antarmuka ipywidgets diganti
Streamlit agar bisa dibuka dari menu utama."""
import base64
import html
import io
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st

from .util import ambil_store, input_teks, pilih_satu, pilih_skor, tampil_html

# Isi form (dari Tugas 1)
DATA = [
 {
  "kode": "EDM01",
  "nama": "Memastikan Penetapan dan Pemeliharaan Kerangka Tata Kelola",
  "kriteria": [
   "Tata kelola TI tidak ada; keputusan terkait SIMRS tidak terdokumentasi.",
   "Tata kelola TI belum sepenuhnya mendukung tujuan rumah sakit; peran dan tanggung jawab belum jelas.",
   "Tata kelola TI sesuai sebagian dengan tujuan rumah sakit; kebijakan ada tetapi belum konsisten diterapkan.",
   "Tata kelola TI selaras dengan sebagian besar tujuan rumah sakit dan dievaluasi secara berkala.",
   "Tata kelola TI sepenuhnya mendukung dan mengarahkan rumah sakit mencapai tujuannya, serta terus diperbaiki."
  ],
  "soal": [
   [
    "Apakah terdapat kebijakan atau SK direksi tentang tata kelola TI dan SIMRS?",
    "SK direksi, kebijakan TI"
   ],
   [
    "Apakah struktur, peran, dan tanggung jawab unit/komite TI ditetapkan secara jelas?",
    "Struktur organisasi, uraian tugas"
   ],
   [
    "Apakah direksi secara berkala mengevaluasi dan mengarahkan strategi TI?",
    "Notulen rapat, laporan evaluasi"
   ]
  ]
 },
 {
  "kode": "EDM02",
  "nama": "Memastikan Pengiriman Manfaat (Benefits Delivery)",
  "kriteria": [
   "Manfaat investasi TI tidak pernah diidentifikasi maupun diukur.",
   "Manfaat investasi TI diidentifikasi sebatas wacana dan belum diukur.",
   "Manfaat investasi TI diukur sebagian dan belum dikaitkan dengan tujuan rumah sakit.",
   "Manfaat investasi TI diukur berkala dan dikaitkan dengan sebagian besar tujuan rumah sakit.",
   "Manfaat investasi TI dioptimalkan, dipantau, dan dilaporkan kepada direksi secara berkelanjutan."
  ],
  "soal": [
   [
    "Apakah investasi TI (SIMRS, perangkat) didukung studi kelayakan atau business case?",
    "Business case, proposal anggaran"
   ],
   [
    "Apakah manfaat SIMRS (mis. waktu tunggu pendaftaran, akurasi tagihan) diukur dengan indikator?",
    "Laporan indikator mutu"
   ],
   [
    "Apakah portofolio investasi TI diprioritaskan sesuai kebutuhan pelayanan?",
    "Rencana anggaran TI, daftar prioritas"
   ]
  ]
 },
 {
  "kode": "EDM03",
  "nama": "Memastikan Optimalisasi Risiko",
  "kriteria": [
   "Risiko TI tidak dikenali dan tidak ada pihak yang bertanggung jawab.",
   "Risiko TI dikenali secara informal tanpa batas toleransi risiko.",
   "Risiko TI didokumentasikan sebagian; selera risiko belum ditetapkan resmi.",
   "Selera risiko ditetapkan dan risiko TI dilaporkan berkala kepada manajemen.",
   "Risiko TI dikelola proaktif, terintegrasi dengan manajemen risiko rumah sakit, dan terus dievaluasi."
  ],
  "soal": [
   [
    "Apakah direksi menetapkan selera atau toleransi risiko TI?",
    "Kebijakan manajemen risiko"
   ],
   [
    "Apakah risiko TI tercantum dalam register risiko rumah sakit?",
    "Register risiko"
   ],
   [
    "Apakah laporan risiko TI ditinjau oleh manajemen secara berkala?",
    "Laporan risiko, notulen rapat"
   ]
  ]
 },
 {
  "kode": "EDM04",
  "nama": "Memastikan Optimalisasi Sumber Daya",
  "kriteria": [
   "Kebutuhan sumber daya TI tidak pernah dinilai dan tidak ada pengelolaan.",
   "Sumber daya TI dikelola seadanya tanpa perencanaan kebutuhan.",
   "Kebutuhan sumber daya TI dinilai sebagian; pemanfaatan belum dipantau.",
   "Sumber daya TI direncanakan dan pemanfaatannya dipantau berkala.",
   "Sumber daya TI dioptimalkan, dievaluasi, dan disesuaikan secara berkelanjutan."
  ],
  "soal": [
   [
    "Apakah kebutuhan sumber daya TI (SDM, perangkat, anggaran) dinilai secara berkala?",
    "Analisis kebutuhan, rencana anggaran TI"
   ],
   [
    "Apakah direksi menyetujui alokasi sumber daya TI sesuai prioritas pelayanan?",
    "Persetujuan anggaran, notulen rapat"
   ],
   [
    "Apakah pemanfaatan sumber daya TI dipantau dan dievaluasi?",
    "Laporan pemanfaatan, hasil evaluasi"
   ]
  ]
 },
 {
  "kode": "EDM05",
  "nama": "Memastikan Transparansi kepada Pemangku Kepentingan",
  "kriteria": [
   "Tidak ada pelaporan TI kepada pemangku kepentingan.",
   "Pelaporan TI dilakukan lisan dan tidak teratur.",
   "Pelaporan TI ada tetapi belum terjadwal dan belum mencakup seluruh pemangku kepentingan.",
   "Pelaporan TI terjadwal, disetujui, dan disampaikan kepada pemangku kepentingan utama.",
   "Pelaporan TI transparan, tepat waktu, dan menjadi dasar pengambilan keputusan."
  ],
  "soal": [
   [
    "Apakah pemangku kepentingan (direksi, unit pelayanan, pengguna SIMRS) telah diidentifikasi?",
    "Daftar pemangku kepentingan"
   ],
   [
    "Apakah laporan kinerja dan kepatuhan TI disampaikan kepada direksi secara berkala?",
    "Laporan kepada direksi"
   ],
   [
    "Apakah ada mekanisme untuk menampung masukan pemangku kepentingan tentang layanan TI?",
    "Notulen rapat, formulir masukan"
   ]
  ]
 },
 {
  "kode": "APO01",
  "nama": "Mengelola Kerangka Manajemen TI",
  "kriteria": [
   "Tidak ada kebijakan, prosedur, maupun struktur pengelola TI.",
   "Prosedur TI hanya berupa kebiasaan lisan dan belum diformalkan.",
   "Kebijakan dan prosedur TI tertulis sebagian dan belum menyeluruh.",
   "Kebijakan, prosedur, dan struktur TI lengkap, disosialisasikan, dan ditinjau berkala.",
   "Kerangka manajemen TI terintegrasi, dipatuhi seluruh unit, dan diperbarui berkelanjutan."
  ],
  "soal": [
   [
    "Apakah terdapat SOP pengelolaan SIMRS yang terdokumentasi dan disahkan?",
    "Dokumen SOP"
   ],
   [
    "Apakah kebijakan TI disosialisasikan kepada seluruh unit pengguna?",
    "Daftar hadir sosialisasi, memo"
   ],
   [
    "Apakah pemisahan tugas dan peran pada SIMRS ditetapkan dengan jelas?",
    "Matriks peran, uraian tugas"
   ]
  ]
 },
 {
  "kode": "APO02",
  "nama": "Mengelola Strategi",
  "kriteria": [
   "Tidak ada rencana strategis TI.",
   "Rencana TI ada tetapi tidak merujuk pada strategi rumah sakit.",
   "Rencana strategis TI sebagian selaras dengan strategi rumah sakit; pelaksanaan belum dipantau.",
   "Rencana strategis TI selaras dan pelaksanaannya dipantau berkala.",
   "Rencana strategis TI terintegrasi dengan strategi rumah sakit dan disesuaikan dengan perubahan kebutuhan."
  ],
  "soal": [
   [
    "Apakah terdapat dokumen rencana strategis atau master plan TI?",
    "Renstra/master plan TI"
   ],
   [
    "Apakah rencana TI merujuk pada visi, misi, dan renstra rumah sakit?",
    "Renstra rumah sakit, pemetaan"
   ],
   [
    "Apakah capaian rencana TI dievaluasi secara berkala?",
    "Laporan capaian"
   ]
  ]
 },
 {
  "kode": "APO03",
  "nama": "Mengelola Arsitektur Enterprise",
  "kriteria": [
   "Tidak ada gambaran arsitektur sistem; aplikasi berjalan sendiri-sendiri.",
   "Gambaran arsitektur ada secara informal dan tidak terdokumentasi.",
   "Arsitektur terdokumentasi sebagian; integrasi antarmodul SIMRS belum menyeluruh.",
   "Arsitektur terdokumentasi, selaras dengan kebutuhan rumah sakit, dan ditinjau berkala.",
   "Arsitektur terintegrasi penuh, menjadi acuan pengembangan, dan diperbarui berkelanjutan."
  ],
  "soal": [
   [
    "Apakah terdapat dokumen arsitektur sistem (aplikasi, data, jaringan, dan infrastruktur) SIMRS?",
    "Dokumen arsitektur, diagram sistem"
   ],
   [
    "Apakah modul SIMRS (pendaftaran, rekam medis, farmasi, laboratorium, billing) terintegrasi dan saling bertukar data?",
    "Diagram integrasi, hasil uji integrasi"
   ],
   [
    "Apakah arsitektur sistem ditinjau dan diperbarui sesuai perubahan kebutuhan rumah sakit?",
    "Catatan revisi arsitektur"
   ]
  ]
 },
 {
  "kode": "APO04",
  "nama": "Mengelola Inovasi",
  "kriteria": [
   "Tidak ada upaya mengidentifikasi atau menilai teknologi baru.",
   "Ide inovasi muncul secara informal dan tidak ditindaklanjuti.",
   "Peluang inovasi dikumpulkan sebagian; penilaian manfaat dan kelayakan belum terstruktur.",
   "Peluang inovasi dinilai manfaat dan kelayakannya serta dilaporkan kepada manajemen.",
   "Inovasi dikelola berkelanjutan, hasilnya diukur, dan menjadi bagian dari strategi rumah sakit."
  ],
  "soal": [
   [
    "Apakah terdapat mekanisme untuk menampung usulan inovasi atau teknologi baru dari pengguna dan unit pelayanan?",
    "Formulir usulan, notulen rapat"
   ],
   [
    "Apakah usulan inovasi TI dinilai manfaat dan kelayakannya sebelum diputuskan?",
    "Hasil kajian, studi kelayakan"
   ],
   [
    "Apakah hasil inovasi yang diterapkan dipantau dan dilaporkan kepada manajemen?",
    "Laporan hasil inovasi"
   ]
  ]
 },
 {
  "kode": "APO05",
  "nama": "Mengelola Portofolio",
  "kriteria": [
   "Tidak ada daftar program, layanan, atau investasi TI.",
   "Daftar investasi TI ada tetapi tidak diprioritaskan.",
   "Portofolio TI dicatat sebagian; prioritas belum mengacu pada tujuan rumah sakit.",
   "Portofolio TI diprioritaskan sesuai tujuan rumah sakit dan dipantau berkala.",
   "Portofolio TI dievaluasi dan disesuaikan berkelanjutan untuk memaksimalkan nilai."
  ],
  "soal": [
   [
    "Apakah terdapat daftar program, layanan, dan investasi TI rumah sakit yang terdokumentasi?",
    "Daftar portofolio TI"
   ],
   [
    "Apakah prioritas investasi TI ditetapkan berdasarkan tujuan dan kebutuhan pelayanan?",
    "Kriteria prioritas, keputusan manajemen"
   ],
   [
    "Apakah kinerja program dan investasi TI dipantau serta dievaluasi secara berkala?",
    "Laporan pemantauan portofolio"
   ]
  ]
 },
 {
  "kode": "BAI01",
  "nama": "Mengelola Program dan Proyek",
  "kriteria": [
   "Tidak ada pengelolaan proyek TI.",
   "Proyek berjalan tanpa rencana tertulis; jadwal dan biaya sering menyimpang.",
   "Rencana proyek ada sebagian; pemantauan belum konsisten.",
   "Proyek direncanakan, dipantau, dan ditinjau setelah implementasi.",
   "Manajemen proyek terstandar, hasil terukur, dan menjadi bahan pembelajaran."
  ],
  "soal": [
   [
    "Apakah setiap proyek TI memiliki rencana (lingkup, jadwal, anggaran, penanggung jawab)?",
    "Dokumen rencana proyek"
   ],
   [
    "Apakah progres proyek dipantau dan dilaporkan kepada manajemen?",
    "Laporan progres"
   ],
   [
    "Apakah dilakukan review pascaimplementasi proyek?",
    "Laporan post-implementation review"
   ]
  ]
 },
 {
  "kode": "BAI03",
  "nama": "Mengelola Identifikasi dan Pembangunan Solusi",
  "kriteria": [
   "Kebutuhan pengguna tidak didokumentasikan dan tidak ada pengujian.",
   "Kebutuhan dikumpulkan informal; pengujian terbatas.",
   "Kebutuhan terdokumentasi sebagian; pengujian ada tetapi belum terstruktur.",
   "Kebutuhan terdokumentasi; solusi diuji (UAT) dan disetujui pengguna sebelum dirilis.",
   "Pengembangan mengikuti metodologi baku, kualitas terukur, dan dokumentasi lengkap."
  ],
  "soal": [
   [
    "Apakah kebutuhan pengguna (dokter, perawat, farmasi, kasir) didokumentasikan?",
    "Dokumen kebutuhan (SRS)"
   ],
   [
    "Apakah modul diuji (UAT) sebelum digunakan?",
    "Berita acara UAT"
   ],
   [
    "Apakah tersedia dokumentasi teknis dan panduan pengguna?",
    "Manual pengguna, dokumen teknis"
   ]
  ]
 },
 {
  "kode": "BAI04",
  "nama": "Mengelola Ketersediaan dan Kapasitas",
  "kriteria": [
   "Kebutuhan ketersediaan dan kapasitas tidak pernah dinilai.",
   "Kapasitas ditambah hanya setelah terjadi gangguan.",
   "Kapasitas dipantau sebagian; perencanaan kebutuhan belum terjadwal.",
   "Ketersediaan dan kapasitas dipantau dan direncanakan berkala.",
   "Kapasitas diprediksi dan dioptimalkan secara proaktif sesuai pertumbuhan layanan."
  ],
  "soal": [
   [
    "Apakah kebutuhan kapasitas server, jaringan, dan penyimpanan data dinilai?",
    "Analisis kapasitas"
   ],
   [
    "Apakah penggunaan sumber daya sistem dipantau secara berkala?",
    "Laporan monitoring sistem"
   ],
   [
    "Apakah rencana peningkatan kapasitas disusun berdasarkan hasil pemantauan?",
    "Rencana peningkatan kapasitas"
   ]
  ]
 },
 {
  "kode": "BAI06",
  "nama": "Mengelola Perubahan",
  "kriteria": [
   "Perubahan dilakukan tanpa permintaan, persetujuan, atau pencatatan.",
   "Perubahan dicatat tidak konsisten; persetujuan bersifat informal.",
   "Prosedur perubahan ada tetapi belum selalu diikuti.",
   "Perubahan melalui permintaan, persetujuan, pengujian, dan pencatatan.",
   "Perubahan terkelola penuh dengan rencana rollback dan evaluasi dampak."
  ],
  "soal": [
   [
    "Apakah ada prosedur permintaan dan persetujuan perubahan sistem?",
    "Formulir change request, SOP"
   ],
   [
    "Apakah perubahan diuji dan disertai rencana rollback?",
    "Catatan pengujian, rencana rollback"
   ],
   [
    "Apakah log perubahan sistem terdokumentasi?",
    "Change log"
   ]
  ]
 },
 {
  "kode": "BAI09",
  "nama": "Mengelola Aset",
  "kriteria": [
   "Tidak ada pencatatan aset TI.",
   "Aset TI dicatat sebagian tanpa pembaruan.",
   "Aset TI dicatat tetapi pemeriksaan fisik dan lisensi belum rutin.",
   "Aset TI dicatat lengkap, diperiksa berkala, dan lisensi dikelola.",
   "Siklus hidup aset TI dikelola penuh dan dioptimalkan berkelanjutan."
  ],
  "soal": [
   [
    "Apakah terdapat daftar inventaris aset TI (perangkat keras dan lunak) yang diperbarui?",
    "Daftar inventaris aset TI"
   ],
   [
    "Apakah lisensi perangkat lunak dikelola dan dipantau masa berlakunya?",
    "Daftar lisensi"
   ],
   [
    "Apakah dilakukan pemeriksaan fisik aset TI secara berkala?",
    "Berita acara pemeriksaan aset"
   ]
  ]
 },
 {
  "kode": "DSS01",
  "nama": "Mengelola Operasi",
  "kriteria": [
   "Tidak ada prosedur operasional; layanan sering terhenti.",
   "Operasional dilakukan reaktif tanpa jadwal.",
   "Prosedur operasional ada; pemantauan dan backup belum rutin.",
   "Operasional terjadwal; backup dan pemantauan dilakukan rutin.",
   "Operasional terotomasi, dipantau real-time, dan dioptimalkan berkelanjutan."
  ],
  "soal": [
   [
    "Apakah ada SOP operasional server, jaringan, dan backup data?",
    "Dokumen SOP"
   ],
   [
    "Apakah backup dilakukan terjadwal dan pemulihannya diuji?",
    "Log backup, hasil uji restore"
   ],
   [
    "Apakah ketersediaan (uptime) SIMRS dipantau?",
    "Laporan monitoring"
   ]
  ]
 },
 {
  "kode": "DSS02",
  "nama": "Mengelola Permintaan Layanan dan Insiden",
  "kriteria": [
   "Tidak ada mekanisme pelaporan insiden.",
   "Insiden dilaporkan lisan tanpa pencatatan.",
   "Insiden dicatat tetapi penyelesaian belum berdasarkan prioritas.",
   "Insiden dicatat, diprioritaskan, dan diselesaikan sesuai target waktu.",
   "Akar masalah dianalisis, pencegahan dilakukan, dan kepuasan pengguna dipantau."
  ],
  "soal": [
   [
    "Apakah tersedia helpdesk atau saluran pelaporan masalah SIMRS?",
    "Formulir atau log helpdesk"
   ],
   [
    "Apakah insiden dicatat, diprioritaskan, dan diselesaikan sesuai target waktu?",
    "Log insiden"
   ],
   [
    "Apakah dilakukan analisis akar masalah atas insiden berulang?",
    "Laporan analisis"
   ]
  ]
 },
 {
  "kode": "DSS03",
  "nama": "Mengelola Masalah",
  "kriteria": [
   "Masalah TI tidak dikelola; insiden yang sama terus berulang.",
   "Masalah ditangani setelah terjadi tanpa pencatatan.",
   "Masalah dicatat tetapi analisis akar penyebab belum konsisten.",
   "Masalah dicatat, dianalisis, dan solusi permanen dilaksanakan.",
   "Masalah diprediksi dan dicegah; pengetahuan solusi terdokumentasi dan dibagikan."
  ],
  "soal": [
   [
    "Apakah masalah TI (insiden berulang) dicatat dan diklasifikasikan?",
    "Daftar masalah (problem log)"
   ],
   [
    "Apakah akar penyebab masalah dianalisis dan solusi permanennya ditetapkan?",
    "Laporan analisis akar masalah"
   ],
   [
    "Apakah solusi masalah didokumentasikan sebagai basis pengetahuan?",
    "Basis pengetahuan, catatan solusi"
   ]
  ]
 },
 {
  "kode": "DSS04",
  "nama": "Mengelola Keberlangsungan",
  "kriteria": [
   "Tidak ada rencana kontinuitas maupun pemulihan.",
   "Ada upaya darurat (genset, pencatatan manual) tanpa dokumen resmi.",
   "Rencana kontinuitas ada tetapi belum diuji.",
   "Rencana diuji berkala dan staf dilatih.",
   "Rencana teruji, diperbarui, dan pemulihan terbukti sesuai target."
  ],
  "soal": [
   [
    "Apakah terdapat rencana kontinuitas bisnis (BCP) dan pemulihan bencana (DRP)?",
    "Dokumen BCP/DRP"
   ],
   [
    "Apakah tersedia prosedur manual saat SIMRS tidak dapat digunakan?",
    "SOP downtime, formulir manual"
   ],
   [
    "Apakah dilakukan simulasi pemulihan secara berkala?",
    "Laporan simulasi"
   ]
  ]
 },
 {
  "kode": "DSS05",
  "nama": "Mengelola Layanan Keamanan",
  "kriteria": [
   "Tidak ada kontrol akses; akun digunakan bersama.",
   "Akun tersedia tetapi hak akses tidak sesuai peran dan kata sandi lemah.",
   "Hak akses sesuai peran sebagian; tinjauan akses belum rutin.",
   "Hak akses berbasis peran dikelola, log aktivitas ditinjau, firewall dan antivirus aktif.",
   "Keamanan berlapis, dipantau berkelanjutan, dan diuji secara berkala."
  ],
  "soal": [
   [
    "Apakah setiap pengguna memiliki akun unik dengan hak akses sesuai peran?",
    "Daftar pengguna, matriks hak akses"
   ],
   [
    "Apakah firewall, antivirus, dan pembaruan keamanan diterapkan?",
    "Konfigurasi, laporan"
   ],
   [
    "Apakah log akses ke data rekam medis dipantau dan ditinjau?",
    "Audit log"
   ]
  ]
 },
 {
  "kode": "MEA01",
  "nama": "Memantau, Mengevaluasi, dan Menilai Kinerja dan Kesesuaian",
  "kriteria": [
   "Tidak ada pemantauan kinerja TI.",
   "Pemantauan dilakukan ad hoc tanpa indikator.",
   "Indikator ditetapkan sebagian; pelaporan tidak teratur.",
   "Indikator ditetapkan dan dilaporkan berkala kepada manajemen.",
   "Kinerja TI dipantau terus-menerus dan hasilnya dipakai untuk perbaikan."
  ],
  "soal": [
   [
    "Apakah terdapat indikator kinerja TI (KPI/SLA)?",
    "Dokumen KPI/SLA"
   ],
   [
    "Apakah laporan kinerja TI disusun secara berkala?",
    "Laporan kinerja TI"
   ],
   [
    "Apakah hasil pemantauan dipakai untuk perbaikan layanan?",
    "Rencana tindak lanjut"
   ]
  ]
 },
 {
  "kode": "MEA02",
  "nama": "Memantau, Mengevaluasi, dan Menilai Sistem Pengendalian Internal",
  "kriteria": [
   "Tidak ada evaluasi pengendalian internal TI.",
   "Evaluasi hanya dilakukan ketika muncul masalah.",
   "Evaluasi dilakukan tetapi belum terjadwal dan temuan belum ditindaklanjuti.",
   "Evaluasi terjadwal dan temuan ditindaklanjuti.",
   "Evaluasi berkelanjutan (audit internal rutin) dan kelemahan kontrol segera diperbaiki."
  ],
  "soal": [
   [
    "Apakah audit internal atau review TI dilakukan secara berkala?",
    "Program dan laporan audit"
   ],
   [
    "Apakah temuan dicatat dan ditindaklanjuti?",
    "Daftar temuan, tindak lanjut"
   ],
   [
    "Apakah hasil evaluasi dilaporkan kepada direksi?",
    "Laporan kepada direksi"
   ]
  ]
 },
 {
  "kode": "MEA03",
  "nama": "Memantau, Mengevaluasi, dan Menilai Kepatuhan terhadap Persyaratan Eksternal",
  "kriteria": [
   "Regulasi terkait TI tidak diidentifikasi.",
   "Regulasi diketahui sebagian dan tidak ada pemantauan kepatuhan.",
   "Regulasi diidentifikasi tetapi kepatuhan belum dinilai menyeluruh.",
   "Kepatuhan dinilai berkala dan ketidaksesuaian ditindaklanjuti.",
   "Kepatuhan dipantau berkelanjutan dan dilaporkan; perubahan regulasi diantisipasi."
  ],
  "soal": [
   [
    "Apakah daftar regulasi yang berlaku (rekam medis, data pribadi, akreditasi) telah diidentifikasi?",
    "Daftar regulasi"
   ],
   [
    "Apakah kesesuaian SIMRS/RME terhadap regulasi dinilai?",
    "Hasil penilaian, daftar periksa"
   ],
   [
    "Apakah terdapat persetujuan (informed consent) penggunaan data pasien?",
    "Formulir persetujuan"
   ]
  ]
 },
 {
  "kode": "MEA04",
  "nama": "Memantau Kepuasan Pengguna dan Mutu Layanan",
  "kriteria": [
   "Kepuasan pengguna tidak pernah dipantau.",
   "Keluhan pengguna ditampung secara informal tanpa pencatatan.",
   "Kepuasan pengguna diukur sebagian dan belum rutin.",
   "Kepuasan pengguna diukur berkala dan hasilnya dilaporkan kepada manajemen.",
   "Hasil pengukuran kepuasan dipakai berkelanjutan untuk meningkatkan mutu layanan."
  ],
  "soal": [
   [
    "Apakah kepuasan pengguna SIMRS diukur secara berkala?",
    "Hasil survei kepuasan"
   ],
   [
    "Apakah keluhan pengguna dicatat dan dianalisis?",
    "Daftar keluhan, laporan analisis"
   ],
   [
    "Apakah hasil pengukuran dilaporkan kepada manajemen?",
    "Laporan kepada manajemen"
   ]
  ]
 },
 {
  "kode": "MEA05",
  "nama": "Memantau Tindak Lanjut dan Perbaikan Berkelanjutan",
  "kriteria": [
   "Tidak ada tindak lanjut atas hasil pemantauan maupun audit.",
   "Tindak lanjut dilakukan seadanya tanpa pencatatan.",
   "Tindak lanjut dicatat tetapi batas waktu dan penanggung jawab belum jelas.",
   "Tindak lanjut memiliki penanggung jawab, batas waktu, dan dipantau.",
   "Perbaikan berkelanjutan berjalan dan efektivitas tindak lanjut dievaluasi."
  ],
  "soal": [
   [
    "Apakah rencana tindak lanjut memiliki penanggung jawab dan batas waktu?",
    "Rencana tindak lanjut"
   ],
   [
    "Apakah pelaksanaan tindak lanjut dipantau hingga selesai?",
    "Laporan status tindak lanjut"
   ],
   [
    "Apakah efektivitas perbaikan dievaluasi dan dilaporkan?",
    "Laporan evaluasi perbaikan"
   ]
  ]
 }
]

RISIKO = {
 "EDM01": "Arah dan tanggung jawab tata kelola TI tidak jelas.",
 "EDM02": "Investasi TI tidak terbukti memberi manfaat bagi pelayanan.",
 "EDM03": "Risiko kebocoran data dan gangguan sistem tidak terkendali.",
 "EDM04": "SDM, anggaran, atau perangkat TI kurang atau terbuang.",
 "EDM05": "Pimpinan mengambil keputusan tanpa informasi TI yang memadai.",
 "APO01": "Pengelolaan SIMRS tidak seragam antarunit.",
 "APO02": "Pengembangan TI tidak selaras dengan strategi rumah sakit.",
 "APO03": "Data antarmodul tidak sinkron atau ganda.",
 "APO04": "Peluang peningkatan mutu layanan terlewat.",
 "APO05": "Anggaran TI terserap pada hal yang bukan prioritas.",
 "BAI01": "Proyek terlambat, melebihi biaya, atau tidak sesuai lingkup.",
 "BAI03": "Aplikasi tidak sesuai kebutuhan pengguna atau mengandung kesalahan.",
 "BAI04": "Sistem lambat atau berhenti saat beban tinggi.",
 "BAI06": "Perubahan sistem menimbulkan gangguan layanan.",
 "BAI09": "Aset hilang, usang, atau lisensi tidak sah.",
 "DSS01": "Layanan terhenti dan data tidak dapat dipulihkan.",
 "DSS02": "Gangguan pelayanan berlangsung lama.",
 "DSS03": "Insiden yang sama terus berulang.",
 "DSS04": "Pelayanan rawat inap lumpuh saat terjadi bencana atau listrik padam.",
 "DSS05": "Data rekam medis diakses pihak yang tidak berwenang.",
 "MEA01": "Penurunan kinerja TI tidak terdeteksi.",
 "MEA02": "Kelemahan pengendalian internal tidak diperbaiki.",
 "MEA03": "Pelanggaran regulasi rekam medis dan data pribadi.",
 "MEA04": "Keluhan pengguna tidak tertangani.",
 "MEA05": "Temuan audit berulang pada periode berikutnya."
}

TARGET = 4
DOMAIN = {"EDM": "Evaluate, Direct and Monitor", "APO": "Align, Plan and Organize",
          "BAI": "Build, Acquire and Implement", "DSS": "Deliver, Service and Support",
          "MEA": "Monitor, Evaluate and Assess"}
BUKTI_AUDIT = [
    "Kebijakan, SK direksi, dan SOP pengelolaan SIMRS", "Struktur organisasi dan uraian tugas unit TI",
    "Rencana strategis atau master plan TI", "Register risiko dan rencana mitigasi risiko TI",
    "Dokumen kebutuhan sistem, berita acara UAT, dan manual pengguna", "Formulir dan log perubahan sistem",
    "Log backup, hasil uji restore, serta dokumen BCP/DRP", "Log insiden dan laporan helpdesk",
    "Daftar akun pengguna, matriks hak akses, dan audit log", "Laporan kinerja TI (KPI/SLA) dan laporan audit internal",
    "Daftar regulasi dan formulir persetujuan (informed consent) pasien"]

def bulat(x):
    """Pembulatan 2 desimal seperti hitungan manual/Excel (0,005 dibulatkan ke atas)."""
    return float(Decimal(str(round(float(x), 9))).quantize(Decimal("0.01"), ROUND_HALF_UP))

def kategori(x):
    for batas, nama in [(1.80, "Sangat Buruk"), (2.60, "Buruk"), (3.40, "Cukup"), (4.20, "Baik"), (5.00, "Sangat Baik")]:
        if round(x, 2) <= batas:
            return nama

def prioritas(gap):
    return "Tinggi" if gap >= 2 else "Sedang" if gap >= 1 else "Rendah"


class Nilai:
    def __init__(self, value):
        self.value = value

soal = [(p, n, t, b) for p in DATA for n, (t, b) in enumerate(p["soal"], 1)]

# ---------- Perhitungan ----------
def hitung(isian):
    proses, detail = [], []
    for p in DATA:
        nilai = []
        for n, ((tanya, bukti), (s, c)) in enumerate(zip(p["soal"], isian[p["kode"]]), 1):
            if s.value:
                nilai.append(s.value)
            detail.append({"Kode": f"{p['kode']}.{n}", "Pertanyaan": tanya, "Bukti": bukti,
                           "Skor": s.value or "Belum dapat dinilai", "Catatan": c.value})
        skor = bulat(sum(nilai) / len(nilai)) if nilai else None
        gap = None if skor is None else bulat(max(0, TARGET - skor))
        proses.append({"Domain": p["kode"][:3], "Proses": p["kode"], "Nama": p["nama"], "Skor aktual": skor,
                       "Target": TARGET, "Gap": gap, "Terisi": f"{len(nilai)}/{len(p['soal'])}",
                       "Kategori": kategori(skor) if nilai else "Belum dapat dinilai"})
    proses = pd.DataFrame(proses)
    proses["Skor aktual"] = proses["Skor aktual"].astype(float)
    proses["Gap"] = proses["Gap"].astype(float)

    rekap = []
    for nama, grup in [(d, proses[proses["Domain"] == d]) for d in DOMAIN] + [("Keseluruhan", proses)]:
        x = grup["Skor aktual"].mean()
        ada = pd.notna(x)
        rekap.append({"Domain": nama, "Skor aktual": bulat(x) if ada else None, "Target": TARGET,
                      "Gap": bulat(max(0, TARGET - bulat(x))) if ada else None,
                      "Kategori": kategori(bulat(x)) if ada else "Belum dapat dinilai"})

    temuan = []
    for _, r in proses[proses["Gap"] > 0].sort_values("Gap", ascending=False).iterrows():
        lemah = [d for d in detail if d["Kode"].startswith(r["Proses"]) and d["Skor"] in (1, 2, 3)]
        temuan.append({
            "No": len(temuan) + 1, "Kode proses": r["Proses"],
            "Temuan": "; ".join(f"{d['Kode']} skor {d['Skor']}" + (f" ({d['Catatan']})" if d["Catatan"] else "") for d in lemah),
            "Risiko / dampak": RISIKO[r["Proses"]],
            "Rekomendasi": "Lengkapi dan terapkan secara konsisten: " + "; ".join(d["Bukti"] for d in lemah) + ".",
            "Prioritas": prioritas(r["Gap"])})
    return proses, pd.DataFrame(rekap), pd.DataFrame(temuan), pd.DataFrame(detail)

def grafik(rekap):
    d = rekap[rekap["Domain"] != "Keseluruhan"]
    fig, ax = plt.subplots(figsize=(7, 3.5))
    y = d["Skor aktual"].astype(float).fillna(0)
    ax.barh(d["Domain"], y, color="#0f766e")
    ax.axvline(TARGET, color="#b91c1c", linestyle="--", label="Target 4")
    for i, v in enumerate(d["Skor aktual"]):
        ax.text(y.iloc[i] + 0.05, i, "belum dinilai" if pd.isna(v) else f"{v:.2f}", va="center")
    ax.set_xlim(0, 5.8); ax.invert_yaxis(); ax.legend(loc="lower right")
    buf = io.BytesIO(); fig.savefig(buf, format="png", bbox_inches="tight"); plt.close(fig)
    return f"<img style='max-width:100%' src='data:image/png;base64,{base64.b64encode(buf.getvalue()).decode()}'>"

def tabel(df):
    return df.fillna("-").to_html(index=False, border=1)

def laporan_html(proses, rekap, temuan, detail, identitas, cek_bukti, cat_bukti, kesimpulan):
    e = html.escape
    total = rekap.iloc[-1]
    belum = int((detail["Skor"] == "Belum dapat dinilai").sum())
    if pd.isna(total["Skor aktual"]):
        otomatis = "Belum ada pertanyaan yang dinilai."
    else:
        otomatis = (f"Rata-rata keseluruhan {total['Skor aktual']:.2f} (kategori {total['Kategori']}) dengan target {TARGET}. "
                    f"Terdapat {len(temuan)} proses di bawah target.")
        if belum:
            otomatis += f" Hasil bersifat sementara karena {belum} pertanyaan belum dapat dinilai."
    info = "".join(f"<b>{k}:</b> {e(v.value) or '................'}<br>" for k, v in identitas.items())
    bukti = pd.DataFrame({"Dokumen / bukti": BUKTI_AUDIT, "Status": [c.value for c in cek_bukti], "Catatan": [c.value for c in cat_bukti]})
    return f"""<style>.lap{{font-family:Arial;max-width:900px}} .lap table{{border-collapse:collapse;width:100%}}
.lap th,.lap td{{padding:5px 8px;text-align:left;vertical-align:top}} .lap h3{{color:#0f766e}}</style>
<div class='lap'><h2>Hasil Audit SIMRS Berbasis COBIT 5</h2><p>{info}<b>Tanggal cetak:</b> {date.today():%d-%m-%Y}</p>
<h3>Rekapitulasi per Domain</h3>{tabel(rekap)}{grafik(rekap)}
<h3>Skor per Proses</h3>{tabel(proses)}
<h3>Temuan dan Rekomendasi</h3>{tabel(temuan) if len(temuan) else "<p>Tidak ada proses di bawah target dari data yang sudah dinilai.</p>"}
<h3>Daftar Bukti</h3>{tabel(bukti)}
<h3>Kesimpulan</h3><p>{e(kesimpulan.value or otomatis)}</p>
<p style='margin-top:40px'>Auditee,<br><br><br>( ............................ )</p>
<p>Auditor,<br><br><br>( Rina Dewi Anggreini )<br>NIM 202453035</p></div>"""


# ============================ ANTARMUKA STREAMLIT ============================
AWALAN = "m035"
STATUS_BUKTI = ["Belum diperiksa", "Tersedia", "Tidak tersedia"]
NAMA_IDENTITAS = ["Organisasi", "Sistem", "Auditor", "Lokasi", "Periode", "Narasumber", "Jabatan"]
IDENT_AWAL = {
    "Organisasi": "Rumah Sakit Rawat Inap Sehat Sentosa",
    "Sistem": "SIMRS (pendaftaran, rekam medis elektronik, farmasi, laboratorium, billing)",
    "Auditor": "Rina Dewi Anggreini (202453035)",
}
LABEL_IDENTITAS = {"Lokasi": "Lokasi audit", "Periode": "Periode / tanggal", "Jabatan": "Jabatan narasumber"}


def excel_bytes(proses, rekap, temuan, detail):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as x:
        for sheet, df in [("Rekapitulasi", rekap), ("Proses", proses), ("Temuan", temuan), ("Jawaban", detail)]:
            df.to_excel(x, sheet_name=sheet, index=False)
    return buf.getvalue()


def render():
    S = ambil_store(AWALAN, skor={}, cat={}, ident={}, status={}, cbukti={}, kesimpulan="")
    ident = S["ident"]
    samping = st.sidebar.container()

    st.title("Audit SIMRS Berbasis COBIT 5")
    st.caption("Rumah Sakit Rawat Inap Sehat Sentosa · 202453035 Rina Dewi Anggreini")

    tab_ident, tab_form, tab_bukti, tab_hasil = st.tabs(["Identitas", "Form penilaian", "Bukti dan kesimpulan", "Hasil audit"])

    with tab_ident:
        for nama in NAMA_IDENTITAS:
            input_teks(AWALAN, ident, nama, LABEL_IDENTITAS.get(nama, nama), IDENT_AWAL.get(nama, ""))

    with tab_form:
        urutan = list(DOMAIN)
        tabs_domain = st.tabs(urutan)
        for dom, tab in zip(urutan, tabs_domain):
            with tab:
                st.caption(DOMAIN[dom])
                for p in DATA:
                    if p["kode"][:3] != dom:
                        continue
                    with st.container(border=True):
                        st.markdown(f"**{p['kode']}: {p['nama']}**")
                        with st.expander("Kriteria skor 1 sampai 5"):
                            for i, k in enumerate(p["kriteria"], 1):
                                st.markdown(f"{i}. {k}")
                        for n, (tanya, bukti) in enumerate(p["soal"], 1):
                            st.markdown(f"{n}. {tanya}")
                            st.caption(f"Bukti: {bukti}")
                            pilih_skor(AWALAN, S["skor"], f"{p['kode']}_{n}", f"Skor {p['kode']}.{n}", label_visibility="collapsed")
                            input_teks(AWALAN, S["cat"], f"{p['kode']}_{n}", f"Catatan {p['kode']}.{n}",
                                       placeholder="Catatan (opsional)", label_visibility="collapsed")

    with tab_bukti:
        st.markdown("**Daftar bukti audit**")
        for i, b in enumerate(BUKTI_AUDIT, 1):
            c1, c2 = st.columns([3, 2])
            with c1:
                pilih_satu(AWALAN, S["status"], f"s{i}", f"{i}. {b}", STATUS_BUKTI, "Belum diperiksa")
            with c2:
                input_teks(AWALAN, S["cbukti"], f"c{i}", f"Catatan bukti {i}", placeholder="Catatan bukti")
        S["kesimpulan"] = st.text_area("Kesimpulan (kosongkan agar dibuat otomatis)", value=S["kesimpulan"], key=f"{AWALAN}_w_kesimpulan")

    with tab_hasil:
        tampil_hasil(S, ident)

    # Bilah samping diisi paling akhir supaya hitungan skor sudah memuat klik terbaru.
    with samping:
        st.markdown("**Skala Likert**")
        for k, v in enumerate(["Sangat Buruk", "Buruk", "Cukup", "Baik", "Sangat Baik"], 1):
            st.markdown(f"{k}. {v}")
        st.caption("Pertanyaan yang dibiarkan kosong dihitung sebagai belum dapat dinilai.")
        n_nilai = sum(1 for v in S["skor"].values() if v)
        st.progress(n_nilai / len(soal))
        st.caption(f"{n_nilai} dari {len(soal)} pertanyaan dinilai")


def tampil_hasil(S, ident):
    if not any(S["skor"].values()):
        st.info("Isi minimal satu skor pada tab Form penilaian, lalu laporan akan muncul di sini.")
        return
    isian = {p["kode"]: [(Nilai(S["skor"].get(f"{p['kode']}_{n}")), Nilai(S["cat"].get(f"{p['kode']}_{n}", "")))
                         for n in range(1, len(p["soal"]) + 1)] for p in DATA}
    identitas = {k: Nilai(ident.get(k, IDENT_AWAL.get(k, ""))) for k in NAMA_IDENTITAS}
    cek = [Nilai(S["status"].get(f"s{i}", "Belum diperiksa")) for i in range(1, len(BUKTI_AUDIT) + 1)]
    cat = [Nilai(S["cbukti"].get(f"c{i}", "")) for i in range(1, len(BUKTI_AUDIT) + 1)]
    proses, rekap, temuan, detail = hitung(isian)
    laporan = laporan_html(proses, rekap, temuan, detail, identitas, cek, cat, Nilai(S["kesimpulan"]))
    tampil_html(laporan, 1600)
    d1, d2, _ = st.columns([1, 1, 2])
    d1.download_button("Unduh Excel (.xlsx)", data=excel_bytes(proses, rekap, temuan, detail),
                       file_name="Audit_SIMRS_Rina.xlsx", type="primary",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    d2.download_button("Unduh laporan (.html)", data=("<meta charset='utf-8'>" + laporan).encode("utf-8"),
                       file_name="Audit_SIMRS_Rina.html", mime="text/html")
