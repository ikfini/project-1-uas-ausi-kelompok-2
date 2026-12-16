"""Menu utama: gabungan program audit COBIT 5 dari anggota kelompok.

Jalankan dengan:  streamlit run app.py
Setiap anggota punya satu berkas di folder modul/. Untuk menambah atau mengganti program anggota,
buat modul baru yang punya fungsi render(), lalu daftarkan di daftar ANGGOTA di bawah.
"""
import importlib
import traceback

import streamlit as st

st.set_page_config(page_title="Audit COBIT 5 - Kelompok", layout="wide")

ANGGOTA = [
    {
        "label": "Ikfini Khaula Khakiki (202453029)",
        "nim": "202453029", "nama": "Ikfini Khaula Khakiki",
        "objek": "PT FinTech Digital Nusantara, layanan dompet digital dan P2P lending",
        "isi": "75 pertanyaan (25 proses × 3), target skor bisa diatur, ringkasan eksekutif, ekspor Excel dan HTML",
        "modul": "modul.Ikfini_029",
    },
    {
        "label": "Rina Dewi Anggreini (202453035)",
        "nim": "202453035", "nama": "Rina Dewi Anggreini",
        "objek": "SIMRS Rumah Sakit Rawat Inap Sehat Sentosa",
        "isi": "75 pertanyaan dengan rubrik skor per proses, bukti audit per pertanyaan, daftar bukti, ekspor Excel dan HTML",
        "modul": "modul.Rina_035",
    },
    {
        "label": "Rohma Puspaningtyas (202453081)",
        "nim": "202453081", "nama": "Rohma Puspaningtyas",
        "objek": "Objek audit diisi di halaman Rekapitulasi",
        "isi": "125 pertanyaan (25 proses × 5) dengan tabel skala, rekap dan grafik, laporan Word (.docx)",
        "modul": "modul.Rohma_081",
    },
    {
        "label": "Syeril Meysila Widya (202453082)",
        "nim": "202453082", "nama": "Syeril Meysila Widya",
        "objek": "Objek audit diisi di halaman Rekapitulasi",
        "isi": "125 pertanyaan (25 proses × 5), rekap dan grafik, laporan Word (.docx)",
        "modul": "modul.Syeril_082",
    },
]
PETA = {a["label"]: a for a in ANGGOTA}


def buka(label):
    st.session_state["menu_utama"] = label


def ke_beranda():
    st.session_state["menu_utama"] = None


def menu_tengah(di_beranda):
    """Dropdown nama anggota di tengah halaman. Di halaman program ada juga tombol kembali ke Beranda."""
    kiri, tengah, kanan = st.columns([1, 2, 1])
    with tengah:
        st.selectbox("Pilih anggota", [a["label"] for a in ANGGOTA], index=None, key="menu_utama",
                     placeholder="Klik untuk memilih nama anggota", label_visibility="collapsed")
    if not di_beranda:
        with kanan:
            st.button("Kembali ke Beranda", on_click=ke_beranda, use_container_width=True)


def halaman_beranda():
    st.markdown("<h1 style='text-align:center'>Audit Sistem Informasi dengan COBIT 5</h1>", unsafe_allow_html=True)
    st.markdown("<p style='text-align:center'>Pilih nama anggota kelompok untuk membuka programnya.</p>", unsafe_allow_html=True)
    menu_tengah(True)
    st.write("")
    kolom = st.columns(2)
    for i, a in enumerate(ANGGOTA):
        with kolom[i % 2]:
            with st.container(border=True):
                st.subheader(a["nama"] or f"Mahasiswa {a['nim']}")
                st.caption(f"NIM {a['nim']}")
                st.write(f"Objek: {a['objek']}")
                st.write(f"Isi program: {a['isi']}")
                st.button("Buka program", key=f"buka_{a['nim']}", on_click=buka, args=(a["label"],))
    st.divider()
    st.caption("Jawaban dan identitas audit disimpan terpisah untuk tiap program selama sesi browser masih terbuka. "
               "Menutup tab atau memuat ulang halaman mengosongkan semuanya, jadi unduh laporan sebelum keluar.")


pilihan = st.session_state.get("menu_utama")
if pilihan is None:
    halaman_beranda()
else:
    menu_tengah(False)
    st.divider()
    try:
        importlib.import_module(PETA[pilihan]["modul"]).render()
    except Exception:
        st.error("Program ini gagal dijalankan. Menu lain tetap bisa dibuka.")
        st.code(traceback.format_exc())