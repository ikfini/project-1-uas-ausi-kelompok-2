"""Fungsi bantu bersama untuk modul yang antarmukanya ditulis ulang ke Streamlit (029 dan 035).

Streamlit membuang nilai widget yang tidak ditampilkan pada satu kali jalan. Karena menu utama
berpindah antarmodul, setiap jawaban disalin ke dict milik modul (store) dan widget diisi lagi
dari dict itu saat ditampilkan kembali.
"""
import streamlit as st


def ambil_store(awalan, **awal):
    kunci = f"{awalan}_store"
    if kunci not in st.session_state:
        st.session_state[kunci] = {k: (v.copy() if hasattr(v, "copy") else v) for k, v in awal.items()}
    return st.session_state[kunci]


def input_teks(awalan, store, kunci, label, default="", area=False, **kw):
    fn = st.text_area if area else st.text_input
    nilai = fn(label, value=store.get(kunci, default), key=f"{awalan}_w_{kunci}", **kw)
    store[kunci] = nilai
    return nilai


def pilih_satu(awalan, store, kunci, label, opsi, default=None, **kw):
    awal = store.get(kunci, default)
    idx = list(opsi).index(awal) if awal in list(opsi) else None
    nilai = st.selectbox(label, list(opsi), index=idx, key=f"{awalan}_w_{kunci}", **kw)
    store[kunci] = nilai
    return nilai


def pilih_skor(awalan, store, kunci, label, opsi=(1, 2, 3, 4, 5), **kw):
    awal = store.get(kunci)
    idx = list(opsi).index(awal) if awal in list(opsi) else None
    nilai = st.radio(label, list(opsi), index=idx, horizontal=True, key=f"{awalan}_r_{kunci}", **kw)
    store[kunci] = nilai
    return nilai


def tampil_html(isi, tinggi=1500):
    """Tampilkan HTML utuh di dalam iframe. Memakai st.iframe bila ada, kalau tidak jatuh ke components.html."""
    if hasattr(st, "iframe"):
        st.iframe(isi, height=tinggi)
    else:
        import streamlit.components.v1 as components
        components.html(isi, height=tinggi, scrolling=True)
