Audit COBIT 5 - gabungan program kelompok

Menjalankan di komputer sendiri
  pip install -r requirements.txt
  streamlit run app.py

Menjalankan di Google Colab
  Buka Jalankan_di_Colab.ipynb, jalankan sel dari atas ke bawah, lalu klik tautan yang muncul.

Susunan folder
  app.py             menu utama dan halaman beranda
  modul/aula_029.py  program 202453029 (antarmuka ditulis ulang ke Streamlit)
  modul/rina_035.py  program 202453035 (antarmuka ditulis ulang ke Streamlit)
  modul/mhs_081.py   program 202453081 (kode asli, dibungkus ke fungsi render)
  modul/mhs_082.py   program 202453082 (kode asli, dibungkus ke fungsi render)
  modul/util.py      fungsi bantu untuk modul 029 dan 035

Mengganti program seseorang: tulis modul baru yang punya fungsi render(), lalu ubah nama modulnya
di daftar ANGGOTA pada app.py. Nama 081 dan 082 bisa diisi di daftar yang sama.
