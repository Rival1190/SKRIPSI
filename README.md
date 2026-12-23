# Klasifikasi Komentar Toxic pada Konten YouTube Bertema Karhutla Menggunakan Multinomial Naive Bayes (Studi Kasus: Kanal Ferry Irwandi)

Aplikasi web berbasis Streamlit ini merupakan implementasi lengkap (4 modul, tema visual *Gambut & Asap*) dari sistem klasifikasi komentar *toxic* dan *non-toxic* untuk penelitian skripsi pada konten YouTube bertema kebakaran hutan dan lahan (karhutla) di kanal **Ferry Irwandi** (ID video: `-W8l4tLeLwY`). Pemodelan menggunakan algoritma **Multinomial Naive Bayes** dengan ekstraksi fitur **TF-IDF** (*unigram-bigram*) dan penanganan ketidakseimbangan kelas **SMOTE** khusus pada data latih.

## Fitur utama (4 modul)

1. **Uji Komentar MNB**
   - Prediksi satu komentar berbahasa Indonesia lengkap dengan skor probabilitas `P(Toxic | X)` dan `P(Non-Toxic | X)`, selisih *log-likelihood*, jejak 3 tahap prapemrosesan Sastrawi (pelestari kata negasi *tidak, bukan, jangan, belum*), dan kontribusi bobot *log-odds* tiap kata.
2. **Eksplorasi & Pelabelan**
   - Menelusuri 2.791 komentar bersih (`dataset_tahap1_filtered.csv`) dengan filter kategori, pencarian, paginasi, panel inspeksi komentar, verifikasi label manual langsung pada sesi aktif, serta unduhan hasil berformat `.xlsx` dan `.csv`.
3. **Batch CSV & YouTube**
   - Unggah berkas `.csv`/`.xlsx` atau ambil komentar langsung dari tautan/ID video YouTube, lengkap dengan penyaringan spam Tahap 1, filter pratinjau, dan ekspor hasil `.xlsx` serta `.csv`.
4. **Evaluasi Model MNB**
   - Perbandingan empiris **MNB Standar** ($\alpha = 1,0$ tanpa SMOTE) dan **MNB + TF-IDF & SMOTE** ($\alpha = 0,2$), menampilkan *Confusion Matrix* 2x2, *Waffle Grid* proporsi dataset 100 sel, 12 fitur kata penciri terkuat kedua kelas, serta panel **Konfigurasi Eksperimen & Latih Ulang Model MNB** langsung di antarmuka web.

## Struktur repositori

```text
SKRIPSI/
├── streamlit_app.py              # Antarmuka Streamlit lengkap 4 modul
├── requirements.txt              # Daftar dependensi Python
├── .streamlit/
│   └── config.toml               # Konfigurasi tema Gambut & Asap
├── dataset_tahap1_filtered.csv   # 2.791 komentar bersih untuk eksplorasi & latih ulang
├── filter_dan_prelabel.py        # Aturan penyaringan komentar Tahap 1
├── scrape_komentar_youtube.py    # Pengambilan komentar YouTube (API v3 / downloader)
├── ml/
│   ├── preprocessing.py          # Prapemrosesan teks bahasa Indonesia & Sastrawi
│   ├── smote_tfidf.py            # SMOTE pada matriks TF-IDF khusus data latih
│   ├── modeling.py               # Pelatihan, evaluasi, dan inferensi Multinomial NB
│   └── dataset_store.py          # Utilitas pembacaan dan penyimpanan dataset
└── models/
    ├── mnb_active.joblib         # Artefak vectorizer TF-IDF dan model MNB terlatih
    └── evaluation_report.json    # Ringkasan metrik evaluasi dan fitur kata teratas
```

## Menjalankan secara lokal

```bash
git clone https://github.com/Rival1190/SKRIPSI.git
cd SKRIPSI
pip install -r requirements.txt
streamlit run streamlit_app.py
```

## Deploy ke Streamlit Community Cloud

1. Buka https://share.streamlit.io lalu pilih **Create app** > **Deploy a public app from GitHub**.
2. Isi **Repository** dengan `Rival1190/SKRIPSI`, **Branch** `main`, dan **Main file path** `streamlit_app.py`.
3. Buka **Advanced settings**, pilih **Python version: 3.11**, lalu klik **Deploy**.
4. *(Opsional)* Untuk pengambilan komentar YouTube memakai YouTube Data API v3, tambahkan `YOUTUBE_API_KEY = "API_KEY_ANDA"` pada **App settings > Secrets**.
