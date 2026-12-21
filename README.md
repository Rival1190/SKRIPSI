# Klasifikasi Komentar Toxic pada Konten YouTube Bertema Karhutla Menggunakan Multinomial Naive Bayes (Studi Kasus: Kanal Ferry Irwandi)

Aplikasi web berbasis Streamlit ini merupakan implementasi sistem klasifikasi komentar *toxic* dan *non-toxic* untuk penelitian skripsi pada konten YouTube bertema kebakaran hutan dan lahan (karhutla) di kanal **Ferry Irwandi** (ID video: `-W8l4tLeLwY`). Pemodelan menggunakan algoritma **Multinomial Naive Bayes** dengan ekstraksi fitur **TF-IDF** (*unigram-bigram*) dan penanganan ketidakseimbangan kelas **SMOTE** khusus pada data latih.

## Fitur utama

1. **Uji Komentar**
   - Mengklasifikasikan satu komentar berbahasa Indonesia secara langsung menjadi `Toxic` atau `Non-Toxic`.
   - Menampilkan probabilitas kedua kelas (`P(Toxic | X)` dan `P(Non-Toxic | X)`), selisih *log-likelihood*, tahapan prapemrosesan teks (*case folding*, pembersihan URL/mention/emoji, dekode *leetspeak*, normalisasi slang, serta *stopword removal* Sastrawi yang mempertahankan kata negasi seperti *tidak, bukan, jangan, belum*), dan kontribusi *log-odds* tiap kata.
2. **Klasifikasi Massal**
   - Mendukung unggahan berkas `.csv` atau `.xlsx` (mendeteksi kolom komentar secara otomatis) serta pengambilan komentar langsung dari tautan atau ID video YouTube.
   - Dilengkapi opsi penyaringan Tahap 1 (menghapus komentar pemilik kanal, spam, tautan, emoji murni, duplikat, dan satu kata tanpa konteks), filter hasil, serta tombol unduh `.csv`.
3. **Evaluasi Model**
   - Membandingkan performa **MNB Standar** ($\alpha = 1,0$ tanpa SMOTE) dan **MNB + TF-IDF & SMOTE** ($\alpha = 0,2$) pada pembagian data uji terstratifikasi.
   - Menampilkan *Confusion Matrix* 2x2 (*TP, FN, FP, TN*), Akurasi, Presisi, *Recall*, F1-Score, Macro F1, serta 12 fitur kata/frasa penciri terkuat untuk kelas *Toxic* dan *Non-Toxic*.

## Struktur repositori

```text
klasifikasi-Komentar-Toxic-Karhutla/
├── streamlit_app.py           # Antarmuka utama aplikasi web Streamlit
├── requirements.txt           # Daftar dependensi Python
├── .streamlit/
│   └── config.toml            # Konfigurasi tema tampilan Streamlit
├── filter_dan_prelabel.py     # Aturan penyaringan komentar Tahap 1
├── scrape_komentar_youtube.py # Pengambilan komentar YouTube (API v3 / downloader)
├── ml/
│   ├── preprocessing.py       # Prapemrosesan teks bahasa Indonesia & Sastrawi
│   ├── smote_tfidf.py         # SMOTE pada matriks TF-IDF khusus data latih
│   ├── modeling.py            # Pelatihan, evaluasi, dan inferensi Multinomial NB
│   └── dataset_store.py       # Utilitas pembacaan dan penyimpanan dataset
└── models/
    ├── mnb_active.joblib      # Artefak vectorizer TF-IDF dan model MNB terlatih
    └── evaluation_report.json # Ringkasan metrik evaluasi dan fitur kata teratas
```

## Teknologi yang digunakan

- **Bahasa & Antarmuka:** Python 3.11, Streamlit
- **Pemelajaran Mesin & NLP:** `scikit-learn`, `PySastrawi`, `NumPy`, `SciPy`, `Joblib`
- **Pengolahan Data & Ekstraksi YouTube:** `Pandas`, `OpenPyXL`, `Requests`, `youtube-comment-downloader`

## Menjalankan secara lokal

```bash
git clone https://github.com/Rival1190/klasifikasi-Komentar-Toxic-Karhutla.git
cd klasifikasi-Komentar-Toxic-Karhutla
pip install -r requirements.txt
streamlit run streamlit_app.py
```

## Deploy ke Streamlit Community Cloud

1. Buka https://share.streamlit.io lalu pilih **Create app** > **Deploy a public app from GitHub**.
2. Isi **Repository** dengan `Rival1190/klasifikasi-Komentar-Toxic-Karhutla`, **Branch** `main`, dan **Main file path** `streamlit_app.py`.
3. Buka **Advanced settings**, pilih **Python version: 3.11**, lalu klik **Deploy**.
4. *(Opsional)* Untuk pengambilan komentar YouTube memakai YouTube Data API v3, tambahkan `YOUTUBE_API_KEY = "API_KEY_ANDA"` pada **App settings > Secrets**.
