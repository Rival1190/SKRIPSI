# Karhutla Toxic Guard (Streamlit)

Aplikasi web klasifikasi komentar *toxic* dan *non-toxic* pada konten YouTube bertema karhutla (studi kasus kanal Ferry Irwandi) menggunakan Multinomial Naive Bayes (TF-IDF + SMOTE).

## Menjalankan secara lokal

```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

## Cara deploy ke Streamlit Community Cloud

1. Buat repositori baru di GitHub, lalu unggah (*push*) seluruh isi folder `deploy_streamlit` ini ke cabang `main`.
2. Buka https://share.streamlit.io dan klik **Create app**.
3. Pilih repositori GitHub tersebut, cabang `main`, dan isi **Main file path** dengan `streamlit_app.py`.
4. Di bagian **Advanced settings**, pilih **Python version: 3.11** (selaras dengan `scikit-learn==1.8.0` dan `numpy==2.4.4` pada `requirements.txt`), lalu klik **Deploy**.
5. (Opsional) Jika ingin mengambil komentar YouTube memakai YouTube Data API v3, tambahkan `YOUTUBE_API_KEY = "ISI_KEY_ANDA"` pada menu **App settings > Secrets**.
