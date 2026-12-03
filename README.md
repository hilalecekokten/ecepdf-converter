# 📄 ECE PDF — Modern Belge & PDF Dönüştürücü

**ECE PDF**, Python ve Streamlit kullanılarak geliştirilmiş, minimalist pastel tonlar ve soft neon mavi detaylarla tasarlanmış kurumsal ve modern bir belge dönüştürme web uygulamasıdır.

---

## 🚀 Temel Özellikler

1. **PDF'i Word'e (.docx) Dönüştürme:**
   - Tablo, metin ve sayfa düzenlerini koruyarak `pdf2docx` motoru ile yüksek doğrulukta Microsoft Word formatına aktarır.
2. **PDF Birleştirici (Merge):**
   - Birden fazla PDF dosyasını `pypdf` altyapısı ile sıralı olarak tek bir PDF dosyasında birleştirir.
3. **Görselleri PDF'e Dönüştürme (JPG / PNG):**
   - Tek veya birden fazla görseli (JPG, JPEG, PNG) sayfa sayfa düzenleyerek tek bir PDF dokümanı haline getirir.
4. **Word'ü (.docx) PDF'e Dönüştürme:**
   - Word belgelerini saf Python (`reportlab` & `python-docx`) motoru ile harici LibreOffice veya Word kurulumuna gerek kalmadan doğrudan bulut ortamlarında (Render, Linux, Docker) hatasız PDF'e dönüştürür.
5. **Modern Kullanıcı Deneyimi:**
   - Açık tema, yumuşak neon mavi vurgular, şık kart tasarımları, dosya boyutu hesaplayıcı, görsel önizleme alanı ve resmi, profesyonel bildirim dili.

---

## 📁 Proje Dizin Yapısı

```text
├── app.py                  # Ana Streamlit uygulama kodu
├── requirements.txt        # Gerekli bağımlılıklar ve kütüphane sürümleri
├── .streamlit/
│   └── config.toml         # Streamlit sunucu ve tema yapılandırması
└── README.md               # Kurulum ve canlıya alma kılavuzu
```

---

## 💻 Yerel Ortamda Çalıştırma (Local Setup)

1. **Gereksinimleri Yükleyin:**
   ```bash
   pip install -r requirements.txt
   ```

2. **Uygulamayı Başlatın:**
   ```bash
   streamlit run app.py
   ```

3. Tarayıcınızda açılan `http://localhost:8501` adresine gidin.

---

## ☁️ Render.com Üzerinde Canlıya Alma (Deployment Guide)

Render'da **Web Service** olarak ücretsiz veya ücretli planda dakikalar içinde yayına alabilirsiniz:

1. **GitHub Deposu Oluşturun:**
   - Bu proje klasörünü GitHub hesabınıza yeni bir repository olarak push edin:
     ```bash
     git init
     git add .
     git commit -m "ECE PDF ilk sürüm"
     git branch -M main
     git remote add origin https://github.com/KULLANICI_ADINIZ/ece-pdf.git
     git push -u origin main
     ```

2. **Render Dashboard'a Gidin:**
   - [render.com](https://render.com) adresine giriş yapın.
   - **New +** > **Web Service** seçeneğine tıklayın.
   - GitHub deponuzu bağlayın.

3. **Yapılandırma Ayarlarını Girin:**
   - **Name:** `ece-pdf` (veya istediğiniz bir isim)
   - **Language / Runtime:** `Python 3`
   - **Region:** Frankfurt (EU) veya size en yakın bölge
   - **Branch:** `main`
   - **Build Command:**
     ```bash
     pip install -r requirements.txt
     ```
   - **Start Command:**
     ```bash
     streamlit run app.py --server.port $PORT --server.address 0.0.0.0 --server.enableCORS false --server.enableXsrfProtection false
     ```

4. **Deploy:**
   - **Create Web Service** butonuna tıklayın.
   - Render otomatik olarak bağımlılıkları yükleyecek ve `https://ece-pdf.onrender.com` gibi canlı bir bağlantı sağlayacaktır.

