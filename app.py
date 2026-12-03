import io
import os
import tempfile
import html
import streamlit as st
from PIL import Image

# Third-party document libraries
import pypdf
from pdf2docx import Converter
from docx import Document
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors

# ==========================================
# SAYFA YAPILANDIRMASI & TEMA AYARLARI
# ==========================================
st.set_page_config(
    page_title="ECE PDF | Akıllı Belge ve PDF Çözümleri",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Modern açık tema ve neon soft mavi detaylar
CUSTOM_CSS = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@300;400;500;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    /* Ana Arka Plan */
    .stApp {
        background: linear-gradient(180deg, #f8fafc 0%, #f1f5f9 100%);
    }

    /* Üst Başlık Kartı */
    .brand-hero {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 18px;
        padding: 26px 32px;
        margin-bottom: 24px;
        box-shadow: 0 4px 20px -2px rgba(14, 165, 233, 0.08);
        display: flex;
        align-items: center;
        justify-content: space-between;
    }

    .brand-title {
        font-size: 2.1rem;
        font-weight: 800;
        letter-spacing: -0.03em;
        color: #0f172a;
        margin: 0;
        display: flex;
        align-items: center;
        gap: 12px;
    }

    .brand-title span.neon-accent {
        color: #0ea5e9;
        text-shadow: 0 0 16px rgba(14, 165, 233, 0.35);
    }

    .brand-subtitle {
        color: #64748b;
        font-size: 0.96rem;
        margin-top: 6px;
        margin-bottom: 0;
    }

    .badge-pill {
        display: inline-block;
        background: #e0f2fe;
        color: #0284c7;
        font-size: 0.78rem;
        font-weight: 600;
        padding: 4px 12px;
        border-radius: 9999px;
        border: 1px solid #bae6fd;
    }

    /* İşlem Kartları */
    .feature-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 16px;
        padding: 24px;
        margin-bottom: 20px;
        box-shadow: 0 2px 12px rgba(0, 0, 0, 0.03);
        transition: all 0.25s ease;
    }

    .feature-card:hover {
        border-color: #7dd3fc;
        box-shadow: 0 8px 24px -4px rgba(14, 165, 233, 0.15);
    }

    /* Buton Tasarımları */
    div.stButton > button:first-child,
    div.stDownloadButton > button:first-child {
        background: linear-gradient(135deg, #0ea5e9 0%, #0284c7 100%);
        color: #ffffff !important;
        border: none;
        padding: 12px 28px;
        font-size: 0.95rem;
        font-weight: 600;
        border-radius: 12px;
        box-shadow: 0 4px 14px rgba(14, 165, 233, 0.35);
        transition: all 0.2s ease;
    }

    div.stButton > button:first-child:hover,
    div.stDownloadButton > button:first-child:hover {
        background: linear-gradient(135deg, #38bdf8 0%, #0369a1 100%);
        box-shadow: 0 6px 20px rgba(14, 165, 233, 0.45);
        transform: translateY(-1px);
    }

    /* Sekme Başlıkları */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background-color: #f1f5f9;
        padding: 6px;
        border-radius: 14px;
    }

    .stTabs [data-baseweb="tab"] {
        height: 44px;
        border-radius: 10px;
        font-weight: 600;
        font-size: 0.92rem;
        color: #475569;
        border: none !important;
        background-color: transparent;
        padding: 0 20px;
    }

    .stTabs [aria-selected="true"] {
        background-color: #ffffff !important;
        color: #0284c7 !important;
        box-shadow: 0 2px 8px rgba(14, 165, 233, 0.18) !important;
    }

    /* Dosya Yükleme Alanı */
    [data-testid="stFileUploader"] {
        border-radius: 14px;
    }

    /* Bilgi İpuçları */
    .info-badge {
        display: flex;
        align-items: center;
        gap: 8px;
        background-color: #f0f9ff;
        border-left: 4px solid #0ea5e9;
        padding: 12px 16px;
        border-radius: 8px;
        font-size: 0.88rem;
        color: #0369a1;
        margin-top: 10px;
        margin-bottom: 16px;
    }

    /* Yan Menü Düzenlemeleri */
    [data-testid="stSidebar"] {
        background-color: #ffffff;
        border-right: 1px solid #e2e8f0;
    }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


# ==========================================
# YARDIMCI VE DÖNÜŞTÜRÜCÜ FONKSİYONLAR
# ==========================================
def format_file_size(size_bytes: int) -> str:
    """Bayt cinsindeki dosya boyutunu okunabilir biçime dönüştürür."""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    elif size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    else:
        return f"{size_bytes / (1024 * 1024):.2f} MB"


def convert_pdf_to_docx(pdf_bytes: bytes) -> bytes:
    """PDF dosyasını Word (.docx) formatına dönüştürür."""
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as temp_pdf:
        temp_pdf.write(pdf_bytes)
        temp_pdf_path = temp_pdf.name

    temp_docx_path = temp_pdf_path.replace(".pdf", ".docx")

    try:
        cv = Converter(temp_pdf_path)
        cv.convert(temp_docx_path, start=0, end=None)
        cv.close()

        with open(temp_docx_path, "rb") as f:
            docx_bytes = f.read()
        return docx_bytes
    finally:
        # Geçici dosyaları temizleme
        if os.path.exists(temp_pdf_path):
            try:
                os.remove(temp_pdf_path)
            except Exception:
                pass
        if os.path.exists(temp_docx_path):
            try:
                os.remove(temp_docx_path)
            except Exception:
                pass


def merge_pdf_files(pdf_file_list) -> bytes:
    """Birden çok PDF dosyasını tek bir PDF belgesinde birleştirir."""
    # pypdf >= 5.0 ve 7.0 sürümlerinde PdfWriter kullanılır, geriye dönük uyumluluk sağlanmıştır
    if hasattr(pypdf, "PdfWriter"):
        merger = pypdf.PdfWriter()
    elif hasattr(pypdf, "PdfMerger"):
        merger = pypdf.PdfMerger()
    else:
        import PyPDF2
        merger = PyPDF2.PdfMerger()
    try:
        for file in pdf_file_list:
            merger.append(io.BytesIO(file.getvalue()))

        output_stream = io.BytesIO()
        merger.write(output_stream)
        merger.close()
        return output_stream.getvalue()
    except Exception as e:
        merger.close()
        raise e


def convert_images_to_pdf(image_files) -> bytes:
    """JPG veya PNG formatındaki görselleri tek bir PDF dosyasına dönüştürür."""
    pil_images = []
    for file in image_files:
        img = Image.open(file)
        # RGBA veya Palette modunu RGB'ye dönüştürme (PDF uyumluluğu için)
        if img.mode in ("RGBA", "LA", "P"):
            background = Image.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            background.paste(img, mask=img.split()[3] if len(img.split()) == 4 else None)
            pil_images.append(background)
        else:
            pil_images.append(img.convert("RGB"))

    if not pil_images:
        raise ValueError("Dönüştürülecek geçerli görsel bulunamadı.")

    output_stream = io.BytesIO()
    # İlk resmi temel alarak sonraki resimleri ekleme
    first_image = pil_images[0]
    rest_images = pil_images[1:] if len(pil_images) > 1 else []

    first_image.save(
        output_stream,
        format="PDF",
        save_all=True,
        append_images=rest_images,
        resolution=100.0
    )
    return output_stream.getvalue()


def convert_docx_to_pdf(docx_bytes: bytes) -> bytes:
    """
    Word (.docx) belgesini ReportLab ile saf Python kullanarak yüksek kaliteli PDF'e dönüştürür.
    Render ve Linux sunucu ortamlarında harici LibreOffice veya Word gereksinimi olmadan kararlı çalışır.
    """
    docx_file = io.BytesIO(docx_bytes)
    doc = Document(docx_file)

    pdf_stream = io.BytesIO()
    pdf_doc = SimpleDocTemplate(
        pdf_stream,
        pagesize=A4,
        rightMargin=45,
        leftMargin=45,
        topMargin=45,
        bottomMargin=45
    )

    styles = getSampleStyleSheet()
    normal_style = styles['Normal']
    normal_style.fontSize = 11
    normal_style.leading = 15
    normal_style.textColor = colors.HexColor("#1e293b")

    story = []

    for paragraph in doc.paragraphs:
        raw_text = paragraph.text.strip()
        if not raw_text:
            story.append(Spacer(1, 8))
            continue

        runs_html = []
        for run in paragraph.runs:
            t = html.escape(run.text)
            if run.bold and run.italic:
                t = f"<b><i>{t}</i></b>"
            elif run.bold:
                t = f"<b>{t}</b>"
            elif run.italic:
                t = f"<i>{t}</i>"
            if run.underline:
                t = f"<u>{t}</u>"
            runs_html.append(t)

        formatted_text = "".join(runs_html) if runs_html else html.escape(raw_text)

        # Başlık ve stil tespiti
        target_style = normal_style
        style_name = (paragraph.style.name or "").lower()
        if "heading 1" in style_name:
            target_style = styles['Heading1']
            target_style.textColor = colors.HexColor("#0284c7")
        elif "heading 2" in style_name:
            target_style = styles['Heading2']
            target_style.textColor = colors.HexColor("#0369a1")
        elif "heading 3" in style_name:
            target_style = styles['Heading3']
            target_style.textColor = colors.HexColor("#0f172a")
        elif "title" in style_name:
            target_style = styles['Title']
            target_style.textColor = colors.HexColor("#0284c7")

        story.append(Paragraph(formatted_text, target_style))
        story.append(Spacer(1, 6))

    # Tablo desteği
    for table in doc.tables:
        table_content = []
        for row in table.rows:
            row_content = [
                Paragraph(html.escape(cell.text.strip()), normal_style)
                for cell in row.cells
            ]
            table_content.append(row_content)

        if table_content:
            reportlab_table = Table(table_content)
            reportlab_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#e0f2fe')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.HexColor('#0369a1')),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                ('TOPPADDING', (0, 0), (-1, -1), 6),
                ('LEFTPADDING', (0, 0), (-1, -1), 8),
                ('RIGHTPADDING', (0, 0), (-1, -1), 8),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e1')),
            ]))
            story.append(reportlab_table)
            story.append(Spacer(1, 10))

    if not story:
        story.append(Paragraph("Belge içeriği boş veya metin içermiyor.", normal_style))

    pdf_doc.build(story)
    return pdf_stream.getvalue()


# ==========================================
# YAN MENÜ (SIDEBAR) BİLGİLENDİRME ALANI
# ==========================================
with st.sidebar:
    st.markdown("### 💠 **ECE PDF** Kontrol Paneli")
    st.markdown(
        """
        <div style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 12px; padding: 14px; margin-bottom: 16px;">
            <p style="margin: 0; font-size: 0.85rem; color: #475569;">
                <b>Sürüm:</b> 2.4.0 (Enterprise)<br>
                <b>Durum:</b> <span style="color: #0ea5e9; font-weight: 600;">● Aktif & Hazır</span><br>
                <b>Motor:</b> pdf2docx & pypdf
            </p>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.markdown("#### 🔒 Veri Güvenliği ve Gizlilik")
    st.markdown(
        """
        Yüklenen tüm belgeleriniz anlık olarak bellek üzerinde (RAM) işlenir.
        İşlem tamamlandığında veya sayfa yenilendiğinde verileriniz sunucudan tamamen temizlenir.
        Dosyalarınız hiçbir üçüncü taraf ile paylaşılmaz.
        """
    )

    st.markdown("---")
    st.markdown("#### 💡 Hızlı İpuçları")
    st.markdown(
        """
        - **PDF'ten Word'e:** Metin tabanlı PDF'lerde en yüksek doğruluk sağlanır.
        - **PDF Birleştirme:** Dosyaları yükledikten sonra sıralamayı kontrol edebilirsiniz.
        - **Görseller:** Çoklu görsel yükleyerek sayfalı bir PDF albümü oluşturabilirsiniz.
        """
    )

    st.markdown("---")
    st.caption("© 2026 ECE PDF Studio. Tüm hakları saklıdır.")


# ==========================================
# ANA BAŞLIK & HERO BÖLÜMÜ
# ==========================================
st.markdown(
    """
    <div class="brand-hero">
        <div>
            <h1 class="brand-title">
                ece <span class="neon-accent">pdf</span>
                <span class="badge-pill">Kurumsal Sürüm</span>
            </h1>
            <p class="brand-subtitle">
                Gelişmiş belge yönetimi, dönüştürme ve birleştirme servisi.
            </p>
        </div>
        <div style="text-align: right; display: none; @media (min-width: 768px) { display: block; }">
            <span style="font-size: 0.85rem; color: #94a3b8;">Hızlı • Güvenli • Yüksek Çözünürlük</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True
)


# ==========================================
# SEKMELER (TABS)
# ==========================================
tab_pdf2word, tab_merge, tab_img2pdf, tab_word2pdf = st.tabs([
    "📄 PDF'i Word'e Dönüştür",
    "📑 PDF Birleştirici",
    "🖼️ Görselleri PDF'e Dönüştür",
    "📝 Word'ü PDF'e Dönüştür"
])


# ----------------------------------------------------
# 1. SEKME: PDF -> WORD (.DOCX)
# ----------------------------------------------------
with tab_pdf2word:
    st.markdown("### PDF'ten Microsoft Word (.docx) Formatına Dönüştürme")
    st.markdown(
        "PDF formatındaki belgelerinizi tabloları, paragrafları ve sayfa düzenini koruyarak düzenlenebilir Word belgesine çevirin."
    )

    uploaded_pdf = st.file_uploader(
        "Dönüştürmek istediğiniz PDF dosyasını seçiniz veya sürükleyip bırakınız:",
        type=["pdf"],
        key="pdf_to_word_uploader",
        help="Yalnızca .pdf uzantılı dosyalar desteklenmektedir."
    )

    if uploaded_pdf is not None:
        file_size_str = format_file_size(uploaded_pdf.size)
        st.info(f"Seçilen Belge: **{uploaded_pdf.name}** ({file_size_str})")

        col1, col2 = st.columns([1, 3])
        with col1:
            convert_btn = st.button("Word'e Dönüştür", key="btn_convert_pdf2docx", use_container_width=True)

        if convert_btn:
            with st.spinner("Belgeniz analiz ediliyor ve Word formatına dönüştürülüyor... Lütfen bekleyiniz."):
                try:
                    docx_result = convert_pdf_to_docx(uploaded_pdf.getvalue())
                    st.success("Belgeniz başarıyla dönüştürüldü! Aşağıdaki butona tıklayarak Word dosyanızı indirebilirsiniz.")
                    
                    output_filename = uploaded_pdf.name.rsplit(".", 1)[0] + ".docx"
                    st.download_button(
                        label=f"📥 {output_filename} Dosyasını İndir",
                        data=docx_result,
                        file_name=output_filename,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )
                except Exception as e:
                    st.error(f"Dönüştürme işlemi sırasında teknik bir sorun oluştu: {str(e)}")
                    st.warning("Lütfen dosyanızın şifreli veya bozuk olmadığından emin olunuz.")


# ----------------------------------------------------
# 2. SEKME: PDF BİRLEŞTİRME (MERGE)
# ----------------------------------------------------
with tab_merge:
    st.markdown("### Birden Fazla PDF Belgesini Birleştirme")
    st.markdown(
        "İstediğiniz sayıda PDF dosyasını yükleyin, sistem sırayla tüm sayfaları tek bir çatı altında birleştirsin."
    )

    uploaded_pdfs = st.file_uploader(
        "Birleştirmek istediğiniz PDF dosyalarını seçiniz (Çoklu seçim yapılabilir):",
        type=["pdf"],
        accept_multiple_files=True,
        key="merge_pdf_uploader",
        help="Ctrl tuşuna basılı tutarak birden fazla PDF dosyası seçebilirsiniz."
    )

    if uploaded_pdfs:
        st.markdown(f"**Yüklenen Dosya Sayısı:** {len(uploaded_pdfs)}")
        
        # Dosya listesini tablo gibi şık göster
        with st.expander("Yüklenen Dosyaların Listesini İncele", expanded=True):
            for i, pdf_file in enumerate(uploaded_pdfs, start=1):
                st.write(f"**{i}.** {pdf_file.name} — *{format_file_size(pdf_file.size)}*")

        col1, col2 = st.columns([1, 3])
        with col1:
            merge_btn = st.button("Tüm PDF'leri Birleştir", key="btn_merge_pdfs", use_container_width=True)

        if merge_btn:
            if len(uploaded_pdfs) < 2:
                st.warning("Birleştirme işlemi yapabilmek için en az 2 adet PDF dosyası yüklemeniz gerekmektedir.")
            else:
                with st.spinner("PDF sayfaları düzenleniyor ve birleştiriliyor..."):
                    try:
                        merged_bytes = merge_pdf_files(uploaded_pdfs)
                        merged_size_str = format_file_size(len(merged_bytes))
                        st.success(f"Tüm belgeler başarıyla birleştirildi! Toplam Boyut: {merged_size_str}")

                        st.download_button(
                            label="📥 Birleştirilmiş PDF Belgesini İndir (ece_birlestirilmis.pdf)",
                            data=merged_bytes,
                            file_name="ece_birlestirilmis.pdf",
                            mime="application/pdf",
                            use_container_width=True
                        )
                    except Exception as e:
                        st.error(f"Birleştirme sırasında beklenmeyen bir hata meydana geldi: {str(e)}")


# ----------------------------------------------------
# 3. SEKME: GÖRSELLER (JPG / PNG) -> PDF
# ----------------------------------------------------
with tab_img2pdf:
    st.markdown("### Görselleri (JPG / PNG) PDF Belgesine Dönüştürme")
    st.markdown(
        "Tek veya çoklu görsel dosyalarınızı yüksek çözünürlük kalitesini koruyarak sayfa sayfa PDF dokümanına dönüştürün."
    )

    uploaded_images = st.file_uploader(
        "PDF'e dönüştürmek istediğiniz görselleri yükleyiniz (JPG, JPEG, PNG):",
        type=["jpg", "jpeg", "png"],
        accept_multiple_files=True,
        key="images_to_pdf_uploader",
        help="Birden fazla görsel yüklenirse hepsi sıralı olarak tek bir PDF dosyasına eklenir."
    )

    if uploaded_images:
        st.markdown(f"**Yüklenen Görsel Sayısı:** {len(uploaded_images)}")
        
        # Görsel önizlemelerini küçük sütunlar halinde göster
        preview_cols = st.columns(min(len(uploaded_images), 4))
        for idx, img_file in enumerate(uploaded_images):
            col_target = preview_cols[idx % len(preview_cols)]
            with col_target:
                try:
                    img_preview = Image.open(img_file)
                    st.image(img_preview, caption=img_file.name[:20], use_container_width=True)
                except Exception:
                    st.write(img_file.name)

        col1, col2 = st.columns([1, 3])
        with col1:
            img_convert_btn = st.button("Görselleri PDF'e Çevir", key="btn_convert_img2pdf", use_container_width=True)

        if img_convert_btn:
            with st.spinner("Görseller sayfa şablonuna yerleştiriliyor ve PDF oluşturuluyor..."):
                try:
                    pdf_from_img = convert_images_to_pdf(uploaded_images)
                    result_size = format_file_size(len(pdf_from_img))
                    st.success(f"Görseller başarıyla PDF formatına dönüştürüldü! (Dosya Boyutu: {result_size})")

                    output_name = "ece_gorseller.pdf"
                    if len(uploaded_images) == 1:
                        output_name = uploaded_images[0].name.rsplit(".", 1)[0] + ".pdf"

                    st.download_button(
                        label=f"📥 {output_name} Dosyasını İndir",
                        data=pdf_from_img,
                        file_name=output_name,
                        mime="application/pdf",
                        use_container_width=True
                    )
                except Exception as e:
                    st.error(f"Görsel dönüştürme işlemi esnasında bir hata oluştu: {str(e)}")


# ----------------------------------------------------
# 4. SEKME: WORD (.DOCX) -> PDF
# ----------------------------------------------------
with tab_word2pdf:
    st.markdown("### Word (.docx) Belgesini PDF Formatına Dönüştürme")
    st.markdown(
        "Microsoft Word belgelerinizi standart PDF formatına çevirerek tüm cihazlarda bozulmadan görüntülenmesini sağlayın."
    )

    uploaded_docx = st.file_uploader(
        "Dönüştürmek istediğiniz Word (.docx) belgesini seçiniz:",
        type=["docx"],
        key="docx_to_pdf_uploader",
        help="Yalnızca .docx uzantılı dosyalar desteklenmektedir."
    )

    if uploaded_docx is not None:
        st.info(f"Seçilen Belge: **{uploaded_docx.name}** ({format_file_size(uploaded_docx.size)})")

        col1, col2 = st.columns([1, 3])
        with col1:
            word_to_pdf_btn = st.button("PDF'e Dönüştür", key="btn_convert_word2pdf", use_container_width=True)

        if word_to_pdf_btn:
            with st.spinner("Word belgesi işleniyor ve PDF belgesi üretiliyor..."):
                try:
                    pdf_result = convert_docx_to_pdf(uploaded_docx.getvalue())
                    st.success("Word belgeniz başarıyla PDF formatına dönüştürüldü!")

                    output_pdf_name = uploaded_docx.name.rsplit(".", 1)[0] + ".pdf"
                    st.download_button(
                        label=f"📥 {output_pdf_name} Belgesini İndir",
                        data=pdf_result,
                        file_name=output_pdf_name,
                        mime="application/pdf",
                        use_container_width=True
                    )
                except Exception as e:
                    st.error(f"Dönüştürme işlemi sırasında bir hata meydana geldi: {str(e)}")
                    st.warning("Lütfen Word belgenizin standart .docx formatında olduğunu kontrol ediniz.")


# ==========================================
# ALT BİLGİ (FOOTER)
# ==========================================
st.markdown("---")
st.markdown(
    """
    <div style="text-align: center; color: #94a3b8; font-size: 0.85rem; padding: 12px 0;">
        <b>ECE PDF</b> • Bulut & Yerel Uyumlu PDF Yönetim Çözümü • Streamlit & Python İle Geliştirildi
    </div>
    """,
    unsafe_allow_html=True
)

