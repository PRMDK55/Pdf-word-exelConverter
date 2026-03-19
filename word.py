import os
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Inches
from pdf2docx import Converter

def pdf_optimize_ve_temizle(input_path):
    """Hata veren CMYK görselleri düzeltir ve PDF'i optimize eder."""
    temp_path = "temp_optimize_edildi.pdf"
    doc = fitz.open(input_path)
    # PDF'i yeniden kaydederek hem temizler hem boyutunu küçültür
    doc.save(temp_path, garbage=4, deflate=True, clean=True)
    doc.close()
    return temp_path

def her_seyi_worde_cevir():
    mevcut_dizin = os.path.dirname(os.path.abspath(__file__))
    os.chdir(mevcut_dizin)
    
    for dosya in os.listdir(mevcut_dizin):
        if dosya.startswith("temp_"): continue # Geçici dosyaları atla
        
        ad, uzanti = os.path.splitext(dosya)
        uzanti = uzanti.lower()
        hedef_word = f"{ad}.docx"

        try:
            # A. PDF -> WORD
            if uzanti == ".pdf":
                print(f"[İŞLENİYOR] {dosya} optimize ediliyor...")
                # Önce PDF'i temizleyip bir kopyasını oluşturuyoruz
                temiz_pdf = pdf_optimize_ve_temizle(dosya)
                
                print(f"[PDF->WORD] {dosya} dönüştürülüyor...")
                cv = Converter(temiz_pdf)
                cv.convert(hedef_word)
                cv.close()
                
                # Geçici dosyayı sil
                if os.path.exists(temiz_pdf):
                    os.remove(temiz_pdf)
                print(f"[TAMAMLANDI] {dosya} başarıyla çevrildi.")

            # B. GÖRSEL -> WORD
            elif uzanti in (".jpg", ".jpeg", ".png", ".bmp"):
                doc = Document()
                doc.add_heading(f'Görsel: {dosya}', 0)
                doc.add_picture(dosya, width=Inches(6))
                doc.save(hedef_word)
                print(f"[RESİM->WORD] {dosya} tamamlandı.")

            # C. METİN (.txt) -> WORD
            elif uzanti == ".txt":
                doc = Document()
                with open(dosya, 'r', encoding='utf-8') as f:
                    doc.add_paragraph(f.read())
                doc.save(hedef_word)
                print(f"[TXT->WORD] {dosya} tamamlandı.")

        except Exception as e:
            print(f"[HATA] {dosya} işlenemedi: {e}")

if __name__ == "__main__":
    her_seyi_worde_cevir()
    input("\nİşlem bitti. Kapatmak için Enter...")