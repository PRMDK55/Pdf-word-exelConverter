import os

import win32com.client

from PIL import Image



def her_seyi_pdfye_donustur():

    mevcut_dizin = os.path.dirname(os.path.abspath(__file__))

    os.chdir(mevcut_dizin)

   

    print(f"--- İşlem Başladı: {mevcut_dizin} ---\n")



    # Uygulamaları arka planda hazırla

    word_app = None

    excel_app = None



    for dosya in os.listdir(mevcut_dizin):

        ad, uzanti = os.path.splitext(dosya)

        uzanti = uzanti.lower()

        tam_yol = os.path.join(mevcut_dizin, dosya)

        hedef_yol = os.path.join(mevcut_dizin, f"{ad}.pdf")



        try:

            # 1. GÖRSELLER (.jpg, .png, .webp, .jfif, .bmp)

            if uzanti in (".jpg", ".jpeg", ".png", ".webp", ".jfif", ".bmp"):

                with Image.open(tam_yol) as img:

                    img.convert('RGB').save(hedef_yol)

                print(f"[GÖRSEL] {dosya} başarıyla dönüştürüldü.")



            # 2. WORD (Eski .doc ve Yeni .docx)

            elif uzanti in (".doc", ".docx"):

                if word_app is None:

                    word_app = win32com.client.Dispatch("Word.Application")

                    word_app.Visible = False

               

                doc = word_app.Documents.Open(tam_yol)

                # 17 = wdExportFormatPDF

                doc.ExportAsFixedFormat(hedef_yol, 17)

                doc.Close()

                print(f"[WORD] {dosya} başarıyla dönüştürüldü.")



            # 3. EXCEL (Eski .xls ve Yeni .xlsx)

            elif uzanti in (".xls", ".xlsx"):

                if excel_app is None:

                    excel_app = win32com.client.Dispatch("Excel.Application")

                    excel_app.Visible = False

               

                wb = excel_app.Workbooks.Open(tam_yol)

                # 0 = xlTypePDF

                wb.ExportAsFixedFormat(0, hedef_yol)

                wb.Close()

                print(f"[EXCEL] {dosya} başarıyla dönüştürüldü.")



        except Exception as e:

            print(f"[HATA] {dosya} dönüştürülemedi: {e}")



    # Uygulamaları güvenli bir şekilde kapat

    if word_app: word_app.Quit()

    if excel_app: excel_app.Quit()



if __name__ == "__main__":

    her_seyi_pdfye_donustur()

    input("\nBütün dosyalar işlendi. Kapatmak için Enter'a basın...")