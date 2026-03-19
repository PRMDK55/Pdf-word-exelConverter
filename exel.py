import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.drawing.image import Image as OpenpyxlImage

def her_seyi_excele_cevir_v2():
    mevcut_dizin = os.path.dirname(os.path.abspath(__file__))
    os.chdir(mevcut_dizin)
    
    for dosya in os.listdir(mevcut_dizin):
        ad, uzanti = os.path.splitext(dosya)
        uzanti = uzanti.lower()
        hedef_excel = f"{ad}.xlsx"

        try:
            # GÖRSEL -> EXCEL (Resmi A1 hücresine koyar)
            if uzanti in (".jpg", ".jpeg", ".png"):
                wb = Workbook()
                ws = wb.active
                img = OpenpyxlImage(dosya)
                ws.add_image(img, 'A1')
                wb.save(hedef_excel)
                print(f"[RESİM->EXCEL] {dosya} Excel'e eklendi.")

            # CSV/TXT -> EXCEL (Veri olarak aktarır)
            elif uzanti in (".csv", ".txt"):
                df = pd.read_csv(dosya, sep=None, engine='python')
                df.to_excel(hedef_excel, index=False)
                print(f"[VERİ->EXCEL] {dosya} tabloya dönüştürüldü.")

        except Exception as e:
            print(f"[HATA] {dosya} işlenemedi: {e}")

if __name__ == "__main__":
    her_seyi_excele_cevir_v2()
    input("\nİşlem bitti. Kapatmak için Enter...")