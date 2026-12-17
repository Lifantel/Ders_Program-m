import random
import shutil
import subprocess
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.properties import PageSetupProperties

GUNLER = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
HAFTA_SONU = {"Cumartesi", "Pazar"}

OKUL_BITIS = 17
HAFTA_ICI_BASLANGIC = 17
HAFTA_SONU_BASLANGIC = 9
GRID_BASLANGIC = 9
BITIS = 22

DOSYA = Path(__file__).with_name("ders_programi.xlsx")

RENKLER = {
    "okul": "D9D9D9",
    "bos": "F2F2F2",
    "ozel": "FFE699",
    "ders": "DDEBF7",
}


def saat_etiketi(saat):
    return f"{saat:02d}:00 - {saat:02d}:50"


GERI_KOMUTLARI = ("g", "geri")


class Geri(Exception):
    """Kullanıcı bir önceki saate dönmek istedi."""


def girdi(mesaj):
    deger = input(mesaj).strip()
    if deger.lower() in GERI_KOMUTLARI:
        raise Geri
    return deger


def kayit_ozeti(kayit):
    metin, _ = kayit
    return metin.replace("\n", " / ")


def sor(gun, saat):
    print(f"\n{gun}  {saat_etiketi(saat)}")
    ders = girdi("  Ders (b = boş, o = özel ders, g = geri): ")

    if ders.lower() in ("", "b", "boş", "bos"):
        return "Boş", "bos"

    if ders.lower() in ("o", "özel", "ozel"):
        ad = girdi("  Özel ders hangi ders (boş geçilebilir): ")
        return (f"Özel Ders\n{ad}" if ad else "Özel Ders"), "ozel"

    konu = girdi("  Konu: ")
    yapilacak = girdi("  Ne çözülecek: ")
    metin = "\n".join(x for x in (ders, konu, yapilacak) if x)
    return metin, "ders"


TEST_DERSLER = {
    "Matematik": ["Türev", "Limit", "Integral", "Fonksiyonlar"],
    "Fizik": ["Hareket", "Elektrik", "Optik", "Kuvvet"],
    "Kimya": ["Mol Kavramı", "Asitler ve Bazlar", "Gazlar"],
    "Biyoloji": ["Hücre", "Genetik", "Sindirim Sistemi"],
    "Türkçe": ["Paragraf", "Dil Bilgisi", "Yazım Kuralları"],
}


def rastgele_sor():
    sans = random.random()
    if sans < 0.15:
        return "Boş", "bos"
    if sans < 0.30:
        return "Özel Ders\n" + random.choice(list(TEST_DERSLER)), "ozel"
    ders = random.choice(list(TEST_DERSLER))
    konu = random.choice(TEST_DERSLER[ders])
    yapilacak = f"{random.choice([20, 30, 40, 50])} soru çöz"
    return f"{ders}\n{konu}\n{yapilacak}", "ders"


def program_topla(test=False):
    program = {}
    slotlar = []
    for gun in GUNLER:
        baslangic = HAFTA_SONU_BASLANGIC if gun in HAFTA_SONU else HAFTA_ICI_BASLANGIC
        for saat in range(baslangic, BITIS):
            slotlar.append((gun, saat))

    i = 0
    while i < len(slotlar):
        gun, saat = slotlar[i]
        if test:
            program[(gun, saat)] = rastgele_sor()
            i += 1
            continue
        try:
            program[(gun, saat)] = sor(gun, saat)
            i += 1
        except Geri:
            if i == 0:
                print("  Geri gidilecek bir önceki kayıt yok.")
                continue
            i -= 1
            onceki = slotlar[i]
            print(f"\n  << Geri alındı: {onceki[0]} {saat_etiketi(onceki[1])}")
            print(f"     Eski kayıt: {kayit_ozeti(program[onceki])}")
    return program


def excel_yaz(program):
    wb = Workbook()
    ws = wb.active
    ws.title = "Ders Programı"

    ince = Side(style="thin", color="999999")
    kenar = Border(left=ince, right=ince, top=ince, bottom=ince)
    ortala = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.cell(row=1, column=1, value="Saat")
    for sutun, gun in enumerate(GUNLER, start=2):
        ws.cell(row=1, column=sutun, value=gun)
    for hucre in ws[1]:
        hucre.font = Font(bold=True, color="FFFFFF")
        hucre.fill = PatternFill("solid", fgColor="305496")
        hucre.alignment = ortala
        hucre.border = kenar

    for satir, saat in enumerate(range(GRID_BASLANGIC, BITIS), start=2):
        ws.cell(row=satir, column=1, value=saat_etiketi(saat))
        ws.row_dimensions[satir].height = 55

        for sutun, gun in enumerate(GUNLER, start=2):
            if (gun, saat) in program:
                metin, tur = program[(gun, saat)]
            else:
                metin, tur = "Okul", "okul"

            hucre = ws.cell(row=satir, column=sutun, value=metin)
            hucre.fill = PatternFill("solid", fgColor=RENKLER[tur])

        for hucre in ws[satir]:
            hucre.alignment = ortala
            hucre.border = kenar
        ws.cell(row=satir, column=1).font = Font(bold=True)

    ws.column_dimensions["A"].width = 16
    for harf in "BCDEFGH":
        ws.column_dimensions[harf].width = 26
    ws.freeze_panes = "B2"

    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.3, bottom=0.3)
    ws.print_options.horizontalCentered = True

    wb.save(DOSYA)


def ods_yap():
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("LibreOffice bulunamadı. xlsx dosyasını açıp 'Farklı Kaydet' ile ods yapabilirsiniz.")
        return
    subprocess.run(
        [soffice, "--headless", "--convert-to", "ods", str(DOSYA), "--outdir", str(DOSYA.parent)],
        check=False,
    )
    print(f"ODS dosyası: {DOSYA.with_suffix('.ods')}")


def main():
    test = input("Hızlı test modu (rastgele doldur)? (e/h): ").strip().lower() in ("e", "evet")
    if not test:
        print("Her saat için ders, konu ve çözülecek şeyi girin.")
        print("Her blok 50 dakika, ardından 10 dakika mola.")
        print("Hata yaptıysanız herhangi bir soruda 'g' yazın: bir önceki saate dönüp yeniden girersiniz.")
    program = program_topla(test)
    excel_yaz(program)
    print(f"\nExcel dosyası: {DOSYA}")
    ods_yap()


if __name__ == "__main__":
    main()
