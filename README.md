# Ders Programı Oluşturucu

Haftalık ders çalışma programını sorular sorarak hazırlayan ve Excel (xlsx) ile OpenDocument (ods) dosyası olarak kaydeden küçük bir Python scriptidir.

## Kurulum

```
pip install openpyxl
```

ODS dosyası için bilgisayarda LibreOffice kurulu olmalıdır. Kurulu değilse yalnızca xlsx üretilir, bu dosya LibreOffice Calc ile açılıp ods olarak kaydedilebilir.

## Kullanım

```
python ders_programi.py
```

Script başlarken test modunu sorar. `e` yazılırsa program rastgele verilerle otomatik dolar, `h` yazılırsa saatler tek tek sorulur.

## Neler yapar

- Hafta içi 17:00 öncesini okul olarak işaretler, bu saatleri sormaz.
- Hafta içi 17:00 ile 22:00 arasını, hafta sonu 09:00 ile 22:00 arasını saat saat sorar.
- Her saat 50 dakika ders ve 10 dakika moladan oluşur (18:00 - 18:50, mola, 19:00 gibi).
- Her saat için ders, konu ve çözülecek şey sorulur.
- Ders alanına `b` yazılırsa (ya da Enter'a basılırsa) saat boş işaretlenir.
- Ders alanına `o` yazılırsa saat özel ders olarak işaretlenir ve istenirse hangi ders olduğu eklenir.

## Çıktı

- Satırlar saatleri, sütunlar günleri gösterir.
- Hücreler renklidir: okul gri, boş açık gri, özel ders sarı, normal dersler açık mavi.
- Dosya A4 yatay ve tek sayfaya sığacak şekilde ayarlanır, doğrudan yazdırılabilir.
- Çıktılar scriptle aynı klasöre `ders_programi.xlsx` ve `ders_programi.ods` adıyla kaydedilir. Aynı isimli eski dosyanın üzerine yazılır.

## Ayarlar

Saatler ve gün listesi `ders_programi.py` dosyasının başındaki sabitlerden değiştirilebilir (`OKUL_BITIS`, `HAFTA_SONU_BASLANGIC`, `BITIS` gibi).
