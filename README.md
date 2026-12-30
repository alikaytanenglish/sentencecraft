# sentencecraft
## Öğrenci girişi ve kayıt
Öğrenciler kendi koduyla girer. Liste, kodlar ve sonuçlar öğretmenin Google tablosunda durur; bu depoya öğrenci bilgisi konmaz.
Tablonun betiği: `google-sheet/Code.gs`. Betik değişince: Apps Script > Dağıt > Dağıtımları yönet > Düzenle > Yeni sürüm (adres aynı kalır).

## Ana ekran simgesi
`manifest.webmanifest` ve `icon-*.png` dosyaları telefondaki simgeyi ve tam ekran açılışı sağlar. İnternetsiz kopya (service worker) bilerek yoktur, böylece eski sürüm takılı kalmaz.

## Yazdırma (test ve kelime kâğıdı)
Teacher page > "Print tests and words". Program `index.html` içinde `f_print` bölümündedir; soruları ve kelimeleri oyunun kendi listelerinden alır, yeni soru ya da kelime eklenince kâğıtlara kendiliğinden girer.
