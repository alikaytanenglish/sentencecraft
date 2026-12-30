# Tikabo
İngilizce oyunu (eski adı: SentenceCraft). Adres: https://alikaytanenglish.github.io/tikabo/

## Tanıtım sayfası
`tanitim/` klasörü öğrenci, veli ve öğretmen için tanıtım sayfasıdır: https://alikaytanenglish.github.io/tikabo/tanitim/ . Resimler oyunun gerçek ekranlarıdır, içindeki öğrenci adları uydurmadır.

## Öğrenci girişi ve kayıt
Öğrenciler kendi koduyla girer. Liste, kodlar ve sonuçlar öğretmenin Google tablosunda durur; bu depoya öğrenci bilgisi konmaz.
Tablonun betiği: `google-sheet/Code.gs`. Betik değişince: Apps Script > Dağıt > Dağıtımları yönet > Düzenle > Yeni sürüm (adres aynı kalır).

## Ana ekran simgesi
`manifest.webmanifest` ve `icon-*.png` dosyaları telefondaki simgeyi ve tam ekran açılışı sağlar. İnternetsiz kopya (service worker) bilerek yoktur, böylece eski sürüm takılı kalmaz.

## Yazdırma (test ve kelime kâğıdı)
Teacher page > "Print tests and words". Program `index.html` içinde `f_print` bölümündedir; soruları ve kelimeleri oyunun kendi listelerinden alır, yeni soru ya da kelime eklenince kâğıtlara kendiliğinden girer.

## Telif
© 2026 Ali Kaytan. Tüm hakları saklıdır.

Oyunun özgün kısımları (soru seçimi ve düzeni, özgün cümleler, tasarım) izinsiz kopyalanamaz, değiştirilip yayımlanamaz ve satılamaz. Öğrenciler, veliler ve öğretmenler oyunu kendi adresinden ücretsiz oynayabilir. Başka bir kullanım için önce izin isteyin.

Ders kitaplarından ve Millî Eğitim Bakanlığı kaynaklarından gelen kısımlar kendi sahiplerinindir; bunlar üzerinde hak iddia edilmez. Üçüncü taraf parçalar (yazı tipi, ses modeli gibi) kendi lisanslarına bağlıdır.

*All rights reserved. The original parts of this game may not be copied, republished or sold without permission. Textbook, ministry and third-party material belongs to its owners.*
