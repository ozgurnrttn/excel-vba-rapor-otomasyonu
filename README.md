# Excel VBA ile Aylık Satış Raporu Otomasyonu

Ham satış dosyasını okuyan, satırları sınıflandıran, aylık raporu (KPI kartları, günlük satış grafiği, en çok satan ürünler, ülke dağılımı) kuran ve PDF'e çeviren bir Excel VBA makrosu.

Vaka çalışması: https://ozgurnurettinozturk.com/excel-vba-rapor-otomasyonu

## Sonuçlar

| | |
|---|---|
| Okunan satır | 541.910 (tek seferde diziye) |
| Tek aylık rapor + PDF | 12,9 sn (dosya açma dahil) |
| 13 aylık rapor + PDF (`TumAylar`) | 26,8 sn |
| Doğrulama | 13 PDF × 6 KPI = 78 değerin hepsi Python ile birebir aynı |

## Satır kuralları

| Sınıf | Kural | Satır |
|---|---|---|
| Satış | Fatura C ile başlamıyor, miktar ve fiyat > 0, ürün kodu | 527.789 |
| İade | C ile başlayan iptal faturası | 8.704 |
| Hizmet kodu | POST, DOT, M, BANK CHARGES, AMAZONFEE… | 2.917 |
| Geçersiz | Miktar ya da fiyat ≤ 0 | 2.500 |

## Dosyalar

- `RaporModulu.bas` — VBA modülü (`RaporOlustur`, `TumAylar`). Türkçe karakterler `\uXXXX` olarak yazıldı ve çalışırken `U()` ile çevriliyor; böylece modül hangi Windows dil ayarında içe aktarılırsa aktarılsın bozulmuyor.
- `Rapor_Otomasyonu.xlsx` — Ayarlar sayfası (kaynak dosya, sayfa adı, rapor ayı, PDF klasörü).
- `dogrulama.py` — Aynı kuralları pandas ile bağımsız uygulayıp her ay için beklenen KPI'ları `beklenen.json`'a yazar.
- `ornek_cikti/` — Makronun ürettiği Kasım ve Aralık 2011 PDF'leri.

## Kurulum

1. `Rapor_Otomasyonu.xlsx`'i açın, Ayarlar sayfasındaki yolları düzeltin.
2. Alt+F11 → File → Import File → `RaporModulu.bas`. Dosyayı `.xlsm` olarak kaydedin.
3. Alt+F8 → `RaporOlustur` (seçili ay) veya `TumAylar` (verideki her ay).

Windows Excel gerekir (`Scripting.Dictionary`).

## Veri

UCI Machine Learning Repository, [Online Retail II](https://archive.ics.uci.edu/dataset/502/online+retail+ii) (CC BY 4.0), "Year 2010-2011" sayfası. Ham veri bu depoda yok; bağlantıdan indirilebilir.
