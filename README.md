# foy-landing — appfoy.com

FÖY'ün tanıtım sitesi. Statik HTML; derleme adımı yok. **`main`'e giren her şey Vercel'de
anında canlıya çıkar** — değişiklikleri önce dalda yap, PR aç, önizlemeyi kontrol et.

## Yayındaki (ziyaretçinin gördüğü) dosyalar

| Yol | Ne |
|---|---|
| `index.html` | Ana sayfa (`appfoy.com/`); `#tanitim-filmleri`, dil grupları `#film-tr` / `#film-en`, film kartları `#film-tanitim-*` / `#film-nakit-*` |
| `portfoy-takip-excel/` · `nakit-akisi-takip-excel/` · `finansal-ozgurluk-hesaplama/` · `bilesik-getiri-hesaplama/` | Dört ücretsiz araç sayfası (adresleri `sitemap.xml`'de) |
| `gizlilik.html` · `kosullar.html` | Gizlilik Politikası ve Kullanım Koşulları (uygulamadan ve mağaza kayıtlarından bağlı) |
| `foy-portfoy-takip-excel.xlsx` | İndirilen Excel şablonu (`tools/excel-uret.mjs` üretir) |
| `foy-nakit-akisi-takip-excel.xlsx` | İndirilen nakit akışı Excel şablonu (`tools/nakit-akisi-excel-uret.mjs` üretir) |
| `assets/` · `assets/film/` | Görseller ve 45 sn tanıtım filmleri (sürümlü adlı, uzun önbellek: `vercel.json`) |
| `og.png` | Paylaşım görseli (5 sayfa `/og.png` olarak bağlı) |
| `googlec6a11880ca2ccc02.html` | Google Search Console doğrulaması — **silme, kökte kalsın** |
| `robots.txt` · `sitemap.xml` · `vercel.json` | Arama motoru ve Vercel yapılandırması (kökte durmalı) |

## DOKUNULMAZ adresler

Bunlar dışarıdan bağlı; taşınırsa ya da adı değişirse kırılır:
`/` · `/portfoy-takip-excel` · `/nakit-akisi-takip-excel` · `/finansal-ozgurluk-hesaplama` · `/bilesik-getiri-hesaplama` ·
`/gizlilik.html` · `/kosullar.html` · `/og.png` · `/foy-portfoy-takip-excel.xlsx` · `/foy-nakit-akisi-takip-excel.xlsx` ·
`/#film-tanitim-tr` · `/#film-nakit-tr` · `/#film-tanitim-en` · `/#film-nakit-en`
(uygulamadaki Menü → Tanıtım Videolarını İzle sayfası bu dört film kartını açar; karşılığı
`FinansalOzgurluk` deposunda `constants/linkler.js`). `#film-tr` / `#film-en` dil grubu başlıkları da
yerinde kalsın.

## Yerel araçlar (`tools/` — sitede yayınlanmaz, `.vercelignore`)

```
node tools/check-pricing.mjs     # fiyat iddiaları (X AY BEDAVA, %X tasarruf) tutarlı mı
node tools/excel-uret.mjs        # Excel şablonunu yeniden üretir (kökteki .xlsx'in üzerine yazar)
node tools/excel-dogrula.mjs     # üretilen şablonun hesaplarını doğrular
node tools/nakit-akisi-excel-uret.mjs     # nakit akışı şablonunu yeniden üretir (kökteki .xlsx'in üzerine yazar)
node tools/nakit-akisi-excel-dogrula.mjs  # nakit akışı şablonunun hesaplarını doğrular
```

Gizlilik/Koşullar metinleri uygulamadaki `constants/texts.js` ile aynı anlamda tutulur.

## Kanal ölçümü (30 Kas 2026)

Amaç: kurulumun hangi kanaldan geldiğini görmek. İki parça, ikisi de ücretsiz ve çerezsiz:

1. **Ziyaret sayacı — Vercel Web Analytics (ücretsiz katman).** 7 sayfanın `<head>`'inde
   `/_vercel/insights/script.js`. Sayaç, Vercel'de projede **Analytics → Enable** yapılınca çalışır
   (yapılana kadar betik 404 verir, sayfaya etkisi yok). Panel ziyaretçi, sayfa, ülke, gelinen site ve
   `utm_source` / `utm_campaign` kırılımı verir.
2. **Kanal etiketi taşıyıcı — `assets/kanal.js`.** Siteye `?utm_source=<kanal>` ile gelen ziyaretçinin
   kanalı mağaza düğmelerine eklenir (sekme boyunca hatırlanır, araç sayfalarında da geçerli):
   - App Store `ct=anasayfa-ust` → `ct=<kanal>-anasayfa-ust` (App Analytics → Kampanyalar)
   - Google Play `utm_source=appfoy` → `utm_source=<kanal>&utm_medium=appfoy` (Play Console → Edinme)
   Etiketsiz ziyaretçide hiçbir bağlantı değişmez.

### Paylaşılan bağlantı düzeni

Dışarıda paylaşılan her site bağlantısı etiketli olur. Kanal adı küçük harf, Türkçe karaktersiz, tireli
(en çok 20 karakter); `utm_campaign` yerini söyler.

| Nerede | Bağlantı |
|---|---|
| X profil bağlantısı | `https://appfoy.com/?utm_source=x&utm_campaign=bio` |
| X gönderisi | `https://appfoy.com/?utm_source=x&utm_campaign=gonderi` |
| YouTube kanal/video açıklaması | `https://appfoy.com/?utm_source=youtube&utm_campaign=aciklama` |
| Instagram profil bağlantısı | `https://appfoy.com/?utm_source=instagram&utm_campaign=bio` |
| TikTok profil bağlantısı | `https://appfoy.com/?utm_source=tiktok&utm_campaign=bio` |
| Reddit / forum yazısı | `https://appfoy.com/portfoy-takip-excel?utm_source=reddit&utm_campaign=<konu>` |
| E-posta | `https://appfoy.com/?utm_source=eposta&utm_campaign=<konu>` |

Doğrudan mağaza bağlantısı paylaşılıyorsa (sitesiz) eski düzen sürer: App Store `ct=<kanal>`,
Play `referrer=utm_source%3D<kanal>`. Sitedeki mağaza düğmelerinin kendi `ct` / `utm_campaign`
değerleri (`anasayfa-ust`, `excel` …) değişmez.
