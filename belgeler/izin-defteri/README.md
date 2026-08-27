# Brüksel Sosyal İşler Müşavirliği – İzin Kayıt Defteri

Strazburg Başkonsolosluğu Din Hizmetleri Ataşeliği izin defteri örnek alınarak
hazırlanmış, yazdırılabilir defter şablonu.

## Dosyalar

| Dosya | Açıklama |
|---|---|
| `bruksel-sosyal-isler-musavirligi-izin-defteri.docx` | Word şablonu (düzenlenebilir) |
| `bruksel-sosyal-isler-musavirligi-izin-defteri.pdf` | Doğrudan yazdırılabilir çıktı |
| `olustur.js` | Şablonu üreten script |

## Yapı

- A4 **yatay**, 1 kapak + **20 kayıt sayfası**, sayfa başına **15 satır** (toplam 300 kayıt).
- Sayfa numarası üst bilgideki kutuda otomatik (1–20).
- Belge yazım denetimi dili `tr-TR`.

### Sütunlar

Sıra No · Kayıt Tarihi · Adı Soyadı · İzin Yılı · Başlangıç Tarihi · Dönüş Tarihi ·
İzin Toplamı · Kalan İzin Toplamı · İzin Türü (Yıllık / Mazeret / Hastalık / Ücretsiz) ·
**4/B Sözleşmeli Personel Ankara'ya Bildirildi mi?** (Evet / Hayır / Kapsam dışı + bildirim tarihi)

Son sütun, orijinal Strazburg defterinde bulunmayan, bu defter için eklenen sütundur.

## Yeniden üretme

```bash
npm install docx
node olustur.js izin-defteri.docx
```

Script başındaki ayarlarla sayfa/satır sayısı ve kurum adı değiştirilebilir:

```js
const SAYFA_ADEDI = 20;   // kayıt sayfası adedi
const SATIR_ADEDI = 15;   // sayfa başına satır
const KURUM_UST = "T.C. BRÜKSEL BÜYÜKELÇİLİĞİ";
const KURUM_ALT = "Sosyal İşler Müşavirliği";
```
