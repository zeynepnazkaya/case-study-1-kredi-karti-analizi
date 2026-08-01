# Kredi Kartı Müşterileri Segmentasyonu

Bir bankanın kredi kartı departmanı için hazırlanmış veri analizi çalışması. 10.127 müşterinin son 12 aylık verisi temizlendi, müşteriler 5 segmente ayrıldı ve iş önerileri üretildi.

**Hazırlayan:** Zeynep Naz Kaya · **Case Study 1** · Excel + Python

---

## Dosyalar

| Dosya | İçerik |
|---|---|
| `veri/00_ham_veri.csv` | Orijinal veri |
| `veri/01_Temizlenmis_Veri.xlsx` | Temizlenmiş veri (10.127 × 33) + işlem kaydı |
| `analiz/02_Analiz.xlsx` | 20 sekmelik analiz: KPI özeti, pivot tabloları, segmentasyon, grafikler |
| `rapor/03_Veri_Temizleme_Raporu.pdf` | Temizlik gerekçeleri ve doğrulama kontrolleri |
| `sunum/04_Yonetici_Sunumu.pptx` | Yönetim sunumu, 15 slayt |
| `temizleme_ve_analiz.py` | Analizi baştan üreten Python betiği |

---

## Veri temizliği

Beş tür sorun tespit edildi. **Hiçbir kayıt silinmedi** — 10.127 satırın tamamı korundu.

| Sorun | Kayıt | Çözüm |
|---|---|---|
| Eksik gelir bilgisi | 1.112 | "Bilinmiyor" ayrı kategori açıldı |
| Eksik kredi limiti | 300 | İş kuralıyla birebir geri kazanıldı |
| Aykırı yaş değeri | 25 | Medyan (46) ile düzeltildi ve işaretlendi |
| Negatif kredi limiti | 10 | İşaret hatası, mutlak değer alındı |
| Eğitim yazım tutarsızlığı | 47 | 11 farklı yazım 7 kategoriye indirildi |

Eksik limitler ortalamayla doldurulmadı. Veride şu özdeşlik bulundu ve limiti dolu olan 9.817 kaydın tamamında sapmasız doğrulandı:

```
Kredi Limiti = Kullanılabilir Limit + Devreden Borç
```

Böylece eksik 300 değer tahmin edilmeden, hesaplanarak geri kazanıldı. Aynı özdeşlik negatif limitlerin de işaret hatası olduğunu gösterdi.

---

## Segmentasyon

Her müşteri harcama tutarı ve işlem sıklığında 1–5 arası puan aldı; toplamı Değer Skoru'nu (2–10) verdi. Ayrıca aktivite düşüşünü yakalayan bir risk sinyali tanımlandı: Ç4/Ç1 işlem oranı < 0,5 **veya** 4+ ay hiç işlem yok.

| Segment | Kural | Müşteri | Ciro Payı | Kayıp Oranı |
|---|---|---|---|---|
| Pasif | Skor ≤ 3 veya 5+ ay pasif | 2.751 | %12,0 | %28,1 |
| Risk Altında | Risk sinyali var | 793 | %6,8 | %35,8 |
| VIP | Skor ≥ 9 | 2.051 | %41,6 | %3,6 |
| Potansiyel VIP | Skor 7–8 | 2.204 | %22,9 | %6,9 |
| Düzenli | Kalan müşteriler | 2.328 | %16,7 | %14,7 |

Kurallar yukarıdan aşağı sırayla uygulanır. Risk sinyali veren müşteri, harcaması yüksek olsa dahi Risk Altında segmentine atanır.

---

## Bulgular

- **Ciro üst segmentte toplanıyor.** Müşterilerin %20'si cironun %44'ünü üretiyor. VIP bir müşteri, Pasif bir müşteriden 4,7 kat fazla harcıyor.
- **Limitin %87'si bakiyeye dönüşmüyor.** $87,4 M limitin $75,6 M'ı boşta; 6.253 müşteri limitinin %30'undan azını kullanıyor.
- **Kaybın üç erken sinyali var.** Tek ürünlü müşteride kayıp %26, altı ürünlüde %11. Çağrı merkezini 5 kez arayanlarda %34. Limitini kullanmayan müşteri 2,7 kat fazla ayrılıyor.
- **Limit artıyor, harcama artmıyor.** En yüksek gelir grubunun limiti en düşüğün 5,3 katı; harcamalar $4.282–$4.529 aralığında yatay.
- **Kadın müşteriler yarı limitle aynı harcamayı yapıyor.** Ortalama limit erkeklerde $12.686, kadınlarda $5.024; harcama farkı %4.

---

## Öneriler

**VIP stratejisi** — Sadakat programı, kart yükseltme, öncelikli hizmet. Cironun %41,6'sı bu 2.051 müşteriden geliyor.

**Çapraz satış** — 1–2 ürünlü müşterilere ürün paketleri, yüksek gelir grubuna birincil kart kampanyası. $70,4 M atıl limit değerlendirilebilir.

**Risk yönetimi** — Ürün sayısı, iletişim sıklığı ve aktivite düşüşünden erken uyarı skoru; riskli ve pasif müşterilere geri kazanım teklifi.

---

## Notlar

```bash
pip install pandas numpy openpyxl && python temizleme_ve_analiz.py
```

- Analiz dosyasındaki tüm tablolar `Veri` sekmesine canlı formüllerle bağlıdır; veri değişirse sonuçlar da değişir.
- `Months_Inactive_12_mon = 0` (29 müşteri) ve Platinum kart (20 müşteri) grupları küçük örneklem nedeniyle yorumlanmadı.
- Cinsiyet–limit bulgusu korelasyondur, nedensellik değildir.
