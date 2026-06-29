# X (Twitter) Scraper Analizi: `twitter-api-client`

`twitter-api-client`, resmi olmayan yollardan Twitter'ın GraphQL ve dahili API uç noktalarını simüle eden, modern yapıda geliştirilmiş bir Python istemci kütüphanesidir.

---

## 📊 Kütüphane Bilgileri ve Durum Değerlendirmesi

| Parametre | Detay / Durum |
| :--- | :--- |
| **Bakım Durumu (Maintenance)** | **YAVAŞ / KISMEN AKTİF** |
| **Geliştirici / Kaynak** | [trevorhobenshield/twitter-api-client](https://github.com/trevorhobenshield/twitter-api-client) |
| **Çalışma Yöntemi** | `auth_token` ve `ct0` çerezleri ile oturum taklidi |
| **Maliyet** | **Ücretsiz (Açık Kaynak)** |
| **Çalışma Durumu** | **KISMEN ÇALIŞIYOR (Profil ve Takip Edilenler Aktif) 🟡** |

---

## ⚠️ Kritik Tespit ve Güncel Durum (Haziran 2026)

Bu kütüphane oturum bazlı çerezleri kullanarak X'in kendi tarayıcı isteklerini simüle eder. Yapılan canlı testlerde:
1. **Profil Sorgusu (`Scraper.users`):** **BAŞARILI.** Hedef profilin tüm detaylarını, ID'sini ve metriklerini çekebilmektedir.
2. **Takip Edilenler (`Scraper.following`):** **BAŞARILI.** Hedef kullanıcının takip ettiği hesapları sorunsuz şekilde çekebilmektedir.
3. **Takipçiler & Arama (`Scraper.followers`, `Search.run`):** **BAŞARISIZ.** X'in GraphQL veri yapılarında ve şema uç noktalarında yaptığı değişiklikler nedeniyle `NoneType` veya ayrıştırma hataları vermektedir.

---

## 🚀 Yetenekler ve Kapsam

*   **Profil Arama (`users`):** Kullanıcı adı üzerinden detaylı hesap analizi.
*   **Takip Listesi (`following`):** Takip edilen hesapların listesi.
*   **Excel Çıktısı (Raporlama):** Başarılı sorgu sonuçlarını ve hataları `X_Scrapers_research/twitter-api-client/twitter_api_client_results.xlsx` dosyasına yazar.

---

## 💻 Kurulum ve Test Rehberi

### 1. Bağımlılıkları Yükleme
```bash
pip install -r X_Scrapers_research/twitter-api-client/requirements.txt
```

### 2. Test Scriptini Çalıştırma
```bash
python X_Scrapers_research/twitter-api-client/example.py
```
