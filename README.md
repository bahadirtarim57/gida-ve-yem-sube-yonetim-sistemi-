# GYSYS — Gıda ve Yem Şubesi Yönetim Sistemi (5996 Sayılı Kanun)

**T.C. Tarım ve Orman Bakanlığı** taşra teşkilatında görev yapan **Gıda ve Yem Şube Müdürlükleri** için geliştirilmiş; **5996 Sayılı Veteriner Hizmetleri, Bitki Sağlığı, Gıda ve Yem Kanunu** kapsamındaki İdari Para Cezaları (İPC), GKGM mevzuatı, saha cep el kitabı ve denetim evraklarını tek platformda toplayan modern web/PWA uygulamasıdır.

## Öne Çıkan Modüller
- **5996 Akıllı İPC Hesaplayıcı:** Madde 40, 41 ve 42 kapsamındaki maktu cezalar, işletme türü kademeleri (*Birincil Üretim / Perakende / Üretim-Depo*), **ciro bazlı (%1) taklit ve tağşiş** alt/üst sınır hesaplama, 3 yıllık tekerrür (2x) ve **%25 peşin ödeme indirimi**.
- **2026 Güncel İPC Cetveli (%25,49 YDO):** Arama, filtreleme, düzenleme ve Excel dışa aktarma.
- **5996 İPC El Kitabı (A4 / A5 PDF) & Eğitim Sunumu (PPTX):** Güncel verilerden tek tıkla canlı PDF kitapçık ve PowerPoint sunumu üretimi.
- **Yeniden Değerleme Oranı (YDO) Motoru:** Yeni yıl oranını tek tıkla tüm ceza tutarlarına, taklit/tağşiş limitlerine ve kitapçıklara uygular (geri alma destekli).
- **Mevzuat Kütüphanesi (GKGM):** 5996 Sayılı Kanun özeti, temel Gıda/Yem Yönetmelikleri, Türk Gıda Kodeksi & Yem Tebliğleri.
- **Dinamik Formlar & Arşiv:** İdari Para Cezası Kararı, Tutanak & Tebligat, El Koyma/İmha, Mülkiyetin Kamuya Geçirilmesi, Resmi Kontrol Formu ve İşletme Sicil Arşivi.

## Kurulum ve Çalıştırma (Yerel)
```bash
npm install
npm run dev
```
Veya doğrudan `SISTEMI_BASLAT_GYSYS.bat` dosyasına çift tıklayın.

**Varsayılan Yönetici Girişi:** `admin@tarimorman.gov.tr` / `admin`

## GitHub, Supabase ve Vercel Kurulumu
1. **Supabase:** Yeni bir Supabase projesi açın, SQL Editor ekranında proje içindeki `supabase_schema.sql` dosyasını çalıştırın.
2. **Ortam Değişkenleri:** `.env.example` dosyasını `.env.local` olarak kopyalayıp `VITE_SUPABASE_URL` ve `VITE_SUPABASE_ANON_KEY` değerlerini girin. *(Girilmezse uygulama otomatik olarak çevrimdışı/localStorage modda çalışır.)*
3. **GitHub:** Klasörde `git init`, `git add .`, `git commit -m "Initial GYSYS"`, ardından kendi GitHub deponuza push edin.
4. **Vercel:** GitHub deponuzu Vercel'e bağlayın, Environment Variables kısmına `VITE_SUPABASE_URL` ve `VITE_SUPABASE_ANON_KEY` ekleyin ve Deploy edin (`vercel.json` SPA yönlendirmeleri hazırdır).
