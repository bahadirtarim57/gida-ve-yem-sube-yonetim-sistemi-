
# GYSYS — Gıda ve Yem Şubesi Yönetim Sistemi (Proje Hafızası)

## 21.12.2026 — İlk Kurulum, 5996/KAYSİS Entegrasyonu, Yayın Seti ve Altyapı
- **Proje Konumu:** `C:\Users\Bahadır\Desktop\Gida_Ve_Yem_Sube_Yonetim_Sistemi`
- **Teknoloji & Altyapı:** React 19 + Vite 8 + PWA (`vite-plugin-pwa`) + Ortak PGTS Supabase (`app_settings` okuma, `gysys_` ön ekli izole depolama) + GitHub/Vercel hazır (`vercel.json`, `.env.example`, `supabase_schema.sql`, `SISTEMI_BASLAT_GYSYS.bat`).
- **5996 Sayılı Kanun & 2026 Güncel İPC Paketi (%25,49 YDO):**
  - `src/data/excel_cezalar.json`: Madde 40, 41 ve 42 kapsamındaki 27 gıda/yem ihlal kalemi (maktu tutarlar, işletme kademeleri, ciro bazlı %1 taklit/tağşiş alt-üst sınırları, adli suç duyuruları).
  - `src/components/Calculator.jsx`: 5996 Akıllı İPC Hesaplayıcı (ciro %1 alt-üst sınır, 3 yıl 2× tekerrür, %25 peşin indirim, karar formuna aktarım).
  - `src/components/RevaluationRate.jsx`: Tek tıkla YDO güncelleme ve geri alma motoru.
- **KAYSİS (DETSİS: 24308110) & GKGM Mevzuat Entegrasyonu:**
  - `src/data/kaysis_mevzuat.json` & `src/components/KaysisKatalog.jsx`: Tarım ve Orman Bakanlığı KAYSİS portalındaki 1.417 yürürlükteki mevzuat içinden derlenen Kanun, 2025/2023/2021 Yönetmelikleri, TGK Tebliğleri, Genelge, Talimat ve Kılavuzlar (doğrudan KAYSİS resmi metin bağlantılarıyla).
- **Kurumsal Arayüz & PGTS Hiyerarşi:**
  - `src/App.jsx`, `src/components/Sidebar.jsx`, `src/components/Login.jsx`, `src/components/PermissionMatrix.jsx`: BSÜSY ve PGTS ile birebir uyumlu üst İl/Birim/Şube-İlçe/Çalışma Yılı seçicileri, GYSYS yetki matrisi sütunları, özel üretilmiş `public/login-bg.png` görseli.
  - `src/utils/hierarchy.js`: PGTS `personnelSort.js` ile %100 aynı unvan/meslek hiyerarşisi ve sicil yılı+sıra no kıdem sıralaması (`sicilNoMap` destekli).
- **Matbaa / Yayın Kalitesinde Kitapçık & Sunum Sistemi (`scripts/generate_booklets.py`, `scripts/generate_mevzuat_kitapcigi.py`):**
  - `public/dokumanlar/IPC_El_Kitabi.pdf`: 12 sayfa gerçek A6 (105×148 mm) Cep El Kitabı; sade İçindekiler, 5996 Temel Dayanak Maddeleri Rehberi, Saha Hızlı Referans, aynı maddeye bağlı kademeli cezaları yan yana gösteren yüksek kontrastlı kartlar, her ceza sayfasında kendi **İlgili Mevzuat (Özet)** kutusu, dış kenar merdiven sekmeleri ve A–Z Fihrist.
  - `public/dokumanlar/IPC_Kitapcigi.pdf`: 6 yaprak A5 Yatay (2×A6) 0 boş sayfalı tel dikiş Baskı Kitapçığı.
  - `public/dokumanlar/IPC_El_Kitabi_Sunumu.pptx`: 12 slaytlık koyu lacivert + altın çerçeveli, dev tutar vurgu kutulu ve ilerleme çubuklu PowerPoint sunumu.
  - `public/dokumanlar/IPC_Mevzuat_Kitapcigi.pdf`: 10 sayfalık tek cilt, fihristli **5996 İPC Dayanak Mevzuat Kitapçığı** (Kanun + Yönetmelikler + TGK Tebliğleri + 2025 Talimatlar + A–Z Fihrist).
- **Vercel Deployment Storage Temizliği:** 4 projede en güncel 3'er canlı sürüm korunarak toplam 51 eski deploy güvenle temizlendi.

## 2026-12-31 � �ube ��lemleri El Kitab� (28 Sayfa), A5/2 & A6/2 Kitap��k ve GitHub Ba�lant�s�
- **28 Sayfa �ube ��lemleri Seti:** scripts/generate_sube_booklets.py ile Sube_Islemleri_El_Kitabi.pdf (28 sayfa), Sube_Islemleri_Kitapcigi.pdf (A5/2, 14 yaprak), Sube_Islemleri_Kitapcigi_A6_2.pdf (A6/2, 14 yaprak) ve Sube_Islemleri_Sunumu.pptx/.pdf (28 slayt) �retildi; IpcKitapcikSunum.jsx i�ine tercihli **A5/2 | A6/2** se�imi eklendi.
- **��erik & Mevzuat D�zeni:** Sayfa 3�26 alt kutular� **�lgili Mevzuat � Form � Madde/Ceza** alt alta s�ral� (YDO uyumlu) standart�na al�nd�; Laboratuvar Sevk (s.21), Katk�/Yan �r�n/Ta��i� (s.22), Organik 5262/Co�rafi ��aret 6769/TRGM (s.23) ve �dari/Mali ��leyi� (s.24) eklendi.
- **GitHub & Canl� Yay�n:** https://github.com/bahadirtarim57/gida-ve-yem-sube-yonetim-sistemi-.git (main) ba�land� ve https://gida-ve-yem-sube-yonetim-sistemi.vercel.app canl�ya al�nd�.

