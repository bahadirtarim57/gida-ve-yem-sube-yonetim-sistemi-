-- =====================================================================
-- GYSYS (Gıda ve Yem Şubesi Yönetim Sistemi) - Supabase Kurulum SQL
-- Yeni Supabase projenizde SQL Editor'e yapıştırıp "Run" tuşuna basın.
-- =====================================================================

-- 1. Ana Anahtar-Değer Depolama Tablosu (Cezalar, Arşiv, Mevzuat, Yetkiler)
CREATE TABLE IF NOT EXISTS public.gysys_storage (
  key TEXT PRIMARY KEY,
  value JSONB NOT NULL,
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

-- 2. Ortak Kurum & Personel Ayarları Tablosu
CREATE TABLE IF NOT EXISTS public.app_settings (
  setting_key TEXT PRIMARY KEY,
  setting_value JSONB NOT NULL,
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

-- 3. İdari Para Cezaları (İPC) İlişkisel Arşiv Tablosu (Opsiyonel Gelişmiş Raporlama)
CREATE TABLE IF NOT EXISTS public.gysys_ipc_kayitlari (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  karar_no TEXT,
  karar_tarihi DATE,
  denetim_tarihi DATE,
  teblig_tarihi DATE,
  isletme_adi TEXT NOT NULL,
  vergi_tc_no TEXT,
  isletme_kayit_onay_no TEXT,
  isletme_turu TEXT, -- Birincil Üretim | Perakende | Üretim / Depo / Toplu Tüketim
  il TEXT DEFAULT 'Sinop',
  ilce TEXT,
  kanun_maddesi TEXT NOT NULL,
  ihlal_nedeni TEXT NOT NULL,
  ceza_turu TEXT DEFAULT 'Maktu', -- Maktu | Ciro Bazlı (%1) | Adli + İdari
  tutar_tl NUMERIC(14, 2) DEFAULT 0,
  indirimli_tutar_tl NUMERIC(14, 2) DEFAULT 0,
  tekerrur BOOLEAN DEFAULT FALSE,
  ek_yaptirim TEXT,
  durum TEXT DEFAULT 'Karar Verildi', -- Karar Verildi | Tebliğ Edildi | Ödendi | İtirazda | Vergi Dairesine Bildirildi
  denetci_personel TEXT,
  aciklama TEXT,
  created_at TIMESTAMPTZ DEFAULT NOW(),
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

-- 4. RLS (Row Level Security) - Kurumsal istemci erişimi için politikalar
ALTER TABLE public.gysys_storage ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.app_settings ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.gysys_ipc_kayitlari ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "gysys_storage_all" ON public.gysys_storage;
CREATE POLICY "gysys_storage_all" ON public.gysys_storage FOR ALL USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "app_settings_all" ON public.app_settings;
CREATE POLICY "app_settings_all" ON public.app_settings FOR ALL USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "gysys_ipc_kayitlari_all" ON public.gysys_ipc_kayitlari;
CREATE POLICY "gysys_ipc_kayitlari_all" ON public.gysys_ipc_kayitlari FOR ALL USING (true) WITH CHECK (true);
