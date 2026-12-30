import {
  Presentation, Home, Wheat, Archive, BookOpen, Calculator, Settings, Users, Scale, PieChart, Shield, LogOut, UserCog, Database, FileText, Rocket, TrendingUp, CheckCircle, AlertTriangle, MapPin, Building2, FileBadge, ClipboardCheck, ShieldAlert, UtensilsCrossed
} from 'lucide-react';

export const IconMap = {
  Presentation, Home, Wheat, Archive, BookOpen, Calculator, Settings, Users, Scale, PieChart,
  Shield, LogOut, UserCog, Database, FileText, Rocket, TrendingUp, CheckCircle, AlertTriangle,
  MapPin, Building2, FileBadge, ClipboardCheck, ShieldAlert, UtensilsCrossed
};

export const defaultSections = [
  {
    id: 'section-genel',
    title: 'GENEL',
    items: [
      { id: '/', label: 'Dashboard', iconName: 'Home', link: '/' }
    ]
  },
  {
    id: 'section-mevzuat',
    title: '5996 SAYILI MEVZUAT',
    items: [
      { id: '/kaysis-katalog', label: 'KAYSİS Resmi Arşiv (24308110)', iconName: 'BookOpen', link: '/kaysis-katalog' },
      { id: '/mevzuat/kanun', label: '5996 Sayılı Kanun', iconName: 'Scale', link: '/mevzuat/kanun' },
      { id: '/mevzuat/yonetmelik', label: 'Gıda & Yem Yönetmelikleri', iconName: 'BookOpen', link: '/mevzuat/yonetmelik' },
      { id: '/mevzuat/teblig', label: 'TGK & Yem Tebliğleri', iconName: 'FileText', link: '/mevzuat/teblig' },
      { id: '/yeniden-degerlendirme', label: 'Yeniden Değerlendirme (YDO)', iconName: 'TrendingUp', link: '/yeniden-degerlendirme' },
      { id: '/ipc-kitapcik', label: 'İPC El Kitabı & Sunum', iconName: 'Presentation', link: '/ipc-kitapcik' }
    ]
  },
  {
    id: 'section-ipc',
    title: '5996 SAYILI YASA İHLALLERİ',
    items: [
      { id: '/ihlaller-ozet', label: 'İhlaller Özeti', iconName: 'PieChart', link: '/ihlaller-ozet' },
      { id: '/kanun-maddeleri', label: '5996 Kanun Rehberi', iconName: 'BookOpen', link: '/kanun-maddeleri' },
      { id: '/hesaplama', label: 'İhlal Karşılığı İPC Hazırlama', iconName: 'Calculator', link: '/hesaplama' },
      { id: '/cezalar', label: '5996 İPC Cetveli', iconName: 'Wheat', link: '/cezalar' },
      { id: '/formlar/idari-para-cezasi', label: 'İdari Para Cezası Kararı', iconName: 'FileText', link: '/formlar/idari-para-cezasi' },
      { id: '/formlar/tutanak-ve-tebligat', label: 'Tutanak ve Tebligat', iconName: 'FileText', link: '/formlar/tutanak-ve-tebligat' },
      { id: '/formlar/el-koyma', label: 'El Koyma / İmha Tutanağı', iconName: 'ShieldAlert', link: '/formlar/el-koyma' },
      { id: '/formlar/mulkiyetin-kamuya-gecirilmesi', label: 'Mülkiyetin Kamuya Geç.', iconName: 'FileText', link: '/formlar/mulkiyetin-kamuya-gecirilmesi' },
      { id: '/formlar/denetim-formu', label: 'Resmi Kontrol Formu', iconName: 'ClipboardCheck', link: '/formlar/denetim-formu' },
      { id: '/formlar/resmi-evraklar', label: 'Resmi Evrak & Ekler (Numune/Süre)', iconName: 'FileBadge', link: '/formlar/resmi-evraklar' },
      { id: '/raporlar', label: 'İstatistik & İcmal', iconName: 'PieChart', link: '/raporlar' },
      { id: '/arsiv', label: 'Ceza Arşivi / İşletme Sicili', iconName: 'Archive', link: '/arsiv' }
    ]
  },
  {
    id: 'section-ayarlar',
    title: 'SİSTEM AYARLARI',
    items: [
      { id: '/ayarlar', label: 'Kurum Ayarları', iconName: 'Settings', link: '/ayarlar' },
      { id: '/veri-yonetimi', label: 'Veri Yönetimi', iconName: 'Database', link: '/veri-yonetimi' },
      { id: '/yetki-matrisi', label: 'Detaylı Yetki Matrisi', iconName: 'Shield', link: '/yetki-matrisi' }
    ]
  }
];
