import React, { useMemo } from 'react';
import { useNavigate } from 'react-router-dom';
import {
  Calculator, BookOpen, Scale, FileText, Archive, TrendingUp,
  Presentation, ShieldAlert, Wheat, ClipboardCheck, ArrowRight
} from 'lucide-react';

const GenelDashboard = ({ cezalarData = [], selectedWorkYear = 2026 }) => {
  const navigate = useNavigate();

  const stats = useMemo(() => {
    const list = Array.isArray(cezalarData) ? cezalarData : [];
    let archiveRecords = [];
    try {
      archiveRecords = JSON.parse(localStorage.getItem('ipc_violations') || '[]');
    } catch {}

    const maktuCount = list.filter((i) => i.ceza_tipi === 'maktu' || !i.ceza_tipi).length;
    const ciroCount = list.filter((i) => i.ceza_tipi === 'ciro').length;
    const adliCount = list.filter((i) => i.ceza_tipi === 'adli').length;

    return {
      totalFines: list.length,
      maktuCount,
      ciroCount,
      adliCount,
      archiveCount: Array.isArray(archiveRecords) ? archiveRecords.length : 0
    };
  }, [cezalarData]);

  const quickActions = [
    {
      title: 'İhlal Karşılığı İPC Hesaplayıcı',
      desc: '5996 m. 40-41-42 maktu, ciro bazlı (%1) taklit/tağşiş ve tekerrür hesabı',
      icon: Calculator,
      color: '#059669',
      bg: '#ecfdf5',
      link: '/hesaplama'
    },
    {
      title: `${selectedWorkYear} İPC El Kitabı & Sunum`,
      desc: 'A4 El Kitabı (PDF), A5 Saha Cep Kitapçığı (PDF) ve PPTX Eğitim Sunumu',
      icon: Presentation,
      color: '#c2410c',
      bg: '#fff7ed',
      link: '/ipc-kitapcik'
    },
    {
      title: '5996 İPC Cetveli',
      desc: `${selectedWorkYear} yılı güncel idari para cezaları tam listesi ve Excel aktarımı`,
      icon: Wheat,
      color: '#0284c7',
      bg: '#f0f9ff',
      link: '/cezalar'
    },
    {
      title: 'İdari Para Cezası Kararı',
      desc: '5996 Sayılı Kanun İdari Yaptırım Karar Tutanağı ve PDF çıktısı oluştur',
      icon: FileText,
      color: '#4f46e5',
      bg: '#eef2ff',
      link: '/formlar/idari-para-cezasi'
    },
    {
      title: '5996 Mevzuat & GKGM Rehberi',
      desc: 'Kanun maddeleri, Gıda/Yem Yönetmelikleri ve Türk Gıda Kodeksi Tebliğleri',
      icon: BookOpen,
      color: '#0f766e',
      bg: '#f0fdfa',
      link: '/kanun-maddeleri'
    },
    {
      title: 'Yeniden Değerleme (YDO)',
      desc: 'Tek tıkla yeni yıl YDO oranını tüm ceza tutarlarına ve kitapçıklara uygula',
      icon: TrendingUp,
      color: '#b45309',
      bg: '#fefce8',
      link: '/yeniden-degerlendirme'
    }
  ];

  return (
    <div style={{ maxWidth: '1320px', margin: '0 auto', display: 'flex', flexDirection: 'column', gap: '22px' }}>
      {/* Üst Karşılama Bandı */}
      <div
        style={{
          background: 'linear-gradient(135deg, #064e3b 0%, #059669 60%, #10b981 100%)',
          borderRadius: '18px', padding: '26px 30px', color: 'white',
          display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '16px',
          boxShadow: '0 10px 25px -5px rgba(5, 150, 105, 0.35)'
        }}
      >
        <div>
          <div style={{ fontSize: '12px', fontWeight: '700', letterSpacing: '1px', opacity: 0.85, marginBottom: '6px' }}>
            T.C. TARIM VE ORMAN BAKANLIĞI • GIDA VE YEM ŞUBESİ YÖNETİM SİSTEMİ
          </div>
          <h1 style={{ margin: 0, fontSize: '24px', fontWeight: '800' }}>
            GYSYS — 5996 Sayılı Kanun İPC & Mevzuat Merkezi ({selectedWorkYear})
          </h1>
          <p style={{ margin: '6px 0 0', fontSize: '13.5px', opacity: 0.9, maxWidth: '720px' }}>
            Gıda ve Kontrol Genel Müdürlüğü (GKGM) mevzuatı, 2026 güncel idari para cezaları (%25,49 YDO), taklit/tağşiş ciro hesaplayıcısı ve saha el kitapçığı tek platformda.
          </p>
        </div>
        <button
          onClick={() => navigate('/hesaplama')}
          style={{
            padding: '12px 20px', borderRadius: '12px', border: 'none', background: 'white',
            color: '#065f46', fontWeight: '700', fontSize: '14px', cursor: 'pointer',
            display: 'inline-flex', alignItems: 'center', gap: '8px', boxShadow: '0 4px 12px rgba(0,0,0,0.12)'
          }}
        >
          <Calculator size={18} /> Hızlı İPC Hesapla <ArrowRight size={16} />
        </button>
      </div>

      {/* Özet İstatistik Kartları */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))', gap: '16px' }}>
        {[
          { label: 'Kayıtlı 5996 İhlal Maddesi', value: stats.totalFines, icon: Scale, color: '#059669', bg: '#ecfdf5' },
          { label: 'Maktu İPC Kalemi', value: stats.maktuCount, icon: ClipboardCheck, color: '#0284c7', bg: '#e0f2fe' },
          { label: 'Ciro Bazlı (%1) / Adli Madde', value: `${stats.ciroCount} / ${stats.adliCount}`, icon: ShieldAlert, color: '#dc2626', bg: '#fef2f2' },
          { label: 'Arşivlenen İPC Kararı', value: stats.archiveCount, icon: Archive, color: '#4f46e5', bg: '#eef2ff' }
        ].map((s, idx) => (
          <div key={idx} style={{ background: 'white', borderRadius: '14px', padding: '18px 20px', border: '1px solid #e2e8f0', display: 'flex', alignItems: 'center', gap: '14px' }}>
            <div style={{ width: '46px', height: '46px', borderRadius: '12px', background: s.bg, color: s.color, display: 'flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0 }}>
              <s.icon size={22} />
            </div>
            <div>
              <div style={{ fontSize: '12px', color: '#64748b', fontWeight: '600' }}>{s.label}</div>
              <div style={{ fontSize: '24px', fontWeight: '800', color: '#0f172a', marginTop: '2px' }}>{s.value}</div>
            </div>
          </div>
        ))}
      </div>

      {/* Hızlı Erişim Modülleri */}
      <div>
        <h3 style={{ margin: '0 0 14px', fontSize: '16px', color: '#0f172a' }}>Hızlı İşlemler ve Modüller</h3>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '16px' }}>
          {quickActions.map((card, i) => (
            <div
              key={i}
              onClick={() => navigate(card.link)}
              style={{
                background: 'white', borderRadius: '14px', padding: '20px', border: '1px solid #e2e8f0',
                cursor: 'pointer', transition: 'transform 0.15s ease, box-shadow 0.15s ease',
                display: 'flex', flexDirection: 'column', gap: '10px'
              }}
            >
              <div style={{ width: '42px', height: '42px', borderRadius: '10px', background: card.bg, color: card.color, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                <card.icon size={20} />
              </div>
              <div style={{ fontSize: '15.5px', fontWeight: '700', color: '#0f172a' }}>{card.title}</div>
              <div style={{ fontSize: '13px', color: '#64748b', lineHeight: '1.45' }}>{card.desc}</div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};

export default GenelDashboard;
