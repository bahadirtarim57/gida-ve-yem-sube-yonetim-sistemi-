import React, { useState, useMemo } from 'react';
import { Search, ExternalLink, BookOpen, Globe, Filter, ShieldCheck } from 'lucide-react';
import kaysisData from '../data/kaysis_mevzuat.json';

const KaysisKatalog = () => {
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCat, setSelectedCat] = useState('Tümü');

  const categories = useMemo(() => {
    const set = new Set(kaysisData.map((d) => d.kategori));
    return ['Tümü', ...Array.from(set)];
  }, []);

  const filtered = useMemo(() => {
    return kaysisData.filter((item) => {
      if (selectedCat !== 'Tümü' && item.kategori !== selectedCat) return false;
      if (!searchTerm.trim()) return true;
      const q = searchTerm.toLocaleLowerCase('tr-TR');
      return (
        item.baslik.toLocaleLowerCase('tr-TR').includes(q) ||
        item.kod.toLocaleLowerCase('tr-TR').includes(q) ||
        item.ozet.toLocaleLowerCase('tr-TR').includes(q) ||
        item.tarih_sayi.toLocaleLowerCase('tr-TR').includes(q)
      );
    });
  }, [searchTerm, selectedCat]);

  const badgeColors = {
    'Kanunlar': { bg: '#fef2f2', text: '#b91c1c' },
    'Kurum Yönetmelikleri': { bg: '#ecfdf5', text: '#047857' },
    'TGK Tebliğleri': { bg: '#eff6ff', text: '#1d4ed8' },
    'Genelgeler': { bg: '#fff7ed', text: '#c2410c' },
    'Talimatlar': { bg: '#f5f3ff', text: '#6d28d9' },
    'Kılavuzlar': { bg: '#f0fdfa', text: '#0f766e' }
  };

  return (
    <div style={{ maxWidth: '1320px', margin: '0 auto', display: 'flex', flexDirection: 'column', gap: '20px' }}>
      <div style={{ background: 'white', borderRadius: '16px', padding: '22px 26px', border: '1px solid #e2e8f0', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '14px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
          <div style={{ width: '44px', height: '44px', borderRadius: '12px', background: '#ecfdf5', color: '#059669', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <Globe size={22} />
          </div>
          <div>
            <h2 style={{ margin: 0, fontSize: '20px', color: '#0f172a' }}>KAYSİS (DETSİS: 24308110) — Gıda & Yem Resmi Mevzuat Arşivi</h2>
            <p style={{ margin: '2px 0 0', fontSize: '13px', color: '#64748b' }}>
              Tarım ve Orman Bakanlığı KAYSİS portalındaki yürürlükteki Kanun, Yönetmelik, TGK Tebliği, Genelge, Talimat ve Kılavuzlar
            </p>
          </div>
        </div>
        <a
          href="https://kms.kaysis.gov.tr/Home/Kurum/24308110"
          target="_blank"
          rel="noreferrer"
          style={{
            padding: '10px 16px', borderRadius: '10px', background: '#059669', color: 'white',
            textDecoration: 'none', fontWeight: '600', fontSize: '13px', display: 'inline-flex', alignItems: 'center', gap: '6px'
          }}
        >
          <ExternalLink size={15} /> KAYSİS Resmi Portalını Aç (1.417 Mevzuat)
        </a>
      </div>

      {/* Arama ve Kategori Sekmeleri */}
      <div style={{ background: 'white', borderRadius: '16px', padding: '18px 22px', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: '14px' }}>
        <div style={{ position: 'relative' }}>
          <Search size={18} style={{ position: 'absolute', left: '14px', top: '50%', transform: 'translateY(-50%)', color: '#94a3b8' }} />
          <input
            type="text"
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            placeholder="Mevzuat adı, sayı, yıl veya konu ara (örn: taklit, mikrobiyolojik, pestisit, zeytinyağı, 2025, kılavuz, kantin)..."
            style={{ width: '100%', padding: '12px 14px 12px 42px', borderRadius: '10px', border: '1px solid #cbd5e1', fontSize: '14px', boxSizing: 'border-box' }}
          />
        </div>

        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
          <Filter size={15} color="#64748b" />
          {categories.map((cat) => {
            const count = cat === 'Tümü' ? kaysisData.length : kaysisData.filter((d) => d.kategori === cat).length;
            const active = selectedCat === cat;
            return (
              <button
                key={cat}
                onClick={() => setSelectedCat(cat)}
                style={{
                  padding: '7px 14px', borderRadius: '999px', border: active ? 'none' : '1px solid #e2e8f0',
                  background: active ? '#059669' : '#f8fafc', color: active ? 'white' : '#334155',
                  fontSize: '12.5px', fontWeight: '600', cursor: 'pointer'
                }}
              >
                {cat} ({count})
              </button>
            );
          })}
        </div>
      </div>

      {/* Sonuç Kartları */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(380px, 1fr))', gap: '14px' }}>
        {filtered.map((item) => {
          const bc = badgeColors[item.kategori] || { bg: '#f1f5f9', text: '#334155' };
          return (
            <div
              key={item.id}
              style={{
                background: 'white', borderRadius: '14px', padding: '18px', border: '1px solid #e2e8f0',
                display: 'flex', flexDirection: 'column', justifyContent: 'space-between', gap: '12px'
              }}
            >
              <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px', marginBottom: '8px' }}>
                  <span style={{ fontSize: '11.5px', fontWeight: '700', padding: '3px 10px', borderRadius: '999px', background: bc.bg, color: bc.text }}>
                    {item.kategori}
                  </span>
                  <span style={{ fontSize: '11.5px', color: '#64748b', fontWeight: '600' }}>{item.tarih_sayi}</span>
                </div>
                <h3 style={{ margin: '0 0 6px', fontSize: '14.5px', color: '#0f172a', lineHeight: '1.4' }}>
                  {item.kod !== '-' ? `[${item.kod}] ` : ''}{item.baslik}
                </h3>
                <p style={{ margin: 0, fontSize: '12.5px', color: '#475569', lineHeight: '1.5' }}>{item.ozet}</p>
              </div>

              <div style={{ display: 'flex', justifyContent: 'flex-end', paddingTop: '8px', borderTop: '1px solid #f1f5f9' }}>
                <a
                  href={item.url}
                  target="_blank"
                  rel="noreferrer"
                  style={{
                    fontSize: '12.5px', fontWeight: '600', color: '#059669', textDecoration: 'none',
                    display: 'inline-flex', alignItems: 'center', gap: '5px'
                  }}
                >
                  <ShieldCheck size={14} /> KAYSİS Resmi Metnini Aç <ExternalLink size={13} />
                </a>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
};

export default KaysisKatalog;
