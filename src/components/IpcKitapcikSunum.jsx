import React, { useState, useEffect, useMemo } from 'react';
import { BookOpen, Presentation, Download, ExternalLink, Eye, Printer, RefreshCw } from 'lucide-react';
import { toast } from 'react-hot-toast';

const IpcKitapcikSunum = ({ selectedWorkYear }) => {
  const [docMeta, setDocMeta] = useState({ activeYear: 2026, year: 2026, docsYear: 2026, updatedAt: null });
  const [selectedId, setSelectedId] = useState('el-kitabi');
  const [isRegenerating, setIsRegenerating] = useState(false);
  const isLocalhost = typeof window !== 'undefined' && (window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1');

  useEffect(() => {
    fetch(`/dokumanlar/meta.json?t=${Date.now()}`)
      .then((res) => (res.ok ? res.json() : null))
      .then((data) => {
        if (data?.year || data?.activeYear) setDocMeta(data);
      })
      .catch(() => {});
  }, []);

  const versionTag = docMeta.updatedAt ? `?v=${encodeURIComponent(docMeta.updatedAt)}` : `?t=${Date.now()}`;
  const activeYear = selectedWorkYear || docMeta.docsYear || docMeta.year || 2026;

  const documents = useMemo(() => [
    {
      id: 'el-kitabi',
      title: `${activeYear} 5996 İPC El Kitabı`,
      desc: 'A5 yatay kağıda basılıp ortadan katlandığında A6 olan el kitabı (8 yaprak).',
      iconColor: '#0A2E52',
      iconBg: '#e0f2fe',
      icon: BookOpen,
      previewUrl: `/dokumanlar/IPC_El_Kitabi.pdf${versionTag}`,
      downloadUrl: `/dokumanlar/IPC_El_Kitabi.pdf${versionTag}`,
      downloadName: `GYSYS_${activeYear}_5996_IPC_El_Kitabi_A5_to_A6.pdf`,
    },
    {
      id: 'kitapcik',
      title: `${activeYear} 5996 İPC Kitapçığı`,
      desc: 'A4 yatay kağıda basılıp ortadan katlandığında A5 olan kitapçık (8 yaprak).',
      iconColor: '#064E3B',
      iconBg: '#d1fae5',
      icon: Printer,
      previewUrl: `/dokumanlar/IPC_Kitapcigi.pdf${versionTag}`,
      downloadUrl: `/dokumanlar/IPC_Kitapcigi.pdf${versionTag}`,
      downloadName: `GYSYS_${activeYear}_5996_IPC_Kitapcigi_A4_to_A5.pdf`,
    },
    {
      id: 'sunum',
      title: `${activeYear} 5996 İPC El Kitabı Sunumu`,
      desc: 'Ceza tutarları, mevzuat özetleri ve El Kitabı sayfalarıyla PowerPoint sunumu.',
      iconColor: '#9A3412',
      iconBg: '#ffedd5',
      icon: Presentation,
      previewUrl: `/dokumanlar/IPC_El_Kitabi.pdf${versionTag}`,
      downloadUrl: `/dokumanlar/IPC_El_Kitabi_Sunumu.pptx${versionTag}`,
      downloadName: `GYSYS_${activeYear}_5996_IPC_El_Kitabi_Sunumu.pptx`,
      isPresentation: true,
    },
  ], [activeYear, versionTag]);

  const selectedDoc = documents.find((d) => d.id === selectedId) || documents[0];

  const handleRegenerate = async () => {
    if (!window.confirm(`${activeYear} yılı güncel 5996 İPC Cetveli ve KAYSİS verilerinden El Kitabı, Baskı Kitapçığı ve PowerPoint Sunumu yeniden üretilecektir. Onaylıyor musunuz?`)) {
      return;
    }
    setIsRegenerating(true);
    const tId = toast.loading('Matbaa kalitesinde El Kitabı, Kitapçık ve Sunum üretiliyor...');
    try {
      const res = await fetch('/api/regenerate-booklets', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ year: activeYear }),
      });
      const data = await res.json();
      if (data.success) {
        setDocMeta((prev) => ({ ...prev, updatedAt: new Date().toISOString() }));
        toast.success(`Tamamlandı! ${data.recordCount} 5996 ihlali ile El Kitabı, Kitapçık ve Sunum yenilendi.`, { id: tId });
      } else {
        toast.error('Üretim hatası: ' + (data.error || 'Bilinmeyen hata'), { id: tId });
      }
    } catch (err) {
      toast.error('Bağlantı hatası: ' + err.message, { id: tId });
    } finally {
      setIsRegenerating(false);
    }
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '20px', maxWidth: '1440px', margin: '0 auto' }}>
      <div style={{ background: 'white', borderRadius: '16px', padding: '18px 24px', border: '1px solid #e2e8f0', boxShadow: '0 2px 6px rgba(0,0,0,0.04)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
          <div style={{ width: '42px', height: '42px', borderRadius: '12px', background: '#ecfdf5', color: '#059669', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <BookOpen size={21} />
          </div>
          <div>
            <h2 style={{ margin: 0, fontSize: '20px', color: '#0f172a' }}>{activeYear} GYSYS — 5996 İPC El Kitabı, Baskı Kitapçığı ve Sunum</h2>
            <p style={{ margin: '2px 0 0', fontSize: '12.5px', color: '#64748b' }}>
              Sinop İl Tarım ve Orman Müdürlüğü • Gıda ve Yem Şube Müdürlüğü Kurumsal Yayın Seti
            </p>
          </div>
        </div>

        {isLocalhost && (
          <button
            onClick={handleRegenerate}
            disabled={isRegenerating}
            style={{
              display: 'inline-flex', alignItems: 'center', gap: '8px',
              padding: '9px 16px', borderRadius: '10px', border: '1px solid #a7f3d0',
              background: isRegenerating ? '#f1f5f9' : '#ecfdf5',
              color: '#047857', fontWeight: '700', fontSize: '13px',
              cursor: isRegenerating ? 'wait' : 'pointer'
            }}
          >
            <RefreshCw size={15} /> {isRegenerating ? 'Üretiliyor...' : 'Güncel Verilerden Yeniden Üret'}
          </button>
        )}
      </div>

      {/* 3 Belge Kartı */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '16px' }}>
        {documents.map((doc) => {
          const Icon = doc.icon;
          const active = selectedId === doc.id;
          return (
            <div
              key={doc.id}
              onClick={() => setSelectedId(doc.id)}
              style={{
                background: 'white', borderRadius: '16px', padding: '20px', cursor: 'pointer',
                border: active ? `2px solid ${doc.iconColor}` : '1px solid #e2e8f0',
                boxShadow: active ? '0 8px 20px rgba(15,23,42,0.08)' : '0 2px 6px rgba(0,0,0,0.03)',
                display: 'flex', flexDirection: 'column', justifyContent: 'space-between', gap: '14px'
              }}
            >
              <div>
                <div style={{ width: '44px', height: '44px', borderRadius: '12px', background: doc.iconBg, color: doc.iconColor, display: 'flex', alignItems: 'center', justifyContent: 'center', marginBottom: '12px' }}>
                  <Icon size={22} />
                </div>
                <h3 style={{ margin: '0 0 6px', fontSize: '16px', color: '#0f172a' }}>{doc.title}</h3>
                <p style={{ margin: 0, fontSize: '12.5px', color: '#64748b', lineHeight: '1.5' }}>{doc.desc}</p>
              </div>
              <div style={{ display: 'flex', gap: '8px' }}>
                <a
                  href={doc.downloadUrl}
                  download={doc.downloadName}
                  onClick={(e) => e.stopPropagation()}
                  style={{
                    flex: 1, padding: '9px 12px', borderRadius: '9px', background: doc.iconColor,
                    color: 'white', textDecoration: 'none', fontWeight: '600', fontSize: '13px',
                    display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: '6px'
                  }}
                >
                  <Download size={15} /> İndir
                </a>
                {!doc.isPresentation && (
                  <a
                    href={doc.previewUrl}
                    target="_blank"
                    rel="noreferrer"
                    onClick={(e) => e.stopPropagation()}
                    style={{
                      padding: '9px 12px', borderRadius: '9px', background: '#f1f5f9',
                      color: '#334155', textDecoration: 'none', fontWeight: '600', fontSize: '13px',
                      display: 'inline-flex', alignItems: 'center', justifyContent: 'center', gap: '5px'
                    }}
                  >
                    <ExternalLink size={15} /> Yeni Sekme
                  </a>
                )}
              </div>
            </div>
          );
        })}
      </div>

      {/* Canlı Gömülü PDF Önizleme */}
      <div style={{ background: 'white', borderRadius: '16px', border: '1px solid #e2e8f0', overflow: 'hidden' }}>
        <div style={{ padding: '14px 20px', borderBottom: '1px solid #e2e8f0', background: '#f8fafc', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', fontWeight: '700', color: '#0f172a', fontSize: '14px' }}>
            <Eye size={17} color="#059669" /> Canlı Önizleme: {selectedDoc.title}
          </div>
          {selectedDoc.isPresentation && (
            <span style={{ fontSize: '12px', color: '#c2410c', fontWeight: '600' }}>
              PowerPoint dosyasını (.pptx) yukarıdaki İndir butonundan indirip açabilirsiniz; aşağıda sunumda kullanılan El Kitabı sayfaları gösterilmektedir.
            </span>
          )}
        </div>
        <iframe
          key={selectedDoc.previewUrl}
          src={selectedDoc.previewUrl}
          title={selectedDoc.title}
          style={{ width: '100%', height: '760px', border: 'none', display: 'block', background: '#e2e8f0' }}
        />
      </div>
    </div>
  );
};

export default IpcKitapcikSunum;
