import React, { useState, useEffect } from 'react';
import { TrendingUp, AlertCircle, CheckCircle, RotateCcw, Database } from 'lucide-react';
import { setItem } from '../lib/storage';
import excelCezalarJson from '../data/excel_cezalar.json';

export default function RevaluationRate({ selectedWorkYear }) {
  const [inflationRate, setInflationRate] = useState('');
  const [targetYear, setTargetYear] = useState(selectedWorkYear ? String(selectedWorkYear + 1) : '2027');
  const [meta, setMeta] = useState(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('gysys_ydo_meta') || 'null');
      if (saved) return saved;
    } catch {}
    return { activeYear: 2026, lastRate: 25.49, updatedAt: '2026-01-01', hasBackup: false };
  });
  const [status, setStatus] = useState('');

  useEffect(() => {
    if (selectedWorkYear) {
      setTargetYear(String(selectedWorkYear + 1));
    }
  }, [selectedWorkYear]);

  const getCurrentFines = () => {
    try {
      const saved = JSON.parse(localStorage.getItem('cezalar') || 'null');
      if (Array.isArray(saved) && saved.length > 0) return saved;
    } catch {}
    return excelCezalarJson.TümCezalar || [];
  };

  const handleApplyIncrease = () => {
    const percentage = parseFloat(String(inflationRate).replace(',', '.'));
    const yearNum = parseInt(targetYear, 10);

    if (isNaN(percentage) || percentage <= 0) {
      setStatus('error: Lütfen geçerli bir Yeniden Değerleme Oranı (%) girin.');
      return;
    }
    if (isNaN(yearNum) || yearNum < 2024 || yearNum > 2100) {
      setStatus('error: Lütfen geçerli bir hedef yıl girin (Örn: 2027).');
      return;
    }

    const ok = window.confirm(
      `%${percentage} Yeniden Değerleme Oranı uygulanarak tüm 5996 İPC tutarları ile taklit/tağşiş alt-üst sınırları ${yearNum} yılı için güncellenecektir.\n\n(Önceki tutarlar otomatik yedeklenir ve tek tıkla geri alınabilir.)\n\nOnaylıyor musunuz?`
    );
    if (!ok) return;

    const current = getCurrentFines();
    localStorage.setItem('gysys_cezalar_backup', JSON.stringify(current));
    localStorage.setItem('gysys_ydo_meta_backup', JSON.stringify(meta));

    const factor = 1 + percentage / 100;
    const updated = current.map((item) => {
      const copy = { ...item };
      if (copy.para_cezasi_tl && !isNaN(Number(copy.para_cezasi_tl)) && Number(copy.para_cezasi_tl) > 0) {
        copy.para_cezasi_tl = String(Math.round(Number(copy.para_cezasi_tl) * factor));
      }
      if (copy.alt_sinir_tl) {
        copy.alt_sinir_tl = Math.round(Number(copy.alt_sinir_tl) * factor);
      }
      if (copy.ust_sinir_tl) {
        copy.ust_sinir_tl = Math.round(Number(copy.ust_sinir_tl) * factor);
      }
      return copy;
    });

    const newMeta = {
      activeYear: yearNum,
      lastRate: percentage,
      updatedAt: new Date().toLocaleString('tr-TR'),
      hasBackup: true
    };

    setItem('cezalar', JSON.stringify(updated));
    setItem('gysys_ydo_meta', JSON.stringify(newMeta));
    localStorage.setItem('app-selectedWorkYear', String(yearNum));
    window.dispatchEvent(new Event('workYearUpdated'));
    window.dispatchEvent(new Event('cezalarUpdated'));

    setMeta(newMeta);
    setInflationRate('');
    setStatus(`success: %${percentage} YDO başarıyla uygulandı (${yearNum} yılı). Tüm 5996 ceza cetveli, hesaplayıcı ve El Kitabı/Sunum çıktıları güncellendi.`);
  };

  const handleRollback = () => {
    const backup = localStorage.getItem('gysys_cezalar_backup');
    if (!backup) return;
    if (!window.confirm('Son Yeniden Değerleme işlemi geri alınıp önceki yıl tutarlarına dönülecektir. Onaylıyor musunuz?')) return;

    const prevMeta = JSON.parse(localStorage.getItem('gysys_ydo_meta_backup') || '{"activeYear":2026,"lastRate":25.49,"hasBackup":false}');
    setItem('cezalar', backup);
    setItem('gysys_ydo_meta', JSON.stringify({ ...prevMeta, hasBackup: false }));
    localStorage.setItem('app-selectedWorkYear', String(prevMeta.activeYear || 2026));
    window.dispatchEvent(new Event('workYearUpdated'));
    window.dispatchEvent(new Event('cezalarUpdated'));
    setMeta({ ...prevMeta, hasBackup: false });
    setStatus('success: Önceki yıl ceza tutarları başarıyla geri yüklendi.');
  };

  const isError = status.startsWith('error:');
  const cleanMsg = status.replace(/^(error:|success:)\s*/, '');

  return (
    <div style={{ maxWidth: '860px', margin: '0 auto', display: 'flex', flexDirection: 'column', gap: '20px' }}>
      <div style={{ background: 'white', borderRadius: '16px', padding: '24px', border: '1px solid #e2e8f0', boxShadow: '0 2px 8px rgba(0,0,0,0.04)' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '18px' }}>
          <div style={{ width: '44px', height: '44px', borderRadius: '12px', background: '#ecfdf5', color: '#059669', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <TrendingUp size={22} />
          </div>
          <div>
            <h2 style={{ margin: 0, fontSize: '20px', color: '#0f172a' }}>5996 Sayılı Kanun — Yeniden Değerleme Oranı (YDO)</h2>
            <p style={{ margin: '2px 0 0', fontSize: '13px', color: '#64748b' }}>
              Aktif Tarife Yılı: <strong>{meta.activeYear}</strong> • Son Uygulanan Oran: <strong>%{meta.lastRate}</strong>
            </p>
          </div>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '14px', marginBottom: '18px' }}>
          <div>
            <label style={{ display: 'block', fontSize: '13px', fontWeight: '600', color: '#334155', marginBottom: '6px' }}>
              Yeni Yeniden Değerleme Oranı (%)
            </label>
            <input
              type="text"
              value={inflationRate}
              onChange={(e) => setInflationRate(e.target.value)}
              placeholder="Örn: 25.49"
              style={{ width: '100%', padding: '11px 14px', borderRadius: '10px', border: '1px solid #cbd5e1', fontSize: '15px', boxSizing: 'border-box' }}
            />
          </div>
          <div>
            <label style={{ display: 'block', fontSize: '13px', fontWeight: '600', color: '#334155', marginBottom: '6px' }}>
              Hedef Tarife Yılı
            </label>
            <input
              type="number"
              value={targetYear}
              onChange={(e) => setTargetYear(e.target.value)}
              style={{ width: '100%', padding: '11px 14px', borderRadius: '10px', border: '1px solid #cbd5e1', fontSize: '15px', boxSizing: 'border-box' }}
            />
          </div>
        </div>

        <div style={{ display: 'flex', gap: '12px', flexWrap: 'wrap' }}>
          <button
            onClick={handleApplyIncrease}
            style={{
              padding: '12px 22px', borderRadius: '10px', border: 'none', background: '#059669',
              color: 'white', fontWeight: '700', fontSize: '14px', cursor: 'pointer', display: 'inline-flex', alignItems: 'center', gap: '8px'
            }}
          >
            <Database size={17} /> Tüm 5996 Cezalarını ve El Kitabını Güncelle
          </button>

          {meta.hasBackup && (
            <button
              onClick={handleRollback}
              style={{
                padding: '12px 18px', borderRadius: '10px', border: '1px solid #fecaca', background: '#fef2f2',
                color: '#dc2626', fontWeight: '600', fontSize: '14px', cursor: 'pointer', display: 'inline-flex', alignItems: 'center', gap: '8px'
              }}
            >
              <RotateCcw size={16} /> Son YDO İşlemini Geri Al
            </button>
          )}
        </div>

        {status && (
          <div style={{
            marginTop: '16px', padding: '12px 16px', borderRadius: '10px',
            background: isError ? '#fef2f2' : '#ecfdf5',
            color: isError ? '#991b1b' : '#065f46',
            border: `1px solid ${isError ? '#fecaca' : '#a7f3d0'}`,
            display: 'flex', alignItems: 'center', gap: '10px', fontSize: '13.5px'
          }}>
            {isError ? <AlertCircle size={18} /> : <CheckCircle size={18} />}
            <span>{cleanMsg}</span>
          </div>
        )}
      </div>
    </div>
  );
}
