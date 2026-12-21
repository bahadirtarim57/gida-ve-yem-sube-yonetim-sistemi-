import React, { useState, useMemo, useEffect } from 'react';
import { Search, Calculator as CalcIcon, AlertCircle, ShieldAlert, CheckCircle, FileText, Building2, Scale, Percent } from 'lucide-react';
import { useNavigate } from 'react-router-dom';

const Calculator = ({ data }) => {
  const navigate = useNavigate();
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('Tümü');
  const [selectedFineId, setSelectedFineId] = useState('');
  const [isRepeated, setIsRepeated] = useState(false);
  const [annualRevenue, setAnnualRevenue] = useState('');

  const allFines = useMemo(() => (Array.isArray(data) ? data : []), [data]);

  const categories = useMemo(() => {
    const set = new Set(allFines.map((f) => f.ana_baslik).filter(Boolean));
    return ['Tümü', ...Array.from(set)];
  }, [allFines]);

  const selectedFine = useMemo(
    () => allFines.find((f) => f.id === selectedFineId) || null,
    [allFines, selectedFineId]
  );

  useEffect(() => {
    setIsRepeated(false);
    setAnnualRevenue('');
  }, [selectedFineId]);

  const filteredFines = useMemo(() => {
    return allFines.filter((item) => {
      if (selectedCategory !== 'Tümü' && item.ana_baslik !== selectedCategory) return false;
      if (!searchTerm.trim()) return true;
      const words = searchTerm.toLocaleLowerCase('tr-TR').split(' ').filter(Boolean);
      const haystack = [
        item.ihlal_nedeni,
        item.kategori,
        item.kanun_maddesi,
        item.madde_36_bendi,
        item.yonetmelik,
        item.teblig,
        item.isletme_turu
      ]
        .join(' ')
        .toLocaleLowerCase('tr-TR');
      return words.every((w) => haystack.includes(w));
    });
  }, [allFines, searchTerm, selectedCategory]);

  const formatTL = (num) =>
    new Intl.NumberFormat('tr-TR', { style: 'currency', currency: 'TRY', maximumFractionDigits: 2 }).format(num || 0);

  const calculation = useMemo(() => {
    if (!selectedFine) return null;

    if (selectedFine.ceza_tipi === 'adli') {
      return {
        isAdli: true,
        isCiro: false,
        baseAmount: 0,
        finalAmount: 0,
        discountedAmount: 0,
        note: selectedFine.adli_not || 'Adli yaptırım / Cumhuriyet Savcılığına suç duyurusu gerektirir.'
      };
    }

    const mult = isRepeated && selectedFine.tekerrur_ikikat ? 2 : 1;

    if (selectedFine.ceza_tipi === 'ciro') {
      const altSinir = Number(selectedFine.alt_sinir_tl || selectedFine.para_cezasi_tl || 474079) * mult;
      const ustSinir = Number(selectedFine.ust_sinir_tl || 4740890) * mult;
      const parsedRev = parseFloat(String(annualRevenue).replace(/\./g, '').replace(',', '.')) || 0;
      const rawOnePercent = parsedRev * (selectedFine.ciro_orani || 0.01);

      let finalAmount = altSinir;
      let appliedRule = 'Gelir girilmediği veya %1 tutarı alt sınırın altında kaldığı için 2026 Alt Sınırı uygulandı.';
      if (parsedRev > 0) {
        if (rawOnePercent < altSinir) {
          finalAmount = altSinir;
          appliedRule = `Hesaplanan %1 (${formatTL(rawOnePercent)}) alt sınırdan düşük olduğu için Alt Sınır uygulandı.`;
        } else if (rawOnePercent > ustSinir) {
          finalAmount = ustSinir;
          appliedRule = `Hesaplanan %1 (${formatTL(rawOnePercent)}) üst sınırı aştığı için Üst Sınır uygulandı.`;
        } else {
          finalAmount = rawOnePercent;
          appliedRule = `Bir önceki mali yıl gayri safi gelirinin %1'i uygulandı.`;
        }
      }

      return {
        isAdli: false,
        isCiro: true,
        altSinir,
        ustSinir,
        rawOnePercent,
        finalAmount,
        discountedAmount: finalAmount * 0.75,
        appliedRule
      };
    }

    const base = parseFloat(String(selectedFine.para_cezasi_tl || '0').replace(/[^\d.,]/g, '').replace(',', '.')) || 0;
    const finalAmount = base * mult;

    return {
      isAdli: false,
      isCiro: false,
      baseAmount: base,
      finalAmount,
      discountedAmount: finalAmount * 0.75
    };
  }, [selectedFine, isRepeated, annualRevenue]);

  const handleGoToDecisionForm = () => {
    if (!selectedFine || !calculation) return;
    navigate('/formlar/idari-para-cezasi', {
      state: {
        prefillFine: selectedFine,
        calculatedAmount: calculation.finalAmount,
        discountedAmount: calculation.discountedAmount,
        isRepeated
      }
    });
  };

  return (
    <div style={{ maxWidth: '1280px', margin: '0 auto', display: 'flex', flexDirection: 'column', gap: '20px' }}>
      <div style={{ background: 'white', borderRadius: '16px', padding: '22px 26px', border: '1px solid #e2e8f0', boxShadow: '0 2px 8px rgba(0,0,0,0.04)' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '16px' }}>
          <div style={{ width: '44px', height: '44px', borderRadius: '12px', background: '#ecfdf5', color: '#059669', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
            <CalcIcon size={22} />
          </div>
          <div>
            <h2 style={{ margin: 0, fontSize: '20px', color: '#0f172a' }}>5996 Sayılı Kanun — Akıllı İPC Hesaplayıcı</h2>
            <p style={{ margin: '2px 0 0', fontSize: '13px', color: '#64748b' }}>
              Maktu cezalar, işletme kademeleri, ciro bazlı (%1) taklit/tağşiş limitleri, 3 yıllık tekerrür ve %25 peşin ödeme indirimi
            </p>
          </div>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: '2fr 1fr', gap: '12px' }}>
          <div style={{ position: 'relative' }}>
            <Search size={18} style={{ position: 'absolute', left: '14px', top: '50%', transform: 'translateY(-50%)', color: '#94a3b8' }} />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="İhlal ara (örn: hijyen, taklit, tağşiş, 41/1-a, onay, kayıt, STT, karekod, etiket)..."
              style={{
                width: '100%', padding: '12px 14px 12px 42px', borderRadius: '10px',
                border: '1px solid #cbd5e1', fontSize: '14px', outline: 'none', boxSizing: 'border-box'
              }}
            />
          </div>
          <select
            value={selectedCategory}
            onChange={(e) => setSelectedCategory(e.target.value)}
            style={{
              width: '100%', padding: '12px 14px', borderRadius: '10px',
              border: '1px solid #cbd5e1', fontSize: '14px', background: 'white'
            }}
          >
            {categories.map((cat) => (
              <option key={cat} value={cat}>{cat}</option>
            ))}
          </select>
        </div>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1.15fr 0.85fr', gap: '20px', alignItems: 'start' }}>
        {/* Sol: İhlal Seçim Listesi */}
        <div style={{ background: 'white', borderRadius: '16px', padding: '18px', border: '1px solid #e2e8f0', maxHeight: '620px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '10px' }}>
          <div style={{ fontSize: '13px', fontWeight: '600', color: '#475569', paddingBottom: '6px', borderBottom: '1px solid #f1f5f9' }}>
            Eşleşen 5996 İhlalleri ({filteredFines.length})
          </div>
          {filteredFines.map((item) => {
            const isSelected = item.id === selectedFineId;
            return (
              <div
                key={item.id}
                onClick={() => setSelectedFineId(item.id)}
                style={{
                  padding: '14px', borderRadius: '12px', cursor: 'pointer',
                  border: isSelected ? '2px solid #059669' : '1px solid #e2e8f0',
                  background: isSelected ? '#ecfdf5' : '#ffffff',
                  transition: 'all 0.15s ease'
                }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px', marginBottom: '6px' }}>
                  <span style={{ fontSize: '12px', fontWeight: '700', color: '#047857', background: '#d1fae5', padding: '3px 9px', borderRadius: '999px' }}>
                    Md. {item.madde_36_bendi}
                  </span>
                  <span style={{ fontSize: '12px', color: '#475569', display: 'inline-flex', alignItems: 'center', gap: '4px' }}>
                    <Building2 size={13} /> {item.isletme_turu || 'Genel'}
                  </span>
                </div>
                <div style={{ fontSize: '14px', fontWeight: '600', color: '#0f172a', marginBottom: '4px' }}>{item.kategori}</div>
                <div style={{ fontSize: '12.5px', color: '#475569', lineHeight: '1.45' }}>{item.ihlal_nedeni}</div>
                <div style={{ marginTop: '8px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: '12px' }}>
                  <span style={{ color: '#64748b' }}>Dayanak: {item.kanun_maddesi}</span>
                  <span style={{ fontWeight: '700', color: item.ceza_tipi === 'adli' ? '#dc2626' : '#0f172a' }}>
                    {item.ceza_tipi === 'adli'
                      ? 'Adli Süreç / Savcılık'
                      : item.ceza_tipi === 'ciro'
                      ? `Ciro %1 (Alt: ${formatTL(item.alt_sinir_tl)})`
                      : formatTL(Number(item.para_cezasi_tl))}
                  </span>
                </div>
              </div>
            );
          })}
        </div>

        {/* Sağ: Hesaplama Özeti */}
        <div style={{ background: 'white', borderRadius: '16px', padding: '22px', border: '1px solid #e2e8f0', position: 'sticky', top: '16px' }}>
          {!selectedFine ? (
            <div style={{ textAlign: 'center', padding: '48px 16px', color: '#64748b' }}>
              <Scale size={42} style={{ margin: '0 auto 12px', opacity: 0.4 }} />
              <div style={{ fontSize: '15px', fontWeight: '600', color: '#334155' }}>Soldan bir 5996 ihlali seçin</div>
              <p style={{ fontSize: '13px', marginTop: '6px' }}>
                Seçtiğiniz maddeye göre 2026 güncel tutarı, ciro bazlı limitler, tekerrür ve %25 peşin ödeme indirimi otomatik hesaplanacaktır.
              </p>
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
              <div>
                <div style={{ fontSize: '12px', fontWeight: '700', color: '#059669' }}>5996 SAYILI KANUN • MADDE {selectedFine.madde_36_bendi}</div>
                <h3 style={{ margin: '4px 0 6px', fontSize: '17px', color: '#0f172a' }}>{selectedFine.kategori}</h3>
                <p style={{ margin: 0, fontSize: '13px', color: '#475569', lineHeight: '1.5' }}>{selectedFine.ihlal_nedeni}</p>
              </div>

              {selectedFine.ceza_tipi === 'ciro' && (
                <div style={{ background: '#fff7ed', border: '1px solid #fed7aa', borderRadius: '12px', padding: '14px' }}>
                  <label style={{ display: 'flex', alignItems: 'center', gap: '6px', fontSize: '13px', fontWeight: '700', color: '#9a3412', marginBottom: '8px' }}>
                    <Percent size={15} /> Bir Önceki Mali Yıl Gayri Safi Geliri (TL)
                  </label>
                  <input
                    type="number"
                    value={annualRevenue}
                    onChange={(e) => setAnnualRevenue(e.target.value)}
                    placeholder="Örn: 65000000 (Boş bırakılırsa alt sınır uygulanır)"
                    style={{
                      width: '100%', padding: '10px 12px', borderRadius: '8px',
                      border: '1px solid #fdba74', fontSize: '14px', boxSizing: 'border-box'
                    }}
                  />
                  <div style={{ fontSize: '12px', color: '#9a3412', marginTop: '6px' }}>
                    2026 Sınırları: Alt {formatTL(calculation.altSinir)} — Üst {formatTL(calculation.ustSinir)}
                  </div>
                </div>
              )}

              {selectedFine.tekerrur_ikikat && (
                <label style={{
                  display: 'flex', alignItems: 'center', gap: '10px', padding: '12px 14px',
                  borderRadius: '10px', border: isRepeated ? '1.5px solid #dc2626' : '1px solid #e2e8f0',
                  background: isRepeated ? '#fef2f2' : '#f8fafc', cursor: 'pointer'
                }}>
                  <input
                    type="checkbox"
                    checked={isRepeated}
                    onChange={(e) => setIsRepeated(e.target.checked)}
                    style={{ width: '18px', height: '18px' }}
                  />
                  <div>
                    <div style={{ fontSize: '13.5px', fontWeight: '600', color: '#0f172a' }}>3 Yıl İçinde Tekerrür (1 Kat Artırım / 2x)</div>
                    <div style={{ fontSize: '12px', color: '#64748b' }}>Aynı fiilin 3 yıl içinde tekrarlanması durumunda ceza tutarı iki katı uygulanır.</div>
                  </div>
                </label>
              )}

              {calculation.isAdli ? (
                <div style={{ background: '#fef2f2', border: '1px solid #fecaca', borderRadius: '12px', padding: '16px', color: '#991b1b' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px', fontWeight: '700', marginBottom: '6px' }}>
                    <ShieldAlert size={18} /> Adli Yaptırım / Suç Duyurusu Gerekli
                  </div>
                  <div style={{ fontSize: '13px', lineHeight: '1.5' }}>{calculation.note}</div>
                </div>
              ) : (
                <div style={{ background: '#0f172a', color: 'white', borderRadius: '14px', padding: '18px' }}>
                  <div style={{ fontSize: '12px', color: '#94a3b8', marginBottom: '4px' }}>HESAPLANAN İDARİ PARA CEZASI (2026)</div>
                  <div style={{ fontSize: '28px', fontWeight: '800', color: '#34d399' }}>{formatTL(calculation.finalAmount)}</div>
                  {calculation.appliedRule && (
                    <div style={{ fontSize: '12px', color: '#cbd5e1', marginTop: '6px' }}>{calculation.appliedRule}</div>
                  )}
                  <div style={{ marginTop: '14px', paddingTop: '12px', borderTop: '1px solid rgba(255,255,255,0.12)', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ fontSize: '13px', color: '#e2e8f0' }}>%25 Peşin Ödeme İndirimli (5326 SK):</span>
                    <span style={{ fontSize: '17px', fontWeight: '700', color: '#fbbf24' }}>{formatTL(calculation.discountedAmount)}</span>
                  </div>
                </div>
              )}

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px', fontSize: '12.5px' }}>
                <div style={{ background: '#f8fafc', padding: '10px 12px', borderRadius: '10px', border: '1px solid #e2e8f0' }}>
                  <div style={{ color: '#64748b' }}>El Koyma / İmha</div>
                  <div style={{ fontWeight: '700', color: '#0f172a', marginTop: '2px' }}>{selectedFine.el_koyma_urun || 'Hayır'}</div>
                </div>
                <div style={{ background: '#f8fafc', padding: '10px 12px', borderRadius: '10px', border: '1px solid #e2e8f0' }}>
                  <div style={{ color: '#64748b' }}>Faaliyet Durdurma / Men</div>
                  <div style={{ fontWeight: '700', color: '#0f172a', marginTop: '2px' }}>{selectedFine.faaliyetten_men || 'Hayır'}</div>
                </div>
              </div>

              <div style={{ fontSize: '12px', color: '#475569', background: '#f1f5f9', padding: '10px 12px', borderRadius: '10px', display: 'flex', gap: '8px', alignItems: 'flex-start' }}>
                <AlertCircle size={16} style={{ flexShrink: 0, marginTop: '2px', color: '#0284c7' }} />
                <span>
                  <strong>Yönetmelik / Tebliğ:</strong> {selectedFine.yonetmelik} {selectedFine.teblig && selectedFine.teblig !== '-' ? `• ${selectedFine.teblig}` : ''}
                </span>
              </div>

              <button
                onClick={handleGoToDecisionForm}
                style={{
                  width: '100%', padding: '13px', borderRadius: '12px', border: 'none',
                  background: '#059669', color: 'white', fontWeight: '700', fontSize: '14px',
                  cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '8px'
                }}
              >
                <FileText size={18} /> İdari Para Cezası Karar Formuna Aktar
              </button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

export default Calculator;
