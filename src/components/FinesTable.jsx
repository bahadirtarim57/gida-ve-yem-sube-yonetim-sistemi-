import React, { useState, useMemo, useEffect } from 'react';
import { Pencil, Trash2, Plus, Filter, Repeat } from 'lucide-react';
import { useLocation } from 'react-router-dom';
import CezaFormModal from './CezaFormModal';

const FinesTable = ({ data, setData, searchTerm, onSave, onDelete }) => {
  const location = useLocation();
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState(null);
  const [selectedCategory, setSelectedCategory] = useState(location.state?.category || 'Tümü');

  useEffect(() => {
    if (location.state?.category) {
      setSelectedCategory(location.state.category);
    }
  }, [location.state]);

  const categories = useMemo(() => {
    const cats = new Set();
    if (Array.isArray(data)) {
      data.forEach(item => {
        if (item.ana_baslik) cats.add(item.ana_baslik);
      });
    }
    return ['Tümü', ...Array.from(cats)];
  }, [data]);

  const filteredData = useMemo(() => {
    let list = Array.isArray(data) ? data : [];
    
    if (selectedCategory !== 'Tümü') {
      list = list.filter(item => item.ana_baslik === selectedCategory);
    }

    if (searchTerm) {
      const searchWords = searchTerm.toLocaleLowerCase('tr-TR').split(' ').filter(Boolean);
      list = list.filter(item => {
        const kanun = String(item.kanun_maddesi || '').toLocaleLowerCase('tr-TR').replace(/[\s\-\/]+/g, '');
        const ihlal = String(item.ihlal_nedeni || '').toLocaleLowerCase('tr-TR');
        const yonetmelik = String(item.yonetmelik || '').toLocaleLowerCase('tr-TR');
        const teblig = String(item.teblig || '').toLocaleLowerCase('tr-TR');
        const madde36 = String(item.madde_36_bendi || '').toLocaleLowerCase('tr-TR');

        return searchWords.every(word => {
          const wordInKanun = kanun.includes(word);
          const wordInIhlal = ihlal.includes(word);
          const wordInYonetmelik = yonetmelik.includes(word);
          const wordInTeblig = teblig.includes(word);
          const wordInMadde36 = madde36.includes(word);

          if (word.length === 1 && word.match(/[a-zçğıöşü]/)) {
            return wordInKanun || wordInMadde36;
          }

          return wordInIhlal || wordInKanun || wordInMadde36 || wordInYonetmelik || wordInTeblig;
        });
      });
    }
    return list;
  }, [data, searchTerm, selectedCategory]);

  const handleEdit = (item) => {
    setEditingItem(item);
    setIsModalOpen(true);
  };

  const handleAdd = () => {
    setEditingItem(null);
    setIsModalOpen(true);
  };

  const handleSaveItem = (savedItem) => {
    if (typeof onSave === 'function') {
      onSave(savedItem);
      return;
    }
    if (typeof setData === 'function') {
      setData((prev) => {
        const list = Array.isArray(prev) ? prev : [];
        const exists = savedItem.id && list.some((i) => i.id === savedItem.id);
        const next = exists
          ? list.map((i) => (i.id === savedItem.id ? savedItem : i))
          : [...list, { ...savedItem, id: savedItem.id || `gida-${Date.now()}` }];
        localStorage.setItem('cezalar', JSON.stringify(next));
        return next;
      });
    }
  };

  const handleDeleteItem = (id) => {
    if (typeof onDelete === 'function') {
      onDelete(id);
      return;
    }
    if (typeof setData === 'function' && window.confirm('Bu ceza kaydı silinecek. Emin misiniz?')) {
      setData((prev) => {
        const next = (Array.isArray(prev) ? prev : []).filter((i) => i.id !== id);
        localStorage.setItem('cezalar', JSON.stringify(next));
        return next;
      });
    }
  };

  const formatAmount = (item) => {
    if (item.ceza_tipi === 'adli') {
      return <span style={{ color: '#dc2626', fontWeight: 700 }}>Adli Ceza (Savcılık)</span>;
    }
    if (item.ceza_tipi === 'ciro_yuzde_1') {
      const alt = Number(String(item.alt_sinir_tl || 0).replace(/\./g, ''));
      const ust = Number(String(item.ust_sinir_tl || 0).replace(/\./g, ''));
      return (
        <div>
          <div style={{ color: '#b91c1c', fontWeight: 700 }}>Gelir × %1</div>
          <div style={{ fontSize: '11px', color: '#475569' }}>
            {alt.toLocaleString('tr-TR')} – {ust.toLocaleString('tr-TR')} ₺
          </div>
        </div>
      );
    }
    const n = Number(String(item.para_cezasi_tl || 0).replace(/\./g, ''));
    return !isNaN(n) && n > 0 ? `${n.toLocaleString('tr-TR')} ₺` : `${item.para_cezasi_tl || '-'} ₺`;
  };

  return (
    <div className="glass-panel" style={{ borderRadius: '16px', overflow: 'hidden', display: 'flex', flexDirection: 'column', height: 'calc(100vh - 115px)', minHeight: '420px' }}>
      <div className="panel-header" style={{ padding: '18px 24px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid rgba(0,0,0,0.08)', flexShrink: 0, background: 'white' }}>
        <h2 style={{ fontSize: '18px', fontWeight: 600, color: '#1f2937', margin: 0, display: 'flex', alignItems: 'center', gap: '8px' }}>
          Tüm İdari Para Cezaları <span style={{ fontSize: '12px', background: '#e0e7ff', color: '#4f46e5', padding: '2px 8px', borderRadius: '12px' }}>{filteredData.length} Kayıt</span>
        </h2>
        
        <div style={{ display: 'flex', gap: '12px' }}>
          <div style={{ position: 'relative' }}>
            <Filter size={16} style={{ position: 'absolute', left: '12px', top: '10px', color: '#6b7280' }} />
            <select 
              value={selectedCategory} 
              onChange={(e) => setSelectedCategory(e.target.value)}
              style={{ padding: '8px 12px 8px 36px', borderRadius: '8px', border: '1px solid #d1d5db', outline: 'none', background: 'white', color: '#374151', fontSize: '14px', cursor: 'pointer' }}
            >
              {categories.map(cat => (
                <option key={cat} value={cat}>{cat}</option>
              ))}
            </select>
          </div>
          <button onClick={handleAdd} className="btn btn-primary" style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
            <Plus size={18} /> Yeni Kayıt Ekle
          </button>
        </div>
      </div>

      <div className="table-container" style={{ flex: 1, minHeight: 0, overflowY: 'auto', overflowX: 'auto', padding: '0 24px 24px 24px' }}>
        <table className="fines-table" style={{ width: '100%', borderCollapse: 'collapse' }}>
          <thead style={{ position: 'sticky', top: 0, zIndex: 5, background: '#f8fafc', boxShadow: '0 1px 0 #e2e8f0' }}>
            <tr>
              <th style={{ padding: '12px 10px' }}>Kategori</th>
              <th style={{ padding: '12px 10px' }}>İhlal Nedeni</th>
              <th style={{ padding: '12px 10px' }}>Kanun / Yönetmelik</th>
              <th style={{ padding: '12px 10px' }}>Para Cezası (TL)</th>
              <th style={{ padding: '12px 10px' }}>El Koyma / Ek Yaptırım</th>
              <th style={{ width: '100px', textAlign: 'center', padding: '12px 10px' }}>İşlemler</th>
            </tr>
          </thead>
          <tbody>
            {filteredData.length === 0 ? (
              <tr>
                <td colSpan="6" className="empty-state" style={{ textAlign: 'center', padding: '40px', color: '#6b7280' }}>
                  Arama kriterlerinize uygun kayıt bulunamadı.
                </td>
              </tr>
            ) : (
              filteredData.map((item, index) => (
                <tr key={item.id || index}>
                  <td>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '4px' }}>
                      <span className="badge badge-primary" style={{ alignSelf: 'flex-start' }}>{item.ana_baslik || 'Genel'}</span>
                      <span style={{ fontSize: '11px', color: '#6b7280' }}>{item.kategori}</span>
                    </div>
                  </td>
                  <td style={{ fontWeight: 500, color: '#1f2937', maxWidth: '300px' }}>
                    {item.ihlal_nedeni}
                    {item.madde_36_bendi && item.madde_36_bendi !== '-' && (
                      <div style={{ fontSize: '12px', color: '#475569', fontWeight: 600, marginTop: '4px' }}>Ceza Maddesi: {item.madde_36_bendi}</div>
                    )}
                  </td>
                  <td>
                    <div style={{ fontSize: '12.5px', display: 'flex', flexDirection: 'column', gap: '4px' }}>
                      <span style={{ background: '#f3f4f6', padding: '2px 6px', borderRadius: '4px', alignSelf: 'flex-start' }}>K: {item.kanun_maddesi}</span>
                      <span style={{ background: '#f3f4f6', padding: '2px 6px', borderRadius: '4px', alignSelf: 'flex-start' }}>Y: {item.yonetmelik}</span>
                    </div>
                  </td>
                  <td style={{ fontWeight: 600, color: '#0f172a', whiteSpace: 'nowrap' }}>
                    {formatAmount(item)}
                    {item.tekerrur_ikikat && (
                      <div style={{ fontSize: '11px', color: '#ea580c', display: 'flex', alignItems: 'center', gap: '4px', marginTop: '4px' }} title="3 Yıl İçinde Tekrarı Halinde İki Katı Uygulanır">
                        <Repeat size={12} /> Tekerrürde 2×
                      </div>
                    )}
                  </td>
                  <td>
                    <div style={{ fontSize: '12.5px' }}>
                      <div style={{ color: String(item.el_koyma_urun || '').toLowerCase().startsWith('evet') ? '#dc2626' : '#059669', fontWeight: 600 }}>El Koyma: {item.el_koyma_urun || 'Hayır'}</div>
                      {item.faaliyetten_men && item.faaliyetten_men !== 'Hayır' && (
                        <div style={{ color: '#b45309', fontSize: '11.5px', marginTop: '3px', fontWeight: 600 }}>Ek: {item.faaliyetten_men}</div>
                      )}
                    </div>
                  </td>
                  <td>
                    <div className="action-buttons" style={{ display: 'flex', gap: '8px', justifyContent: 'center' }}>
                      <button onClick={() => handleEdit(item)} className="btn-icon" title="Düzenle">
                        <Pencil size={16} />
                      </button>
                      <button onClick={() => handleDeleteItem(item.id)} className="btn-icon btn-icon-danger" title="Sil">
                        <Trash2 size={16} />
                      </button>
                    </div>
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>

      <CezaFormModal
        isOpen={isModalOpen}
        onClose={() => setIsModalOpen(false)}
        onSave={(savedData) => {
          handleSaveItem(savedData);
          setIsModalOpen(false);
        }}
        initialData={editingItem}
      />
    </div>
  );
};

export default FinesTable;
