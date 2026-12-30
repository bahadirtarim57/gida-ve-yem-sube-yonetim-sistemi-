import React, { useState } from 'react';
import { Printer, FileText, FlaskConical, Clock, ShieldAlert, ClipboardCheck } from 'lucide-react';

const DOC_TYPES = [
  { id: 'numune', label: 'Numune Alma Tutanağı & Etiketi', icon: FlaskConical, ref: 'Resmi Kontroller Yön. m. 19–28' },
  { id: 'sure', label: 'Süre Verme (Uygunsuzluk) Tutanağı', icon: Clock, ref: '5996 SK & Resmi Kont. Yön.' },
  { id: 'muhurleme', label: 'Faaliyet Durdurma / Mühürleme Tutanağı', icon: ShieldAlert, ref: '5996 m. 40/1-a, 41/1-a, 41/1-b' },
  { id: 'haccp', label: 'Hijyen & HACCP Doğrulama Listesi', icon: ClipboardCheck, ref: 'Gıda Hijyeni Yön. m. 5–7' },
];

const ResmiEvrakMerkezi = () => {
  const [activeDoc, setActiveDoc] = useState('numune');
  const [form, setForm] = useState({
    tarih: new Date().toISOString().split('T')[0],
    saat: '10:30',
    evrakNo: '',
    isletmeAdi: '',
    kayitOnayNo: '',
    adres: '',
    yetkiliAd: '',
    urunAdi: '',
    partiLot: '',
    stt: '',
    miktar: '',
    sicaklik: '',
    muhurNo: '',
    analizTuru: 'Mikrobiyolojik / Kimyasal / Tağşiş',
    sahitTeslim: 'Şahit numune mühürlü olarak işletmeye yediemin teslim edilmiştir (7 gün itiraz hakkı).',
    verilenSure: '15 Gün',
    eksiklikler: '',
    gorevli1: '',
    gorevli2: '',
    haccpChecks: {
      kayitOnay: true,
      karekod: true,
      sogukZincir: true,
      personelHijyen: true,
      hasere: true,
      haccpKayit: true,
      izlenebilirlik: true,
    }
  });

  const handleChange = (e) => setForm({ ...form, [e.target.name]: e.target.value });
  const toggleCheck = (key) => setForm({ ...form, haccpChecks: { ...form.haccpChecks, [key]: !form.haccpChecks[key] } });
  const currentMeta = DOC_TYPES.find((d) => d.id === activeDoc) || DOC_TYPES[0];

  const inputStyle = { width: '100%', padding: '7px 10px', borderRadius: '6px', border: '1px solid #cbd5e1', fontSize: '13px' };
  const labelStyle = { display: 'block', fontSize: '12px', fontWeight: '600', color: '#334155', marginBottom: '4px' };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '20px', maxWidth: '1400px', margin: '0 auto' }}>
      <div className="no-print" style={{ background: 'white', borderRadius: '14px', padding: '18px 24px', border: '1px solid #e2e8f0', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
          <FileText size={22} color="#059669" />
          <div>
            <h2 style={{ margin: 0, fontSize: '18px', color: '#0f172a' }}>Gıda ve Yem Şubesi — Resmi Evrak & Ekler Merkezi</h2>
            <div style={{ fontSize: '12.5px', color: '#64748b' }}>5996 SK ve Resmi Kontroller Yönetmeliği kapsamında kullanılan tüm saha tutanakları</div>
          </div>
        </div>
        <button onClick={() => window.print()} className="btn btn-primary" style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
          <Printer size={16} /> Seçili Evrakı Yazdır (A4)
        </button>
      </div>

      <div className="no-print" style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(230px, 1fr))', gap: '12px' }}>
        {DOC_TYPES.map((doc) => {
          const IconComp = doc.icon;
          const active = activeDoc === doc.id;
          return (
            <button
              key={doc.id}
              onClick={() => setActiveDoc(doc.id)}
              style={{
                textAlign: 'left', padding: '14px 16px', borderRadius: '12px', cursor: 'pointer',
                background: active ? '#ecfdf5' : 'white',
                border: active ? '2px solid #059669' : '1px solid #e2e8f0',
                display: 'flex', alignItems: 'center', gap: '10px'
              }}
            >
              <IconComp size={20} color={active ? '#059669' : '#64748b'} />
              <div>
                <div style={{ fontSize: '13.5px', fontWeight: '700', color: '#0f172a' }}>{doc.label}</div>
                <div style={{ fontSize: '11.5px', color: '#64748b' }}>{doc.ref}</div>
              </div>
            </button>
          );
        })}
      </div>

      <div style={{ display: 'flex', gap: '24px', alignItems: 'flex-start', flexWrap: 'wrap' }}>
        <div className="no-print" style={{ flex: '1 1 340px', background: 'white', borderRadius: '14px', padding: '20px', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: '12px' }}>
          <h3 style={{ margin: '0 0 6px', fontSize: '15px', color: '#0f172a' }}>Evrak Bilgileri</h3>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
            <div><label style={labelStyle}>Tarih</label><input type="date" name="tarih" value={form.tarih} onChange={handleChange} style={inputStyle} /></div>
            <div><label style={labelStyle}>Saat</label><input type="text" name="saat" value={form.saat} onChange={handleChange} style={inputStyle} /></div>
            <div><label style={labelStyle}>Evrak / Tutanak No</label><input type="text" name="evrakNo" value={form.evrakNo} onChange={handleChange} style={inputStyle} /></div>
            <div><label style={labelStyle}>Kayıt / Onay No</label><input type="text" name="kayitOnayNo" value={form.kayitOnayNo} onChange={handleChange} placeholder="TR-57-..." style={inputStyle} /></div>
          </div>
          <div><label style={labelStyle}>İşletme Adı / Unvanı</label><input type="text" name="isletmeAdi" value={form.isletmeAdi} onChange={handleChange} style={inputStyle} /></div>
          <div><label style={labelStyle}>İşletme Adresi</label><input type="text" name="adres" value={form.adres} onChange={handleChange} style={inputStyle} /></div>
          <div><label style={labelStyle}>İşletme Yetkilisi Adı Soyadı</label><input type="text" name="yetkiliAd" value={form.yetkiliAd} onChange={handleChange} style={inputStyle} /></div>

          {activeDoc === 'numune' && (
            <>
              <div><label style={labelStyle}>Numune Alınan Ürün Adı</label><input type="text" name="urunAdi" value={form.urunAdi} onChange={handleChange} style={inputStyle} /></div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
                <div><label style={labelStyle}>Parti / Lot No</label><input type="text" name="partiLot" value={form.partiLot} onChange={handleChange} style={inputStyle} /></div>
                <div><label style={labelStyle}>STT / TETT</label><input type="text" name="stt" value={form.stt} onChange={handleChange} style={inputStyle} /></div>
                <div><label style={labelStyle}>Miktar (Analiz + Şahit)</label><input type="text" name="miktar" value={form.miktar} onChange={handleChange} style={inputStyle} /></div>
                <div><label style={labelStyle}>Mühür No</label><input type="text" name="muhurNo" value={form.muhurNo} onChange={handleChange} style={inputStyle} /></div>
              </div>
              <div><label style={labelStyle}>İstenen Analiz</label><input type="text" name="analizTuru" value={form.analizTuru} onChange={handleChange} style={inputStyle} /></div>
            </>
          )}

          {(activeDoc === 'sure' || activeDoc === 'muhurleme') && (
            <>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
                {activeDoc === 'sure' && <div><label style={labelStyle}>Verilen Süre</label><input type="text" name="verilenSure" value={form.verilenSure} onChange={handleChange} style={inputStyle} /></div>}
                {activeDoc === 'muhurleme' && <div><label style={labelStyle}>Mühür Numarası</label><input type="text" name="muhurNo" value={form.muhurNo} onChange={handleChange} style={inputStyle} /></div>}
              </div>
              <div><label style={labelStyle}>Tespit Edilen Hususlar / Gerekçe</label><textarea name="eksiklikler" rows={4} value={form.eksiklikler} onChange={handleChange} style={inputStyle} /></div>
            </>
          )}

          {activeDoc === 'haccp' && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
              <label style={labelStyle}>Kontrol Maddeleri (Uygun Olanları İşaretleyin)</label>
              {[
                ['kayitOnay', 'İşletme Kayıt / Onay Belgesi mevcut'],
                ['karekod', 'Gıda İşletmesi Karekodu görünür yerde'],
                ['sogukZincir', 'Soğuk zincir (+4°C / -18°C) uygun'],
                ['personelHijyen', 'Personel hijyeni ve kıyafet uygun'],
                ['hasere', 'Haşere mücadele kayıtları güncel'],
                ['haccpKayit', 'HACCP kritik kontrol kayıtları tutuluyor'],
                ['izlenebilirlik', '1 adım geri / ileri fatura-lot kayıtları tam'],
              ].map(([k, lbl]) => (
                <label key={k} style={{ display: 'flex', alignItems: 'center', gap: '8px', fontSize: '12.5px', cursor: 'pointer' }}>
                  <input type="checkbox" checked={form.haccpChecks[k]} onChange={() => toggleCheck(k)} /> {lbl}
                </label>
              ))}
            </div>
          )}

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px' }}>
            <div><label style={labelStyle}>1. Kontrol Görevlisi</label><input type="text" name="gorevli1" value={form.gorevli1} onChange={handleChange} style={inputStyle} /></div>
            <div><label style={labelStyle}>2. Kontrol Görevlisi</label><input type="text" name="gorevli2" value={form.gorevli2} onChange={handleChange} style={inputStyle} /></div>
          </div>
        </div>

        <div className="print-area" style={{ width: '210mm', minHeight: '297mm', background: 'white', padding: '18mm', boxShadow: '0 4px 12px rgba(0,0,0,0.08)', color: 'black', fontFamily: '"Times New Roman", Times, serif', fontSize: '13.5px' }}>
          <div style={{ textAlign: 'center', borderBottom: '2px solid black', paddingBottom: '10px', marginBottom: '16px' }}>
            <div style={{ fontWeight: 'bold', fontSize: '15px' }}>T.C. SİNOP VALİLİĞİ</div>
            <div style={{ fontWeight: 'bold', fontSize: '14px' }}>İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
            <div style={{ fontWeight: 'bold', fontSize: '16px', marginTop: '8px' }}>{currentMeta.label.toLocaleUpperCase('tr-TR')}</div>
            <div style={{ fontSize: '12px', marginTop: '2px' }}>({currentMeta.ref})</div>
          </div>

          <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '14px', fontWeight: 'bold' }}>
            <span>Evrak No: {form.evrakNo || '................'}</span>
            <span>Tarih / Saat: {form.tarih ? new Date(form.tarih).toLocaleDateString('tr-TR') : '..../..../........'} — {form.saat}</span>
          </div>

          <table style={{ width: '100%', borderCollapse: 'collapse', border: '1.5px solid black', marginBottom: '16px' }}>
            <tbody>
              <tr><td style={{ border: '1px solid black', padding: '7px', fontWeight: 'bold', width: '32%' }}>İşletme Adı / Unvanı</td><td style={{ border: '1px solid black', padding: '7px' }}>{form.isletmeAdi || '............................................................'}</td></tr>
              <tr><td style={{ border: '1px solid black', padding: '7px', fontWeight: 'bold' }}>Kayıt / Onay No</td><td style={{ border: '1px solid black', padding: '7px' }}>{form.kayitOnayNo || 'TR-57-................'}</td></tr>
              <tr><td style={{ border: '1px solid black', padding: '7px', fontWeight: 'bold' }}>Adresi</td><td style={{ border: '1px solid black', padding: '7px' }}>{form.adres || '............................................................'}</td></tr>
              <tr><td style={{ border: '1px solid black', padding: '7px', fontWeight: 'bold' }}>İşletme Yetkilisi</td><td style={{ border: '1px solid black', padding: '7px' }}>{form.yetkiliAd || '........................................'}</td></tr>
            </tbody>
          </table>

          {activeDoc === 'numune' && (
            <table style={{ width: '100%', borderCollapse: 'collapse', border: '1.5px solid black', marginBottom: '16px' }}>
              <tbody>
                <tr><td style={{ border: '1px solid black', padding: '7px', fontWeight: 'bold', width: '32%' }}>Ürün Adı</td><td style={{ border: '1px solid black', padding: '7px' }}>{form.urunAdi}</td></tr>
                <tr><td style={{ border: '1px solid black', padding: '7px', fontWeight: 'bold' }}>Parti / Lot No & STT</td><td style={{ border: '1px solid black', padding: '7px' }}>{form.partiLot} / {form.stt}</td></tr>
                <tr><td style={{ border: '1px solid black', padding: '7px', fontWeight: 'bold' }}>Alınan Miktar & Mühür No</td><td style={{ border: '1px solid black', padding: '7px' }}>{form.miktar} — Mühür: {form.muhurNo}</td></tr>
                <tr><td style={{ border: '1px solid black', padding: '7px', fontWeight: 'bold' }}>İstenen Analiz</td><td style={{ border: '1px solid black', padding: '7px' }}>{form.analizTuru}</td></tr>
                <tr><td colSpan={2} style={{ border: '1px solid black', padding: '10px' }}>{form.sahitTeslim}</td></tr>
              </tbody>
            </table>
          )}

          {(activeDoc === 'sure' || activeDoc === 'muhurleme') && (
            <div style={{ border: '1.5px solid black', padding: '12px', minHeight: '140px', marginBottom: '16px', lineHeight: '1.6' }}>
              <div style={{ fontWeight: 'bold', marginBottom: '6px' }}>{activeDoc === 'sure' ? `TESPİT EDİLEN UYGUNSUZLUKLAR (VERİLEN SÜRE: ${form.verilenSure})` : `FAALİYET DURDURMA / MÜHÜRLEME GEREKÇESİ (MÜHÜR NO: ${form.muhurNo || '........'})`}</div>
              <div style={{ whiteSpace: 'pre-wrap' }}>{form.eksiklikler || '................................................................................................................................................'}</div>
            </div>
          )}

          {activeDoc === 'haccp' && (
            <table style={{ width: '100%', borderCollapse: 'collapse', border: '1.5px solid black', marginBottom: '16px' }}>
              <thead><tr><th style={{ border: '1px solid black', padding: '7px', textAlign: 'left' }}>Kontrol Kriteri</th><th style={{ border: '1px solid black', padding: '7px', width: '22%', textAlign: 'center' }}>Durum</th></tr></thead>
              <tbody>
                {[
                  ['kayitOnay', 'İşletme Kayıt / Onay Belgesi (5996 m. 30/1)'],
                  ['karekod', 'Gıda İşletmesi Karekodu (5996 m. 31/6)'],
                  ['sogukZincir', 'Soğuk Zincir / Sıcaklık Kontrolü (+4°C / -18°C)'],
                  ['personelHijyen', 'Personel Hijyeni ve Eğitim'],
                  ['hasere', 'Haşere Mücadele ve Temizlik Kayıtları'],
                  ['haccpKayit', 'HACCP Prosedür ve Kayıtları (5996 m. 29/3)'],
                  ['izlenebilirlik', 'İzlenebilirlik (1 Adım Geri / İleri — m. 24/2)'],
                ].map(([k, lbl]) => (
                  <tr key={k}><td style={{ border: '1px solid black', padding: '7px' }}>{lbl}</td><td style={{ border: '1px solid black', padding: '7px', textAlign: 'center', fontWeight: 'bold' }}>{form.haccpChecks[k] ? 'UYGUN' : 'UYGUN DEĞİL'}</td></tr>
                ))}
              </tbody>
            </table>
          )}

          <p style={{ lineHeight: '1.6', marginBottom: '28px' }}>
            İşbu tutanak/form mahallinde düzenlenerek okunup imza altına alınmıştır. İşletme yetkilisinin imzadan imtina etmesi halinde durum en az iki kontrol görevlisince imza ile tespit edilir.
          </p>

          <div style={{ display: 'flex', justifyContent: 'space-between', textAlign: 'center', marginTop: '30px' }}>
            <div style={{ width: '32%' }}><strong>1. Kontrol Görevlisi</strong><br/><br/>{form.gorevli1 || '........................'}<br/>İmza</div>
            <div style={{ width: '32%' }}><strong>2. Kontrol Görevlisi</strong><br/><br/>{form.gorevli2 || '........................'}<br/>İmza</div>
            <div style={{ width: '32%' }}><strong>İşletme Yetkilisi</strong><br/><br/>{form.yetkiliAd || '........................'}<br/>İmza</div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default ResmiEvrakMerkezi;
