import React, { useMemo } from 'react';
import { ShieldAlert, Wheat, AlertOctagon, ClipboardCheck, AlertCircle, Scale } from 'lucide-react';
import { useNavigate } from 'react-router-dom';

const IhlallerDashboard = ({ data }) => {
  const navigate = useNavigate();

  const stats = useMemo(() => {
    let total = 0;
    let guvenilirlik = 0;
    let hijyenOnay = 0;
    let ozelKanunlar = 0;

    if (Array.isArray(data)) {
      total = data.length;
      guvenilirlik = data.filter((d) => {
        const b = String(d.madde_36_bendi || '');
        return b.startsWith('5996/40') || b.startsWith('40/');
      }).length;
      hijyenOnay = data.filter((d) => {
        const b = String(d.madde_36_bendi || '');
        return b.startsWith('5996/41') || b.startsWith('41/') || b.startsWith('5996/42') || b.startsWith('42/');
      }).length;
      ozelKanunlar = total - guvenilirlik - hijyenOnay;
    }

    return { total, guvenilirlik, hijyenOnay, ozelKanunlar };
  }, [data]);

  return (
    <div className="dashboard-container">
      <div className="hero-section glass-panel" style={{ borderRadius: '16px', overflow: 'hidden' }}>
        <div style={{ padding: '32px 40px', background: 'linear-gradient(to right, #ffffff, #f8fafc)', borderBottom: '1px solid rgba(0,0,0,0.05)' }}>
          <h1 style={{ fontSize: '24px', fontWeight: 700, color: '#1e293b', marginBottom: '8px' }}>
            Gıda ve Yem Şube Müdürlüğü — İdari Yaptırım Veritabanı
          </h1>
          <p style={{ color: '#64748b', fontSize: '15px', maxWidth: '820px', lineHeight: 1.6 }}>
            5996, 4733, 4250, 5977 ve 5262 sayılı kanunlar kapsamındaki tüm idari para cezaları ve yaptırımlar. Aşağıdaki kartlara tıklayarak ceza cetveline geçebilirsiniz.
          </p>
        </div>

        <div className="stats-grid" style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '20px', padding: '32px 40px' }}>
          <div className="stat-card" onClick={() => navigate('/cezalar', { state: { category: 'Tümü' } })} style={{ background: '#fff', borderRadius: '12px', padding: '24px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)', display: 'flex', flexDirection: 'column', alignItems: 'center', textAlign: 'center', cursor: 'pointer' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '16px' }}>
              <AlertCircle size={24} color="#3b82f6" />
              <div style={{ fontSize: '14px', fontWeight: 600, color: '#64748b' }}>Toplam İhlal Maddesi</div>
            </div>
            <div style={{ fontSize: '36px', fontWeight: 700, color: '#1e293b', lineHeight: 1 }}>{stats.total}</div>
          </div>

          <div className="stat-card" onClick={() => navigate('/cezalar')} style={{ background: '#fff', borderRadius: '12px', padding: '24px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)', display: 'flex', flexDirection: 'column', alignItems: 'center', textAlign: 'center', cursor: 'pointer' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '16px' }}>
              <Wheat size={24} color="#10b981" />
              <div style={{ fontSize: '14px', fontWeight: 600, color: '#64748b' }}>Gıda & Yem Güvenilirliği (5996/40)</div>
            </div>
            <div style={{ fontSize: '36px', fontWeight: 700, color: '#1e293b', lineHeight: 1 }}>{stats.guvenilirlik}</div>
          </div>

          <div className="stat-card" onClick={() => navigate('/cezalar')} style={{ background: '#fff', borderRadius: '12px', padding: '24px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)', display: 'flex', flexDirection: 'column', alignItems: 'center', textAlign: 'center', cursor: 'pointer' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '16px' }}>
              <ClipboardCheck size={24} color="#f97316" />
              <div style={{ fontSize: '14px', fontWeight: 600, color: '#64748b' }}>Hijyen, Onay & Kayıt (5996/41–42)</div>
            </div>
            <div style={{ fontSize: '36px', fontWeight: 700, color: '#1e293b', lineHeight: 1 }}>{stats.hijyenOnay}</div>
          </div>

          <div className="stat-card" onClick={() => navigate('/cezalar')} style={{ background: '#fff', borderRadius: '12px', padding: '24px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.05)', display: 'flex', flexDirection: 'column', alignItems: 'center', textAlign: 'center', cursor: 'pointer' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '16px' }}>
              <Scale size={24} color="#8b5cf6" />
              <div style={{ fontSize: '14px', fontWeight: 600, color: '#64748b' }}>Alkol, Tütün, GDO & Organik</div>
            </div>
            <div style={{ fontSize: '36px', fontWeight: 700, color: '#1e293b', lineHeight: 1 }}>{stats.ozelKanunlar}</div>
          </div>
        </div>
      </div>

      <div className="white-card" style={{ marginTop: '20px', padding: '24px', background: '#fff', borderRadius: '12px', border: '1px solid #e2e8f0' }}>
        <h3 style={{ marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
          <AlertOctagon size={20} color="#dc2626" /> Önemli Uygulama Esasları
        </h3>
        <ul style={{ paddingLeft: '20px', lineHeight: '1.7', color: '#4b5563' }}>
          <li><strong>Tekerrür (5996 SK):</strong> Aynı fiilin 3 yıl içinde tekrarında idari para cezaları 2 katı uygulanır; taklit/tağşişte 2. tekrarda adli süreç ve sektörden men devreye girer.</li>
          <li><strong>Peşin Ödeme (5326 SK m. 17/6):</strong> Tebliğden itibaren 30 gün içinde ödenen idari para cezalarında %25 indirim uygulanır.</li>
          <li><strong>İtiraz Mercii Farkı:</strong> 5996, 4250 ve 5262 SK cezalarına 15 gün içinde <strong>Sulh Ceza Hâkimliğine</strong>; 4733 SK (belgesiz alkol/tütün, internet, nargile) cezalarına 15 gün içinde <strong>İdare Mahkemesine</strong> itiraz edilir.</li>
          <li><strong>Adli Süreç:</strong> Sağlığa zararlı gıda (5996/40/1/a), resmi evrakta sahtecilik (5996/42/1), onaysız GDO (5977/15) ve 18 yaş altına alkol/tütün satışı (TCK m. 194) Cumhuriyet Savcılığına bildirilir.</li>
        </ul>
      </div>
    </div>
  );
};

export default IhlallerDashboard;
