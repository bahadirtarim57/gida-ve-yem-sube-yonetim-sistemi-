import React, { useState, useEffect } from 'react';
import { BrowserRouter as Router, Routes, Route, Navigate, useLocation } from 'react-router-dom';
import Sidebar from './components/Sidebar';
import GenelDashboard from './components/GenelDashboard';
import IhlallerDashboard from './components/IhlallerDashboard';
import FinesTable from './components/FinesTable';
import Calculator from './components/Calculator';
import FormGenerator from './components/FormGenerator';
import Archive from './components/Archive';
import Reports from './components/Reports';
import LawArticles from './components/LawArticles';
import MevzuatYukle from './components/MevzuatYukle';
import KaysisKatalog from './components/KaysisKatalog';
import IpcKitapcikSunum from './components/IpcKitapcikSunum';
import ErrorBoundary from './components/ErrorBoundary';
import InstitutionSettings from './components/InstitutionSettings';
import DataManagement from './components/DataManagement';
import PersonnelList from './components/PersonnelList';
import RoleAssignments from './components/RoleAssignments';
import PermissionMatrix from './components/PermissionMatrix';
import RevaluationRate from './components/RevaluationRate';
import Login from './components/Login';
import GhostLoginModal from './components/GhostLoginModal';
import ElKoymaTutanagi from './components/forms/ElKoymaTutanagi';
import IdariParaCezasiKarari from './components/forms/IdariParaCezasiKarari';
import TutanakVeTebligat from './components/forms/TutanakVeTebligat';
import MulkiyetinKamuya from './components/forms/MulkiyetinKamuya';
import DenetimFormu from './components/forms/DenetimFormu';
import ResmiEvrakMerkezi from './components/forms/ResmiEvrakMerkezi';
import './index.css';
import excelCezalarJson from './data/excel_cezalar.json';
import { PROVINCES, DISTRICTS } from './utils/turkeyData';
import { getBranches } from './utils/excelData';
import { Toaster } from 'react-hot-toast';
import { UserCircle, Palette, Ghost, Menu, X } from 'lucide-react';
import { loadFromSupabase, uploadLocalToSupabase } from './lib/storage';
import { useAuth } from './context/AuthContext';

const SearchBar = ({ searchTerm, setSearchTerm }) => {
  const location = useLocation();
  const allowedPaths = ['/cezalar', '/hesaplama'];
  if (!allowedPaths.includes(location.pathname)) return null;

  return (
    <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
      <input
        type="text"
        placeholder="5996 İhlal Nedeni veya Madde Ara..."
        value={searchTerm}
        onChange={(e) => setSearchTerm(e.target.value)}
        style={{ background: 'white', border: '1px solid #e5e7eb', borderRadius: '8px', padding: '8px 12px', minWidth: '220px' }}
      />
    </div>
  );
};

function App() {
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCity, setSelectedCity] = useState(() => localStorage.getItem('app-selectedCity') || 'Sinop');
  const [selectedUnitType, setSelectedUnitType] = useState(() => localStorage.getItem('app-selectedUnitType') || 'Şube');
  const [selectedUnit, setSelectedUnit] = useState(() => localStorage.getItem('app-selectedUnit') || 'Gıda ve Yem Şube Müdürlüğü');
  const [selectedDistrict, setSelectedDistrict] = useState(() => localStorage.getItem('app-selectedDistrict') || '');
  const [activeSystemYear] = useState(2026);
  const [selectedWorkYear, setSelectedWorkYear] = useState(() => {
    const saved = parseInt(localStorage.getItem('app-selectedWorkYear') || '', 10);
    return isNaN(saved) ? 2026 : saved;
  });
  const [availableYears] = useState([2025, 2026, 2027]);

  const [theme, setTheme] = useState(localStorage.getItem('app-theme') || 'theme-green');
  const [showThemeColors, setShowThemeColors] = useState(false);
  const [showGhostModal, setShowGhostModal] = useState(false);
  const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);
  const [, setPermTick] = useState(0);

  useEffect(() => {
    const bump = () => setPermTick((t) => t + 1);
    window.addEventListener('permissionsUpdated', bump);
    window.addEventListener('settingsSynced', bump);
    return () => {
      window.removeEventListener('permissionsUpdated', bump);
      window.removeEventListener('settingsSynced', bump);
    };
  }, []);

  const [cezalarData, setCezalarData] = useState(() => {
    const defaults = excelCezalarJson.TümCezalar || [];
    try {
      const saved = JSON.parse(localStorage.getItem('cezalar') || 'null');
      if (Array.isArray(saved) && saved.length > 0) {
        const defaultMap = new Map(defaults.map(d => [d.id, d]));
        const merged = saved.map(s => {
          const def = defaultMap.get(s.id);
          return def ? { ...def, ...s, kanun_maddesi: def.kanun_maddesi, madde_36_bendi: def.madde_36_bendi } : s;
        });
        const savedIds = new Set(merged.map(m => m.id));
        defaults.forEach(d => {
          if (!savedIds.has(d.id)) merged.push(d);
        });
        return merged;
      }
    } catch {}
    return defaults;
  });

  const { user: currentUser, login, setUser: setCurrentUser, originalAdminUser, stopImpersonating } = useAuth();

  const currentDistricts = selectedCity && DISTRICTS[selectedCity] ? DISTRICTS[selectedCity] : [];
  const dynamicBranches = (() => {
    try {
      const list = getBranches();
      if (Array.isArray(list) && list.length > 0) {
        return list.includes('Gıda ve Yem Şube Müdürlüğü') ? list : ['Gıda ve Yem Şube Müdürlüğü', ...list];
      }
    } catch {}
    return [
      'Gıda ve Yem Şube Müdürlüğü',
      'Bitkisel Üretim ve Bitki Sağlığı Şube Müdürlüğü',
      'Hayvan Sağlığı ve Yetiştiriciliği Şube Müdürlüğü',
      'Kırsal Kalkınma ve Örgütlenme Şube Müdürlüğü',
      'Koordinasyon ve Tarımsal Veriler Şube Müdürlüğü',
      'İdari ve Mali İşler Şube Müdürlüğü'
    ];
  })();

  const activeUnitName =
    selectedUnitType === 'İlçe'
      ? (selectedDistrict ? `${selectedDistrict} İlçe Tarım ve Orman Müdürlüğü` : 'İlçe Seçilmedi')
      : (selectedUnitType === 'Şube' ? (selectedUnit || 'Şube Seçilmedi') : 'Birim Seçilmedi');

  useEffect(() => {
    localStorage.setItem('app-selectedCity', selectedCity);
    localStorage.setItem('app-selectedUnitType', selectedUnitType);
    localStorage.setItem('app-selectedUnit', selectedUnit);
    localStorage.setItem('app-selectedDistrict', selectedDistrict);
    localStorage.setItem('app-selectedWorkYear', String(selectedWorkYear));
  }, [selectedCity, selectedUnitType, selectedUnit, selectedDistrict, selectedWorkYear]);

  useEffect(() => {
    const syncFromSupabase = async () => {
      const count = await loadFromSupabase();
      if (count === 0) {
        await uploadLocalToSupabase();
      }
    };
    syncFromSupabase();
  }, []);

  useEffect(() => {
    const reloadCezalar = () => {
      try {
        const saved = JSON.parse(localStorage.getItem('cezalar') || 'null');
        if (Array.isArray(saved) && saved.length > 0) setCezalarData(saved);
      } catch {}
    };
    const reloadYear = () => {
      const saved = parseInt(localStorage.getItem('app-selectedWorkYear') || '', 10);
      if (!isNaN(saved)) setSelectedWorkYear(saved);
    };
    window.addEventListener('cezalarUpdated', reloadCezalar);
    window.addEventListener('workYearUpdated', reloadYear);
    return () => {
      window.removeEventListener('cezalarUpdated', reloadCezalar);
      window.removeEventListener('workYearUpdated', reloadYear);
    };
  }, []);

  useEffect(() => {
    document.body.className = theme;
    localStorage.setItem('app-theme', theme);
  }, [theme]);

  if (!currentUser) {
    return (
      <>
        <Toaster position="top-right" />
        <Login
          onLogin={login}
          activeUnitName={activeUnitName}
          selectedCity={selectedCity}
        />
      </>
    );
  }

  const currentAreaPerms = (() => {
    if (!currentUser) return {};
    try {
      const permsMap = JSON.parse(localStorage.getItem('gysys_area_permissions') || '{}');
      const norm = (s) => String(s || '').replace(/\u00a0/g, ' ').toLocaleLowerCase('tr-TR').replace(/\s+/g, ' ').trim();
      const targetName = norm(currentUser.adSoyad || currentUser.name || '');
      const matchedKey = Object.keys(permsMap).find((k) => norm(k) === targetName);
      return matchedKey ? (permsMap[matchedKey] || {}) : {};
    } catch {
      return {};
    }
  })();

  const isCoordinatorOrManager = (() => {
    if (!currentUser || currentUser.impersonated) return false;
    const roleStr = String(currentUser.role || currentUser.unvan || '').toLocaleLowerCase('tr-TR');
    return currentUser.sicil === 'admin' || roleStr.includes('koordinatör') || roleStr.includes('müdür') || roleStr.includes('yönetici');
  })();

  const canViewAllDocs = isCoordinatorOrManager || Boolean(currentAreaPerms.kitapcik_sunum || (currentAreaPerms.tumu && currentAreaPerms.ayarlar));
  const canAccessSettings = isCoordinatorOrManager || Boolean(currentAreaPerms.ayarlar || currentAreaPerms.tumu);

  return (
    <ErrorBoundary>
      <Router>
        <Toaster position="top-right" />
        <div className="app-layout" style={{ display: 'flex', height: '100dvh', overflow: 'hidden', background: '#f8fafc' }}>
          <Sidebar
            isMobileMenuOpen={isMobileMenuOpen}
            setIsMobileMenuOpen={setIsMobileMenuOpen}
            currentUser={currentUser}
            setCurrentUser={setCurrentUser}
            selectedCity={selectedCity}
            selectedUnitType={selectedUnitType}
            selectedUnit={selectedUnit}
            selectedDistrict={selectedDistrict}
            canViewAllDocs={canViewAllDocs}
          />

          <div className="main-content" style={{ flex: 1, display: 'flex', flexDirection: 'column', minWidth: 0, minHeight: 0, height: '100dvh', overflow: 'hidden' }}>
            <header
              className="top-header"
              style={{
                background: 'white', borderBottom: '1px solid #e2e8f0', padding: '12px 24px',
                display: 'flex', alignItems: 'center', flexWrap: 'wrap', gap: '14px', position: 'sticky', top: 0, zIndex: 30
              }}
            >
              <button
                onClick={() => setIsMobileMenuOpen(!isMobileMenuOpen)}
                style={{ background: 'none', border: '1px solid #e2e8f0', borderRadius: '8px', padding: '6px', cursor: 'pointer', display: 'flex' }}
                title="Menü"
              >
                {isMobileMenuOpen ? <X size={18} /> : <Menu size={18} />}
              </button>

              {/* BSÜSY & PGTS Tarzı İl / Birim / Şube-İlçe / Çalışma Yılı Seçicileri */}
              <div className="unit-selector" style={{ display: 'flex', alignItems: 'center', flexWrap: 'wrap', gap: '14px', flex: 1 }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                  <span style={{ fontSize: '12.5px', fontWeight: '600', color: '#4b5563', whiteSpace: 'nowrap' }}>İl Seçiniz:</span>
                  <select
                    value={selectedCity}
                    onChange={(e) => {
                      setSelectedCity(e.target.value);
                      setSelectedDistrict('');
                    }}
                    style={{ background: 'white', border: '1px solid #cbd5e1', borderRadius: '8px', padding: '7px 10px', fontSize: '13px', cursor: 'pointer' }}
                  >
                    <option value="">İl Seçiniz</option>
                    {PROVINCES.map((p) => <option key={p} value={p}>{p}</option>)}
                  </select>
                </div>

                <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                  <span style={{ fontSize: '12.5px', fontWeight: '600', color: '#4b5563', whiteSpace: 'nowrap' }}>Birim Seçiniz:</span>
                  <select
                    value={selectedUnitType}
                    onChange={(e) => {
                      setSelectedUnitType(e.target.value);
                      setSelectedDistrict('');
                      if (e.target.value === 'Şube' && !selectedUnit) {
                        setSelectedUnit('Gıda ve Yem Şube Müdürlüğü');
                      }
                    }}
                    style={{ background: 'white', border: '1px solid #cbd5e1', borderRadius: '8px', padding: '7px 10px', fontSize: '13px', cursor: 'pointer' }}
                  >
                    <option value="">Birim Seçiniz</option>
                    <option value="Şube">Şube</option>
                    <option value="İlçe">İlçe</option>
                  </select>
                </div>

                {selectedUnitType === 'Şube' && (
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <span style={{ fontSize: '12.5px', fontWeight: '600', color: '#4b5563', whiteSpace: 'nowrap' }}>Şube Seçiniz:</span>
                    <select
                      value={selectedUnit}
                      onChange={(e) => setSelectedUnit(e.target.value)}
                      style={{ background: 'white', border: '1px solid #cbd5e1', borderRadius: '8px', padding: '7px 10px', fontSize: '13px', cursor: 'pointer', maxWidth: '250px' }}
                    >
                      <option value="">Şube Seçiniz</option>
                      {dynamicBranches.map((sube) => (
                        <option key={sube} value={sube}>{sube}</option>
                      ))}
                    </select>
                  </div>
                )}

                {selectedUnitType === 'İlçe' && (
                  <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                    <span style={{ fontSize: '12.5px', fontWeight: '600', color: '#4b5563', whiteSpace: 'nowrap' }}>İlçe Seçiniz:</span>
                    <select
                      value={selectedDistrict}
                      onChange={(e) => setSelectedDistrict(e.target.value)}
                      style={{ background: 'white', border: '1px solid #cbd5e1', borderRadius: '8px', padding: '7px 10px', fontSize: '13px', cursor: 'pointer' }}
                    >
                      <option value="">{selectedCity ? 'İlçe Seçiniz' : 'Önce İl Seçiniz'}</option>
                      {currentDistricts.map((ilce) => (
                        <option key={ilce} value={ilce}>{ilce} İlçe Tarım ve Orman Müdürlüğü</option>
                      ))}
                    </select>
                  </div>
                )}

                <SearchBar searchTerm={searchTerm} setSearchTerm={setSearchTerm} />

                <div style={{ display: 'flex', alignItems: 'center', gap: '6px', marginLeft: 'auto' }}>
                  <span style={{ fontSize: '12.5px', fontWeight: '600', color: '#4b5563', whiteSpace: 'nowrap' }}>Çalışma Yılı:</span>
                  <select
                    value={selectedWorkYear}
                    onChange={(e) => setSelectedWorkYear(Number(e.target.value))}
                    style={{
                      background: selectedWorkYear !== activeSystemYear ? '#fff7ed' : '#ecfdf5',
                      border: selectedWorkYear !== activeSystemYear ? '1px solid #fb923c' : '1px solid #6ee7b7',
                      color: selectedWorkYear !== activeSystemYear ? '#c2410c' : '#047857',
                      borderRadius: '8px', padding: '7px 10px', fontWeight: '700', fontSize: '13px', cursor: 'pointer'
                    }}
                  >
                    {availableYears.map((yr) => (
                      <option key={yr} value={yr}>{yr}</option>
                    ))}
                  </select>
                </div>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                <div style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '5px 12px', background: '#eff6ff', borderRadius: '999px', border: '1px solid #bfdbfe', color: '#1e40af', fontSize: '12px', fontWeight: '700' }}>
                  <UserCircle size={15} /> Hoşgeldiniz, {currentUser.adSoyad}
                </div>

                {originalAdminUser && (
                  <button
                    onClick={stopImpersonating}
                    style={{ padding: '6px 12px', borderRadius: '999px', border: '1px solid #fecaca', background: '#fef2f2', color: '#dc2626', fontWeight: '700', fontSize: '12px', cursor: 'pointer' }}
                  >
                    Yöneticiye Dön
                  </button>
                )}

                {isCoordinatorOrManager && (
                  <button
                    onClick={() => setShowGhostModal(true)}
                    title="Personel Kimliğine Bürün"
                    style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', background: '#f3e8ff', border: '1px solid #d8b4fe', borderRadius: '999px', padding: '5px 12px', cursor: 'pointer', color: '#7e22ce', fontSize: '12px', fontWeight: '700' }}
                  >
                    <Ghost size={15} /> Kimliğine Bürün
                  </button>
                )}

                {activeUnitName && activeUnitName !== 'Birim Seçilmedi' && (
                  <div style={{ display: 'inline-flex', alignItems: 'center', padding: '5px 12px', background: '#ecfdf5', borderRadius: '999px', border: '1px solid #a7f3d0', color: '#047857', fontSize: '12px', fontWeight: '700' }}>
                    Birim: {activeUnitName}
                  </div>
                )}

                <div style={{ position: 'relative' }}>
                  <button
                    onClick={() => setShowThemeColors(!showThemeColors)}
                    title="Tema Rengi"
                    style={{ background: '#f1f5f9', border: 'none', borderRadius: '8px', padding: '8px', cursor: 'pointer', color: '#475569' }}
                  >
                    <Palette size={17} />
                  </button>
                  {showThemeColors && (
                    <div style={{ position: 'absolute', right: 0, top: '42px', background: 'white', padding: '10px', borderRadius: '10px', boxShadow: '0 8px 24px rgba(0,0,0,0.12)', display: 'flex', gap: '8px', zIndex: 50 }}>
                      {[
                        { id: 'theme-green', color: '#059669' },
                        { id: 'theme-blue', color: '#2563eb' },
                        { id: 'theme-indigo', color: '#4f46e5' },
                        { id: 'theme-slate', color: '#334155' }
                      ].map((t) => (
                        <button
                          key={t.id}
                          onClick={() => { setTheme(t.id); setShowThemeColors(false); }}
                          style={{ width: '24px', height: '24px', borderRadius: '50%', background: t.color, border: theme === t.id ? '2px solid #0f172a' : 'none', cursor: 'pointer' }}
                        />
                      ))}
                    </div>
                  )}
                </div>
              </div>
            </header>

            <main style={{ flex: 1, minHeight: 0, padding: '24px', overflowY: 'auto', overflowX: 'auto' }}>
              <Routes>
                <Route path="/" element={<GenelDashboard cezalarData={cezalarData} selectedWorkYear={selectedWorkYear} />} />
                <Route path="/ihlaller-ozet" element={<IhlallerDashboard data={cezalarData} selectedWorkYear={selectedWorkYear} />} />
                <Route path="/kanun-maddeleri" element={<LawArticles data={cezalarData} selectedWorkYear={selectedWorkYear} />} />
                <Route path="/kaysis-katalog" element={<KaysisKatalog />} />
                <Route path="/mevzuat/kanun" element={<MevzuatYukle category="kanun" selectedWorkYear={selectedWorkYear} />} />
                <Route path="/mevzuat/yonetmelik" element={<MevzuatYukle category="yonetmelik" selectedWorkYear={selectedWorkYear} />} />
                <Route path="/mevzuat/teblig" element={<MevzuatYukle category="teblig" selectedWorkYear={selectedWorkYear} />} />
                <Route path="/yeniden-degerlendirme" element={<RevaluationRate selectedWorkYear={selectedWorkYear} />} />
                <Route path="/ipc-kitapcik" element={<IpcKitapcikSunum selectedWorkYear={selectedWorkYear} activeSystemYear={activeSystemYear} canViewAllDocs={canViewAllDocs} />} />
                <Route path="/hesaplama" element={<Calculator data={cezalarData} />} />
                <Route path="/cezalar" element={<FinesTable data={cezalarData} setData={setCezalarData} searchTerm={searchTerm} />} />
                <Route path="/formlar" element={<FormGenerator data={cezalarData} />} />
                <Route path="/formlar/idari-para-cezasi" element={<IdariParaCezasiKarari data={cezalarData} />} />
                <Route path="/formlar/tutanak-ve-tebligat" element={<TutanakVeTebligat data={cezalarData} />} />
                <Route path="/formlar/el-koyma" element={<ElKoymaTutanagi data={cezalarData} />} />
                <Route path="/formlar/mulkiyetin-kamuya-gecirilmesi" element={<MulkiyetinKamuya data={cezalarData} />} />
                <Route path="/formlar/denetim-formu" element={<DenetimFormu data={cezalarData} />} />
                <Route path="/formlar/resmi-evraklar" element={<ResmiEvrakMerkezi />} />
                <Route path="/raporlar" element={<Reports data={cezalarData} />} />
                <Route path="/arsiv" element={<Archive data={cezalarData} />} />
                <Route path="/ayarlar" element={canAccessSettings ? <InstitutionSettings selectedCity={selectedCity} setSelectedCity={setSelectedCity} selectedUnit={selectedUnit} setSelectedUnit={setSelectedUnit} /> : <Navigate to="/" replace />} />
                <Route path="/veri-yonetimi" element={canAccessSettings ? <DataManagement /> : <Navigate to="/" replace />} />
                <Route path="/personel" element={canAccessSettings ? <PersonnelList /> : <Navigate to="/" replace />} />
                <Route path="/roller" element={canAccessSettings ? <RoleAssignments /> : <Navigate to="/" replace />} />
                <Route
                  path="/yetki-matrisi"
                  element={
                    canAccessSettings ? (
                      <PermissionMatrix
                        selectedCity={selectedCity}
                        selectedUnitType={selectedUnitType}
                        selectedUnit={selectedUnit}
                        selectedDistrict={selectedDistrict}
                      />
                    ) : (
                      <Navigate to="/" replace />
                    )
                  }
                />
                <Route path="*" element={<Navigate to="/" replace />} />
              </Routes>
            </main>
          </div>

          {showGhostModal && (
            <GhostLoginModal
              isOpen={showGhostModal}
              onClose={() => setShowGhostModal(false)}
              selectedUnitType={selectedUnitType}
              selectedUnit={selectedUnit}
              selectedDistrict={selectedDistrict}
            />
          )}
        </div>
      </Router>
    </ErrorBoundary>
  );
}

export default App;
