/**
 * GYSYS - Ortak PGTS Supabase destekli storage katmanı.
 * Ortak PGTS personel/e-posta verilerini (app_settings) okur;
 * GYSYS'ye ait tüm verileri ise BSÜSY ile çakışmaması için "gysys_" ön ekli anahtarlarla saklar.
 */
import { supabase, isSupabaseConfigured } from './supabase';
import { sortPersonnelByHierarchy } from '../utils/hierarchy';
import { PERSONELLER } from '../utils/excelData';

const SHARED_APP_SETTINGS_KEYS = [
  'personnelHistoryData',
  'editedPersonnelData',
  'branchPersonnelData',
  'personnelEmailData',
  'sicilNoMap'
];

const SYNCED_KEYS = [
  'user_roles',
  'pendingChanges',
  'ipc_violations',
  'cezalar',
  'tutanaklar',
  'subeler',
  'kurumAyarlari',
  'veriYonetimi',
  'themeColor',
  'mevzuat_kanun',
  'mevzuat_yonetmelik',
  'mevzuat_teblig_gida',
  'mevzuat_teblig_yem',
  'mevzuat_meta',
  'mevzuat_by_year',
  'gysys_personnel_data',
  'gysys_area_permissions',
  'gysys_ydo_meta',
];

const remoteKeyOf = (localKey) => (localKey.startsWith('gysys_') ? localKey : `gysys_${localKey}`);

export async function loadFromSupabase() {
  if (!isSupabaseConfigured || !supabase) return 0;
  try {
    let totalLoaded = 0;

    const { data: ipcData, error: ipcError } = await supabase
      .from('ipc_storage')
      .select('key, value')
      .like('key', 'gysys_%');

    if (!ipcError && ipcData) {
      ipcData.forEach(({ key, value }) => {
        if (value !== null && value !== undefined) {
          const localKey = SYNCED_KEYS.includes(key) ? key : key.replace(/^gysys_/, '');
          localStorage.setItem(localKey, typeof value === 'string' ? value : JSON.stringify(value));
          totalLoaded++;
        }
      });
    }

    const { data: appData, error: appError } = await supabase
      .from('app_settings')
      .select('setting_key, setting_value')
      .in('setting_key', SHARED_APP_SETTINGS_KEYS);

    if (!appError && appData) {
      appData.forEach(({ setting_key, setting_value }) => {
        if (setting_value !== null && setting_value !== undefined) {
          const valueToSave = typeof setting_value === 'object' ? JSON.stringify(setting_value) : setting_value;
          localStorage.setItem(setting_key, valueToSave);
          totalLoaded++;
        }
      });
    }

    window.dispatchEvent(new Event('settingsSynced'));
    return totalLoaded;
  } catch (err) {
    console.warn('GYSYS Supabase bağlantı uyarısı:', err.message);
    return 0;
  }
}

export async function saveToSupabase(key, value) {
  if (!isSupabaseConfigured || !supabase) return;
  if (!SYNCED_KEYS.includes(key) && !SHARED_APP_SETTINGS_KEYS.includes(key)) return;

  try {
    let parsed = value;
    if (typeof value === 'string') {
      try { parsed = JSON.parse(value); } catch { parsed = value; }
    }

    if (SHARED_APP_SETTINGS_KEYS.includes(key)) {
      await supabase
        .from('app_settings')
        .upsert({ setting_key: key, setting_value: parsed }, { onConflict: 'setting_key' });
    } else {
      await supabase
        .from('ipc_storage')
        .upsert({ key: remoteKeyOf(key), value: parsed, updated_at: new Date().toISOString() }, { onConflict: 'key' });
    }
  } catch (err) {
    console.warn(`Supabase kaydetme uyarısı (${key}):`, err.message);
  }
}

export function setItem(key, value) {
  const strValue = typeof value === 'string' ? value : JSON.stringify(value);
  localStorage.setItem(key, strValue);
  saveToSupabase(key, strValue);
}

export async function uploadLocalToSupabase() {
  if (!isSupabaseConfigured || !supabase) return 0;
  let uploaded = 0;
  for (const key of SYNCED_KEYS) {
    const raw = localStorage.getItem(key);
    if (raw) {
      await saveToSupabase(key, raw);
      uploaded++;
    }
  }
  return uploaded;
}

/**
 * PGTS ortak Supabase veritabanından (app_settings) seçili şube/ilçede
 * AN İTİBARIYLA AKTİF olan personelleri çeker ve kurumsal hiyerarşiye göre sıralar.
 */
export async function fetchPgtsBranchPersonnel(targetUnitName) {
  const result = [];
  if (!targetUnitName) return result;

  const norm = (s) => String(s || '').replace(/\u00a0/g, ' ').toLocaleLowerCase('tr-TR').replace(/\s+/g, ' ').trim();
  const targetNorm = norm(targetUnitName);
  const targetShort = targetNorm
    .replace(' ilçe tarım ve orman müdürlüğü', '')
    .replace(' ilçe tarım müdürlüğü', '')
    .replace(' şube müdürlüğü', '')
    .trim();

  const matchesUnit = (unitStr) => {
    const u = norm(unitStr);
    if (!u) return false;
    if (u === targetNorm || u.includes(targetNorm) || targetNorm.includes(u)) return true;
    if (targetShort && targetShort.length >= 3 && u.includes(targetShort)) return true;
    return false;
  };

  const parseDate = (dStr) => {
    if (!dStr) return null;
    const s = String(dStr).trim();
    if (!s) return null;
    if (s.includes('-')) {
      const parts = s.split('-');
      if (parts.length === 3) return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    }
    if (s.includes('.')) {
      const parts = s.split('.');
      if (parts.length === 3) return new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]));
    }
    return null;
  };

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const isActiveRecord = (rec) => {
    if (!rec || typeof rec !== 'object') return false;
    const start = parseDate(rec.baslangic);
    const end = parseDate(rec.ayrilis);
    if (start && start > today) return false;
    if (end && end < today) return false;
    return true;
  };

  try {
    const map = {};
    if (isSupabaseConfigured && supabase) {
      const { data: appData, error } = await supabase
        .from('app_settings')
        .select('setting_key, setting_value')
        .in('setting_key', [
          'editedPersonnelData',
          'personnelHistoryData',
          'personnelEmailData',
          'sicilNoMap',
          'deletedPersonnelData',
        ]);

      if (!error && appData) {
        appData.forEach(({ setting_key, setting_value }) => {
          let val = setting_value;
          if (typeof val === 'string') {
            try { val = JSON.parse(val); } catch {}
          }
          map[setting_key] = val;
        });
      }
    }

    const editedData = map.editedPersonnelData || {};
    const historyData = map.personnelHistoryData || {};
    const emailData = map.personnelEmailData || {};
    const sicilMap = map.sicilNoMap || {};
    const deletedList = Array.isArray(map.deletedPersonnelData) ? map.deletedPersonnelData : [];
    const deletedSet = new Set(deletedList.map((d) => norm(typeof d === 'string' ? d : (d?.name || d?.adSoyad))));

    const staticMap = {};
    (PERSONELLER || []).forEach((p) => {
      if (p?.name) staticMap[norm(p.name)] = p;
    });

    const candidateNames = new Map();
    const registerName = (n) => {
      const clean = String(n || '').replace(/\u00a0/g, ' ').trim();
      if (!clean) return;
      const k = norm(clean);
      if (!candidateNames.has(k)) candidateNames.set(k, clean);
    };

    Object.keys(historyData).forEach(registerName);
    Object.keys(editedData).forEach(registerName);
    (PERSONELLER || []).forEach((p) => registerName(p?.name));

    const findObjByName = (obj, name) => {
      if (!obj || typeof obj !== 'object') return undefined;
      if (obj[name] !== undefined) return obj[name];
      const nKey = norm(name);
      const foundKey = Object.keys(obj).find((k) => norm(k) === nKey);
      return foundKey !== undefined ? obj[foundKey] : undefined;
    };

    candidateNames.forEach((displayName, normName) => {
      if (deletedSet.has(normName)) return;

      const edited = findObjByName(editedData, displayName) || {};
      if (edited.isDeleted === true) return;

      const baseP = staticMap[normName] || {};
      const hist = findObjByName(historyData, displayName);

      let activeInTarget = false;
      let matchedUnitName = targetUnitName;

      if (Array.isArray(hist)) {
        if (hist.length === 0) return;
        const activeEntry = hist.find((h) => matchesUnit(h?.unit) && isActiveRecord(h));
        if (activeEntry) {
          activeInTarget = true;
          matchedUnitName = activeEntry.unit || targetUnitName;
        }
      } else {
        const fallbackUnit = edited.unit || edited.birim || baseP.unit || '';
        if (matchesUnit(fallbackUnit)) {
          const end = parseDate(edited.ayrilis);
          if (!end || end >= today) {
            activeInTarget = true;
            matchedUnitName = fallbackUnit || targetUnitName;
          }
        }
      }

      if (!activeInTarget) return;

      const finalName = String(edited.name || displayName).replace(/\u00a0/g, ' ').trim();
      const title = edited.title || edited.gorev || baseP.title || '';
      const profession = edited.profession || edited.unvan || baseP.profession || '';
      const sicil = edited.sicilNo || edited.sicil || edited.contact || findObjByName(sicilMap, displayName) || baseP.contact || '';
      const emailObj = findObjByName(emailData, displayName);
      const email = (typeof emailObj === 'string' ? emailObj : emailObj?.email) || edited.email || '';

      result.push({
        id: `gysys-${normName.replace(/[^a-z0-9]/g, '')}`,
        adSoyad: finalName,
        name: finalName,
        title,
        profession,
        unvan: title ? (profession ? `${title} • ${profession}` : title) : profession,
        birim: matchedUnitName,
        unit: matchedUnitName,
        sicil,
        email,
      });
    });
  } catch (err) {
    console.warn('PGTS personel çekme hatası:', err);
  }

  return sortPersonnelByHierarchy(result);
}

export async function syncPgtsEmailDataFromSupabase() {
  if (!isSupabaseConfigured || !supabase) return false;
  try {
    const [{ data: appRows }, { data: ipcRows }] = await Promise.all([
      supabase
        .from('app_settings')
        .select('setting_key, setting_value')
        .in('setting_key', ['personnelEmailData', 'editedPersonnelData']),
      supabase
        .from('ipc_storage')
        .select('key, value')
        .in('key', ['gysys_personnel_data', 'gysys_area_permissions'])
    ]);

    if (appRows) {
      appRows.forEach(({ setting_key, setting_value }) => {
        if (setting_value !== null && setting_value !== undefined) {
          localStorage.setItem(setting_key, typeof setting_value === 'object' ? JSON.stringify(setting_value) : setting_value);
        }
      });
    }
    if (ipcRows) {
      ipcRows.forEach(({ key, value }) => {
        if (value !== null && value !== undefined) {
          localStorage.setItem(key, typeof value === 'object' ? JSON.stringify(value) : value);
        }
      });
    }
    return true;
  } catch {
    return false;
  }
}

export async function savePgtsPasswordToSupabase(personnelName, email, passwordHash) {
  try {
    const existing = JSON.parse(localStorage.getItem('personnelEmailData') || '{}');
    existing[personnelName] = {
      ...(existing[personnelName] || {}),
      email,
      passwordHash,
      updatedAt: new Date().toISOString()
    };
    setItem('personnelEmailData', JSON.stringify(existing));
    return true;
  } catch {
    return false;
  }
}
