/**
 * GYSYS - PGTS ile %100 uyumlu merkezi hiyerarşik personel sıralama modülü.
 * 1. Sıralama: İl/Şube/İlçe Müdürleri > Şef > Mühendis > İnspektör > Veteriner > Avukat/Kimyager/Biyolog > Sayman > Tekniker > Teknisyen > Memur > VHKİ > İşçi
 * 2. Aynı meslek grubunda: Sicil Yılı & Sıra No (Eskiden yeniye / düşük sicil no yukarıda: 1988 > 2012 > 2020 > 2024)
 *    - 2 haneli yıllarda >= 60 ise 19xx (örn 88 -> 1988)
 *    - 2 haneli yıllarda < 60 ise 20xx (örn 12 -> 2012)
 *    - Telefon numaraları (05xx) sicil olarak değerlendirilmez
 * 3. Sicili olmayanlar: Türkçe alfabetik sıra
 */

const norm = (s) => {
  if (!s) return '';
  return String(s).toLocaleLowerCase('tr-TR').replace(/i̇/g, 'i').replace(/\s+/g, ' ').trim();
};

export const isPhone = (str) => {
  if (!str) return false;
  const digits = String(str).replace(/\D/g, '');
  return digits.length >= 10 && (digits.startsWith('05') || digits.startsWith('5') || digits.startsWith('905'));
};

export const getUnitGroupIndex = (unit, title) => {
  const u = (title || '').toLowerCase();
  const brm = (unit || '').toLowerCase();
  if (u.includes('il müdürü') || u.includes('müdür yardımcısı') || brm === 'müdürler') return 0;
  if (brm.includes('hukuk')) return 1;
  if (brm.includes('şube')) return 2;
  if (brm.includes('ilçe')) return 3;
  return 4;
};

export const getRank = (p) => {
  if (!p) return 99;
  const combined = norm(`${p.title || ''} ${p.profession || ''} ${p.role || ''} ${p.unvan || ''} ${p.gorev || ''}`);

  // Üst Düzey Yöneticiler
  if (combined.includes('il müdür') && !combined.includes('yardımcı')) {
    if (combined.includes('v.') || combined.includes('vekili') || combined.endsWith(' v')) return 2;
    return 1;
  }
  if (combined.includes('il müdür') && combined.includes('yardımcı')) {
    if (combined.includes('v.') || combined.includes('vekili') || combined.endsWith(' v')) return 4;
    return 3;
  }
  if (combined.includes('şube müdür')) {
    if (combined.includes('v.') || combined.includes('vekili') || combined.endsWith(' v')) return 6;
    return 5;
  }
  if (combined.includes('ilçe müdür')) {
    if (combined.includes('v.') || combined.includes('vekili') || combined.endsWith(' v')) return 8;
    return 7;
  }
  if (combined.includes('müdür') || combined.includes('sorumlu') || combined.includes('başkan')) return 9;

  // Meslek Grupları (PGTS ile birebir sıra)
  if (combined.includes('şef')) return 10;
  if (combined.includes('mühendis')) return 11;
  if (combined.includes('inspektör')) return 12;
  // Veteriner Sağlık Teknikeri / Teknisyeni önce ayrılır
  if (combined.includes('tekniker') || combined.includes('laborant')) return 16;
  if (combined.includes('teknisyen')) return 17;
  if (combined.includes('veteriner')) return 13;
  if (combined.includes('avukat') || combined.includes('kimyager') || combined.includes('biyolog') || combined.includes('diyetisyen')) return 14;
  if (combined.includes('sayman')) return 15;
  if (combined.includes('sivil savunma')) return 18;
  if (combined.includes('memur')) return 19;
  if (combined.includes('vhki') || combined.includes('v.h.k.i') || combined.includes('büro personeli')) return 20;
  if (combined.includes('şoför') || combined.includes('sofor')) return 21;
  if (combined.includes('kaptan') || combined.includes('gemi')) return 22;
  if (combined.includes('destek personeli')) return 23;
  if (combined.includes('kor') || combined.includes('güv') || combined.includes('guv')) return 24;
  if (combined.includes('bekçi')) return 25;
  if (combined.includes('hizmetli')) return 26;
  if (combined.includes('işçi')) return 27;

  return 99;
};

export const getHierarchyScore = (title, profession) => {
  const rank = getRank({ title, profession });
  return 1000 - rank * 10;
};

export const parseSicilForSort = (p) => {
  if (!p && p !== 0) return NaN;
  if (typeof p === 'number') return p;

  let raw = '';
  if (typeof p === 'string') {
    raw = p;
  } else if (typeof p === 'object') {
    raw = String(p.sicilNo || p.sicil_no || p.sicil || p['SİCİL NO'] || p.contact || '').trim();

    const cleanName = String(p.name || p.adSoyad || p.originalName || '').trim();
    if ((!raw || isPhone(raw)) && cleanName && typeof window !== 'undefined' && window.localStorage) {
      try {
        const sicilMap = JSON.parse(window.localStorage.getItem('sicilNoMap') || '{}');
        if (sicilMap[cleanName] && !isPhone(sicilMap[cleanName])) {
          raw = String(sicilMap[cleanName]).trim();
        }
        if (!raw || isPhone(raw)) {
          const editedData = JSON.parse(window.localStorage.getItem('editedPersonnelData') || '{}');
          if (editedData[cleanName]?.sicilNo && !isPhone(editedData[cleanName].sicilNo)) {
            raw = String(editedData[cleanName].sicilNo).trim();
          }
        }
      } catch {}
    }
  }

  raw = raw.trim();
  if (!raw || isPhone(raw)) return NaN;

  const cleanRaw = raw.replace(/\s+/g, '');

  // Format 1: Tire / Bölü / Nokta içeren siciller ("2020-02344", "88-1061", "12-049")
  const matchHyphen = cleanRaw.match(/^(\d{2,4})[-/._](\d+)$/);
  if (matchHyphen) {
    let year = parseInt(matchHyphen[1], 10);
    const seq = parseInt(matchHyphen[2], 10);
    if (year < 100) {
      year = year >= 60 ? 1900 + year : 2000 + year;
    }
    return year * 1000000000 + seq;
  }

  // Format 2: Bitişik yıl ve sıra no (örn: 202002344, 19881061)
  if (cleanRaw.length >= 6 && /^\d+$/.test(cleanRaw)) {
    const y4 = parseInt(cleanRaw.slice(0, 4), 10);
    if (y4 >= 1960 && y4 <= 2099) {
      const seq = parseInt(cleanRaw.slice(4), 10) || 0;
      return y4 * 1000000000 + seq;
    }
    const y2 = parseInt(cleanRaw.slice(0, 2), 10);
    if (y2 >= 60 && y2 <= 99) {
      return (1900 + y2) * 1000000000 + (parseInt(cleanRaw.slice(2), 10) || 0);
    }
    if (y2 >= 0 && y2 < 60) {
      return (2000 + y2) * 1000000000 + (parseInt(cleanRaw.slice(2), 10) || 0);
    }
  }

  // Format 3: Düz rakam siciller
  const digitsOnly = cleanRaw.replace(/\D/g, '');
  if (digitsOnly.length > 0) {
    const num = parseInt(digitsOnly, 10);
    return isNaN(num) ? NaN : num;
  }

  return NaN;
};

export const parseSicilYear = (sicil) => {
  const val = parseSicilForSort(sicil);
  return isNaN(val) ? 9999 : val;
};

export const sortPersonnelByHierarchy = (personnelList) => {
  if (!Array.isArray(personnelList)) return [];
  return [...personnelList].sort((a, b) => {
    if (!a && !b) return 0;
    if (!a) return 1;
    if (!b) return -1;

    // 1. PGTS Unvan / Meslek Hiyerarşisi (rank küçük olan üstte)
    const rankA = getRank(a);
    const rankB = getRank(b);
    if (rankA !== rankB) return rankA - rankB;

    // 2. Aynı meslek grubunda Sicil Yılı & Sıra No (düşük sicil no yukarıda)
    const numA = parseSicilForSort(a);
    const numB = parseSicilForSort(b);

    if (!isNaN(numA) && !isNaN(numB)) {
      if (numA !== numB) return numA - numB;
    }
    if (!isNaN(numA) && isNaN(numB)) return -1;
    if (isNaN(numA) && !isNaN(numB)) return 1;

    // 3. Son çare: Türkçe Alfabetik
    const nameA = a.name || a.adSoyad || a['ADI SOYADI'] || '';
    const nameB = b.name || b.adSoyad || b['ADI SOYADI'] || '';
    return nameA.localeCompare(nameB, 'tr-TR');
  });
};
