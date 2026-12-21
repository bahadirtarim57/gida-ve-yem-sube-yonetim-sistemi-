import initialLawData from '../data/law_articles.json';
import initialRegulationData from '../data/regulation_articles.json';
import initialTebligTicariData from '../data/teblig_ticari.json';
import initialTebligAmatorData from '../data/teblig_amator.json';
import { setItem } from '../lib/storage';

export const MEVZUAT_CONFIG = {
  kanun: {
    key: 'kanun',
    storageKey: 'mevzuat_kanun',
    fileName: 'law_articles.json',
    label: '5996 Sayılı Veteriner Hizmetleri, Bitki Sağlığı, Gıda ve Yem Kanunu',
    shortLabel: 'Kanun (5996)',
    mevzuatUrl: 'https://www.mevzuat.gov.tr/MevzuatMetin/1.5.5996.pdf',
    mevzuatPageUrl: 'https://www.mevzuat.gov.tr/mevzuat?MevzuatNo=5996&MevzuatTur=1&MevzuatTertip=5',
    defaultData: initialLawData,
  },
  yonetmelik: {
    key: 'yonetmelik',
    storageKey: 'mevzuat_yonetmelik',
    fileName: 'regulation_articles.json',
    label: 'Gıda ve Yem Temel Yönetmelikleri (GKGM)',
    shortLabel: 'Yönetmelikler',
    mevzuatUrl: 'https://www.tarimorman.gov.tr/GKGM/Menu/81/Mevzuat',
    mevzuatPageUrl: 'https://www.tarimorman.gov.tr/GKGM/Menu/81/Mevzuat',
    defaultData: initialRegulationData,
  },
  teblig_ticari: {
    key: 'teblig_ticari',
    storageKey: 'mevzuat_teblig_ticari',
    fileName: 'teblig_ticari.json',
    label: 'Türk Gıda Kodeksi (TGK) Gıda Tebliğleri',
    shortLabel: 'TGK Gıda Tebliğleri',
    mevzuatUrl: 'https://www.tarimorman.gov.tr/GKGM/Menu/81/Mevzuat',
    mevzuatPageUrl: 'https://www.tarimorman.gov.tr/GKGM/Menu/81/Mevzuat',
    defaultData: initialTebligTicariData,
  },
  teblig_amator: {
    key: 'teblig_amator',
    storageKey: 'mevzuat_teblig_amator',
    fileName: 'teblig_amator.json',
    label: 'Yem Mevzuatı ve Özel Hijyen Tebliğleri',
    shortLabel: 'Yem & Özel Tebliğler',
    mevzuatUrl: 'https://guvenilirgida.tarimorman.gov.tr/',
    mevzuatPageUrl: 'https://guvenilirgida.tarimorman.gov.tr/',
    defaultData: initialTebligAmatorData,
  },
};

function loadYearlyStore() {
  try {
    const raw = localStorage.getItem('mevzuat_by_year');
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (e) {}
  return {};
}

export function getMevzuatArticles(tabKey, year = null) {
  const cfg = MEVZUAT_CONFIG[tabKey];
  if (!cfg) return [];
  const defaults = cfg.defaultData || [];
  const enrichWithDefaults = (list) => {
    if (!Array.isArray(list) || list.length === 0) return defaults;
    // Eski önbellekte kesin eşleştirme (eslesme / iliskili_idler) yoksa güncel varsayılan seti kullan
    const hasExactMapping = list.some(item => Array.isArray(item.eslesme) || Array.isArray(item.iliskili_idler));
    if (!hasExactMapping && defaults.length >= list.length) {
      return defaults;
    }
    return list;
  };
  try {
    if (year) {
      const store = loadYearlyStore();
      const yrStr = String(year);
      if (Array.isArray(store[yrStr]?.[tabKey]) && store[yrStr][tabKey].length > 0) {
        return enrichWithDefaults(store[yrStr][tabKey]);
      }
      // Seçili yıl için özel kayıt yoksa, ondan küçük en yakın kayıtlı yılı miras al
      const lowerYears = Object.keys(store)
        .map(Number)
        .filter((y) => !isNaN(y) && y < Number(year) && Array.isArray(store[String(y)]?.[tabKey]) && store[String(y)][tabKey].length > 0)
        .sort((a, b) => b - a);
      if (lowerYears.length > 0) {
        return enrichWithDefaults(store[String(lowerYears[0])][tabKey]);
      }
    }

    const saved = localStorage.getItem(cfg.storageKey);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed) && parsed.length > 0) {
        return enrichWithDefaults(parsed);
      }
    }
  } catch (e) {
    console.warn(`Mevzuat okuma hatası (${tabKey}):`, e);
  }
  return defaults;
}

export function getMevzuatMeta(year = null, tabKey = null) {
  try {
    const saved = localStorage.getItem('mevzuat_meta');
    if (saved) {
      const meta = JSON.parse(saved);
      if (year && tabKey) {
        return meta[`${year}_${tabKey}`] || meta[tabKey] || null;
      }
      return meta;
    }
  } catch (e) {}
  return year && tabKey ? null : {};
}

export async function saveMevzuatArticles(tabKey, articles, sourceInfo = 'Kopyala-Yapıştır', year = null) {
  const cfg = MEVZUAT_CONFIG[tabKey];
  if (!cfg) throw new Error('Geçersiz mevzuat türü');

  if (year) {
    const store = loadYearlyStore();
    const yrStr = String(year);
    if (!store[yrStr]) store[yrStr] = {};
    store[yrStr][tabKey] = articles;
    setItem('mevzuat_by_year', JSON.stringify(store));
  } else {
    setItem(cfg.storageKey, JSON.stringify(articles));
  }

  // Meta bilgiyi güncelle
  const meta = getMevzuatMeta() || {};
  const metaEntry = {
    updatedAt: new Date().toISOString(),
    count: articles.length,
    source: sourceInfo,
    year: year || null,
  };
  if (year) {
    meta[`${year}_${tabKey}`] = metaEntry;
  } else {
    meta[tabKey] = metaEntry;
  }
  setItem('mevzuat_meta', JSON.stringify(meta));

  // Yerel dev sunucusu çalışıyorsa JSON dosyasını da güncelle (canlıda sessizce geç)
  try {
    await fetch('/api/save-articles', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ fileName: cfg.fileName, data: articles }),
    });
  } catch (e) {
    // Canlı sitede /api/save-articles olmayabilir, Supabase kaydı yeterlidir
  }

  // Kanun Rehberi ve diğer dinleyicileri bilgilendir
  window.dispatchEvent(new CustomEvent('mevzuatUpdated', { detail: { tabKey, year } }));
  return true;
}

/**
 * Kopyalanan ham metni veya PDF'ten çıkarılan metni madde madde ayırır.
 * Desteklenen formatlar:
 * - Madde 1 - / Madde 1 – / MADDE 1- / MADDE 1 — / MADDE 1.
 * - Ek Madde 1 - / EK MADDE 1-
 * - Geçici Madde 1 - / GEÇİCİ MADDE 1-
 * - Mükerrer Madde 1 -
 */
export function parseMevzuatText(rawText) {
  if (!rawText || !rawText.trim()) return [];

  let text = rawText
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    // mevzuat.gov.tr PDF üst/alt bilgi temizliği
    .replace(/Mevzuat\s*Tarihi\s*:.*?\n/gi, '')
    .replace(/Mevzuat\s*No\s*:\s*\d+.*?\n/gi, '')
    .replace(/Mevzuat\s*Tertibi\s*:.*?\n/gi, '')
    .replace(/^\s*Sayfa\s*\d+\s*$/gim, '');

  // Satır başında başlayan madde başlıklarını yakala
  const headerRegex = /(?:^|\n)\s*((?:EK\s+|Ek\s+|GEÇİCİ\s+|Geçici\s+|MÜKERRER\s+|Mükerrer\s+)?(?:MADDE|Madde)\s+(\d+[A-Za-zÇĞİÖŞÜçğıöşü]?))\s*([-–—\.:])/g;

  const matches = [];
  let match;
  while ((match = headerRegex.exec(text)) !== null) {
    const startIdx = match.index + (match[0].startsWith('\n') ? 1 : 0);
    const fullHeader = match[1].trim();
    const num = match[2].trim();

    let prefix = '';
    const lowerHeader = fullHeader.toLocaleLowerCase('tr-TR');
    if (lowerHeader.startsWith('ek ')) prefix = 'Ek ';
    else if (lowerHeader.startsWith('geçici ')) prefix = 'Geçici ';
    else if (lowerHeader.startsWith('mükerrer ')) prefix = 'Mükerrer ';

    matches.push({
      startIdx,
      maddeKey: `${prefix}${num}`,
      baslik: fullHeader.replace(/\s+/g, ' '),
    });
  }

  if (matches.length === 0) {
    return [];
  }

  const articles = [];
  const seenKeys = new Map();

  for (let i = 0; i < matches.length; i++) {
    const current = matches[i];
    const nextStart = i + 1 < matches.length ? matches[i + 1].startIdx : text.length;
    const icerik = text.slice(current.startIdx, nextStart).trim();

    // Aynı madde numarası tekrar ederse (ör. içindekiler + asıl metin) daha uzun olanı tut
    if (seenKeys.has(current.maddeKey)) {
      const existingIdx = seenKeys.get(current.maddeKey);
      if (icerik.length > articles[existingIdx].icerik.length) {
        articles[existingIdx] = {
          madde: current.maddeKey,
          baslik: current.baslik,
          icerik,
        };
      }
    } else {
      seenKeys.set(current.maddeKey, articles.length);
      articles.push({
        madde: current.maddeKey,
        baslik: current.baslik,
        icerik,
      });
    }
  }

  return articles;
}

/**
 * Tarayıcı içinde PDF dosyasından metin çıkarır (pdfjs-dist).
 */
export async function extractTextFromPdf(file) {
  const pdfjsLib = await import('pdfjs-dist');
  const workerUrl = new URL('pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url).toString();
  pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl;

  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

  let fullText = '';
  for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
    const page = await pdf.getPage(pageNum);
    const content = await page.getTextContent();

    // Satır sonlarını y koordinatına göre koruyarak birleştir
    let lastY = null;
    let pageLines = [];
    let currentLine = '';

    for (const item of content.items) {
      if (!('str' in item)) continue;
      const y = item.transform ? Math.round(item.transform[5]) : null;
      if (lastY !== null && y !== null && Math.abs(y - lastY) > 4) {
        pageLines.push(currentLine.trim());
        currentLine = item.str;
      } else {
        currentLine += (currentLine && !currentLine.endsWith(' ') && !item.str.startsWith(' ') ? ' ' : '') + item.str;
      }
      if (y !== null) lastY = y;
    }
    if (currentLine.trim()) {
      pageLines.push(currentLine.trim());
    }
    fullText += pageLines.join('\n') + '\n';
  }

  return fullText.trim();
}
