import argparse
import base64
import json
import os
import shutil
import subprocess
import tempfile
from datetime import datetime

import fitz  # PyMuPDF
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXCEL_JSON = os.path.join(BASE_DIR, "src", "data", "excel_cezalar.json")
DOCS_DIR = os.path.join(BASE_DIR, "public", "dokumanlar")
META_JSON = os.path.join(DOCS_DIR, "meta.json")
ASSETS_DIR = os.path.join(BASE_DIR, "scripts", "assets")

EDGE_PATHS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
]

SECTIONS = [
    {"no": 1, "short": "1. GIDA GÜV.", "tab": "1 • GIDA GÜV.", "title": "Gıda ve Yem Güvenilirliği", "color": "#0A2E52", "rgb": (10, 46, 82), "tab_top": "14mm"},
    {"no": 2, "short": "2. TAKLİT/ETİKET", "tab": "2 • TAKLİT", "title": "Taklit, Tağşiş ve Etiket", "color": "#8B1313", "rgb": (139, 19, 19), "tab_top": "34mm"},
    {"no": 3, "short": "3. HİJYEN/HACCP", "tab": "3 • HİJYEN", "title": "Hijyen ve HACCP", "color": "#0B4F71", "rgb": (11, 79, 113), "tab_top": "54mm"},
    {"no": 4, "short": "4. ONAY & KAYIT", "tab": "4 • ONAY/KAYIT", "title": "Onay, Kayıt ve Kontrol", "color": "#9A3412", "rgb": (154, 52, 18), "tab_top": "74mm"},
    {"no": 5, "short": "5. STT & İZLEN.", "tab": "5 • STT/QR", "title": "STT, Karekod ve İzlenebilirlik", "color": "#064E3B", "rgb": (6, 78, 59), "tab_top": "94mm"},
    {"no": 6, "short": "6. ALKOL/GDO/ORG", "tab": "6 • ÖZEL KAN.", "title": "Alkol, Tütün, GDO, Organik & Fihrist", "color": "#115E59", "rgb": (17, 94, 89), "tab_top": "114mm"},
]


def img_to_data_uri(path):
    if not path or not os.path.exists(path):
        return ""
    ext = os.path.splitext(path)[1].lower().lstrip(".")
    mime = "image/png" if ext == "png" else "image/jpeg"
    with open(path, "rb") as f:
        return f"data:{mime};base64,{base64.b64encode(f.read()).decode('ascii')}"


def fmt_tl(val):
    try:
        n = int(round(float(str(val).replace(".", "").replace(",", "."))))
        if n <= 0:
            return "-"
        return f"{n:,} TL".replace(",", ".")
    except Exception:
        return str(val or "-")


def find_browser():
    for p in EDGE_PATHS:
        if os.path.exists(p):
            return p
    raise RuntimeError("Microsoft Edge veya Chrome bulunamadı.")


def render_html_to_pdf(html_str, out_pdf_path):
    browser = find_browser()
    with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as tf:
        tf.write(html_str)
        html_path = tf.name
    try:
        cmd = [
            browser,
            "--headless=new",
            "--disable-gpu",
            "--no-sandbox",
            "--print-to-pdf-no-header",
            f"--print-to-pdf={out_pdf_path}",
            f"file:///{html_path.replace(os.sep, '/')}",
        ]
        subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=90)
    finally:
        try:
            os.remove(html_path)
        except OSError:
            pass


def get_fine_map(fines):
    return {it.get("id"): it for it in fines}


def tl_of(fmap, fid, fallback):
    it = fmap.get(fid)
    if not it:
        return fmt_tl(fallback)
    return fmt_tl(it.get("para_cezasi_tl") or it.get("alt_sinir_tl") or fallback)


def lim_of(fmap, fid, key, fallback):
    it = fmap.get(fid)
    if not it:
        return fmt_tl(fallback)
    return fmt_tl(it.get(key) or fallback)


def build_pages_and_slides_data(fines, year):
    """20 sayfalık (4'ün tam katı = 10 yaprak A5/A4, 0 boş sayfa) tüm Gıda ve Yem Şubesi yaptırımları El Kitabı."""
    fmap = get_fine_map(fines)

    p_40b = tl_of(fmap, "gida-40-1-b", 132108)
    p_40c = tl_of(fmap, "gida-40-1-c", 132108)
    p_40d_ur = tl_of(fmap, "gida-40-1-d-uretici", 132108)
    p_40d_et = tl_of(fmap, "gida-40-1-d-etiket", 52801)
    p_40e = tl_of(fmap, "gida-40-1-e", 132108)
    p_40f = tl_of(fmap, "gida-40-1-f-gericekme", 132108)
    p_40g_bil = tl_of(fmap, "gida-40-1-g-bildirim", 132108)
    p_40h = tl_of(fmap, "gida-40-1-h-isbirligi", 79224)
    p_40no = tl_of(fmap, "gida-40-1-no-acil", 132108)
    p_40g_onay = tl_of(fmap, "gida-40-1-g-onaysiz-urun", 264309)
    p_40g_izl = tl_of(fmap, "gida-40-1-g-izlenebilirlik", 52801)
    p_40i = tl_of(fmap, "gida-40-1-i-personel", 79224)
    p_40j = tl_of(fmap, "gida-40-1-j-kodeks", 132108)
    p_40k_et = tl_of(fmap, "gida-40-1-k-etiket", 132108)
    p_40k_tan = tl_of(fmap, "gida-40-1-k-tanitim", 264309)
    p_40l_ur_alt = lim_of(fmap, "gida-40-1-l-uretici", "alt_sinir_tl", 474079)
    p_40l_pr_alt = lim_of(fmap, "gida-40-1-l-perakende", "alt_sinir_tl", 132108)
    p_40l_ust = lim_of(fmap, "gida-40-1-l-uretici", "ust_sinir_tl", 4740890)
    p_40m = tl_of(fmap, "gida-40-1-m", 132108)

    p_41a_bir = tl_of(fmap, "gida-41-1-a-birincil", 26360)
    p_41a_per = tl_of(fmap, "gida-41-1-a-perakende", 52801)
    p_41a_ur = tl_of(fmap, "gida-41-1-a-uretim", 132108)
    p_41a_haccp = tl_of(fmap, "gida-41-1-a-haccp", 52801)

    p_41b_ur = tl_of(fmap, "gida-41-1-b-uretim", 264309)
    p_41b_dep = tl_of(fmap, "gida-41-1-b-depo", 132108)
    p_41c_ur = tl_of(fmap, "gida-41-1-c-uretim", 52801)
    p_41c_per = tl_of(fmap, "gida-41-1-c-perakende", 26360)
    p_41c_eng = tl_of(fmap, "gida-41-1-c-engelleme", 132108)
    p_41d_stt = tl_of(fmap, "gida-41-1-d-stt", 26360)
    p_41e_qr = tl_of(fmap, "gida-41-1-e-karekod", 26360)
    p_41i_ith = tl_of(fmap, "gida-41-1-i-ithalat", 132108)

    p_4733_bel = tl_of(fmap, "tadab-4733-belgesiz", 302484)
    p_4733_int = tl_of(fmap, "tadab-4733-internet", 605070)
    p_4733_nar = tl_of(fmap, "tadab-4733-nargile", 302484)
    p_4250_gec = tl_of(fmap, "tadab-4250-gece", 616308)
    p_4250_rek = tl_of(fmap, "tadab-4250-reklam", 103207)
    p_5262_org = tl_of(fmap, "organik-5262-sahte", 132108)

    def thumb_tab(page_num, sec_idx):
        sec = SECTIONS[sec_idx]
        side_cls = "thumb-right" if page_num % 2 == 1 else "thumb-left"
        return f'<div class="thumb-tab {side_cls}" style="background:{sec["color"]}; top:{sec["tab_top"]};">{sec["tab"]}</div>'

    def section_band(sec_idx, title):
        sec = SECTIONS[sec_idx]
        return f'<div class="sec-band" style="background:{sec["color"]}"><span class="sec-band-badge">BÖLÜM {sec["no"]}</span><div class="sec-band-title">{title}</div></div>'

    def law_box(rows, accent):
        rows_html = "".join(
            f'<div class="ls-block"><div class="ls-code" style="color:{accent}">{c}</div><div class="ls-txt">{t}</div></div>'
            for c, t in rows
        )
        return f'<div class="law-sum" style="border-left-color:{accent}"><div class="ls-head" style="color:{accent}">İLGİLİ MEVZUAT HÜKÜMLERİ</div>{rows_html}</div>'

    def penalty_card(title, bent, kanun, yon, teblig, tiers, elkoyma="HAYIR", men="HAYIR", accent="#0A2E52"):
        pills = [f'<span class="ref-pill"><strong>Kanun:</strong> {kanun}</span>']
        if yon and yon != "-":
            pills.append(f'<span class="ref-pill"><strong>Yön:</strong> {yon}</span>')
        if teblig and teblig != "-":
            pills.append(f'<span class="ref-pill"><strong>Tebliğ:</strong> {teblig}</span>')

        tiers_html = "".join(
            f'<div class="tier-box {"tier-red" if t.get("red") else ""}">'
            f'<div class="tier-lbl">{t["label"]}</div>'
            f'<div class="tier-val" style="color:{"#8B1313" if t.get("red") else accent}">{t["val"]}</div>'
            f'</div>'
            for t in tiers
        )

        ek_cls = "tag-red" if any(k in elkoyma.upper() for k in ("EVET", "TOPLATMA", "SAVCILIK")) else "tag-gray"
        men_cls = "tag-red" if any(k in men.upper() for k in ("EVET", "DURDURMA", "MEN", "SAVCILIK")) else "tag-gray"

        return f"""
        <div class="p-card">
          <div class="p-card-top">
            <div class="p-card-title">{title}</div>
            <span class="p-bent" style="background:{accent}">{bent}</span>
          </div>
          <div class="p-pills">{''.join(pills)}</div>
          <div class="tiers-grid">{tiers_html}</div>
          <div class="p-foot-row">
            <span>El Koyma: <strong class="{ek_cls}">{elkoyma}</strong></span>
            <span>Ek Yaptırım: <strong class="{men_cls}">{men}</strong></span>
          </div>
        </div>
        """

    logo_uri = img_to_data_uri(os.path.join(ASSETS_DIR, "bakanlik_logo.png"))
    banner_uri = img_to_data_uri(os.path.join(ASSETS_DIR, "cover_food_banner.jpg"))
    dots_html = "".join(f'<span class="dot-item"><i style="background:{s["color"]}"></i>{s["short"]}</span>' for s in SECTIONS)
    banner_bg = f'background-image:url("{banner_uri}"); background-size:cover; background-position:center;' if banner_uri else "background:#f8fafc;"

    pages = []

    # SAYFA 1: ÖN KAPAK
    pages.append({
        "is_cover": True,
        "html": f"""
        <section class="page cover-page">
          <div class="cover-top-bar"></div>
          <div class="cover-header">
            <div class="tc-title">T.C. SİNOP VALİLİĞİ</div>
            <div class="sub-title">İl Tarım ve Orman Müdürlüğü</div>
            <div class="branch-title">Gıda ve Yem Şube Müdürlüğü</div>
            {f'<img class="cover-logo" src="{logo_uri}" alt="Logo" />' if logo_uri else ''}
            <div class="year-pill">{year} YILI</div>
          </div>
          <div class="cover-box" style="{banner_bg}">
            <div class="cover-box-inner">
              <div class="law-kicker">5996 • 4733 • 4250 • 5977 • 5262 • 6769</div>
              <div class="cover-main-title">İDARİ PARA CEZASI<br/>VE SAHA DENETİM<br/>EL KİTABI</div>
            </div>
          </div>
          <div class="cover-dots">{dots_html}</div>
          <div class="cover-footer">SİNOP • {year}</div>
        </section>
        """,
    })

    # SAYFA 2: İÇİNDEKİLER
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="toc-head">İÇİNDEKİLER</div>

          <div class="toc-sec" style="background:#334155">USUL, ALO 174, NUMUNE VE FORMLAR</div>
          <div class="toc-row"><span>Süreler, Yetki, İtiraz (Sulh Ceza / İdare Mah.)</span><b>3</b></div>
          <div class="toc-row"><span>Alo 174 Gıda Hattı & Numune / Şahit Numune / İtiraz</span><b>4</b></div>
          <div class="toc-row"><span>Resmi Kontrol Formları, Tutanaklar ve Ekleri</span><b>5</b></div>

          <div class="toc-sec" style="background:#0A2E52">BÖLÜM 1 — GIDA VE YEM GÜVENİLİRLİĞİ (5996 SK)</div>
          <div class="toc-row"><span>Sağlığa Zararlı Gıda (40/1-a) & Zararlı Yem (40/1-b)</span><b>6</b></div>
          <div class="toc-row"><span>Temas Malzemesi (40/1-c) & Kalıntı/Bulaşan (40/1-d)</span><b>7</b></div>
          <div class="toc-row"><span>Onaysız Özel Ürün (40/1-ğ) & Ek-1 Personel (40/1-ı)</span><b>8</b></div>
          <div class="toc-row"><span>Türk Gıda Kodeksi (40/1-j) & Yasaklama / RASFF (40/1-e, m)</span><b>9</b></div>
          <div class="toc-row"><span>Geri Çekme, Acil Durum & İthalat/İhracat (40/1-f..o • 41/1-ı)</span><b>10</b></div>

          <div class="toc-sec" style="background:#8B1313">BÖLÜM 2 — TAKLİT, TAĞŞİŞ VE ETİKET</div>
          <div class="toc-row"><span>Taklit ve Tağşiş (%1 Ciro — 40/1-l) & Etiket/Tanıtım (40/1-k)</span><b>11–12</b></div>

          <div class="toc-sec" style="background:#0B4F71">BÖLÜM 3 & 4 — HİJYEN, ONAY, KAYIT VE KONTROL</div>
          <div class="toc-row"><span>Hijyen & HACCP (41/1-a) • Onaysız/Kayıtsız (41/1-b, c)</span><b>13–14</b></div>
          <div class="toc-row"><span>Kontrolü Engelleme (41/1-ç) & Evrakta Sahtecilik (42/1)</span><b>15</b></div>

          <div class="toc-sec" style="background:#064E3B">BÖLÜM 5 & 6 — STT, KAREKOD, İZLENEBİLİRLİK & ÖZEL KANUNLAR</div>
          <div class="toc-row"><span>Bozulmuş/STT (41/1-d), Karekod (41/1-e), İzlenebilirlik (40/1-ğ)</span><b>16–17</b></div>
          <div class="toc-row"><span>Alkol & Tütün (4733 & 4250/4207 SK) • GDO, Organik & Coğ. İşaret</span><b>18–20</b></div>

          <div class="toc-sec" style="background:#1E3A8A">SAHA DENETİM REHBERLERİ (İŞLETME TÜRÜNE GÖRE)</div>
          <div class="toc-row"><span>Süt/Mandıra (21) • Kasap/Et/Balık (22) • İmalathaneler (23)</span><b>21–23</b></div>
          <div class="toc-row"><span>Fırın/Pastane (24) • Lokanta/Otel/Catering (25) • Market/Pazar (26)</span><b>24–26</b></div>
          <div class="toc-row"><span>Kantin/Aktar/E-Tic. (27) • Depo/Nakil/İth. (28) • Alkol & Yem (29)</span><b>27–29</b></div>

          <div class="toc-sec" style="background:#115E59">SAHA ÇİZELGELERİ & FİHRİST</div>
          <div class="toc-row"><span>Çizelge A (Limitler) • B (Onay/Ek-1) • C (Tutanak/Ekler)</span><b>30–32</b></div>
          <div class="toc-row"><span>A–Z Fihrist (33–34) • Çizelge D: 2026 Tüm İPC Özeti (35)</span><b>33–35</b></div>

          <div class="toc-sec" style="background:#0F766E">ŞUBE İŞLEMLERİ & YENİ PERSONEL REHBERİ</div>
          <div class="toc-row"><span>İşletme Kayıt (36) • Onay & Ek-1 (37) • İthalat/TADAB/Yem (38)</span><b>36–38</b></div>
          <div class="toc-row"><span>Yeni Personel Günlük İş Akışı, GGBS & Sistemler</span><b>39</b></div>

          <div class="page-foot">— 2 —</div>
        </section>
        """,
        "pill_text": "İÇİNDEKİLER",
        "pill_rgb": (17, 94, 89),
        "slide_title": "İçindekiler",
        "hl_label": f"{year} YILI GIDA VE YEM ŞUBESİ EL KİTABI",
        "hl_val": "6 KANUN  |  9 SEKTÖR  |  40 SAYFA",
        "bullets": [
            "Usul, Alo 174, Numune Alma ve Resmi Formlar/Ekler (s. 3–5).",
            "Tüm İPC Maddeleri ve Mevzuat Hükümleri: 5996, 4733, 4250, 5977, 5262, 6769 SK (s. 6–20).",
            "9 Sektör Rehberi (s. 21–29), Çizelge A–D & Fihrist (s. 30–35), Şube İşlemleri & Yeni Personel (s. 36–39)."
        ]
    })

    # SAYFA 3: SÜRELER, YETKİ VE LİMİTLER
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#8B1313"><span class="sec-band-badge">USUL</span><div class="sec-band-title">SÜRELER, YETKİ VE LİMİTLER</div></div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">1</span> ÖDEME, İNDİRİM VE İTİRAZ (5326 SK m. 17 & 27)</div>
            <div class="tiers-grid">
              <div class="tier-box"><div class="tier-lbl">Peşin Ödeme</div><div class="tier-val" style="color:#064E3B">%25 İndirim</div></div>
              <div class="tier-box"><div class="tier-lbl">İtiraz Süresi</div><div class="tier-val" style="color:#0A2E52">15 Gün</div></div>
              <div class="tier-box"><div class="tier-lbl">Ödeme Süresi</div><div class="tier-val" style="color:#9A3412">30 Gün</div></div>
            </div>
            <div class="p-tekerrur"><strong>Yetki (5996 m. 42/2):</strong> İl Müdürü (yazılı devirle İlçe Müdürü). <strong>İtiraz Mercii:</strong> 5996, 4250 ve 5262 SK cezalarına <strong>Sulh Ceza Hâkimliği</strong>; <strong>4733 SK</strong> (alkol/tütün belgesiz/internet/nargile) cezalarına <strong>İdare Mahkemesi</strong>. 30 günde ödenmeyen cezalar Vergi Dairesine bildirilir.</div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">2</span> 3 YILLIK TEKERRÜR VE ADLİ SÜREÇ</div>
            <div class="tiers-grid">
              <div class="tier-box tier-red"><div class="tier-lbl">3 Yıl Tekerrür</div><div class="tier-val" style="color:#8B1313">2 Katı (2×)</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Sağlığa Zararlı</div><div class="tier-val" style="color:#8B1313">1–5 Yıl Hapis</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Sahtecilik</div><div class="tier-val" style="color:#8B1313">Savcılık</div></div>
            </div>
            <div class="p-tekerrur">Aynı fiilin 3 yıl içinde tekrarında idari para cezası bir kat artırılarak (2×) uygulanır. Taklit/tağşişte 2. tekrarda adli kovuşturma ve sektörden men devreye girer.</div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#064E3B">3</span> TAKLİT VE TAĞŞİŞ CİRO SINIRLARI (m. 40/1-l)</div>
            <div class="tiers-grid">
              <div class="tier-box"><div class="tier-lbl">Hesap</div><div class="tier-val" style="color:#0A2E52">Gelir × %1</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Üretici Alt</div><div class="tier-val" style="color:#8B1313">{p_40l_ur_alt}</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Üst Sınır</div><div class="tier-val" style="color:#8B1313">{p_40l_ust}</div></div>
            </div>
            <div class="p-tekerrur">Yeni kurulan veya geliri tespit edilemeyen işletmelerde doğrudan Alt Sınır uygulanır.</div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5326 SK (Kabahatler Kanunu) m. 17, 27 • 5996 SK m. 42/2 • 4733 SK • 6183 SK.<br/>
            <strong>5326 SK m. 17, 27:</strong> 15 gün itiraz süresi; peşin ödemede %25 (1/4) indirim uygulanır.<br/>
            <strong>5996 SK m. 42/2:</strong> İPC yetkisi İl Müdürüne (yazılı devirle İlçe Müdürüne) aittir.<br/>
            <strong>4733 SK (Tütün/Alkol):</strong> Belgesiz veya açık tütün/alkol İPC'lerine itiraz 15 gün içinde İdare Mahkemesine yapılır.<br/>
            <strong>6183 SK (Tahsilat):</strong> 30 gün içinde ödenmeyen kesinleşmiş İPC'ler tahsil için Vergi Dairesine bildirilir.<br/>
            <strong>40/1-l (Taklit/Tağşiş):</strong> Önceki yıl gayrisafi geliri × %1 (Alt {p_40l_ur_alt}, Üst {p_40l_ust}).
          </div>
          <div class="page-foot">— 3 —</div>
        </section>
        """,
        "pill_text": "USUL VE YETKİ",
        "pill_rgb": (139, 19, 19),
        "slide_title": "Süreler, Yetki, Tekerrür ve Ciro Sınırları",
        "hl_label": "5326 SK & 5996 m. 42",
        "hl_val": "%25 İndirim  |  15 Gün İtiraz  |  2× Tekerrür",
        "bullets": [
            "Peşin Ödeme (5326 m. 17/6): 30 gün içinde ödenen cezalarda %25 indirim uygulanır.",
            "İtiraz (15 Gün): 5996, 4250 ve 5262 SK → Sulh Ceza Hâkimliği; 4733 SK → İdare Mahkemesi. Yetkili makam İl/İlçe Müdürüdür (m. 42/2).",
            f"Taklit ve Tağşiş (40/1-l): Önceki yıl gayri safi geliri × %1 (Üretici Alt: {p_40l_ur_alt} • Üst: {p_40l_ust})."
        ]
    })

    # SAYFA 4: ALO 174 GIDA HATTI & NUMUNE ALMA / ŞAHİT NUMUNE / İTİRAZ USULÜ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0A2E52"><span class="sec-band-badge">USUL</span><div class="sec-band-title">ALO 174 & NUMUNE ALMA / İTİRAZ USULÜ</div></div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">1</span> ALO 174 GIDA HATTI & İHBAR DENETİM SÜRELERİ</div>
            <div class="tiers-grid">
              <div class="tier-box tier-red"><div class="tier-lbl">Gıda Zehirlenmesi</div><div class="tier-val" style="color:#8B1313">DERHAL</div></div>
              <div class="tier-box"><div class="tier-lbl">Standart İhbar</div><div class="tier-val" style="color:#0A2E52">En Geç 15 Gün</div></div>
              <div class="tier-box"><div class="tier-lbl">Yemek Şahit Numune</div><div class="tier-val" style="color:#064E3B">72 Saat Sakla</div></div>
            </div>
            <div class="p-tekerrur">Alo 174 / CİMER / yazılı ihbarlarda gizlilik esastır; kontrol görevlisi şikâyetçinin kimliğini işletmeye açıklayamaz. Sonuç GGBS'ye işlenip başvuru sahibine bildirilir. Zehirlenme şüphesinde Sağlık Müdürlüğü ile eş zamanlı numune alınır.</div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0B4F71">2</span> NUMUNE ALMA, MÜHÜRLEME & ŞAHİT NUMUNE (Resmi Kont. m. 19–28)</div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>Ücretsiz Numune (5996 m. 31/3):</strong> İşletmeci analiz ve şahit numunesini bedelsiz verir; vermemesi kontrolü engellemedir (41/1-ç: {p_41c_eng}).<br/>
              • <strong>2 Takım Mühürlü Numune:</strong> Biri laboratuvara, diğeri (şahit) mühürlü ve soğuk zincir/saklama şartı belirtilerek işletmeye yediemin teslim edilir (mikrobiyolojik/hızlı bozulan ürünlerde tek takım analiz edilir, şahit ayrılmaz).<br/>
              • <strong>Numune Etiketi & Tutanağı:</strong> Parti/lot no, üretim/STT, sıcaklık, miktar, mühür no ve tarafların imzası eksiksiz yazılır.
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#064E3B">3</span> ANALİZ SONUCUNA İTİRAZ HAKKI (7 GÜN)</div>
            <div class="p-tekerrur" style="margin-top:0">
              Uygunsuz analiz raporu işletmeye tebliğ edilir. İşletmeci tebliğden itibaren <strong>7 gün içinde</strong> (ücreti kendisine ait olmak üzere) şahit numunenin referans/yetkili laboratuvarda incelenmesini isteyebilir. Şahit analiz sonucu kesindir; uygunsuz çıkarsa İPC + toplatma/imha uygulanır.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 31/3 • 41/1-ç • Resmi Kontroller Yön. m. 19–28 • 7201 SK.<br/>
            <strong>Form:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + Uygunsuzlukta İPC Kararı (7201 SK ile tebliğ).<br/>
            <strong>5996 m. 31/3:</strong> İşletmeci resmi kontrollerde kolaylık ve ücretsiz numune vermek zorundadır.<br/>
            <strong>41/1-ç:</strong> Kontrolü engelleme veya bilgi-belge/numune vermeme cezası: <strong>{p_41c_eng}</strong>.<br/>
            <strong>Resmi Kont. Yön. m. 19–28:</strong> Numune 2 takım alınır; 7 gün itirazda şahit numune UGRL'ye gider.<br/>
            <strong>7201 SK (Tebligat Kanunu):</strong> İPC kararının ve analiz raporunun imza, PTT veya KEP ile resmî tebliğ usulü.
          </div>
          <div class="page-foot">— 4 —</div>
        </section>
        """,
        "pill_text": "USUL • ALO 174 & NUMUNE",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Alo 174, Numune Alma ve Şahit Numune Usulü",
        "hl_label": "RESMİ KONTROLLER YÖN. m. 19–28",
        "hl_val": "15 Gün İhbar  |  7 Gün İtiraz  |  72 Saat Şahit",
        "bullets": [
            "Alo 174: Gıda zehirlenmesinde derhal, standart ihbarlarda en geç 15 gün içinde sonuçlandırılır; ihbarcı gizliliği esastır.",
            "Numune Alma: Bedelsiz 2 takım (analiz + şahit) mühürlü alınır; mikrobiyolojik/hızlı bozulanlarda şahit ayrılmaz.",
            "İtiraz Hakkı: Analiz sonucunun tebliğinden itibaren 7 gün içinde şahit numune analizi talep edilebilir; sonuç kesindir."
        ]
    })

    # SAYFA 5: RESMİ KONTROL FORMLARI, TUTANAKLAR VE EKLERİ REHBERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#9A3412"><span class="sec-band-badge">FORMLAR</span><div class="sec-band-title">RESMİ KONTROL FORMLARI VE EKLERİ</div></div>

          <table class="chk-tbl">
            <thead><tr><th style="width:31%">Resmi Form / Tutanak</th><th style="width:43%">Ne Zaman Düzenlenir?</th><th style="width:26%">Zorunlu Ekler</th></tr></thead>
            <tbody>
              <tr><td><b>1. Resmi Kontrol Raporu</b><br/>(GGBS Denetim Formu)</td><td>Her rutin, takip, şikâyet ve ihbar denetiminde (Üretim, Satış, Toplu Tük., Kantin, Yem)</td><td>İşletme Kayıt/Onay fotokopisi, fotoğraf</td></tr>
              <tr><td><b>2. Süre Verme Tutanağı</b><br/>(Uygunsuzluk Bildirimi)</td><td>İnsan sağlığını doğrudan tehdit etmeyen teknik/hijyen eksikliğinde (makul süre verilir)</td><td>Takip denetimi tarihi + imzalı tutanak</td></tr>
              <tr><td><b>3. Numune Alma Tutanağı</b><br/>(Resmi Kont. Yön. Ekleri)</td><td>Analiz için ürün alındığında (etiket, mikrobiyoloji, kalıntı, tağşiş, GDO, yem)</td><td>Mühürlü Numune Etiketi + Şahit Teslimi</td></tr>
              <tr><td><b>4. El Koyma / Yediemin / İmha Tutanağı</b></td><td>STT geçmiş (41/1-d), taklit/tağşiş (40/1-l), onaysız takviye (40/1-ğ), belgesiz alkol/tütün (4733)</td><td>Parti/lot, miktar, STT listesi + İmha tutanağı</td></tr>
              <tr><td><b>5. Faaliyet Durdurma / Mühürleme Tutanağı</b></td><td>Onaysız çalışma (41/1-b), ağır hijyen (41/1-a), sağlığa zararlı üretim (40/1-a)</td><td>Mühür no, fotoğraf, kolluk/zabıta imzası</td></tr>
              <tr><td><b>6. Mülkiyetin Kamuya Geçirilmesi Kararı</b></td><td>El konulan ürünlerin kamuya geçirilip imhası veya tasfiyesi gerektiğinde</td><td>El koyma tutanağı + İl/İlçe Müdürü onayı</td></tr>
              <tr><td><b>7. İdari Para Cezası Kararı & Tebligat</b></td><td>Tespit edilen her kabahatte (5326 SK + 7201 Tebligat Kanunu)</td><td>Tutanak, analiz raporu, vergi/ciro belgesi</td></tr>
              <tr><td><b>8. C. Savcılığı Suç Duyurusu Dosyası</b></td><td>Zararlı gıda (40/1-a), tağşiş 2. tekrar, sahtecilik (42/1), direnme, GDO (5977), 18 yaş altı</td><td>Tüm tutanak, analiz raporu, ifade/kolluk</td></tr>
            </tbody>
          </table>

          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 SK • Resmi Kontroller Yön. • 4733 SK • 5977 SK • 7201 SK.<br/>
            <strong>İmza İmtina & 7201 SK:</strong> İşletmeci imzadan kaçınırsa tutanağa <em>"İmzadan imtina etmiştir"</em> şerhi düşülüp en az 2 görevli imzalar ve 7201 SK (Tebligat Kanunu) ile tebliğ edilir.<br/>
            <strong>41/1-a (Hijyen):</strong> Hijyen/HACCP ihlali ({p_41a_per}–{p_41a_ur}); ağır ihlalde mühürleme.<br/>
            <strong>41/1-b (Onaysız):</strong> Onay Belgesiz çalışma ({p_41b_ur}) + Faaliyet Durdurma.<br/>
            <strong>41/1-d (STT) & 40/1-l (Tağşiş):</strong> Bozulmuş/STT geçmiş ({p_41d_stt}) / Tağşiş (%1 Ciro, Alt {p_40l_ur_alt}+) + El Koyma.<br/>
            <strong>40/1-a • 42/1 • 5977 • TCK 194:</strong> Zararlı gıda, sahte evrak, GDO, 18 yaş altı alkol → Savcılık Suç Duyurusu.
          </div>
          <div class="page-foot">— 5 —</div>
        </section>
        """,
        "pill_text": "USUL • FORMLAR & EKLER",
        "pill_rgb": (154, 52, 18),
        "slide_title": "Resmi Kontrol Formları, Tutanaklar ve Ekleri",
        "hl_label": "GGBS • 5996 SK • 5326 SK • 7201 SK",
        "hl_val": "8 TEMEL RESMİ FORM VE TUTANAK",
        "bullets": [
            "Her denetimde Resmi Kontrol Raporu tutulur; hafif eksiklikte Süre Verme, ağır ihlalde Faaliyet Durdurma/Mühürleme yapılır.",
            "El koymada parti/lot/STT/miktar listesi + Yediemin/İmha tutanağı ve Mülkiyetin Kamuya Geçirilmesi Kararı eksiksiz düzenlenir.",
            "İşletmeci imzadan kaçınırsa 'İmzadan imtina etmiştir' şerhiyle en az 2 görevli imzalar ve 7201 SK gereği tebliğ edilir."
        ]
    })

    # SAYFA 6: BÖLÜM 1 — SAĞLIĞA ZARARLI GIDA (40/1-a) & ZARARLI YEM (40/1-b)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(6, 0)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(0, "Sağlığa Zararlı Gıda ve Yem (40/1-a, b)")}

          {penalty_card(
              "Kişilerin Hayatını ve Sağlığını Tehlikeye Sokan Gıda", "40/1-a",
              "5996 m. 21/1", "Mikrobiyoloji Yön. m. 5", "TGK",
              [{"label": "Adli Ceza", "val": "1–5 Yıl Hapis + Adli Para", "red": True},
               {"label": "3 Yıl Tekrarda", "val": "5–10 Yıl Sektörden Men", "red": True}],
              elkoyma="EVET (Toplatma + İmha)", men="SAVCILIK", accent="#0A2E52"
          )}

          {penalty_card(
              "Hayvan Sağlığına Zararlı Yem Üretimi / Arzı", "40/1-b",
              "5996 m. 21/2", "Yem Arzı Yön. m. 5", "İstenmeyen Mad.",
              [{"label": "Yem İşletmesi (Üretim / İthalat / Satış)", "val": p_40b}],
              elkoyma="EVET (Toplatma + İmha)", men="HAYIR", accent="#0A2E52"
          )}

          {law_box([
              ("5996 m. 21/1 (40/1-a)", "Güvenilir olmayan, insan sağlığına zararlı veya tüketime uygun olmayan gıda piyasaya arz edilemez. Tespitinde İPC yerine masrafları sorumlusuna ait olmak üzere piyasadan toplatma, mülkiyetin kamuya geçirilerek imhası ve Cumhuriyet Savcılığına suç duyurusu yapılır."),
              ("Mikrobiyolojik Kriterler Yön. m. 5 (RG 13.02.2025)", "Gıdalarda Salmonella, Listeria monocytogenes, Stafilokok enterotoksinleri, E. coli vb. patojenlerin yasal limitleri aşması insan sağlığına zararlı gıda kapsamında işlem görür."),
              ("5996 m. 21/2", "Hayvan sağlığı için tehlike oluşturan, bozulmuş veya bulaşan limitini aşan yemler piyasaya arz edilemez."),
              ("Yem Arzı Yön. m. 5", "Aflatoksin B1 ve ağır metal limitini aşan yemler toplatılır ve imha edilir."),
              ("5996 m. 40/1-b", f"Zararlı yem arzında {p_40b} İPC uygulanır (3 yıl tekrarda 2×)."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 6 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • GIDA GÜVENİLİRLİĞİ",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Sağlığa Zararlı Gıda (40/1-a) ve Yem (40/1-b)",
        "hl_label": "40/1-a (ADLİ)  &  40/1-b (İPC)",
        "hl_val": f"1–5 Yıl Hapis  |  {p_40b}",
        "bullets": [
            "5996 m. 21/1 (40/1-a): Sağlığa zararlı gıdada İPC değil 1–5 yıl hapis + adli para + toplatma/imha + Savcılık (tekrarda 5–10 yıl men).",
            "Mikrobiyolojik Kriterler Yön. m. 5 (2025): Salmonella, Listeria, E. coli vb. patojen tespiti bu kapsamda işlem görür.",
            f"5996 m. 21/2 (40/1-b): Hayvan sağlığına zararlı yem arzında {p_40b} İPC + toplatma/imha (Yem Arzı Yön. m. 5)."
        ]
    })

    # SAYFA 5: BÖLÜM 1 — TEMAS EDEN MALZEME (40/1-c) & KALINTI/BULAŞAN (40/1-d)
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(7, 0)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(0, "Temas Eden Malzeme ve Kalıntı (40/1-c, d)")}

          {penalty_card(
              "Gıda ile Temas Eden Madde / Malzeme İhlali", "40/1-c",
              "5996 m. 21/3", "TGK Temas Yön. m. 5", "Plastik / Metal",
              [{"label": "Üretim / İthalat / Piyasaya Arz", "val": p_40c}],
              elkoyma="EVET (Mülkiyet Kamuya)", men="HAYIR", accent="#0A2E52"
          )}

          {penalty_card(
              "Kalıntı / Bulaşan Limit Aşımı & Şekli Etiket", "40/1-d",
              "5996 m. 21/5", "Bulaşanlar & MRL m. 5", "Talimat 23128520",
              [{"label": "Üretim / Depo (Limit Aşımı)", "val": p_40d_ur},
               {"label": "Perakende (Sadece Etiket)", "val": p_40d_et}],
              elkoyma="Riskli ise Toplatma", men="HAYIR", accent="#0A2E52"
          )}

          {law_box([
              ("5996 m. 21/3", "Gıda ile temas eden madde ve malzemeler insan sağlığını tehlikeye atamaz."),
              ("TGK Temas Malz. Yön. m. 5", "Plastik/metal/seramik kaplar gıdaya migrasyon yapamaz, tadını/kokusunu bozamaz."),
              ("5996 m. 40/1-c", f"Uygunsuz temas malzemesi arzında {p_40c} İPC uygulanır."),
              ("5996 m. 21/5 (40/1-d)", "Pestisit, veteriner ilacı kalıntısı veya bulaşan maksimum limitlerini aşan gıda/yem piyasaya arz edilemez. Aykırılık sadece şekli etiket bilgisindeyse alt kademe ceza uygulanır."),
              ("Bulaşanlar (2023) & Pestisit MRL (2021) m. 5", "Aflatoksin, okratoksin, kurşun, kadmiyum, cıva veya MRL üstü pestisit tespitinde (Talimat 23128520 / 18400054) hasat geciktirme, toplatma, imha ve İPC uygulanır."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 7 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • TEMAS & KALINTI",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Temas Eden Malzeme (40/1-c) ve Kalıntı (40/1-d)",
        "hl_label": "40/1-c  &  40/1-d — 2026 TARİFESİ",
        "hl_val": f"{p_40d_et}  |  {p_40c}",
        "bullets": [
            f"5996 m. 21/3 (40/1-c): Gıdaya zararlı madde geçiren/bileşimi bozan ambalaj-malzemede {p_40c} + el koyma (TGK Temas Yön. m. 5).",
            f"5996 m. 21/5 (40/1-d): Aflatoksin, ağır metal veya MRL üstü pestisit tespitinde {p_40d_ur}; sadece şekli etikette {p_40d_et}.",
            "Dayanak: TGK Bulaşanlar Yön. m. 5 (2023), Pestisit MRL Yön. m. 5 (2021) ve Hasat Öncesi Pestisit Talimatı (23128520)."
        ]
    })

    # SAYFA 6: BÖLÜM 1 — ONAYSIZ ÖZEL ÜRÜN (40/1-ğ) & EK-1 PERSONEL (40/1-ı)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(8, 0)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(0, "Onaysız Ürün ve Zorunlu Personel (40/1-ğ, ı)")}

          {penalty_card(
              "Onaya Tabi Ürünleri (Takviye Edici Gıda vb.) Onaysız Arz", "40/1-ğ",
              "5996 m. 28/1", "Takviye Yön. m. 5, 12", "TGK Takviye Teb.",
              [{"label": "Üretim / İthalat / İnternet veya İşyeri Satışı", "val": p_40g_onay, "red": True}],
              elkoyma="EVET (Mülkiyet Kamuya)", men="HAYIR", accent="#0A2E52"
          )}

          {penalty_card(
              "Zorunlu Teknik Personel (Ek-1) Bulundurmama", "40/1-ı",
              "5996 m. 22/7", "Kayıt-Onay Yön. Ek-1", "-",
              [{"label": "Ek-1 Kapsamındaki Üretim İşletmeleri", "val": p_40i}],
              elkoyma="HAYIR", men="HAYIR", accent="#0A2E52"
          )}

          {law_box([
              ("5996 m. 28/1", "Takviye edici gıdalar ile özel tıbbi amaçlı/bebek beslenme ürünleri Bakanlıktan onay almadan üretilemez, ithal edilemez ve satılamaz."),
              ("Takviye Edici Gıdalar Yön. m. 5, 12", "Her ürün için GGBS üzerinden onay numarası alınması zorunludur."),
              ("5996 m. 40/1-ğ", f"Onaysız takviye gıda arzında {p_40g_onay} İPC uygulanır ve ürünlere el konulur."),
              ("5996 m. 22/7", "Gıda ve yem işletmeleri, faaliyet alanlarına göre zorunlu meslek mensubu çalıştırmak zorundadır."),
              ("Kanun Ek-1 Listesi", "Kesimhane, et/süt/su ürünleri, yemek/yem fabrikası ile ≥30 HP veya ≥10 çalışanlı tesislerde Gıda/Ziraat/Kimya Müh. veya Vet. Hekim şarttır."),
              ("5996 m. 40/1-ı", f"Zorunlu teknik personel çalıştırmayana {p_40i} İPC uygulanır."),
              ("Tekerrür", "Her iki fiilin 3 yıl içinde tekrarında ceza 2 katı uygulanır."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 8 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • ÖZEL ÜRÜN & PERSONEL",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Onaysız Özel Ürün (40/1-ğ) ve Ek-1 Personel (40/1-ı)",
        "hl_label": "40/1-ı  &  40/1-ğ — 2026 TARİFESİ",
        "hl_val": f"{p_40i}  |  {p_40g_onay}",
        "bullets": [
            f"5996 m. 28/1 (40/1-ğ): Bakanlık onay numarası olmadan takviye edici gıda/özel ürün arzında {p_40g_onay} + el koyma (Takviye Yön. m. 5, 12).",
            f"5996 m. 22/7 (40/1-ı): Kanun Ek-1 listesindeki tesislerde zorunlu teknik personel (mühendis/veteriner hekim) bulundurmama {p_40i}.",
            "30 HP üzeri veya 10+ personel çalıştıran üretim tesisleri ile et/süt/yem tesisleri Ek-1 kapsamındadır."
        ]
    })

    # SAYFA 7: BÖLÜM 1 — TÜRK GIDA KODEKSİ (40/1-j) & YASAKLAMA/RASFF (40/1-e, m)
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(9, 0)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(0, "Kodeks, Yasaklama ve RASFF (40/1-j, e, m)")}

          {penalty_card(
              "Türk Gıda Kodeksine Aykırı Ürün Üretimi / Arzı", "40/1-j",
              "5996 m. 23/1", "TGK Katkı Yön. m. 5", "53 Ürün Tebliği",
              [{"label": "Üretim / İthalat / Piyasaya Arz", "val": p_40j}],
              elkoyma="Gerekli Hallerde", men="HAYIR", accent="#0A2E52"
          )}

          {penalty_card(
              "Bakanlık Yasakları & Hızlı Uyarı (RASFF) İhlali", "40/1-e & m",
              "5996 m. 21/6 & 25/2", "Resmi Kontroller Yön.", "RASFF / UKİP",
              [{"label": "Yasaklama İhlali (40/1-e)", "val": p_40e},
               {"label": "Hızlı Uyarı / RASFF (40/1-m)", "val": p_40m}],
              elkoyma="EVET (Acil Toplatma)", men="HAYIR", accent="#0A2E52"
          )}

          {law_box([
              ("5996 m. 23/1", "Gıda, katkı maddesi ve aroma vericiler Türk Gıda Kodeksi ve ilgili ürün tebliğlerindeki kriterlere uymak zorundadır."),
              ("TGK Katkı Maddeleri Yön. m. 5", "Katkı maddeleri yalnızca izin verilen gıdalarda ve belirlenen üst limitlerde kullanılabilir."),
              ("5996 m. 40/1-j", f"Kodeks ve katkı limitine aykırı üretim/arzda {p_40j} İPC uygulanır."),
              ("5996 m. 21/6 (40/1-e)", "Bakanlık tarafından insan, hayvan veya bitki sağlığı gerekçesiyle belirli ürün/bölgeler için getirilen geçici kısıtlama veya yasaklamalara aykırı hareket edilemez."),
              ("5996 m. 25/2 (40/1-m)", "Ulusal veya uluslararası Hızlı Uyarı Sistemi (RASFF) bildirimine istinaden Bakanlıkça verilen acil geri çağırma ve toplatma talimatlarına derhal uyulur."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 9 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • KODEKS & RASFF",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Türk Gıda Kodeksi (40/1-j) ve Yasaklar / RASFF",
        "hl_label": "40/1-j, e, m — 2026 TARİFESİ",
        "hl_val": f"{p_40j}",
        "bullets": [
            f"5996 m. 23/1 (40/1-j): TGK Katkı Maddeleri Yön. m. 5 (2023) ve 53 ürün tebliğine aykırı üretim/arzda {p_40j}.",
            f"5996 m. 21/6 (40/1-e): Bakanlık kısıtlama ve yasaklarına uymayanlara {p_40e} + el koyma.",
            f"5996 m. 25/2 (40/1-m): Hızlı Uyarı (RASFF) acil toplatma/geri çağırma tedbirine uymayanlara {p_40m}."
        ]
    })

    # SAYFA 8: BÖLÜM 1 — GERİ ÇEKME, BİLDİRİM, ACİL DURUM & İTHALAT/İHRACAT (40/1-f,g,h,n,o & 41/1-ı)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(10, 0)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(0, "Geri Çekme, Acil Durum & İthalat (40/1-f..o, 41/1-ı)")}

          {penalty_card(
              "Geri Çekme, Bildirim, İşbirliği ve Acil Durum İhlalleri", "40/1-f, g, h, n, o",
              "5996 m. 22/2-5 & 25–26", "Resmi Kontroller Yön.", "-",
              [{"label": "İşbirliği Yapmama (40/1-h)", "val": p_40h},
               {"label": "Geri Çekme / Bildirim / Acil (f, g, n, o)", "val": p_40f, "red": True}],
              elkoyma="EVET (Toplatma)", men="HAYIR", accent="#0A2E52"
          )}

          {penalty_card(
              "Kaçak / Uygunsuz İthal Ürünü Toplamama (İthalat–İhracat)", "41/1-ı",
              "5996 m. 34", "Bitkisel İthalat & Geri Dönen Yön.", "-",
              [{"label": "İthalatçı / İhracatçı / Sorumlu İşletme", "val": p_41i_ith, "red": True}],
              elkoyma="EVET (İmha / Mahrecine İade)", men="HAYIR", accent="#0A2E52"
          )}

          {law_box([
              ("5996 m. 22/2, 4, 5 (40/1-f, g, h)", "Güvenilir olmayan ürünü piyasadan geri çekmeyen ve Bakanlığa bildirmeyen (40/1-f), tüketiciyi bilgilendirmeyen/kayıt vermeyen (40/1-g) veya risk azaltma tedbirlerinde işbirliği yapmayan (40/1-h) işletmeciye İPC kesilir."),
              ("5996 m. 25–26 (40/1-n, o)", "Acil durum, kriz yönetimi veya ihtiyati tedbir kapsamında Bakanlıkça alınan kısıtlama ve toplatma kararlarına uymayanlara İPC ve el koyma uygulanır."),
              ("5996 m. 34 (41/1-ı — İthalat & İhracat)", "Ülkeye kaçak sokulan veya ithalat resmi kontrol şartlarına aykırı ürünleri piyasadan toplamayanlara İPC kesilir; ürünler masrafları sorumlusuna ait olmak üzere mahrecine iade veya imha edilir."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 10 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • GERİ ÇEKME & İTHALAT",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Geri Çekme, Acil Durum ve İthalat/İhracat",
        "hl_label": "40/1-f, g, h, n, o  &  41/1-ı — 2026 TARİFESİ",
        "hl_val": f"{p_40h}  |  {p_40f}",
        "bullets": [
            f"5996 m. 22/2, 4, 5: Ürünü geri çekmeme/bildirmeme (40/1-f) ve tüketiciyi bilgilendirmeme (40/1-g) {p_40f}; işbirliği yapmama (40/1-h) {p_40h}.",
            f"5996 m. 25–26 (40/1-n, o): Acil durum, kriz yönetimi ve ihtiyati tedbir kararlarına uymama {p_40no} + el koyma.",
            f"5996 m. 34 (41/1-ı): Kaçak veya uygunsuz ithal ürünü piyasadan toplamama {p_41i_ith} + mahrecine iade veya imha."
        ]
    })

    # SAYFA 9: BÖLÜM 2 — TAKLİT VE TAĞŞİŞ (40/1-l)
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(11, 1)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(1, "Taklit ve Tağşiş — %1 Ciro (40/1-l)")}

          {penalty_card(
              "Gıda veya Yemde Taklit / Tağşiş (Yıllık Gayri Safi Gelir × %1)", "40/1-l",
              "5996 m. 24/3", "Taklit–Tağşiş Yön. m. 5–7", "Et/Süt/Bal/Yağ",
              [{"label": "Üretici / İthalatçı Alt", "val": p_40l_ur_alt, "red": True},
               {"label": "İzlenebilirliksiz Per. Alt", "val": p_40l_pr_alt},
               {"label": "2026 Üst Sınır", "val": p_40l_ust, "red": True}],
              elkoyma="EVET (Mülkiyet Kamuya)", men="2. TEKRARDA ADLİ + MEN", accent="#8B1313"
          )}

          {law_box([
              ("5996 m. 24/3", "Ürünü şeklen başka ürüne benzetmek (taklit) veya hileli madde katmak/öz unsurunu eksiltmek (tağşiş) yasaktır."),
              ("Taklit–Tağşiş Yön. m. 5–7", "Kesinleşen taklit ve tağşiş tespitleri Bakanlıkça kamuoyuna ifşa edilir."),
              ("5996 m. 40/1-l", f"Ceza = önceki yıl gayrisafi geliri × %1 (Alt sınır: {p_40l_ur_alt}+)."),
              ("Tekerrür ve Kamuoyu İfşası", "3 yıl içinde 1. tekrarda alt ve üst sınır 2 katına çıkar; 2. tekrarda 1–5 yıl hapis + sektörden men uygulanır. Kesinleşen firmalar guvenilirgida.tarimorman.gov.tr'de ifşa edilir."),
              ("Başlıca Tebliğ İhlalleri", "Et Teb. m. 5 (tek tırnaklı/kanatlı/MAE karıştırma, kasapta hazır kıyma) • Peynir 2015/6 m. 5 (bitkisel yağ/nişasta) • Zeytinyağı 2017/26 m. 5 (tohum yağı) • Bal Teb. m. 5 (C4/şeker şurubu) • Çay/Baharat (Sudan/gıda boyası)."),
          ], "#8B1313")}
          <div class="page-foot">Bölüm 2 — 11 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 2 • TAKLİT & TAĞŞİŞ",
        "pill_rgb": (139, 19, 19),
        "slide_title": "Taklit ve Tağşiş (%1 Ciro) — 5996 m. 40/1-l",
        "hl_label": "40/1-l — 2026 CİRO SINIRLARI",
        "hl_val": f"{p_40l_pr_alt}  |  {p_40l_ur_alt}  –  {p_40l_ust}",
        "bullets": [
            f"5996 m. 24/3 & Taklit–Tağşiş Yön. m. 5–7: Önceki mali yıl gayri safi geliri × %1 (Üretici Alt: {p_40l_ur_alt}, Perakende Alt: {p_40l_pr_alt}, Üst: {p_40l_ust}).",
            "Et (tür tespiti/MAE), Peynir 2015/6 (bitkisel yağ), Zeytinyağı 2017/26 (tohum yağı), Bal (C4/şurup), Çay/Baharat (boya) en sık tağşiş kalemleridir.",
            "3 yılda 1. tekrarda sınırlar 2×; 2. tekrarda adli süreç + sektörden men; kesinleşen firmalar Güvenilir Gıda'da ilan edilir."
        ]
    })

    # SAYFA 10: BÖLÜM 2 — ETİKET–ANALİZ & YANILTICI TANITIM (40/1-k)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(12, 1)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(1, "Etiket ve Yanıltıcı Tanıtım (40/1-k)")}

          {penalty_card(
              "Etiket–Analiz Uyuşmazlığı & Yanıltıcı Reklam / Tanıtım", "40/1-k",
              "5996 m. 24/4", "TGK Etiket m. 7, 9", "Beslenme Beyan. m. 5",
              [{"label": "Etiket / Beyan Uyuşmazlığı", "val": p_40k_et},
               {"label": "Yanıltıcı Tanıtım / Reklam", "val": p_40k_tan, "red": True}],
              elkoyma="EVET (Etiket İhlalinde)", men="HAYIR", accent="#8B1313"
          )}

          {law_box([
              ("5996 m. 24/4 (40/1-k)", "Gıda ve yemin etiketlenmesi, tanıtımı, sunumu ve reklamı tüketiciyi yanıltıcı şekilde yapılamaz; gıdaya sahip olmadığı özellikler (hastalık tedavi/önleme iddiası vb.) atfedilemez."),
              ("TGK Etiketleme Yön. m. 7 & m. 9 (RG 26.01.2017)", "Ambalajda gıda adı, bileşenler listesi, alerjen vurgusu, net miktar, TETT/STT, işletme kayıt/onay numarası, menşe ülke ve beslenme bildirimi doğru ve okunaklı bulunmak zorundadır. Analiz sonucuyla çelişen beyan 40/1-k kapsamındadır."),
              ("TGK Beslenme Beyanları Yön. m. 5 (RG 20.04.2023)", "'Şekersiz, düşük yağlı, yüksek proteinli, lif kaynağı' gibi beslenme beyanları yalnızca yönetmelik ekindeki sayısal limitleri sağlayan ürünlerde kullanılabilir (Kılavuz: 2025/2)."),
          ], "#8B1313")}
          <div class="page-foot">Bölüm 2 — 12 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 2 • ETİKET & TANITIM",
        "pill_rgb": (139, 19, 19),
        "slide_title": "Etiket–Analiz Uyuşmazlığı ve Yanıltıcı Tanıtım",
        "hl_label": "40/1-k — 2026 TARİFESİ",
        "hl_val": f"{p_40k_et}  |  {p_40k_tan}",
        "bullets": [
            f"Etiket–Analiz Uyuşmazlığı (40/1-k): {p_40k_et} + ürünlere el koyma (TGK Etiketleme Yön. m. 7, 9).",
            f"Yanıltıcı Reklam / Sağlık Beyanı (40/1-k): {p_40k_tan} (TGK Beslenme Beyanları Yön. m. 5 & Kılavuz 2025/2).",
            "Alerjen, TETT/STT, menşe, kayıt/onay no ve bileşen beyanları analizle birebir uyuşmalıdır."
        ]
    })

    # SAYFA 11: BÖLÜM 3 — HİJYEN VE HACCP (41/1-a)
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(13, 2)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(2, "Hijyen ve HACCP (41/1-a)")}

          {penalty_card(
              "Genel ve Özel Hijyen Esaslarına Aykırı Faaliyet", "41/1-a",
              "5996 m. 29/2", "Gıda Hijyeni m. 5–6", "Kantin / Kızartma",
              [{"label": "Birincil Üretim", "val": p_41a_bir},
               {"label": "Perakende İşyeri", "val": p_41a_per},
               {"label": "Üretim / Depo / Toplu Tük.", "val": p_41a_ur, "red": True}],
              elkoyma="Gerekirse", men="AĞIR İHLALDE DURDURMA", accent="#0B4F71"
          )}

          {penalty_card(
              "HACCP İlkelerini Kurmama veya Uygulamama", "41/1-a (m. 29/3)",
              "5996 m. 29/3", "Gıda Hijyeni m. 7", "Yem Hijyeni",
              [{"label": "Üretim / Toplu Tüketim / Yem İşletmesi", "val": p_41a_haccp}],
              elkoyma="HAYIR", men="HAYIR", accent="#0B4F71"
          )}

          {law_box([
              ("5996 m. 29/2", "İşletmeci üretim, depolama ve satışın her aşamasında genel ve özel hijyen esaslarını sağlamak zorundadır."),
              ("Gıda Hijyeni Yön. m. 5–6", "Temizlik, içilebilir su, haşere mücadelesi, atık yönetimi ve soğuk zincir şarttır; ağır ihlalde faaliyet durdurulur."),
              ("5996 m. 41/1-a", f"Hijyen ihlalinde {p_41a_per}–{p_41a_ur} İPC uygulanır."),
              ("5996 m. 29/3", "Birincil üretim hariç tüm gıda ve yem işletmecileri HACCP ilkelerine dayalı prosedürleri uygulamak zorundadır."),
              ("Gıda Hijyeni Yön. m. 7", "HACCP kayıtları güncel tutulur ve resmi kontrolde ibraz edilir."),
              ("Özel Hijyen Yönetmelikleri", "Hayvansal Gıdalar Özel Hijyen m. 5 (et/süt soğuk zincir) • Okul Kantinleri Yön. m. 5–6 (yasaklı gıda ve hijyen eğitimi) • Kızartma Yağları Yön. m. 5 (%25 polar madde üst sınırı)."),
          ], "#0B4F71")}
          <div class="page-foot">Bölüm 3 — 13 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 3 • HİJYEN & HACCP",
        "pill_rgb": (11, 79, 113),
        "slide_title": "Hijyen Esasları ve HACCP — 5996 m. 41/1-a",
        "hl_label": "41/1-a — 2026 TARİFESİ",
        "hl_val": f"{p_41a_bir}  |  {p_41a_per}  |  {p_41a_ur}",
        "bullets": [
            f"5996 m. 29/2 (41/1-a): Birincil Üretim {p_41a_bir} • Perakende {p_41a_per} • Üretim/Depo/Toplu Tüketim {p_41a_ur} (Gıda Hijyeni Yön. m. 5–6).",
            f"5996 m. 29/3 (HACCP): Sistemi kurmama/uygulamama {p_41a_haccp} (Gıda Hijyeni Yön. m. 7 — birincil üretim hariç).",
            "Kantinlerde yasaklı gıda/eğitim (Okul Kantinleri m. 5–6) ve kızartma yağında %25 polar madde sınırı (m. 5) bu kapsamdadır."
        ]
    })

    # SAYFA 12: BÖLÜM 4 — ONAYSIZ (41/1-b) & KAYITSIZ (41/1-c) ÇALIŞMA
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(14, 3)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(3, "Onaysız ve Kayıtsız Çalışma (41/1-b, c)")}

          {penalty_card(
              "İşletme Onay Belgesi Almadan Faaliyet Gösterme", "41/1-b",
              "5996 m. 30/1", "Kayıt–Onay m. 5, 7", "Ek-1 Onay Listesi",
              [{"label": "Onaysız Depo / Satış", "val": p_41b_dep},
               {"label": "Onaysız Üretim / Kesimhane", "val": p_41b_ur, "red": True}],
              elkoyma="EVET (Mülkiyet Kamuya)", men="FAALİYET DURDURMA", accent="#9A3412"
          )}

          {penalty_card(
              "İşletme Kayıt Belgesi Almadan Faaliyet Gösterme", "41/1-c",
              "5996 m. 30/1", "Kayıt–Onay m. 5, 6", "-",
              [{"label": "Perakende / Toplu Tüketim", "val": p_41c_per},
               {"label": "Üretim İşyeri", "val": p_41c_ur}],
              elkoyma="HAYIR", men="HAYIR", accent="#9A3412"
          )}

          {law_box([
              ("5996 m. 30/1 (Onay)", "Kesimhane, et/süt/yumurta/su ürünleri işleme, soğuk depo ve yem fabrikaları Onay Belgesi almadan çalışamaz."),
              ("Kayıt–Onay Yön. m. 5, 7", "Önce 3 ay Şartlı Onay, HACCP doğrulanınca Kesin Onay verilir."),
              ("5996 m. 41/1-b", f"Onaysız çalışmada {p_41b_ur} İPC + faaliyet durdurma + el koyma uygulanır."),
              ("Kayda Tabi İşletmeler (5996 m. 30/1 & Kayıt–Onay Yön. m. 5, 6)", "Onay kapsamı dışındaki tüm market, bakkal, kasap, manav, fırın, pastane, lokanta, restoran, kafe, kantin, yemekhane, depo ve bitkisel üretim/paketleme yerleri İl/İlçe Müdürlüğünden İşletme Kayıt Belgesi almadan çalışamaz."),
          ], "#9A3412")}
          <div class="page-foot">Bölüm 4 — 14 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 4 • ONAY & KAYIT",
        "pill_rgb": (154, 52, 18),
        "slide_title": "Onaysız (41/1-b) ve Kayıtsız (41/1-c) Çalışma",
        "hl_label": "41/1-b & c — 2026 TARİFESİ",
        "hl_val": f"{p_41c_per}  |  {p_41c_ur}  |  {p_41b_ur}",
        "bullets": [
            f"Onaya Tabi Tesisler (m. 30/1, Kayıt–Onay m. 5, 7): Kesimhane, et/süt işleme, soğuk hava deposu, yem fabrikası — Onaysız Üretim {p_41b_ur}, Depo/Satış {p_41b_dep} + Faaliyet Durdurma + El Koyma.",
            f"Kayda Tabi İşletmeler (m. 30/1, Kayıt–Onay m. 5, 6): Market, kasap, fırın, lokanta, kafe, kantin — Kayıtsız Perakende {p_41c_per}, Üretim {p_41c_ur}.",
            "Onaysız üretilen hayvansal gıdalar hiçbir şekilde piyasaya arz edilemez."
        ]
    })

    # SAYFA 13: BÖLÜM 4 — KONTROLÜ ENGELLEME (41/1-ç) & EVRAKTA SAHTECİLİK (42/1)
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(15, 3)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(3, "Kontrol Engelleme ve Sahtecilik (41/1-ç, 42/1)")}

          {penalty_card(
              "Resmi Kontrolü Engelleme / Numune Aldırmama", "41/1-ç",
              "5996 m. 31/3", "Resmi Kontroller m. 5", "-",
              [{"label": "Tüm Gıda ve Yem İşletmeleri", "val": p_41c_eng}],
              elkoyma="HAYIR", men="SUÇSA SAVCILIK", accent="#9A3412"
          )}

          {penalty_card(
              "Resmi Evrakta / Analiz Raporunda Tahrifat veya Sahtecilik", "42/1",
              "5996 m. 42/1", "Resmi Kontroller Yön.", "Lab. Talimatı 2025",
              [{"label": "Tüm İşletme ve İlgililer", "val": "İşlem Durdurma + Savcılık", "red": True}],
              elkoyma="İşlem Durdurma", men="SAVCILIK SUÇ DUYURUSU", accent="#9A3412"
          )}

          {law_box([
              ("5996 m. 31/3 & Resmi Kontroller Yön. m. 5 (41/1-ç)", "İşletmeci; resmi kontrollerin habersiz yapılmasını kabul etmek, bina, depo, nakliye aracı, yazılı ve bilgisayar kayıtlarına erişim sağlamak, ücretsiz numune vermek ve her türlü kolaylığı göstermek zorundadır. Engelleme halinde kolluk kuvveti desteği istenir; fiil suç oluşturuyorsa (tehdit/hakaret/direnme) ayrıca Savcılığa bildirilir."),
              ("5996 m. 42/1 (Evrakta Sahtecilik)", "Bakanlıkça istenen resmi belgelerde, sağlık sertifikasında, onay/kayıt belgesinde veya laboratuvar analiz raporunda tahrifat/sahtecilik yaparak kurumu yanılttığı tespit edilenlerin işlemleri durdurulur, belgeleri iptal edilir ve Cumhuriyet Savcılığına suç duyurusunda bulunulur."),
          ], "#9A3412")}
          <div class="page-foot">Bölüm 4 — 15 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 4 • RESMİ KONTROL",
        "pill_rgb": (154, 52, 18),
        "slide_title": "Kontrol Engelleme (41/1-ç) ve Sahtecilik (42/1)",
        "hl_label": "41/1-ç (İPC)  &  42/1 (SAVCILIK)",
        "hl_val": f"{p_41c_eng}  |  Savcılık",
        "bullets": [
            f"5996 m. 31/3 & Resmi Kontroller Yön. m. 5 (41/1-ç): Ücretsiz numune, depo/araç/bilgisayar kaydı erişimi ve denetim kolaylığı zorunludur; aksinde {p_41c_eng} + kolluk desteği.",
            "Fiil görevliye direnme/tehdit/hakaret oluşturuyorsa ayrıca Cumhuriyet Savcılığına suç duyurusu yapılır.",
            "5996 m. 42/1: Resmi belge, sertifika veya analiz raporunda tahrifat/sahtecilikte işlemler durdurulur ve Savcılığa bildirilir."
        ]
    })

    # SAYFA 14: BÖLÜM 5 — STT / BOZULMUŞ ÜRÜN (41/1-d) & KAREKOD (41/1-e)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(16, 4)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(4, "STT Geçmiş Ürün ve Karekod (41/1-d, e)")}

          {penalty_card(
              "Bozulmuş, Kokuşmuş, Ambalajı Hasarlı veya STT Geçmiş Ürün", "41/1-d",
              "5996 m. 31/6", "Resmi Kontroller m. 33", "TGK Etiketleme",
              [{"label": "Perakende / Depo / Toplu Tüketim", "val": p_41d_stt, "red": True}],
              elkoyma="EVET (Mülkiyet Kamuya + İmha)", men="HAYIR", accent="#064E3B"
          )}

          {penalty_card(
              "Gıda İşletmesi Karekodunu Görünür Yerde Bulundurmama", "41/1-e",
              "5996 m. 31/6", "Resmi Kontroller Yön.", "GKGM Karekod",
              [{"label": "Satış ve Toplu Tüketim İşletmeleri", "val": p_41e_qr}],
              elkoyma="HAYIR", men="HAYIR", accent="#064E3B"
          )}

          {law_box([
              ("5996 m. 31/6 & Resmi Kontroller Yön. m. 33 (41/1-d)", "Resmi kontrolde bozulduğu, kokuştuğu, ambalajının hasar gördüğü veya Son Tüketim Tarihi (STT) geçtiği tespit edilen ürünler satış reyonunda ya da depoda bulundurulamaz. Ürünlere el konularak yediemin/imha tutanağı düzenlenir; tutanakta ürün adı, miktarı, parti/lot no ve STT eksiksiz yazılır."),
              ("Gıda İşletmesi Karekodu (41/1-e)", "Market, bakkal, kasap, manav, fırın, pastane, lokanta, restoran, kafe ve kantinlerde Bakanlıkça üretilen Gıda İşletmesi Karekodu tüketicinin kolayca görebileceği ve okutabileceği yerde bulundurulmak zorundadır."),
          ], "#064E3B")}
          <div class="page-foot">Bölüm 5 — 16 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 5 • STT & KAREKOD",
        "pill_rgb": (6, 78, 59),
        "slide_title": "STT Geçmiş Ürün (41/1-d) ve Karekod (41/1-e)",
        "hl_label": "41/1-d  &  41/1-e — 2026 TARİFESİ",
        "hl_val": f"{p_41d_stt}",
        "bullets": [
            f"5996 m. 31/6 & Resmi Kontroller m. 33 (41/1-d): Bozulmuş, ambalajı hasarlı veya STT geçmiş üründe {p_41d_stt} + el koyma, mülkiyetin kamuya geçirilmesi ve imha.",
            "El koyma tutanağında ürün adı, miktarı, parti/lot numarası, STT ve yediemin/imha bilgileri mutlaka yer almalıdır.",
            f"Gıda İşletmesi Karekodu (41/1-e): Satış ve toplu tüketim yerlerinde karekod bulundurmama {p_41e_qr}."
        ]
    })

    # SAYFA 15: BÖLÜM 5 — İZLENEBİLİRLİK (40/1-ğ) & ÜRÜN TEBLİĞLERİ KONTROLÜ
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(17, 4)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(4, "İzlenebilirlik ve Ürün Tebliğleri (40/1-ğ)")}

          {penalty_card(
              "İzlenebilirlik (1 Adım Geri – 1 Adım İleri) Kayıt Eksikliği", "40/1-ğ",
              "5996 m. 24/2", "Resmi Kontroller Yön.", "-",
              [{"label": "Üretim / Perakende / Yem İşletmesi", "val": p_40g_izl}],
              elkoyma="HAYIR", men="HAYIR", accent="#064E3B"
          )}

          {law_box([
              ("5996 m. 24/2 (40/1-ğ — İzlenebilirlik)", "Her gıda ve yem işletmecisi, ürün veya hammaddeyi kimden aldığını (1 adım geri) ve perakende hariç kime sattığını (1 adım ileri) fatura, sevk irsaliyesi ve parti/lot kayıtlarıyla belgelemek ve denetimde ibraz etmek zorundadır."),
              ("Yumurta Tebliği (2014/55) & Ekmek Tebliği (2012/2)", "A sınıfı yumurtalarda yetiştirme metodu kodu (0–3) ve işletme numarası damgalı olmalı, yumurtlama tarihinden itibaren en geç 28 günde tüketiciye ulaşmalıdır. Ambalajsız ekmek sadece hijyen dolabında, eldiven/maşa ile satılabilir."),
              ("Enerji İçecekleri (2017/4) & Tahin (2015/27)", "Enerji içeceklerinde toplam kafein 150 mg/L'yi aşamaz, 18 yaş altına satılamaz ve spor içeceği gibi tanıtılamaz. Tahine susam yağı dışında başka bitkisel yağ karıştırılamaz."),
          ], "#064E3B")}
          <div class="page-foot">Bölüm 5 — 17 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 5 • İZLENEBİLİRLİK",
        "pill_rgb": (6, 78, 59),
        "slide_title": "İzlenebilirlik (40/1-ğ) ve Ürün Tebliğleri",
        "hl_label": "40/1-ğ — 2026 TARİFESİ",
        "hl_val": f"{p_40g_izl}",
        "bullets": [
            f"5996 m. 24/2 (40/1-ğ): Tedarikçi ve alıcı (1 adım geri–ileri) fatura, irsaliye ve parti/lot kayıtlarını ibraz etmeme {p_40g_izl}.",
            "Yumurta 2014/55: Yetiştirme kodu + işletme no damgası ve 28 gün raf ömrü • Ekmek 2012/2: Hijyen dolabı ve maşa/eldiven.",
            "Enerji İçeceği 2017/4: 150 mg/L kafein sınırı ve 18 yaş altı satış yasağı • Tahin 2015/27: Yabancı yağ yasağı."
        ]
    })

    # SAYFA 16: BÖLÜM 6 — ALKOL & TÜTÜN SATIŞ / SUNUM (4733 SK)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(18, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(5, "Alkol ve Tütün Satış / Sunum (4733 SK)")}

          {penalty_card(
              "TADAB Satış Belgesiz Alkol / Tütün Satışı & İnternet Satışı", "4733 m. 8/5-g, k",
              "4733 m. 8/5-g, k", "Satış ve Sunum Yön.", "TADAB 2026",
              [{"label": "Belgesiz Satış / Depo (8/5-g)", "val": f"{p_4733_bel} +", "red": True},
               {"label": "İnternet / Posta Satışı (8/5-k)", "val": f"{p_4733_int} +", "red": True}],
              elkoyma="EVET (Mülkiyet Kamuya)", men="İTİRAZ: İDARE MAHKEMESİ", accent="#115E59"
          )}

          {penalty_card(
              "Belgesiz Nargile Sunumu / Açık Tütün ve Makaron Satışı", "4733 m. 8/5-ı",
              "4733 m. 8/5-ı", "Satış ve Sunum Yön.", "TADAB 2026",
              [{"label": "Kafe / Restoran / Tütün Satış Yeri", "val": p_4733_nar, "red": True}],
              elkoyma="EVET (Nargile & Ürünler)", men="İTİRAZ: İDARE MAHKEMESİ", accent="#115E59"
          )}

          {law_box([
              ("4733 m. 8/5-g (Belgesiz Satış)", "TADAB satış belgesi olmadan tütün mamulü, alkol veya alkollü içki satan/depolayanlara 302.484 TL – 15.129.934 TL İPC kesilir ve ürünlerin mülkiyeti kamuya geçirilir."),
              ("4733 m. 8/5-k & 8/5-ı", "İnternet, telefon, faks veya posta yoluyla alkol/tütün satışı 605.070 – 3.025.926 TL; Nargilelik Tütün Mamulü Sunum Uygunluk Belgesi olmadan nargile sunumu veya açık tütün/makaron satışı 302.484 TL + el koyma yaptırımına tabidir."),
              ("İtiraz Mercii Farkı", "4733 SK cezalarına itiraz Sulh Ceza Hâkimliğine değil, 15 gün içinde İdare Mahkemesine yapılır."),
          ], "#115E59")}
          <div class="page-foot">Bölüm 6 — 18 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 6 • ALKOL & TÜTÜN (4733)",
        "pill_rgb": (17, 94, 89),
        "slide_title": "Alkol ve Tütün Satış / Sunum — 4733 SK",
        "hl_label": "4733 SK m. 8/5 — 2026 TADAB TARİFESİ",
        "hl_val": f"{p_4733_bel}  |  {p_4733_int}",
        "bullets": [
            f"Belgesiz Alkol/Tütün Satışı (8/5-g): {p_4733_bel} – 15.129.934 TL + el koyma • İnternet/Posta Satışı (8/5-k): {p_4733_int} – 3.025.926 TL.",
            f"Belgesiz Nargile Sunumu / Açık Tütün–Makaron (8/5-ı): {p_4733_nar} + nargile ve ürünlere el koyma.",
            "Önemli Usul Farkı: 4733 SK kapsamındaki İPC'lere itiraz 15 gün içinde İdare Mahkemesine yapılır."
        ]
    })

    # SAYFA 17: BÖLÜM 6 — GECE ALKOL SATIŞI, REKLAM & 18 YAŞ ALTI (4250 & 4207 SK)
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(19, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(5, "Gece Satış, Reklam & 18 Yaş Altı (4250 & 4207 SK)")}

          {penalty_card(
              "22:00 – 06:00 Saatleri Arasında Perakende Alkol Satışı", "4250 m. 6/5 & m. 7",
              "4250 m. 6/5, 7", "Satış ve Sunum Yön.", "TADAB 2026",
              [{"label": "Alt Sınır", "val": p_4250_gec, "red": True},
               {"label": "Üst Sınır", "val": "3.034.170 TL", "red": True}],
              elkoyma="HAYIR", men="İTİRAZ: SULH CEZA (15 GÜN)", accent="#115E59"
          )}

          {penalty_card(
              "Alkol Reklamı / Promosyonu & 18 Yaş Altına Satış / Sunum", "4250 m. 6 & 4207 SK",
              "4250 m. 6 • 4207 SK", "TCK m. 194", "TADAB 2026",
              [{"label": "Reklam / Promosyon", "val": f"{p_4250_rek} +"},
               {"label": "18 Yaş Altı Satış", "val": "İPC + TCK m. 194", "red": True}],
              elkoyma="HAYIR", men="SAVCILIK (18 YAŞ ALTI)", accent="#115E59"
          )}

          {law_box([
              ("4250 m. 6/5 & m. 7 (Gece Satış Yasağı)", "Perakende alkollü içki satışı (tekel, market, büfe) saat 22:00 ile 06:00 arasında kesinlikle yasaktır. Aykırılıkta 616.308 – 3.034.170 TL İPC uygulanır (itiraz 15 gün Sulh Ceza Hâkimliği)."),
              ("4250 m. 6/1–3 (Reklam, Promosyon ve Mesafe)", "Alkollü içkilerin her türlü reklamı, kampanyası, promosyonu ve ücretsiz dağıtımı yasaktır (103.207 – 4.130.222 TL). Okul ve ibadethanelere 100 m mesafe şartı aranır."),
              ("4250 m. 6 & 4207 SK (18 Yaş Altı)", "18 yaşını doldurmamış kişilere alkollü içki, tütün mamulü veya nargile satılamaz ve sunulamaz; İPC yanında TCK m. 194 (sağlık için tehlikeli madde temini) uyarınca Savcılığa bildirilir."),
          ], "#115E59")}
          <div class="page-foot">Bölüm 6 — 19 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 6 • 4250 & 4207 SK",
        "pill_rgb": (17, 94, 89),
        "slide_title": "Gece Alkol Satışı, Reklam ve 18 Yaş Altı — 4250 SK",
        "hl_label": "4250 SK m. 6 & 7 — 2026 TARİFESİ",
        "hl_val": f"{p_4250_rek}  |  {p_4250_gec}",
        "bullets": [
            f"22:00–06:00 Perakende Alkol Satışı (4250 m. 6/5): {p_4250_gec} – 3.034.170 TL (İtiraz: 15 gün Sulh Ceza Hâkimliği).",
            f"Alkol Reklamı / Promosyonu (4250 m. 6): {p_4250_rek} – 4.130.222 TL; okul/ibadethane 100 m mesafe şartı.",
            "18 Yaş Altı Alkol/Tütün/Nargile Satışı (4250 & 4207 SK): İPC + TCK m. 194 kapsamında Cumhuriyet Savcılığı."
        ]
    })

    # SAYFA 18: BÖLÜM 6 — BİYOGÜVENLİK / GDO (5977 SK) & ORGANİK TARIM (5262 SK)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(20, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(5, "Biyogüvenlik / GDO (5977) & Organik Tarım (5262)")}

          {penalty_card(
              "İzinsiz GDO İthalatı / Üretimi ve Etiket–İzlenebilirlik İhlali", "5977 m. 15",
              "5977 m. 5, 15", "GDO Yönetmeliği", "-",
              [{"label": "Onaysız GDO (Adli)", "val": "5–12 Yıl Hapis", "red": True},
               {"label": "Etiket / Kayıt İhlali", "val": "YDO'lu İPC + İmha"}],
              elkoyma="EVET (İmha / İade)", men="SAVCILIK SUÇ DUYURUSU", accent="#115E59"
          )}

          {penalty_card(
              "Sertifikasız Ürünü 'Organik' Adıyla Satma / Etiketleme", "5262 m. 12",
              "5262 m. 12", "Organik Tarım Yön.", "-",
              [{"label": "Üretim / Perakende / Semt Pazarı", "val": p_5262_org, "red": True}],
              elkoyma="EVET (Toplatma)", men="YETKİ İPTALİ", accent="#115E59"
          )}

          {law_box([
              ("5977 m. 5 & m. 15 (Biyogüvenlik / GDO)", "Bakanlık onayı olmayan GDO ve ürünlerinin ithalatı, üretimi, gıda veya yemde kullanılması ile bebek mamalarında GDO bulunması kesinlikle yasaktır (5–12 yıl hapis + 10.000 güne kadar adli para cezası). Onaylı yemlik GDO'da etiket/izlenebilirlik/bulaşma ihlalinde İPC kesilir."),
              ("5262 m. 12 (Organik Tarım) & 6769 SK (Coğrafi İşaret)", "Geçerli Organik Tarım Sertifikası olmayan ürünü 'organik/ekolojik/biyolojik' adıyla satanlara 132.108 TL İPC + toplatma uygulanır. Tescilli coğrafi işaretli ürünleri (Sinop mantısı, kestane balı vb.) şartnamesine aykırı üreten/satanlara 6769 SK & 5996 m. 40/1-k/l kapsamında işlem yapılır."),
          ], "#115E59")}
          <div class="page-foot">Bölüm 6 — 20 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 6 • GDO & ORGANİK",
        "pill_rgb": (17, 94, 89),
        "slide_title": "Biyogüvenlik / GDO (5977) ve Organik Tarım (5262)",
        "hl_label": "5977 SK m. 15  &  5262 SK m. 12",
        "hl_val": f"5–12 Yıl Hapis  |  {p_5262_org}",
        "bullets": [
            "5977 m. 15 (GDO): Onaysız GDO ithalatı/üretimi/kullanımı ve bebek mamalarında GDO tespitinde 5–12 yıl hapis + 10.000 güne kadar adli para + imha/iade.",
            "Onaylı GDO yemlerde etiketleme, izlenebilirlik ve bildirim ihlallerinde YDO'lu İPC uygulanır.",
            f"5262 m. 12 (Organik): Sertifikasız ürünü 'organik/ekolojik/biyolojik' adıyla satma/etiketleme {p_5262_org} + toplatma."
        ]
    })

    # =========================================================================
    # SEKTÖR BAZLI SAHA DENETİM REHBERLERİ (SAYFA 21–29)
    # =========================================================================
    def sector_page(page_num, title, subtitle, rows, note_text, slide_title, hl_label, hl_val, bullets, accent="#1E3A8A"):
        side_cls = "p-odd" if page_num % 2 == 1 else "p-even"
        tab_cls = "thumb-right" if page_num % 2 == 1 else "thumb-left"
        rows_html = "".join(
            f'<tr><td><b>{k}</b></td><td>{d}</td><td class="c-m">{m}</td></tr>'
            for k, d, m in rows
        )
        return {
            "html": f"""
            <section class="page inner-page {side_cls}">
              <div class="thumb-tab {tab_cls}" style="background:{accent}; top:54mm;">SAHA • {page_num - 20}</div>
              <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
              <div class="sec-band" style="background:{accent}"><span class="sec-band-badge">SAHA {page_num - 20}</span><div class="sec-band-title">{title}</div></div>
              <div class="sub-strip">{subtitle}</div>
              <table class="chk-tbl">
                <thead><tr><th style="width:28%">Kontrol Noktası</th><th style="width:48%">Aranan Şart / Saha Tespiti</th><th style="width:24%">İhlal / 2026 İPC</th></tr></thead>
                <tbody>{rows_html}</tbody>
              </table>
              <div class="mini-note">{note_text}</div>
              <div class="page-foot">Saha Rehberi — {page_num} —</div>
            </section>
            """,
            "pill_text": f"SAHA REHBERİ • {page_num - 20} / 9",
            "pill_rgb": (30, 58, 138),
            "slide_title": slide_title,
            "hl_label": hl_label,
            "hl_val": hl_val,
            "bullets": bullets,
        }

    # SAYFA 21: SÜT VE SÜT ÜRÜNLERİ İMALATHANELERİ / MANDIRALAR / SÜT TOPLAMA
    pages.append(sector_page(
        21,
        "Süt ve Süt Ürünleri / Mandıralar / Süt Toplama",
        "Hayvansal Gıdalar Özel Hijyen Yön. • Çiğ Süt, Peynir (2015/6), Tereyağı & Fermente Süt Teb.",
        [
            ("İşletme Onay Belgesi", "Süt işleme/mandıra/toplama merkezi onaysız çalışamaz; tanımlama işareti (TR-57-...) şarttır.", f"41/1-b<br/>{p_41b_ur} + Durd."),
            ("Ek-1 Teknik Personel", "Süt ve süt ürünleri işleyen tesislerde Gıda/Ziraat Müh. veya Veteriner Hekim zorunlu.", f"40/1-ı<br/>{p_40i}"),
            ("Çiğ Süt Soğuk Zincir", "Çiğ süt soğutma tankında ≤ +4°C (günlük alımda ≤ +6°C), nakilde ≤ +10°C korunmalı.", f"41/1-a<br/>{p_41a_ur}"),
            ("Pastörizasyon & HACCP", "Sıcaklık-süre kayıtları (72°C/15 sn), fosfataz kontrolü ve HACCP kayıtları denetlenir.", f"41/1-a<br/>{p_41a_haccp}"),
            ("Antibiyotik / Somatik", "Çiğ sütte antibiyotik kalıntısı, aflatoksin M1, su katma veya somatik hücre aşımı.", f"40/1-d<br/>{p_40d_ur}"),
            ("Bitkisel Yağ / Nişasta", "Peynir, tereyağı, yoğurt, dondurmada bitkisel yağ (palm/margarin), nişasta veya jelatin tağşişi.", f"40/1-l (%1 Ciro)<br/>{p_40l_ur_alt}+"),
            ("İzlenebilirlik", "Müstahsil makbuzu, süt toplama defteri, parti/lot ve sevk irsaliyeleri ibraz edilir.", f"40/1-ğ<br/>{p_40g_izl}"),
        ],
        f"<strong>İlgili Mevzuat:</strong> Özel Hijyen Yön. • Çiğ Süt, Peynir (2015/6) &amp; Tereyağı Teb.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + Ağır ihlalde Mühürleme + İPC Kararı (7201 SK).<br/><strong>41/1-b:</strong> Onay Belgesi almadan süt/mandıra işletme ({p_41b_ur})<br/><strong>40/1-ı:</strong> Zorunlu teknik personel (Ek-1) çalıştırmama ({p_40i})<br/><strong>41/1-a:</strong> Çiğ süt/hijyen ({p_41a_ur}) • HACCP/kayıt ({p_41a_haccp})<br/><strong>40/1-d:</strong> Antibiyotik/Aflatoksin M1 kalıntısı ({p_40d_ur})<br/><strong>40/1-l:</strong> Bitkisel yağ/nişasta tağşişi (%1 Ciro, Alt {p_40l_ur_alt}+) + İfşa",
        "Süt, Mandıra ve Süt Toplama Merkezleri Denetimi",
        "ONAY • SOĞUK ZİNCİR • TAĞŞİŞ",
        f"{p_41a_ur}  |  {p_41b_ur}  |  %1 Ciro",
        [
            f"Onay Belgesi (41/1-b: {p_41b_ur} + Durdurma) ve Ek-1 Teknik Personel (40/1-ı: {p_40i}) ilk kontrol noktasıdır.",
            "Çiğ süt ≤ +4°C/+6°C soğuk zincir, pastörizasyon (72°C/15 sn) kayıtları, antibiyotik ve Aflatoksin M1 limitleri kontrol edilir.",
            f"Peynir/tereyağı/yoğurtta bitkisel yağ veya nişasta tespiti 40/1-l (%1 ciro, Alt: {p_40l_ur_alt}) + el koyma + kamuoyu ifşasıdır."
        ]
    ))

    # SAYFA 22: KASAP, ET İŞLEME, KESİMHANE, KANATLI & BALIK/SU ÜRÜNLERİ
    pages.append(sector_page(
        22,
        "Kasap, Et İşleme, Kesimhane & Balık / Su Ürünleri",
        "Hayvansal Gıdalar Özel Hijyen Yön. • Et Tebliği (2019/1) • Su Ürünleri Hijyen & Etiketleme",
        [
            ("Onay / Kayıt Ayrımı", "Kesimhane, parçalama, et/balık işleme → Onay (41/1-b); Kasap/balıkçı perakende → Kayıt (41/1-c).", f"41/1-b/c<br/>{p_41c_per}–{p_41b_ur}"),
            ("Hazır Kıyma Yasağı", "Kasaplarda önceden çekilmiş/bekletilmiş kıyma bulundurulamaz; müşteri talebinde anlık çekilir.", f"40/1-j<br/>{p_40j}"),
            ("Sağlık İşareti & Fatura", "Karkas/etlerde kesimhane sağlık damgası ve veteriner sağlık raporu / fatura şarttır.", f"40/1-ğ<br/>{p_40g_izl}"),
            ("Tür Tespiti & MAE", "Kırmızı ette tek tırnaklı/domuz/kanatlı, sucuk/köftede sakatat/MAE veya soya tağşişi.", f"40/1-l (%1 Ciro)<br/>{p_40l_ur_alt}+"),
            ("Soğuk Zincir", "Kırmızı et ≤ +7°C, kanatlı ≤ +4°C, sakatat ≤ +3°C, kıyma ≤ +2°C, taze balık 0°C/+2°C (buzlu).", f"41/1-a<br/>{p_41a_per} / {p_41a_ur}"),
            ("Balık / Su Ürünleri", "Çözdürülmüş ürün 'taze' satılamaz; parazit/histamin/ağır metal ve kokuşma kontrol edilir.", f"41/1-d / 40/1-k<br/>{p_41d_stt} / {p_40k_et}"),
            ("Bozulmuş / Kaçak Et", "Kokuşmuş, rengi değişmiş veya menşei belirsiz et/balığa derhal el konulup imha edilir.", f"41/1-d / 40/1-a<br/>{p_41d_stt} / Adli"),
        ],
        f"<strong>İlgili Mevzuat:</strong> Özel Hijyen Yön. • Et Teb. (2019/1) • Su Ürünleri.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + El Koyma/İmha Tutanağı + İPC Kararı (7201 SK).<br/><strong>41/1-b,c:</strong> Onaysız kesimhane ({p_41b_ur}) / Kayıtsız kasap-balıkçı ({p_41c_per})<br/><strong>40/1-j:</strong> Hazır kıyma ve et kodeksi aykırılığı ({p_40j})<br/><strong>40/1-ğ:</strong> Sağlık damgası ve fatura/izlenebilirlik eksikliği ({p_40g_izl})<br/><strong>40/1-l:</strong> Tür karıştırma/MAE tağşişi (%1 Ciro, Alt {p_40l_ur_alt}+)<br/><strong>41/1-a:</strong> Soğuk zincir/hijyen (Perakende {p_41a_per} / Üretim {p_41a_ur})<br/><strong>41/1-d:</strong> Kokuşmuş/bozulmuş et-balık ({p_41d_stt}) + El Koyma",
        "Kasap, Et İşleme, Kesimhane ve Balık Satış Denetimi",
        "HAZIR KIYMA • SAĞLIK DAMGASI • TÜR TAĞŞİŞİ",
        f"{p_40j}  |  {p_41b_ur}  |  %1 Ciro",
        [
            f"Kasapta hazır kıyma (40/1-j: {p_40j}), kesimhane sağlık damgası/fatura (40/1-ğ: {p_40g_izl}) ve soğuk zincir (+2°C/+4°C/+7°C) kontrol edilir.",
            f"Et/sucuk/dönerde tür karıştırma veya MAE tespiti 40/1-l (%1 ciro, Alt: {p_40l_ur_alt}) + el koyma + ifşa yaptırımına tabidir.",
            f"Taze balıkta 0/+2°C buzlama ve 'çözdürülmüş' beyanı aranır; kokuşmuş/menşesiz ürüne derhal el konulur (41/1-d: {p_41d_stt})."
        ]
    ))

    # SAYFA 23: GIDA İMALATHANELERİ (YAĞ, BAL, TAHİN, SALÇA, TATLI, BAHARAT, İÇECEK)
    pages.append(sector_page(
        23,
        "Gıda İmalathaneleri (Yağ, Bal, Tatlı, Baharat, İçecek)",
        "TGK Ürün Tebliğleri • Kayıt–Onay Yön. • Ek-1 Personel • Taklit/Tağşiş & Bulaşanlar",
        [
            ("Zeytinyağı & Sıvı Yağ", "Zeytinyağına tohum yağı (ayçiçek/kanola/pirina) karıştırma; asitlik, peroksit, UV kriteri.", f"40/1-l / 40/1-j<br/>{p_40l_ur_alt}+ / {p_40j}"),
            ("Bal & Arı Ürünleri", "C4 şeker şurubu, fruktoz/glukoz, prolin, diastaz, HMF, kalıntı ve yapay bal kontrolü.", f"40/1-l<br/>{p_40l_ur_alt}+"),
            ("Tahin / Helva / Pekmez", "Tahine yabancı bitkisel yağ, pekmeze glukoz şurubu veya şeker ilavesi, aflatoksin.", f"40/1-l / 40/1-d<br/>{p_40l_ur_alt}+ / {p_40d_ur}"),
            ("Salça / Konserve / Turşu", "Brix/kuru madde, izin verilmeyen koruyucu (sodyum benzoat/sorbat), bombajlı kutu.", f"40/1-j / 40/1-a<br/>{p_40j} / Adli"),
            ("Baklava / Tatlı / Çikolata", "Fıstık yerine bezelye/yer fıstığı/boya, tereyağı yerine margarin, ilaç etken maddesi (sildenafil).", f"40/1-l / 40/1-a<br/>%1 Ciro / Hapis"),
            ("Baharat / Çay / Kahve", "Sudan boyası/gıda boyası, yabancı bitki, aflatoksin/okratoksin, ağır metal.", f"40/1-a / 40/1-l<br/>Adli / %1 Ciro"),
            ("Ek-1 & Kayıt / HACCP", "30 HP üstü veya 10+ çalışanlı imalathanede Ek-1 personel, Kayıt Belgesi ve HACCP şart.", f"40/1-ı / 41/1-a,c<br/>{p_40i} / {p_41c_ur}"),
        ],
        f"<strong>İlgili Mevzuat:</strong> TGK Ürün Tebliğleri • Kayıt–Onay Yön. • 5996 SK.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + İPC Kararı (7201 SK) + Yasaklı boya/ilaçta Savcılık Suç Duyurusu.<br/><strong>40/1-l:</strong> Taklit/tağşiş — hileli madde katma (%1 Ciro, Alt {p_40l_ur_alt}+) + İfşa<br/><strong>40/1-d:</strong> Pestisit, aflatoksin veya ağır metal kalıntısı ({p_40d_ur})<br/><strong>40/1-j:</strong> Türk Gıda Kodeksi ve katkı limitine aykırılık ({p_40j})<br/><strong>40/1-a:</strong> Sağlığa zararlı gıda/boya/ilaç etkeni (1–5 Yıl Hapis)<br/><strong>40/1-ı:</strong> Zorunlu teknik personel (Ek-1) çalıştırmama ({p_40i})",
        "Gıda İmalathaneleri Saha Denetim Rehberi",
        "YAĞ • BAL • TAHİN • TATLI • BAHARAT • SALÇA",
        f"{p_40j}  |  {p_40l_ur_alt}+  |  Adli",
        [
            "Zeytinyağında tohum yağı, balda C4/şurup, tahinde yabancı yağ, baklavada fıstık/tereyağı hilesi ve baharatta boya öncelikli tağşiş alanlarıdır.",
            "Çikolata/macun/içeceklerde ilaç etken maddesi (sildenafil/sibutramin) veya Sudan boyası tespitinde 40/1-a (1–5 yıl hapis + Savcılık) uygulanır.",
            f"30 HP üzeri veya 10+ çalışanlı tüm gıda imalathanelerinde Ek-1 personel (40/1-ı: {p_40i}) ve HACCP (41/1-a: {p_41a_haccp}) zorunludur."
        ]
    ))

    # SAYFA 24: FIRIN, PASTANE VE UNLU MAMULLER
    pages.append(sector_page(
        24,
        "Fırın, Pastane ve Unlu Mamuller Denetimi",
        "TGK Ekmek Tebliği (2012/2) • Gıda Hijyeni Yön. • Kızartma Yağları Yön. • Ek-1 Personel",
        [
            ("Kayıt & Ek-1 Personel", "İşletme Kayıt Belgesi zorunlu; 30 HP üzeri veya 10+ çalışanda Ek-1 teknik personel şart.", f"41/1-c / 40/1-ı<br/>{p_41c_ur} / {p_40i}"),
            ("Ekmek Hijyen Dolabı", "Ambalajsız ekmek sadece kapalı hijyen dolabında, maşa/eldivenle satılır; elle temas yasak.", f"41/1-a / 40/1-j<br/>{p_41a_per} / {p_40j}"),
            ("Ekmek Tuz & Gramaj", "Tuz oranı kuru maddede en fazla %1,5; taşıma kasaları ve ekmek nakil araçları hijyenik olmalı.", f"40/1-j / 41/1-a<br/>{p_40j} / {p_41a_ur}"),
            ("Krema & Pasta Soğuk Zincir", "Yaş pasta, sütlü tatlı ve kremalı ürünler ≤ +4°C dolapta muhafaza edilmeli; STT takibi şart.", f"41/1-a / 41/1-d<br/>{p_41a_ur} / {p_41d_stt}"),
            ("Kızartma Yağı (Lokma/Tulumba)", "Kızartma yağında polar madde ≤ %25, asit sayısı ≤ 2,5 olmalı; test çubuğu/cihazla ölçülür.", f"41/1-a<br/>{p_41a_ur}"),
            ("Hamurhane & Haşere", "Un eleği, hamur teknesi, paslanmaz ekipman, zemin/duvar temizliği ve haşere kontrol kayıtları.", f"41/1-a<br/>{p_41a_ur} (+ Durd.)"),
            ("Karekod & Alerjen", "Satış noktasında Gıda İşletmesi Karekodu ve ambalajsız ürünlerde gluten/süt/fındık alerjen bilgisi.", f"41/1-e / 40/1-k<br/>{p_41e_qr} / {p_40k_et}"),
        ],
        f"<strong>İlgili Mevzuat:</strong> Ekmek Teb. (2012/2) • Gıda Hijyeni Yön. • 5996 SK.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Süre Verme Tutanağı + Ağır ihlalde Mühürleme + İPC Kararı (7201 SK).<br/><strong>41/1-c:</strong> Kayıt Belgesi almadan fırın/pastane işletme ({p_41c_ur})<br/><strong>40/1-ı:</strong> Zorunlu teknik personel (Ek-1) çalıştırmama ({p_40i})<br/><strong>41/1-a:</strong> Hijyen, soğuk zincir ve %25 polar ihlali (Perakende {p_41a_per} / Üretim {p_41a_ur})<br/><strong>40/1-j:</strong> Ekmek tuz oranı (≤ %1,5) ve kodeks aykırılığı ({p_40j})<br/><strong>41/1-e:</strong> İşletmede Karekod bulundurmama ({p_41e_qr})",
        "Fırın, Pastane ve Unlu Mamuller Denetimi",
        "EKMEK TEB. (2012/2) • HİJYEN • POLAR %25",
        f"{p_41a_per}  |  {p_41a_ur}  |  {p_40i}",
        [
            f"Ambalajsız ekmek kapalı dolap ve maşa/eldivenle satılmalı, tuz ≤ %1,5 olmalı (40/1-j: {p_40j} • 41/1-a: {p_41a_per}/{p_41a_ur}).",
            f"Pastanelerde kremalı ürünler ≤ +4°C dolapta tutulmalı; lokma/tulumba kızartma yağında polar madde %25'i aşmamalıdır.",
            f"30 HP üzeri veya 10+ çalışanlı fırın/pastanelerde Ek-1 teknik personel (40/1-ı: {p_40i}) ve HACCP kayıtları kontrol edilir."
        ]
    ))

    # SAYFA 25: LOKANTA, RESTORAN, OTEL, KAFE VE YEMEK/CATERING FABRİKALARI
    pages.append(sector_page(
        25,
        "Lokanta, Restoran, Otel, Kafe & Yemek Fabrikaları",
        "Gıda Hijyeni Yön. • Toplu Tüketim Kuralları • Kızartma Yağları Yön. • Etiket/Alerjen",
        [
            ("Kayıt & Karekod", "İşletme Kayıt Belgesi ve tüketicinin görebileceği yerde Gıda İşletmesi Karekodu zorunlu.", f"41/1-c / 41/1-e<br/>{p_41c_per} / {p_41e_qr}"),
            ("72 Saat Şahit Numune", "Yemek fabrikası, otel, hastane, okul yemekhanesi her öğün her yemekten 250 g / 72 saat saklar.", f"41/1-a<br/>{p_41a_ur}"),
            ("Sıcak & Soğuk Zincir", "Sıcak yemek servisi ≥ +63°C, soğuk meze/et ≤ +4°C, dondurulmuş ≤ -18°C; çözdürülen tekrar donmaz.", f"41/1-a<br/>{p_41a_ur}"),
            ("Mutfak & Çapraz Bulaşma", "Çiğ et/sebze kesme tahtaları ve bıçakları ayrı; davlumbaz, zemin, gider, personel bone/el hijyeni.", f"41/1-a<br/>{p_41a_ur} (+ Durd.)"),
            ("Kızartma Yağı (%25 Polar)", "Fritöz yağları düzenli değişmeli; polar madde > %25 tespitinde yağ imha edilir + İPC.", f"41/1-a<br/>{p_41a_ur}"),
            ("Menü / Tağşiş & Alerjen", "Menüde 'dana/kuzu/tereyağı' yazıp kanatlı/sakatat/margarin kullanmak tağşiş; alerjen bilgisi şart.", f"40/1-l / 40/1-k<br/>{p_40l_pr_alt}+ / {p_40k_et}"),
            ("Yemek Fabrikası Ek-1", "Yemek fabrikası ve toplu yemek üreticilerinde (kapasiteden bağımsız) Ek-1 personel + HACCP şart.", f"40/1-ı / 41/1-a<br/>{p_40i} / {p_41a_haccp}"),
        ],
        f"<strong>İlgili Mevzuat:</strong> Gıda Hijyeni Yön. • Kızartma Yağları • 5996 SK.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + STT/tağşişte El Koyma + İPC Kararı (7201 SK).<br/><strong>41/1-c,e:</strong> Kayıt Belgesi almadan çalışma ve Karekod bulundurmama ({p_41e_qr})<br/><strong>41/1-a:</strong> 72 saat şahit numune, sıcaklık (≥+63°C/≤+4°C) ve %25 polar ihlali ({p_41a_ur})<br/><strong>40/1-l:</strong> Menüdeki ürünle sunulan ürünün uyumsuzluğu/tağşişi (%1 Ciro, Alt {p_40l_pr_alt}+) + İfşa<br/><strong>40/1-ı:</strong> Yemek fabrikalarında zorunlu teknik personel (Ek-1) çalıştırmama ({p_40i})",
        "Lokanta, Otel, Kafe ve Yemek Fabrikaları Denetimi",
        "72 SAAT ŞAHİT • SICAK/SOĞUK ZİNCİR • HİJYEN",
        f"{p_41e_qr}  |  {p_41a_ur}  |  {p_40i}",
        [
            f"Otel ve yemek fabrikalarında her öğünden 72 saat şahit numune, sıcak serviste ≥ +63°C, soğukta ≤ +4°C ve fritözde ≤ %25 polar şarttır.",
            f"Yemek fabrikalarında kapasiteden bağımsız Ek-1 personel (40/1-ı: {p_40i}) ve HACCP (41/1-a: {p_41a_haccp}) zorunludur.",
            f"Menüde 'dana/tereyağı' beyan edip farklı et/yağ sunmak 40/1-l tağşiş kapsamındadır; Karekod (41/1-e: {p_41e_qr}) görünür olmalıdır."
        ]
    ))

    # SAYFA 26: MARKET, BAKKAL, MANAV, ŞARKÜTERİ, SEMT PAZARI & YUMURTA
    pages.append(sector_page(
        26,
        "Market, Bakkal, Manav, Şarküteri, Pazar & Yumurta",
        "Resmi Kontroller m. 33 • TGK Etiketleme • Yumurta Tebliği (2014/55) • Karekod",
        [
            ("Kayıt & Karekod", "Market, bakkal, manav, şarküteri Kayıt Belgesi ve görünür Gıda İşletmesi Karekodu bulundurur.", f"41/1-c / 41/1-e<br/>{p_41c_per} / {p_41e_qr}"),
            ("STT / Bozulmuş Ürün", "Reyon ve depoda STT geçmiş, küflenmiş, şişmiş, ambalajı yırtık ürün bulundurulamaz.", f"41/1-d<br/>{p_41d_stt} + El Koy."),
            ("Şarküteri & Süt Dolabı", "Açık peynir/zeytin/sucuk dolapları ≤ +4°C; dökme üründe etiket/üretici/STT bilgisi ibraz edilmeli.", f"41/1-a / 40/1-ğ<br/>{p_41a_per} / {p_40g_izl}"),
            ("Yumurta (2014/55)", "A sınıfı yumurtada yetiştirme kodu (0–3) + işletme no damgası ve 28 gün raf ömrü kontrol edilir.", f"40/1-j / 41/1-d<br/>{p_40j} / {p_41d_stt}"),
            ("Manav & Pestisit / Pazar", "Yaş meyve-sebzede pestisit kalıntı numunesi; semt pazarında ambalajsız süt/et/peynir satışı yasak.", f"40/1-d / 41/1-a<br/>{p_40d_ur} / {p_41a_per}"),
            ("Etiket & Organik İddiası", "Türkçe etiket, kayıt/onay no, alerjen kontrolü; sertifikasız ürüne 'organik/köy' etiketi yasak.", f"40/1-k / 5262<br/>{p_40k_et} / {p_5262_org}"),
            ("İzlenebilirlik (Fatura)", "Reyondaki tüm ürünlerin alış faturası/irsaliyesi (1 adım geri) ibraz edilmek zorundadır.", f"40/1-ğ<br/>{p_40g_izl}"),
        ],
        f"<strong>İlgili Mevzuat:</strong> Resmi Kont. Yön. m. 33 • Etiketleme Yön. • Yumurta Teb. (2014/55) • 5262 SK.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + STT'de El Koyma/İmha + Mülkiyetin Kamuya Geçirilmesi + İPC Kararı (7201 SK).<br/><strong>41/1-c,e:</strong> Kayıt Belgesi ve Karekod bulundurmama ({p_41e_qr})<br/><strong>41/1-d:</strong> STT geçmiş/bozulmuş ürün satışı ({p_41d_stt}) + El Koyma<br/><strong>41/1-a:</strong> Şarküteri dolabı (≤+4°C) ve pazar hijyen ihlali ({p_41a_per})<br/><strong>40/1-j:</strong> Yumurta 28 gün/damga ve kodeks aykırılığı ({p_40j})<br/><strong>40/1-d / 40/1-ğ:</strong> Manavda pestisit kalıntısı ({p_40d_ur}) / Alış faturası eksikliği ({p_40g_izl})<br/><strong>5262 m. 12/1:</strong> Sertifikasız organik satış ({p_5262_org}) + toplatma",
        "Market, Bakkal, Manav, Şarküteri ve Semt Pazarı",
        "STT • KAREKOD • YUMURTA 28 GÜN • FATURA",
        f"{p_41d_stt}  |  {p_41a_per}  |  {p_40g_izl}",
        [
            f"STT geçmiş, bozulmuş veya ambalajı hasarlı üründe 41/1-d ({p_41d_stt}) + el koyma, mülkiyetin kamuya geçirilmesi ve imha uygulanır.",
            f"Yumurtada yetiştirme kodu (0–3) + işletme no damgası ve 28 gün raf ömrü; şarküteri dolaplarında ≤ +4°C ve fatura (40/1-ğ: {p_40g_izl}) aranır.",
            f"Sertifikasız ürünü 'organik' diye satan manav/pazar esnafına 5262 m. 12 ({p_5262_org}) + toplatma uygulanır."
        ]
    ))

    # SAYFA 27: OKUL KANTİNLERİ + AKTARLAR / TAKVİYE EDİCİ GIDA / E-TİCARET
    pages.append(sector_page(
        27,
        "Okul Kantinleri + Aktar, Takviye Gıda & E-Ticaret",
        "Okul Kantinleri Özel Hijyen Yön. • Takviye Edici Gıdalar Yön. • Beslenme Beyanları Yön.",
        [
            ("Kantin Yasaklı Gıdalar", "Enerji içeceği, gazlı/kolalı içecek, cips, kızartma, çikolata/şekerleme vb. yasaklı ürün satılamaz.", f"41/1-a<br/>{p_41a_per}"),
            ("Kantin Hijyen & Eğitim", "Kantin çalışanlarının MEB/Bakanlık Özel Hijyen Eğitimi Belgesi, Kayıt Belgesi ve Karekod şart.", f"41/1-a, c, e<br/>{p_41a_per} / {p_41e_qr}"),
            ("Kantin STT & İzlenebilirlik", "Tost/sandviç malzemeleri (sucuk/kaşar) faturalı ve STT'li olmalı; soğuk zincir ≤ +4°C korunur.", f"41/1-d / 40/1-ğ<br/>{p_41d_stt} / {p_40g_izl}"),
            ("Aktar / Takviye Onay No", "Vitamin, mineral, bitkisel kapsül/tablet/macunlarda Bakanlık Takviye Onay Numarası şarttır.", f"40/1-ğ<br/>{p_40g_onay} + El Koy."),
            ("Sağlık / Tedavi Beyanı", "Aktar veya internette 'zayıflatır, kansere/şekere iyi gelir' gibi hastalık tedavi beyanı yasaktır.", f"40/1-k<br/>{p_40k_tan}"),
            ("Aktarda İlaç Etken Madde", "Bitkisel macun/çay/kahvede sildenafil, sibutramin vb. ilaç etken maddesi tespitinde adli işlem.", f"40/1-a<br/>1–5 Yıl Hapis"),
            ("E-Ticaret / İnternet Satışı", "İnternet/sosyal medya gıda satıcısı Kayıt Belgesi almalı; onaysız takviye/alkol/tütün satılamaz.", f"41/1-c / 4733<br/>{p_41c_per} / {p_4733_int}"),
        ],
        f"<strong>İlgili Mevzuat:</strong> Okul Kantinleri Yön. • Takviye Gıda Yön. • 5996 SK • 4733 SK.<br/><strong>Formlar:</strong> Okul Kantini Denetim Formu + El Koyma Tutanağı + İPC Kararı (7201 SK) + İlaç etkende Savcılık Suç Duyurusu.<br/><strong>41/1-a:</strong> Kantinde yasaklı gıda/hijyen ihlali ({p_41a_per})<br/><strong>41/1-c,e:</strong> Kayıtsız e-ticaret/kantin &amp; Karekod eksikliği ({p_41c_per})<br/><strong>40/1-ğ:</strong> Onay numarasız takviye edici gıda satışı ({p_40g_onay}) + El Koyma<br/><strong>40/1-k:</strong> Hastalık tedavi/sağlık beyanı yasağı ({p_40k_tan})<br/><strong>40/1-a:</strong> Macun/çay/kahvede ilaç etken maddesi (1–5 Yıl Hapis + Savcılık)<br/><strong>4733 SK:</strong> İnternet/sosyal medya alkol-tütün satışı ({p_4733_bel}+)",
        "Okul Kantinleri, Aktarlar ve E-Ticaret Denetimi",
        "KANTİN YASAKLARI • TAKVİYE ONAYI • SAĞLIK BEYANI",
        f"{p_41a_per}  |  {p_40g_onay}  |  {p_40k_tan}",
        [
            f"Okul kantinlerinde yasaklı gıda satışı ve hijyen eğitimi eksikliği 41/1-a ({p_41a_per}); Kayıt (41/1-c) ve Karekod (41/1-e: {p_41e_qr}) zorunludur.",
            f"Aktar/eczane/internette Bakanlık onay numarasız takviye edici gıda satışı 40/1-ğ ({p_40g_onay}) + el koymadır.",
            f"Hastalık tedavi/zayıflatma iddiası 40/1-k ({p_40k_tan}); üründe ilaç etken maddesi tespiti 40/1-a (1–5 yıl hapis + Savcılık) kapsamındadır."
        ]
    ))

    # SAYFA 28: SOĞUK HAVA DEPOLARI, GIDA NAKİL ARAÇLARI & İTHALAT–İHRACAT
    pages.append(sector_page(
        28,
        "Soğuk Hava Depoları, Nakil Araçları & İthalat–İhracat",
        "Kayıt–Onay Yön. • Gıda Hijyeni Yön. • 5996 m. 34 • Bitkisel İthalat & Geri Dönen Yön.",
        [
            ("Soğuk Hava Deposu Onay", "Hayvansal gıda depolayan soğuk hava depoları Onay Belgesi (41/1-b), bitkisel depolar Kayıt alır.", f"41/1-b / 41/1-c<br/>{p_41b_dep} / {p_41c_per}"),
            ("Sıcaklık & Kayıt Cihazı", "Soğuk oda (+4°C) ve donmuş oda (-18°C) kalibreli sıcaklık kaydedici (termograf) kayıtları tutulur.", f"41/1-a<br/>{p_41a_ur}"),
            ("İstifleme & Çapraz Bulaşma", "Ürünler zemin/duvardan ayrı palet üstünde, çiğ-pişmiş ve gıda-kimyasal ayrı depolanmalıdır.", f"41/1-a<br/>{p_41a_ur}"),
            ("Gıda Nakil Araçları", "Frigorifik/kapalı kasa, temizlenebilir yüzey, sıcaklık kontrolü ve sevk irsaliyesi (yol denetimi).", f"41/1-a / 40/1-ğ<br/>{p_41a_ur} / {p_40g_izl}"),
            ("İthalat Resmi Kontrolü", "Gümrükten kontrolsüz/kaçak sokulan veya ithalat şartına uymayan ürünü piyasadan toplamama.", f"41/1-ı (m. 34)<br/>{p_41i_ith} + İmha"),
            ("İhracattan Geri Dönen", "RASFF/kalıntı/mikotoksin nedeniyle geri dönen ürünlerin gümrükte analiz, imha veya yem değerlendirmesi.", f"40/1-m / 41/1-ı<br/>{p_40m} / {p_41i_ith}"),
            ("Depoda STT / İzlenebilirlik", "Depoda STT geçmiş, etiketsiz veya irsaliyesiz ürün tespitinde derhal el koyma uygulanır.", f"41/1-d / 40/1-ğ<br/>{p_41d_stt} / {p_40g_izl}"),
        ],
        f"<strong>İlgili Mevzuat:</strong> Kayıt–Onay Yön. • Gıda Hijyeni Yön. • 5996 m. 34.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Kolluk destekli Yol Denetim Tutanağı + İade/İmha Tutanağı + İPC Kararı (7201 SK).<br/><strong>41/1-b:</strong> Hayvansal soğuk hava deposunu Onay Belgesiz işletme ({p_41b_dep})<br/><strong>41/1-a:</strong> Termograf/sıcaklık, istifleme ve nakil aracı hijyen ihlali ({p_41a_ur})<br/><strong>40/1-ğ:</strong> Sevk irsaliyesi ve izlenebilirlik eksikliği ({p_40g_izl})<br/><strong>41/1-ı:</strong> Kaçak/uygunsuz ithal ürünü piyasadan toplamama ({p_41i_ith})<br/><strong>40/1-m:</strong> RASFF ve acil toplatma kararına uymama ({p_40m})",
        "Soğuk Hava Depoları, Nakil Araçları ve İthalat/İhracat",
        "ONAY • TERMOGRAF • YOL DENETİMİ • m. 34",
        f"{p_41a_ur}  |  {p_41b_dep}  |  {p_41i_ith}",
        [
            f"Hayvansal gıda soğuk hava depoları İşletme Onay Belgesine tabidir (41/1-b: {p_41b_dep} + Durdurma); +4°C/-18°C termograf kayıtları incelenir.",
            f"Gıda nakil araçlarında frigorifik kasa, sıcaklık ve sevk irsaliyesi kontrol edilir (41/1-a: {p_41a_ur} • 40/1-ğ: {p_40g_izl}).",
            f"Kaçak veya uygunsuz ithal/geri dönen ürünleri toplamayanlara 41/1-ı ({p_41i_ith}) + mahrecine iade veya imha uygulanır."
        ]
    ))

    # SAYFA 29: ALKOL–TÜTÜN–NARGİLE SATIŞ/SUNUM & YEM FABRİKALARI / BAYİLERİ
    pages.append(sector_page(
        29,
        "Alkol–Tütün–Nargile Yerleri & Yem Fabrikaları / Bayileri",
        "4733 & 4250 & 4207 SK (TADAB) • Yem Hijyeni Yön. • Yemlerin Piyasaya Arzı Yön. • 5977 GDO",
        [
            ("TADAB Satış Belgesi", "Tekel, market, restoran, bar TADAB satış belgesi olmadan alkol/tütün satamaz ve depolayamaz.", f"4733 8/5-g<br/>{p_4733_bel}+ (İdare)"),
            ("Nargile / Açık Tütün", "Nargilelik Tütün Sunum Uygunluk Belgesi olmadan nargile sunumu veya açık tütün/makaron satışı.", f"4733 8/5-ı<br/>{p_4733_nar} + El Koy."),
            ("Gece, Reklam & 18 Yaş Altı", "22:00–06:00 perakende alkol satışı, reklam/promosyon, 100 m mesafe ve 18 yaş altı satış yasağı.", f"4250 m. 6–7<br/>{p_4250_gec} / TCK 194"),
            ("Yem Fabrikası Onay & Ek-1", "Yem fabrikaları Onay Belgesi (41/1-b), HACCP (41/1-a) ve Ek-1 Ziraat Müh./Vet. Hekim bulundurur.", f"41/1-b / 40/1-ı<br/>{p_41b_ur} / {p_40i}"),
            ("Yem Bayisi Kayıt & Etiket", "Yem bayileri Kayıt Belgesi alır; karma yem çuvallarında onay no, üretim/SKT, protein/kül beyanı şart.", f"41/1-c / 40/1-k<br/>{p_41c_per} / {p_40k_et}"),
            ("Zararlı Yem & Aflatoksin B1", "Aflatoksin B1, ağır metal, küflü/bozulmuş veya hayvan sağlığına zararlı yem arzı yasaktır.", f"40/1-b / 40/1-d<br/>{p_40b} + İmha"),
            ("Yemlik GDO (5977 SK)", "Onaysız GDO yem ithali/kullanımı adli suçtur; onaylı yemlik GDO'da etiket/izlenebilirlik şarttır.", f"5977 m. 15<br/>5–12 Yıl / İPC"),
        ],
        f"<strong>İlgili Mevzuat:</strong> 4733 SK • 4250 SK • 5996 SK (Yem Hijyeni) • 5977 SK (Biyogüvenlik/GDO).<br/><strong>Formlar:</strong> TADAB Tespit Tutanağı + Resmî Kontrol Raporu + El Koyma Tutanağı + İPC Kararı (7201 SK) + Savcılık Suç Duyurusu.<br/><strong>İtiraz Farkı:</strong> 4733 SK → 15 gün İdare Mahkemesi • 4250 &amp; 5996 SK → 15 gün Sulh Ceza<br/><strong>4733 SK (8/5-g,ı,k):</strong> Belgesiz ({p_4733_bel}+), nargile belgesiz ({p_4733_nar}), internet ({p_4733_int}+)<br/><strong>4250 SK (m. 6–7):</strong> Gece alkol satışı ({p_4250_gec}); 18 yaş altında TCK 194 (Savcılık)<br/><strong>41/1-b / 41/1-c:</strong> Onaysız yem fabrikası ({p_41b_ur}) / Kayıtsız yem bayisi ({p_41c_per})<br/><strong>40/1-ı / 40/1-k:</strong> Yem fabrikasında Ek-1 eksikliği ({p_40i}) / Yem etiket-beyan ({p_40k_et})<br/><strong>40/1-b / 5977 m. 15:</strong> Zararlı yem ({p_40b}) / Onaysız GDO (5–12 Yıl Hapis)",
        "Alkol–Tütün–Nargile ve Yem İşletmeleri Denetimi",
        "TADAB (4733/4250) • YEM HİJYENİ • GDO (5977)",
        f"{p_4733_bel}+  |  {p_4250_gec}  |  {p_40b}",
        [
            f"Alkol/tütün/nargile denetiminde TADAB belgesi (4733 8/5-g: {p_4733_bel}+), 22:00–06:00 yasağı (4250: {p_4250_gec}) ve 18 yaş altı (TCK 194) kontrol edilir.",
            f"Yem fabrikalarında Onay (41/1-b: {p_41b_ur}), Ek-1 personel (40/1-ı: {p_40i}), zararlı yem/Aflatoksin B1 (40/1-b: {p_40b}) denetlenir.",
            "Onaysız GDO yem tespitinde 5977 m. 15 uyarınca el koyma/imha ve Cumhuriyet Savcılığına suç duyurusu yapılır."
        ]
    ))

    # =========================================================================
    # SAHA HIZLI BAŞVURU ÇİZELGELERİ & A–Z FİHRİST (SAYFA 30–35)
    # =========================================================================

    # SAYFA 30: ÇİZELGE A — KRİTİK SAHA SICAKLIK, SÜRE VE KİMYASAL LİMİTLER
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(30, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#115E59"><span class="sec-band-badge">ÇİZELGE A</span><div class="sec-band-title">KRİTİK SAHA LİMİTLERİ & SICAKLIKLAR</div></div>

          <table class="chk-tbl">
            <thead><tr><th style="width:36%">Konu / Parametre</th><th style="width:36%">Yasal Limit / Kural</th><th style="width:28%">Dayanak / İhlal</th></tr></thead>
            <tbody>
              <tr><td><b>Dondurulmuş Gıdalar</b></td><td>≤ -18°C (çözdürülen tekrar donmaz)</td><td>Hijyen Yön. • 41/1-a</td></tr>
              <tr><td><b>Taze Balık / Su Ürünleri</b></td><td>0°C ile +2°C (buz içinde muhafaza)</td><td>Özel Hijyen • 41/1-a</td></tr>
              <tr><td><b>Kıyma / Sakatat</b></td><td>Kıyma ≤ +2°C • Sakatat ≤ +3°C</td><td>Özel Hijyen • 41/1-a</td></tr>
              <tr><td><b>Kanatlı Eti / Süt / Şarküteri</b></td><td>≤ +4°C (Çiğ süt günlük alımda ≤ +6°C)</td><td>Özel Hijyen • 41/1-a</td></tr>
              <tr><td><b>Kırmızı Et (Karkas/Parça)</b></td><td>≤ +7°C</td><td>Özel Hijyen • 41/1-a</td></tr>
              <tr><td><b>Sıcak Yemek Servisi</b></td><td>≥ +63°C (pişirme merkezi ≥ +75°C)</td><td>Gıda Hijyeni • 41/1-a</td></tr>
              <tr><td><b>Kızartma Yağı Polar Madde</b></td><td>≤ %25 Polar Madde • Asit ≤ 2,5</td><td>Kızartma Yön. • 41/1-a</td></tr>
              <tr><td><b>Yemek Şahit Numunesi</b></td><td>250 g / en az 72 saat (≤ +4°C)</td><td>Toplu Tük. • 41/1-a</td></tr>
              <tr><td><b>A Sınıfı Yumurta Raf Ömrü</b></td><td>En geç 28 gün + 0–3 yetiştirme damgası</td><td>Tebliğ 2014/55 • 40/1-j</td></tr>
              <tr><td><b>Ekmek Tuz Üst Sınırı</b></td><td>Kuru maddede ≤ %1,5</td><td>Tebliğ 2012/2 • 40/1-j</td></tr>
              <tr><td><b>Enerji İçeceği Kafein / Yaş</b></td><td>≤ 150 mg/L • 18 yaş altına yasak</td><td>Tebliğ 2017/4 • 40/1-j</td></tr>
              <tr><td><b>Alkol Gece Satışı / Mesafe</b></td><td>22:00–06:00 yasak • Okul/Camii 100 m</td><td>4250 m. 6 • m. 7</td></tr>
              <tr><td><b>Alo 174 / Analiz İtirazı</b></td><td>İhbar ≤ 15 gün • Şahit itiraz 7 gün</td><td>Resmi Kont. Yön.</td></tr>
            </tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 SK • Gıda Hijyeni Yön. • Özel Hijyen Yön. • 4250 SK • Resmi Kont. Yön.<br/>
            <strong>Gıda & Özel Hijyen Yön. (41/1-a):</strong> Sıcaklık, polar (%25) ve şahit numune ihlali: Perakende {p_41a_per} / Üretim {p_41a_ur}.<br/>
            <strong>5996 m. 40/1-j (Kodeks):</strong> Yumurta 28 gün, ekmek tuzu (≤ %1,5) ve enerji içeceği kafein/yaş ihlali: {p_40j}.<br/>
            <strong>4250 SK m. 6–7:</strong> 22:00–06:00 gece alkol satışı ({p_4250_gec}) ve okul/camii 100 m mesafe kuralı.<br/>
            <strong>Resmi Kont. Yön.:</strong> Alo 174 ihbar incelemesi en geç 15 gün; şahit numune itirazı 7 gün içinde yapılır.
          </div>
          <div class="page-foot">Çizelge A — 30 —</div>
        </section>
        """,
        "pill_text": "ÇİZELGE A • SAHA LİMİTLERİ",
        "pill_rgb": (17, 94, 89),
        "slide_title": "Çizelge A — Kritik Saha Sıcaklık ve Limitler",
        "hl_label": "SOĞUK ZİNCİR • POLAR • ŞAHİT • SÜRELER",
        "hl_val": "-18°C  |  +4°C  |  ≥ +63°C  |  %25 Polar",
        "bullets": [
            "Soğuk Zincir: Donmuş ≤ -18°C • Balık 0/+2°C • Kıyma ≤ +2°C • Kanatlı/Süt/Şarküteri ≤ +4°C • Kırmızı Et ≤ +7°C • Sıcak Servis ≥ +63°C.",
            "Kimyasal/Fiziksel: Kızartma yağı ≤ %25 polar • Ekmek tuzu ≤ %1,5 • Enerji içeceği ≤ 150 mg/L kafein • Yumurta ≤ 28 gün.",
            "Süreler: Yemek şahit numunesi 72 saat • Analiz itirazı 7 gün • Alo 174 ihbar sonuçlandırma 15 gün • Alkol yasağı 22:00–06:00."
        ]
    })

    # SAYFA 31: ÇİZELGE B — ONAYA TABİ / KAYDA TABİ İŞLETMELER & EK-1 ZORUNLU PERSONEL
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(31, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#9A3412"><span class="sec-band-badge">ÇİZELGE B</span><div class="sec-band-title">ONAY / KAYIT AYRIMI & EK-1 PERSONEL</div></div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">1</span> İŞLETME ONAY BELGESİNE TABİ TESİSLER (41/1-b: {p_41b_ur})</div>
            <div class="p-tekerrur" style="margin-top:0">
              • Kesimhaneler, parçalama tesisleri, et/kıyma/hazırlanmış et/et ürünleri işleme tesisleri.<br/>
              • Çiğ süt toplama merkezleri, mandıralar, süt ve süt ürünleri işleme tesisleri.<br/>
              • Su ürünleri işleme/paketleme/arındırma tesisleri, yumurta paketleme/işleme tesisleri.<br/>
              • Hayvansal gıda depolayan bağımsız soğuk hava depoları, jelatin/kolajen ve <strong>yem fabrikaları</strong>.
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0B4F71">2</span> İŞLETME KAYIT BELGESİNE TABİ İŞLETMELER (41/1-c: {p_41c_per} / {p_41c_ur})</div>
            <div class="p-tekerrur" style="margin-top:0">
              • Market, bakkal, kasap, manav, balıkçı, şarküteri, büfe, aktar, yem bayii, e-ticaret.<br/>
              • Lokanta, restoran, otel mutfağı, kafe, pastane, fırın, okul kantini, yemekhane.<br/>
              • Bitkisel gıda üretim/paketleme tesisleri (un, yağ, bal, salça, şekerleme, içecek, baharat) ve bitkisel depolar.
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">3</span> KANUN EK-1 ZORUNLU TEKNİK PERSONEL (40/1-ı: {p_40i})</div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>Kapasiteden Bağımsız Zorunlu:</strong> Kesimhane, et/süt/su ürünleri işleme, yemek fabrikası, hazır yemek, takviye edici gıda, bebek maması, yem fabrikası.<br/>
              • <strong>30 HP Üzeri veya 10+ Çalışanlı:</strong> Un, ekmek/unlu mamul, sıvı yağ, bal/şekerleme, içecek, alkollü içki, meyve-sebze işleme tesisleri.<br/>
              • <strong>Meslek Grupları:</strong> İşin nev'ine göre Gıda / Ziraat / Su Ürünleri / Kimya Mühendisi, Veteriner Hekim, Kimyager.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 30/1 • m. 22/7 • Kayıt–Onay Yön. m. 5, 6, 7 • Kanun Ek-1.<br/>
            <strong>5996 m. 30/1 & Kayıt-Onay m. 5–7:</strong> İşletmeler faaliyete geçmeden Onay veya Kayıt Belgesi almak zorundadır.<br/>
            <strong>41/1-b (Onaysız):</strong> Onay Belgesi almadan çalışma cezası: Üretim {p_41b_ur} / Depo-Satış {p_41b_dep} + Mühürleme.<br/>
            <strong>41/1-c (Kayıtsız):</strong> Kayıt Belgesi almadan çalışma cezası: Perakende {p_41c_per} / Üretim {p_41c_ur}.<br/>
            <strong>5996 m. 22/7 & Ek-1 (40/1-ı):</strong> Zorunlu teknik personel (Ek-1) çalıştırmama cezası: {p_40i}.
          </div>
          <div class="page-foot">Çizelge B — 31 —</div>
        </section>
        """,
        "pill_text": "ÇİZELGE B • ONAY & EK-1",
        "pill_rgb": (154, 52, 18),
        "slide_title": "Çizelge B — Onay/Kayıt Ayrımı ve Ek-1 Personel",
        "hl_label": "5996 m. 30/1 & KANUN EK-1",
        "hl_val": f"Onay: {p_41b_ur}  |  Kayıt: {p_41c_per}/{p_41c_ur}  |  Ek-1: {p_40i}",
        "bullets": [
            f"Onay (41/1-b: {p_41b_ur} + Durdurma): Kesimhane, et/süt/su ürünleri/yumurta işleme, hayvansal soğuk depo ve yem fabrikaları.",
            f"Kayıt (41/1-c: {p_41c_per}/{p_41c_ur}): Market, kasap, fırın, lokanta, otel, kantin, aktar, yem bayii ve bitkisel üretim yerleri.",
            f"Ek-1 Personel (40/1-ı: {p_40i}): Et/süt/su ürünleri/yemek/yem tesislerinde her zaman; diğer üretimlerde ≥ 30 HP veya ≥ 10 çalışanda zorunlu."
        ]
    })

    # SAYFA 32: ÇİZELGE C — İHLALE GÖRE ZORUNLU TUTANAK VE EKLER KONTROL MATRİSİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(32, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0A2E52"><span class="sec-band-badge">ÇİZELGE C</span><div class="sec-band-title">İHLALE GÖRE TUTANAK & EKLER MATRİSİ</div></div>

          <table class="chk-tbl">
            <thead><tr><th style="width:28%">İhlal Türü</th><th style="width:36%">Zorunlu Tutanak / Karar</th><th style="width:36%">Dosya Ekleri & İşlem</th></tr></thead>
            <tbody>
              <tr><td><b>Sağlığa Zararlı (40/1-a)</b></td><td>Numune + El Koyma + İmha + Savcılık</td><td>Analiz raporu, toplatma, mühür, C. Savcılığı</td></tr>
              <tr><td><b>Taklit / Tağşiş (40/1-l)</b></td><td>Numune + El Koyma + Mülk. Kamuya + İPC</td><td>Analiz + Vergi dairesi ciro yazısı + İfşa</td></tr>
              <tr><td><b>Hijyen / HACCP (41/1-a)</b></td><td>Resmi Kontrol + Süre Verme / İPC</td><td>Fotoğraf; ağır ihlalde Mühürleme Tutanağı</td></tr>
              <tr><td><b>Onaysız Çalışma (41/1-b)</b></td><td>Faaliyet Durdurma + El Koyma + İPC</td><td>Mühür no, fotoğraf, Mülk. Kamuya Geçirme</td></tr>
              <tr><td><b>Kayıtsız / Karekod (41/1-c,e)</b></td><td>Resmi Kontrol Raporu + İPC Kararı</td><td>Vergi levhası/kimlik, 7201 Tebligat</td></tr>
              <tr><td><b>STT / Bozulmuş (41/1-d)</b></td><td>El Koyma + Yediemin/İmha + İPC</td><td>Ürün/parti/lot/STT listesi + Mülk. Kamuya</td></tr>
              <tr><td><b>Kontrol Engelleme (41/1-ç)</b></td><td>Engelleme Tutanağı + Kolluk + İPC</td><td>En az 2 görevli + Kolluk imzası (+ Savcılık)</td></tr>
              <tr><td><b>Sahtecilik (42/1)</b></td><td>İşlem Durdurma + Savcılık Suç Duyurusu</td><td>Sahte evrak/rapor aslı/sureti + Belge iptali</td></tr>
              <tr><td><b>Alkol / Tütün (4733 SK)</b></td><td>Tespit + El Koyma + İPC (İdare Mah.)</td><td>Kolluk tutanağı + Mülk. Kamuya + TADAB</td></tr>
              <tr><td><b>Alkol Gece / 18 Yaş (4250)</b></td><td>Tespit + İPC (Sulh Ceza) + Savcılık</td><td>Saatli tutanak/fiş; 18 yaş altında TCK m. 194</td></tr>
              <tr><td><b>GDO (5977) / Organik (5262)</b></td><td>Numune + El Koyma + Savcılık / İPC</td><td>Analiz/sertifika yokluğu + Toplatma/İmha</td></tr>
            </tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 SK • 4733 SK • 4250 SK • 5977 SK • 5262 SK • 7201 SK.<br/>
            <strong>5996 SK (40/1-a, 40/1-l):</strong> Sağlığa zararlı (1–5 Yıl Hapis + Savcılık) • Taklit-tağşiş (%1 Ciro, Alt {p_40l_ur_alt}+ + İfşa).<br/>
            <strong>5996 SK (41/1-a,b,c,d,ç):</strong> Hijyen ({p_41a_per}–{p_41a_ur}), Onaysız ({p_41b_ur}), Kayıtsız ({p_41c_per}), STT ({p_41d_stt}), Engelleme ({p_41c_eng}).<br/>
            <strong>4733 SK (TADAB) & 4250 SK (Alkol):</strong> Belgesiz tütün/alkol ({p_4733_bel}+, İdare Mah.) • Gece alkol ({p_4250_gec}, Sulh Ceza).<br/>
            <strong>5977 SK (GDO) & 5262 SK (Organik):</strong> İzinsiz GDO (5–12 Yıl Hapis) • Sertifikasız organik ({p_5262_org} + Toplatma).<br/>
            <strong>7201 SK (Tebligat):</strong> Tüm İPC kararları imza, PTT veya KEP ile resmî olarak tebliğ edilir.
          </div>
          <div class="page-foot">Çizelge C — 32 —</div>
        </section>
        """,
        "pill_text": "ÇİZELGE C • TUTANAK MATRİSİ",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Çizelge C — İhlale Göre Zorunlu Tutanak ve Ekler",
        "hl_label": "EKSİKSİZ DOSYA VE HUKUKİ GEÇERLİLİK",
        "hl_val": "TUTANAK + EK + TEBLİGAT (7201 SK)",
        "bullets": [
            "Taklit/tağşiş (40/1-l) dosyasında mutlaka analiz raporu + vergi dairesi gayri safi gelir yazısı + el koyma/mülkiyet kararı bulunur.",
            "STT geçmiş/bozulmuş ürün (41/1-d) ve onaysız çalışmada (41/1-b) parti/lot/miktar listesi + yediemin/imha tutanağı zorunludur.",
            "4733 SK kararlarında itiraz mercii İdare Mahkemesi; 5996, 4250 ve 5262 SK kararlarında Sulh Ceza Hâkimliği olarak yazılır."
        ]
    })

    # SAYFA 33–34: A–Z FİHRİST (2 SAYFAYA FERAH BÖLÜNMÜŞ — 40 KONU)
    az_all = [
        ("18 Yaş Altı Alkol / Tütün / Nargile", "19", "4250 / 4207", "TCK m. 194", "Savcılık"),
        ("22:00–06:00 Perakende Alkol Satışı", "19", "4250 m. 7", "Satış Sunum Yön.", "m. 6/5"),
        ("Acil Durum / Kriz / İhtiyati Tedbir", "10", "40/1-n, o", "Resmi Kont.", "m. 25–26"),
        ("Aktarlar & Takviye Edici Gıda Denetimi", "27", "40/1-ğ, k", "Takviye Yön.", "m. 28/1"),
        ("Alkol Reklamı / Promosyonu / 100 m", "19", "4250 m. 7", "Satış Sunum Yön.", "m. 6"),
        ("Alkol/Tütün Belgesiz Satış (TADAB)", "18", "4733 8/5-g", "İdare Mah.", "m. 8/5-g"),
        ("Alkol/Tütün İnternet / Posta Satışı", "18", "4733 8/5-k", "İdare Mah.", "m. 8/5-k"),
        ("Alo 174 Gıda Hattı & İhbar Süreleri", "4", "Usul", "Resmi Kont.", "15 Gün"),
        ("Bakanlık Yasakları / Kısıtlamaları", "9", "40/1-e", "Resmi Kont.", "m. 21/6"),
        ("Balık / Su Ürünleri Satış & İşleme", "22", "41/1-a,b,d", "Özel Hijyen", "0/+2°C"),
        ("Bozulmuş / Kokuşmuş / STT Geçmiş Ürün", "16", "41/1-d", "Resmi Kont. m. 33", "m. 31/6"),
        ("Bulaşan & Pestisit Kalıntı Limit Aşımı", "7", "40/1-d", "Bulaşan/MRL m. 5", "m. 21/5"),
        ("Coğrafi İşaretli Ürün Denetimi", "20", "6769 / 40/1-k", "6769 SK", "Şartname"),
        ("E-Ticaret / İnternet Gıda Satışı", "27", "41/1-c, 40/1-ğ", "Kayıt–Onay", "m. 30/1"),
        ("Etiket–Analiz Uyuşmazlığı", "12", "40/1-k", "TGK Etiket m. 7, 9", "m. 24/4"),
        ("Evrakta Tahrifat / Sahtecilik", "15", "42/1", "Resmi Kont.", "Savcılık"),
        ("Fırın, Pastane ve Unlu Mamul Denetimi", "24", "40/1-j, 41/1-a", "Ekmek Teb.", "2012/2"),
        ("GDO İzinsiz İthalat / Üretim / Etiket", "20", "5977 m. 15", "GDO Yön.", "5–12 Yıl"),
        ("Geri Çekme / Bildirim / İşbirliği", "10", "40/1-f,g,h", "Resmi Kont.", "m. 22/2–5"),
        ("Gıda İmalathaneleri (Yağ/Bal/Tatlı/Bah.)", "23", "40/1-l, j, a", "TGK Tebliğ.", "Saha 3"),
        ("Gıda ile Temas Eden Madde/Malzeme", "7", "40/1-c", "TGK Temas m. 5", "m. 21/3"),
        ("Gıda İşletmesi Karekod Bulundurmama", "16", "41/1-e", "Resmi Kont.", "m. 31/6"),
        ("HACCP Sistemini Kurmama / Uygulamama", "13", "41/1-a", "Gıda Hijyeni m. 7", "m. 29/3"),
        ("Hijyen Esaslarına Aykırılık (3 Kademe)", "13", "41/1-a", "Gıda Hijyeni m. 5–6", "m. 29/2"),
        ("Hızlı Uyarı (RASFF) Tedbir İhlali", "9", "40/1-m", "Resmi Kont.", "m. 25/2"),
        ("İthalat / İhracat Kaçak Ürün Toplamama", "10", "41/1-ı", "İthalat Yön.", "m. 34"),
        ("İzlenebilirlik Kaydı Bulundurmama", "17", "40/1-ğ", "Resmi Kont.", "m. 24/2"),
        ("Kasap, Et İşleme ve Kesimhane Denetimi", "22", "40/1-j,l, 41/1-b", "Et Teb. 2019/1", "Saha 2"),
        ("Kayıt Belgesi Olmadan Çalışma", "14", "41/1-c", "Kayıt–Onay m. 5, 6", "m. 30/1"),
        ("Lokanta, Otel, Kafe & Yemek Fabrikaları", "25", "41/1-a, 40/1-ı", "72 Saat Şahit", "Saha 5"),
        ("Market, Bakkal, Manav, Pazar & Yumurta", "26", "41/1-d,e, 40/1-j", "Yumurta 2014/55", "Saha 6"),
        ("Nargile Belgesiz Sunum / Açık Tütün", "18", "4733 8/5-ı", "İdare Mah.", "m. 8/5-ı"),
        ("Numune Alma, Şahit Numune & 7 Gün İtiraz", "4", "Usul", "Resmi Kont. m. 19–28", "m. 31/3"),
        ("Okul Kantinleri & Yemekhane Denetimi", "27", "41/1-a,c,d,e", "Kantin Hij. Yön.", "Saha 7"),
        ("Onay Belgesi Olmadan Çalışma", "14", "41/1-b", "Kayıt–Onay m. 5, 7", "m. 30/1"),
        ("Organik Sertifikasız Satış / Etiket", "20", "5262 m. 12", "Organik Tarım Yön.", "m. 12"),
        ("Resmi Kontrol Formları & Tutanak Ekleri", "5", "Formlar", "GGBS / 7201 SK", "Çiz. C: 32"),
        ("Resmi Kontrolü Engelleme / Direnme", "15", "41/1-ç", "Resmi Kont. m. 5", "m. 31/3"),
        ("Sağlığı Tehlikeye Sokan Gıda (Adli)", "6", "40/1-a", "Mikrobiyoloji m. 5", "m. 21/1"),
        ("Soğuk Hava Depoları & Gıda Nakil Araçları", "28", "41/1-a, b", "Termograf", "Saha 8"),
        ("Süt & Süt Ürünleri / Mandıralar Denetimi", "21", "41/1-b, 40/1-l", "Peynir 2015/6", "Saha 1"),
        ("Taklit veya Tağşiş (%1 Ciro)", "11", "40/1-l", "Taklit Yön. m. 5–7", "m. 24/3"),
        ("Türk Gıda Kodeksine Aykırı Ürün", "9", "40/1-j", "TGK Katkı m. 5", "m. 23/1"),
        ("Yanıltıcı Tanıtım / Sağlık Beyanı", "12", "40/1-k", "Beslenme m. 5", "m. 24/4"),
        ("Yem Fabrikaları, Bayiler & Zararlı Yem", "6 / 29", "40/1-b, 41/1-b", "Yem Hijyeni Yön.", "m. 21/2"),
        ("Zorunlu Teknik Personel (Ek-1)", "8 / 31", "40/1-ı", "Kayıt–Onay Ek-1", "m. 22/7"),
    ]
    az_p1 = az_all[:23]
    az_p2 = az_all[23:]

    def render_az(rows):
        return "".join(
            f'<tr><td>{k}</td><td class="c-s"><b>{s}</b></td><td class="c-m">{m}</td><td>{y}</td><td>{t}</td></tr>'
            for k, s, m, y, t in rows
        )

    # SAYFA 33: FİHRİST (1 / 2)
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(33, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(5, "FİHRİST (1 / 2 — A–H)")}
          <table class="az-tbl">
            <thead><tr><th>Konu / İhlal / Sektör</th><th style="width:9%;text-align:center">S</th><th style="width:17%">Ceza</th><th style="width:21%">Yön. / Mercii</th><th style="width:14%">Dayanak</th></tr></thead>
            <tbody>{render_az(az_p1)}</tbody>
          </table>
          <div class="page-foot">Fihrist — 33 —</div>
        </section>
        """,
        "pill_text": "FİHRİST • 1 / 2",
        "pill_rgb": (17, 94, 89),
        "slide_title": "A–Z Fihrist (1 / 2)",
        "hl_label": "KAYSİS: 24308110",
        "hl_val": "46 KONU  |  6 KANUN  |  36 SAYFA",
        "bullets": [
            "A'dan H'ye tüm kanun, yönetmelik, tebliğ, sektör denetimi ve usul başlıkları.",
            "Her satırda sayfa numarası, ceza bendi, dayanak yönetmelik veya itiraz mercii yer alır.",
            "Resmi arşiv: kms.kaysis.gov.tr/Home/Kurum/24308110"
        ]
    })

    # SAYFA 34: FİHRİST (2 / 2)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(34, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(5, "FİHRİST (2 / 2 — İ–Z)")}
          <table class="az-tbl">
            <thead><tr><th>Konu / İhlal / Sektör</th><th style="width:9%;text-align:center">S</th><th style="width:17%">Ceza</th><th style="width:21%">Yön. / Mercii</th><th style="width:14%">Dayanak</th></tr></thead>
            <tbody>{render_az(az_p2)}</tbody>
          </table>
          <div class="p-tekerrur" style="margin-top:1mm;">KAYSİS: <strong>kms.kaysis.gov.tr/Home/Kurum/24308110</strong></div>
          <div class="page-foot">Fihrist — 34 —</div>
        </section>
        """,
        "pill_text": "FİHRİST • 2 / 2",
        "pill_rgb": (17, 94, 89),
        "slide_title": "A–Z Fihrist (2 / 2)",
        "hl_label": "KAYSİS: 24308110 • GKGM • TADAB",
        "hl_val": "TAM KAPSAMLI SAHA REHBERİ",
        "bullets": [
            "İ'den Z'ye kalan tüm sektör, ceza, çizelge ve tutanak başlıklarının sayfa eşleştirmesi.",
            "Tüm güncel yönetmelik ve talimatlar GYSYS KAYSİS ekranında yer alır.",
            "Resmi arşiv: kms.kaysis.gov.tr/Home/Kurum/24308110"
        ]
    })

    # SAYFA 35: ÇİZELGE D — 2026 YILI TÜM İPC TUTARLARI TEK BAKIŞTA ÖZET CETVELİ
    ozet_rows = [
        ("Sağlığa Zararlı Gıda (40/1-a)", "1–5 Yıl Hapis", "Adli + İmha"),
        ("Zararlı Yem / Temas / Kalıntı (40/1-b,c,d)", p_40b, "El Koyma"),
        ("Bakanlık Yasağı / Geri Çekme / RASFF (40/1-e,f,g,m,n,o)", p_40e, "Toplatma"),
        ("Risk İşbirliği Yapmama (40/1-h) & Ek-1 Personel (40/1-ı)", p_40i, "3 Yıl 2×"),
        ("İzlenebilirlik (40/1-ğ) & Şekli Etiket (40/1-d)", p_40g_izl, "3 Yıl 2×"),
        ("Onaysız Takviye Edici Gıda (40/1-ğ)", p_40g_onay, "El Koyma"),
        ("Türk Gıda Kodeksi (40/1-j) & Etiket–Analiz (40/1-k)", p_40j, "El Koyma"),
        ("Yanıltıcı Tanıtım / Sağlık Beyanı (40/1-k)", p_40k_tan, "3 Yıl 2×"),
        ("Taklit ve Tağşiş — %1 Ciro (40/1-l)", f"{p_40l_pr_alt} / {p_40l_ur_alt}+", f"Üst: {p_40l_ust}"),
        ("Hijyen: Birincil / Perakende / Üretim (41/1-a)", f"{p_41a_bir} / {p_41a_per} / {p_41a_ur}", "Ağırda Durd."),
        ("HACCP Kurmama / Uygulamama (41/1-a)", p_41a_haccp, "3 Yıl 2×"),
        ("Onaysız Çalışma: Depo / Üretim (41/1-b)", f"{p_41b_dep} / {p_41b_ur}", "Durdurma + EK"),
        ("Kayıtsız Çalışma: Perakende / Üretim (41/1-c)", f"{p_41c_per} / {p_41c_ur}", "3 Yıl 2×"),
        ("Kontrolü Engelleme (41/1-ç) & İthalat Kaçak (41/1-ı)", p_41c_eng, "Kolluk / İmha"),
        ("Bozulmuş / STT Geçmiş (41/1-d) & Karekod (41/1-e)", p_41d_stt, "El Koyma (STT)"),
        ("Evrakta Sahtecilik (42/1) & İzinsiz GDO (5977)", "Savcılık / 5–12 Yıl", "İşlem Durd."),
        ("Alkol/Tütün Belgesiz & Nargile (4733 8/5-g,ı)", f"{p_4733_bel}+", "İdare Mah."),
        ("Alkol/Tütün İnternet Satışı (4733 8/5-k)", f"{p_4733_int}+", "İdare Mah."),
        ("Alkol 22:00–06:00 (4250) & Reklam (4250)", f"{p_4250_gec} / {p_4250_rek}+", "Sulh Ceza"),
        ("Sertifikasız 'Organik' Satış (5262 m. 12)", p_5262_org, "Toplatma"),
    ]
    ozet_html = "".join(
        f'<tr><td>{k}</td><td class="c-m">{t}</td><td>{n}</td></tr>'
        for k, t, n in ozet_rows
    )
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(35, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#8B1313"><span class="sec-band-badge">ÇİZELGE D</span><div class="sec-band-title">{year} TÜM İPC TUTARLARI ÖZET CETVELİ</div></div>
          <table class="az-tbl">
            <thead><tr><th>İhlal / Madde</th><th style="width:33%">{year} Tutar</th><th style="width:20%">Not / Mercii</th></tr></thead>
            <tbody>{ozet_html}</tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 SK • 4733 SK • 4250 SK • 5977 SK • 5262 SK • 5326 SK • 7201 SK.<br/>
            <strong>5996 SK (40/1-a..o):</strong> Sağlığa zararlı (1–5 Yıl Hapis), zararlı yem/temas/kalıntı ({p_40b}), kodeks ({p_40j}), taklit-tağşiş (%1 Ciro, Alt {p_40l_ur_alt}+).<br/>
            <strong>5996 SK (41/1-a..ı):</strong> Hijyen ({p_41a_bir}/{p_41a_per}/{p_41a_ur}), onaysız ({p_41b_dep}/{p_41b_ur}), kayıtsız ({p_41c_per}/{p_41c_ur}), engelleme ({p_41c_eng}), STT ({p_41d_stt}).<br/>
            <strong>4733 SK (TADAB) & 4250 SK (Alkol):</strong> Belgesiz satış ({p_4733_bel}+) • Gece alkol ({p_4250_gec}).<br/>
            <strong>5977 SK (GDO) & 5262 SK (Organik):</strong> İzinsiz GDO (5–12 Yıl) • Sertifikasız organik ({p_5262_org}).<br/>
            <strong>5326 SK & 7201 SK:</strong> 15 gün itiraz / %25 peşin indirim (5326 SK) ve resmî tebligat usulü (7201 SK).
          </div>
          <div class="page-foot">Çizelge D — 35 —</div>
        </section>
        """,
        "pill_text": f"ÇİZELGE D • {year} İPC ÖZETİ",
        "pill_rgb": (139, 19, 19),
        "slide_title": f"Çizelge D — {year} Yılı Tüm İPC Tutarları Özeti",
        "hl_label": f"{year} YDO (%25,49) GÜNCEL TARİFE",
        "hl_val": "TEK SAYFADA TÜM İPC TUTARLARI",
        "bullets": [
            "5996, 4733, 4250, 5977 ve 5262 sayılı kanunların tamamının 2026 yılı tutarları tek çizelgede.",
            "30 günde peşin ödemede %25 indirim • 3 yıl içinde tekrarda 2× artış.",
            "YDO güncellendiğinde bu tablo dahil tüm kitapçık ve sunum tek tıkla otomatik yenilenir."
        ]
    })

    # =========================================================================
    # ŞUBE İŞLEMLERİ & YENİ PERSONEL REHBERİ (SAYFA 36–39)
    # =========================================================================

    # SAYFA 36: İŞLETME KAYIT BELGESİ İŞLEMLERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0F766E"><span class="sec-band-badge">İŞLEM 1</span><div class="sec-band-title">İŞLETME KAYIT BELGESİ İŞLEMLERİ</div></div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0F766E">1</span> KİMLER ALIR? (Kayıt–Onay Yön. m. 5, 6)</div>
            <div class="p-tekerrur" style="margin-top:0">
              Onay kapsamı dışındaki tüm <strong>market, bakkal, kasap, manav, fırın, pastane, lokanta, restoran, kafe, kantin, yemekhane, aktar, yem bayii, e-ticaret</strong> ve <strong>bitkisel gıda üretim/paketleme</strong> yerleri faaliyete geçmeden önce İl/İlçe Müdürlüğünden İşletme Kayıt Belgesi alır (Kayıtsız: 41/1-c).
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">2</span> BAŞVURUDA GEREKLİ BELGELER</div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>Başvuru Dilekçesi & Beyanname</strong> (Gıda/Yem İşletmesi Kayıt Başvuru Formu).<br/>
              • <strong>Kapasite Raporu / Ekspertiz Raporu</strong> (Üretim işletmeleri için — 30 HP / 10+ çalışan kontrolü).<br/>
              • <strong>Ek-1 Teknik Personel Sözleşmesi</strong> (30 HP üzeri veya 10+ çalışanlı üretim yerlerinde).<br/>
              • <strong>Döner Sermaye Ücret Makbuzu</strong> (İl Müdürlüğü Döner Sermaye Birim Fiyat Listesine göre).
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#9A3412">3</span> SÜREÇ, ÜCRET VE DENETİM</div>
            <div class="p-tekerrur" style="margin-top:0">
              Evraklar tamamsa başvuru GGBS'ye işlenir, <strong>İşletme Kayıt Belgesi (TR-57-K-...)</strong> düzenlenir. Ücretler Bakanlık Döner Sermaye İşletmesi yıllık birim fiyat tarifesine göre (faaliyet türü/kapasiteye göre) alınır. Belge sonrası en geç <strong>3 ay içinde</strong> ilk resmi kontrol yapılır; unvan/adres/faaliyet değişikliğinde belge yenilenir.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 30/1 ve Kayıt–Onay Yön. m. 5–6: Onay kapsamı dışındaki tüm gıda/yem işletmeleri Kayıt Belgesi almadan çalışamaz.<br/>
            <strong>Form:</strong> Denetimde Resmî Kontrol Raporu; belgesiz tespitte İPC Kararı düzenlenir ve 7201 SK ile imza/PTT/KEP tebliğ edilir.<br/>
            <strong>41/1-c:</strong> Kayıt Belgesi almadan çalışma cezası: <strong>Perakende/Toplu Tüketim {p_41c_per} • Üretim {p_41c_ur}</strong>.
          </div>
          <div class="page-foot">Şube İşlemleri — 36 —</div>
        </section>
        """,
        "pill_text": "ŞUBE İŞLEMLERİ • KAYIT",
        "pill_rgb": (15, 118, 110),
        "slide_title": "İşletme Kayıt Belgesi İşlemleri",
        "hl_label": "KAYIT–ONAY YÖN. m. 5, 6 • GGBS",
        "hl_val": "TR-57-K-...  |  DÖNER SERMAYE  |  3 AY KONTROL",
        "bullets": [
            "Market, kasap, fırın, lokanta, kafe, kantin, aktar, yem bayii ve bitkisel üretim yerleri Kayıt Belgesi alır.",
            "Gerekli belgeler: Dilekçe/Beyanname, Döner Sermaye Makbuzu, üretimde Kapasite Raporu ve şartı varsa Ek-1 sözleşme.",
            "Belge GGBS'den düzenlenir; ücret Bakanlık Döner Sermaye birim fiyat listesinden alınır, 3 ay içinde ilk denetim yapılır."
        ]
    })

    # SAYFA 37: İŞLETME ONAY / ŞARTLI ONAY BELGESİ & EK-1 PERSONEL İŞLEMLERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#8B1313"><span class="sec-band-badge">İŞLEM 2</span><div class="sec-band-title">İŞLETME ONAY & EK-1 PERSONEL İŞLEMLERİ</div></div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">1</span> KİMLER ALIR? (Kayıt–Onay Yön. m. 5, 7)</div>
            <div class="p-tekerrur" style="margin-top:0">
              <strong>Kesimhaneler, parçalama tesisleri, et/süt/su ürünleri/yumurta işleme tesisleri, hayvansal soğuk hava depoları</strong> ve <strong>yem fabrikaları</strong> Onay Belgesi almadan çalışamaz (Onaysız: 41/1-b: {p_41b_ur} + Faaliyet Durdurma).
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">2</span> GEREKLİ TEKNİK DOSYA & ŞARTLI ONAY SÜRECİ</div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>Teknik Dosya:</strong> Dilekçe, beyanname, iş akış şeması, tesis yerleşim krokisi, HACCP planı, su analiz raporu, kapasite raporu, <strong>Ek-1 Teknik Personel Sözleşmesi</strong> ve <strong>Döner Sermaye Makbuzu</strong>.<br/>
              • <strong>Yerinde İnceleme:</strong> Alt yapı uygunsa önce <strong>3 aylık Şartlı Onay (TR-57-...)</strong> verilir (gerekirse +3 ay uzatılır).<br/>
              • <strong>Kesin Onay:</strong> 3 ay içinde HACCP ve üretim şartları yerinde doğrulanınca Kesin Onay Belgesi düzenlenir.
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#064E3B">3</span> EK-1 ZORUNLU PERSONEL TESCİLİ</div>
            <div class="p-tekerrur" style="margin-top:0">
              Çalıştırılacak mühendis/veteriner hekimin diploma sureti, SGK işe giriş bildirgesi ve noter/oda onaylı sözleşmesi dosyaya eklenip GGBS'ye işlenir. Personel ayrılırsa işletme <strong>30 gün içinde</strong> yenisini bildirmek zorundadır (40/1-ı: {p_40i}).
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 30/1 • m. 22/7 • Kayıt–Onay Yön. m. 5, 7 • Kanun Ek-1.<br/>
            <strong>Form:</strong> Yerinde İnceleme Formu; onaysız/eksikte Mühürleme + El Koyma Tutanağı + İPC Kararı (7201 SK ile tebliğ).<br/>
            <strong>5996 m. 30/1 &amp; Kayıt–Onay m. 5, 7:</strong> Onaya tabi tesisler Şartlı/Kesin Onay Belgesi almadan çalışamaz.<br/>
            <strong>41/1-b:</strong> Onay Belgesi almadan çalışma cezası: <strong>Üretim {p_41b_ur} • Depo/Satış {p_41b_dep}</strong> + faaliyet durdurma.<br/>
            <strong>5996 m. 22/7 &amp; Ek-1:</strong> Kapsamdaki işletmeler zorunlu teknik personel istihdam etmek zorundadır.<br/>
            <strong>40/1-ı:</strong> Zorunlu teknik personel çalıştırmama veya 30 gün içinde bildirmeme cezası: <strong>{p_40i}</strong>.
          </div>
          <div class="page-foot">Şube İşlemleri — 37 —</div>
        </section>
        """,
        "pill_text": "ŞUBE İŞLEMLERİ • ONAY & EK-1",
        "pill_rgb": (139, 19, 19),
        "slide_title": "İşletme Onay Belgesi ve Ek-1 Personel İşlemleri",
        "hl_label": "KAYIT–ONAY YÖN. m. 5, 7 • 3+3 AY ŞARTLI ONAY",
        "hl_val": f"TR-57-...  |  Onaysız: {p_41b_ur} + Durd.",
        "bullets": [
            "Kesimhane, et/süt/su ürünleri/yumurta işleme, hayvansal soğuk depo ve yem fabrikaları Onay Belgesine tabidir.",
            "Teknik dosya + HACCP + Ek-1 personel + Döner Sermaye makbuzu sonrası yerinde incelemeyle 3 ay Şartlı Onay verilir.",
            f"Ek-1 teknik personel ayrılışında 30 gün içinde yeni personel GGBS'ye işlenmelidir (40/1-ı: {p_40i})."
        ]
    })

    # SAYFA 38: İTHALAT, İHRACAT, TAKVİYE GIDA, TADAB & YEM İŞLEMLERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0A2E52"><span class="sec-band-badge">İŞLEM 3</span><div class="sec-band-title">İTHALAT, TAKVİYE, TADAB & YEM İŞLEMLERİ</div></div>

          <table class="chk-tbl">
            <thead><tr><th style="width:28%">İşlem Türü</th><th style="width:48%">Yapılacak İşlem & Gerekli Belgeler</th><th style="width:24%">Ücret / Sistem</th></tr></thead>
            <tbody>
              <tr><td><b>İthalat / İhracat</b><br/>(Sağlık Sertifikası)</td><td>GGBS ön bildirim, gümrük beyannamesi, analiz raporu ve Bitki/Hayvan Sağlık Sertifikası düzenlenmesi.</td><td>Döner Sermaye<br/>GGBS İthalat/İhr.</td></tr>
              <tr><td><b>Takviye Edici Gıda</b><br/>(Onay Başvurusu)</td><td>Bileşen listesi, etken madde dozajı, Türkçe etiket örneği ve analiz raporu ile onay numarası verilmesi.</td><td>Döner Sermaye<br/>GGBS Takviye</td></tr>
              <tr><td><b>Alkol / Tütün / Nargile</b><br/>(TADAB İşlemleri)</td><td>Satış Belgesi / Nargile Sunum Belgesi başvurusu, okul/ibadethane 100 m mesafe tespiti ve süre uzatımı.</td><td>TADAB Tarifesi<br/>İl/İlçe TADAB</td></tr>
              <tr><td><b>Yem İşletmeleri</b><br/>(Onay / Kayıt / Etiket)</td><td>Yem fabrikası onay, yem bayisi kayıt, karma yem ve yem katkı maddesi etiket/analiz kontrolü.</td><td>Döner Sermaye<br/>GGBS Yem</td></tr>
              <tr><td><b>Alo 174 / CİMER</b><br/>(Şikâyet Yönetimi)</td><td>İhbarın GGBS'den alınması, gizlilikle yerinde denetim, gerekirse numune ve 15 günde sonuç girişi.</td><td>Ücretsiz<br/>Alo 174 / GGBS</td></tr>
            </tbody>
          </table>

          <div class="mini-note"><strong>Döner Sermaye Kuralı:</strong> Tüm belge, sertifika ve analiz ücretleri her yıl Bakanlıkça yayımlanan <em>Döner Sermaye Birim Fiyat Listesi</em> üzerinden İl Müdürlüğü Döner Sermaye Saymanlığına yatırılır; makbuz dosyaya eklenir.</div>
          <div class="page-foot">Şube İşlemleri — 38 —</div>
        </section>
        """,
        "pill_text": "ŞUBE İŞLEMLERİ • ÖZEL",
        "pill_rgb": (10, 46, 82),
        "slide_title": "İthalat, Takviye Gıda, TADAB ve Yem İşlemleri",
        "hl_label": "GGBS • TADAB • ALO 174 • DÖNER SERMAYE",
        "hl_val": "5 TEMEL ŞUBE İŞLEM AKIŞI",
        "bullets": [
            "İthalat/İhracat ve Takviye Edici Gıda onayları GGBS üzerinden yürütülür; ücretler Döner Sermaye birim fiyatından alınır.",
            "TADAB işlemlerinde alkol/tütün satış belgesi, nargile sunum belgesi ve 100 m mesafe uygunluğu incelenir.",
            "Alo 174 ve CİMER ihbarları gizlilikle en geç 15 gün içinde sonuçlandırılıp GGBS'ye işlenir."
        ]
    })

    # SAYFA 39: YENİ ATANAN PERSONEL İÇİN GÜNLÜK İŞ AKIŞI & SİSTEMLER
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#1E3A8A"><span class="sec-band-badge">YENİ PERSONEL</span><div class="sec-band-title">GÜNLÜK İŞ AKIŞI & SİSTEMLER REHBERİ</div></div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#1E3A8A">1</span> GÖREVE BAŞLAMA & DENETİM ÇANTASI</div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>Yetkilendirme:</strong> Kontrol Görevlisi Kimlik Kartı ve GGBS kullanıcı yetkisi tanımlanır.<br/>
              • <strong>Saha Çantası:</strong> Kimlik kartı, kalibreli termometre, kızartma yağı polar cihazı/çubuğu, numune poşeti, mühür/etiket, GGBS/tutanak formları (Resmi Kontrol, Süre, Numune, El Koyma).
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#064E3B">2</span> SAHADA ADIM ADIM DENETİM SIRASI</div>
            <div class="p-tekerrur" style="margin-top:0">
              1) İşletmeye girişte <strong>Kontrol Görevlisi Kimliğini</strong> ibraz et.<br/>
              2) <strong>Kayıt/Onay Belgesi, Karekod</strong> ve varsa <strong>Ek-1 Personel</strong> durumunu kontrol et.<br/>
              3) Fiziki hijyen, soğuk zincir (+4°C/-18°C), STT/bozulmuş ürün, etiket ve fatura (izlenebilirlik) bak.<br/>
              4) Uygunsuzluk varsa: Hafifte <strong>Süre Verme</strong>, STT/sağlık riskinde <strong>El Koyma</strong>, şüphede <strong>Numune</strong>, kabahatte <strong>İPC Teklif/Karar</strong> düzenle; tümünü <strong>GGBS</strong>'ye işle.
            </div>
          </div>

          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">3</span> KULLANILAN RESMİ SİSTEMLER</div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>GGBS:</strong> Gıda Güvenliği Bilgi Sistemi (kayıt/onay, denetim, numune, İPC).<br/>
              • <strong>KAYSİS (24308110):</strong> Güncel kanun, yönetmelik, tebliğ ve talimatlar.<br/>
              • <strong>guvenilirgida.tarimorman.gov.tr:</strong> Taklit/tağşiş ifşa ve karekod sorgulama.
            </div>
          </div>
          <div class="page-foot">Yeni Personel — 39 —</div>
        </section>
        """,
        "pill_text": "YENİ PERSONEL • İŞ AKIŞI",
        "pill_rgb": (30, 58, 138),
        "slide_title": "Yeni Personel İçin Günlük İş Akışı ve Sistemler",
        "hl_label": "GGBS • KAYSİS • GÜVENİLİR GIDA • ALO 174",
        "hl_val": "4 ADIMDA SAHA DENETİM SÜRECİ",
        "bullets": [
            "Göreve başlarken Kontrol Görevlisi Kimlik Kartı ve GGBS yetkisi alınır; termometre, mühür, numune poşeti ve tutanaklar hazırlanır.",
            "Sahada: 1) Kimlik ibrazı, 2) Kayıt/Onay/Karekod/Ek-1, 3) Hijyen/Sıcaklık/STT/Etiket/Fatura, 4) Tutanak + GGBS girişi.",
            "Tüm güncel mevzuat KAYSİS (24308110) üzerinden, ifşa ve karekod ise guvenilirgida.tarimorman.gov.tr üzerinden takip edilir."
        ]
    })

    # SAYFA 40: ARKA KAPAK (HAZIRLAYAN VE DERLEYEN: Bahadır ŞENOĞLU)
    pages.append({
        "is_back": True,
        "html": f"""
        <section class="page back-cover">
          <div class="cover-top-bar"></div>
          <div class="back-center">
            {f'<img class="back-logo" src="{logo_uri}" alt="Logo" />' if logo_uri else ''}
            <div class="back-inst">Sinop İl Tarım ve Orman Müdürlüğü</div>
            <div class="back-branch">Gıda ve Yem Şube Müdürlüğü</div>
            <div class="credit-box">
              <div class="credit-title">HAZIRLAYAN VE DERLEYEN</div>
              <div class="credit-row"><strong>Bahadır ŞENOĞLU</strong></div>
            </div>
            <div class="back-links">
              KAYSİS (24308110) • GKGM • TADAB • guvenilirgida.tarimorman.gov.tr
            </div>
          </div>
          <div class="cover-footer">GYSYS • {year}</div>
        </section>
        """,
        "pill_text": "KÜNYE",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Sinop İl Tarım ve Orman Müdürlüğü",
        "hl_label": "HAZIRLAYAN VE DERLEYEN",
        "hl_val": "Bahadır ŞENOĞLU",
        "bullets": [
            f"Gıda ve Yem Şubesi İdari Para Cezası, Şube İşlemleri ve Saha Denetim El Kitabı ({year} — 40 Sayfa).",
            "YDO güncellendiğinde tüm tutarlar, El Kitabı, Kitapçık ve Sunum tek tıkla yenilenir.",
            "KAYSİS (24308110) • GKGM • TADAB • guvenilirgida.tarimorman.gov.tr"
        ]
    })

    import re as _re_foot
    _notlar_html = lambda _cls: f"""
        <section class="page inner-page {_cls}">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#334155"><span class="sec-band-badge">NOTLAR</span><div class="sec-band-title">ŞUBE &amp; SAHA NOTLARI</div></div>
          <div style="flex:1;border:0.35mm dashed #cbd5e1;border-radius:2mm;padding:3mm;display:flex;flex-direction:column;justify-content:space-between;">
            {''.join('<div style="border-bottom:0.25mm solid #e2e8f0;height:6.5mm;"></div>' for _ in range(13))}
          </div>
        </section>
    """
    _notlar_on = {"html": _notlar_html("p-even"), "pill_text": "NOTLAR", "pill_rgb": (51, 65, 85), "slide_title": "Şube ve Saha Notları", "hl_label": "GYSYS • SİNOP", "hl_val": "NOTLAR", "bullets": ["Saha denetimleri ve şube işlemleri için not alanı."]}
    _notlar_arka = {"html": _notlar_html("p-odd"), "pill_text": "NOTLAR", "pill_rgb": (51, 65, 85), "slide_title": "Şube ve Saha Notları", "hl_label": "GYSYS • SİNOP", "hl_val": "NOTLAR", "bullets": ["Saha denetimleri ve şube işlemleri için not alanı."]}
    pages.insert(1, _notlar_on)
    pages.insert(-1, _notlar_arka)
    if len(pages) > 40:
        del pages[38:len(pages)-2]
    for _idx in range(2, len(pages) - 2):
        _pnum = _idx - 1
        pages[_idx]["html"] = _re_foot.sub(r'<div class="page-foot">[^<]*?(— \d+ —)</div>', f'<div class="page-foot">— {_pnum} —</div>', pages[_idx]["html"])
    full_html = f"""<!doctype html>
<html lang="tr">
<head>
<meta charset="utf-8" />
<title>GYSYS {year} — Gıda ve Yem Şubesi İPC El Kitabı</title>
<style>
  @page {{ size: 105mm 148mm; margin: 0; }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; padding: 0; font-family: 'Segoe UI', Arial, sans-serif; color: #000000; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  .page {{ width: 105mm; height: 148mm; position: relative; overflow: hidden; page-break-after: always; background: #ffffff; }}

  .cover-top-bar {{ height: 3.5mm; background: linear-gradient(90deg, #8B1313 0%, #0A2E52 50%, #064E3B 100%); }}
  .cover-header {{ text-align: center; padding: 5mm 6mm 2mm; }}
  .tc-title {{ font-size: 10.5pt; font-weight: 900; color: #0A2E52; }}
  .sub-title {{ font-size: 8pt; font-weight: 700; color: #0f172a; margin-top: 0.7mm; }}
  .branch-title {{ font-size: 7.5pt; font-weight: 800; color: #064E3B; margin-top: 0.5mm; }}
  .cover-logo {{ width: 19mm; height: 19mm; object-fit: contain; margin: 2.5mm auto 2mm; display: block; }}
  .year-pill {{ display: inline-block; background: #8B1313; color: #ffffff; font-weight: 900; font-size: 8.5pt; padding: 1.1mm 6.5mm; border-radius: 999px; letter-spacing: 0.6px; }}
  .cover-box {{ margin: 3.5mm 6.5mm 2.5mm; height: 46mm; border-radius: 3.5mm; border: 1.2pt solid #94a3b8; display: flex; align-items: center; justify-content: center; padding: 4mm; }}
  .cover-box-inner {{ background: rgba(255,255,255,0.94); border-radius: 2.5mm; padding: 3.5mm 4.5mm; text-align: center; border: 0.8pt solid #cbd5e1; }}
  .law-kicker {{ font-size: 6.4pt; font-weight: 900; color: #064E3B; letter-spacing: 0.4px; margin-bottom: 1.2mm; }}
  .cover-main-title {{ font-size: 10.8pt; font-weight: 900; color: #0A2E52; line-height: 1.24; }}
  .cover-dots {{ margin: 2.5mm 6.5mm; padding: 1.8mm 2.2mm; border: 0.7pt solid #cbd5e1; border-radius: 2.2mm; display: flex; flex-wrap: wrap; justify-content: center; gap: 1.2mm 2.4mm; background: #f8fafc; }}
  .dot-item {{ font-size: 5.2pt; font-weight: 800; color: #0f172a; display: inline-flex; align-items: center; gap: 1mm; }}
  .dot-item i {{ width: 1.9mm; height: 1.9mm; border-radius: 50%; display: inline-block; }}
  .cover-footer {{ position: absolute; bottom: 0; left: 0; right: 0; height: 7.5mm; background: #0A2E52; color: #ffffff; font-size: 6.6pt; font-weight: 800; letter-spacing: 1px; display: flex; align-items: center; justify-content: center; border-top: 1.1mm solid #064E3B; }}

  .inner-page {{ padding: 4mm 5.5mm 6.2mm 5.5mm; }}
  .p-odd {{ padding-right: 8.2mm; }}
  .p-even {{ padding-left: 8.2mm; }}

  .thumb-tab {{ position: absolute; width: 5.2mm; padding: 2.8mm 0; color: #ffffff; font-size: 4.8pt; font-weight: 900; writing-mode: vertical-rl; text-align: center; letter-spacing: 0.4px; }}
  .thumb-left {{ left: 0; border-radius: 0 1.8mm 1.8mm 0; transform: rotate(180deg); }}
  .thumb-right {{ right: 0; border-radius: 1.8mm 0 0 1.8mm; }}

  .page-head {{ font-size: 5.3pt; color: #0f172a; font-weight: 700; border-bottom: 0.9pt solid #0A2E52; padding-bottom: 0.8mm; margin-bottom: 2mm; }}

  .sec-band {{ border-radius: 2mm; padding: 1.7mm 2.5mm; color: #ffffff; display: flex; align-items: center; gap: 2mm; margin-bottom: 2mm; }}
  .sec-band-badge {{ background: #ffffff; color: #0f172a; border-radius: 1.2mm; padding: 0.5mm 1.8mm; font-size: 5.4pt; font-weight: 900; white-space: nowrap; }}
  .sec-band-title {{ font-size: 7.5pt; font-weight: 900; line-height: 1.15; color: #ffffff; }}

  .toc-head {{ font-size: 7.8pt; font-weight: 900; color: #0A2E52; border-bottom: 1.1pt solid #0A2E52; padding-bottom: 0.45mm; margin-bottom: 1mm; }}
  .toc-sec {{ color: #ffffff; font-size: 5.2pt; font-weight: 900; padding: 0.55mm 1.8mm; border-radius: 1mm; margin-top: 1mm; margin-bottom: 0.3mm; }}
  .toc-row {{ display: flex; justify-content: space-between; gap: 1.5mm; font-size: 5.05pt; color: #0f172a; font-weight: 600; padding: 0.32mm 0.8mm; border-bottom: 0.3pt dotted #94a3b8; }}
  .toc-row b {{ color: #0A2E52; font-weight: 900; }}

  .p-card, .ref-card {{ border: 0.85pt solid #64748b; border-radius: 2mm; padding: 1.7mm 2.2mm; margin-bottom: 1.8mm; background: #ffffff; }}
  .p-card-top {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 1.5mm; margin-bottom: 0.8mm; }}
  .p-card-title {{ font-size: 6.8pt; font-weight: 900; color: #000000; line-height: 1.2; }}
  .p-bent {{ color: #ffffff; font-size: 5.6pt; font-weight: 900; padding: 0.45mm 1.8mm; border-radius: 1mm; white-space: nowrap; }}
  .p-pills {{ display: flex; flex-wrap: wrap; gap: 0.9mm; margin-bottom: 1.1mm; }}
  .ref-pill {{ font-size: 5pt; color: #0f172a; font-weight: 600; background: #f1f5f9; border: 0.55pt solid #94a3b8; border-radius: 0.8mm; padding: 0.3mm 1.2mm; }}

  .ref-h {{ font-size: 6.7pt; font-weight: 900; color: #000000; display: flex; align-items: center; gap: 1.4mm; margin-bottom: 1.3mm; }}
  .nb {{ width: 4mm; height: 4mm; border-radius: 50%; color: #ffffff; font-size: 6pt; font-weight: 900; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; }}

  .tiers-grid {{ display: flex; gap: 1.1mm; width: 100%; }}
  .tier-box {{ flex: 1; background: #ffffff; border: 0.8pt solid #94a3b8; border-radius: 1.2mm; padding: 0.95mm 1.1mm; text-align: center; }}
  .tier-red {{ background: #fff1f2; border-color: #8B1313; }}
  .tier-lbl {{ font-size: 4.9pt; font-weight: 800; color: #0f172a; margin-bottom: 0.3mm; }}
  .tier-val {{ font-size: 6.8pt; font-weight: 900; white-space: nowrap; }}

  .p-foot-row {{ display: flex; justify-content: space-between; font-size: 5.1pt; color: #0f172a; font-weight: 600; margin-top: 0.9mm; padding-top: 0.65mm; border-top: 0.45pt solid #cbd5e1; }}
  .tag-red {{ color: #8B1313; font-weight: 900; }}
  .tag-gray {{ color: #0f172a; font-weight: 800; }}
  .p-tekerrur {{ font-size: 5.15pt; color: #0f172a; font-weight: 600; line-height: 1.32; margin-top: 0.9mm; }}

  .law-sum {{ border: 0.8pt solid #64748b; border-left: 1.6mm solid; border-radius: 1.8mm; padding: 1.8mm 2.2mm; background: #f8fafc; }}
  .ls-head {{ font-size: 5.8pt; font-weight: 900; margin-bottom: 1mm; letter-spacing: 0.3px; }}
  .ls-block {{ margin-bottom: 1.1mm; padding-bottom: 0.9mm; border-bottom: 0.35pt dashed #cbd5e1; }}
  .ls-block:last-child {{ margin-bottom: 0; padding-bottom: 0; border-bottom: none; }}
  .ls-code {{ font-size: 5.3pt; font-weight: 900; margin-bottom: 0.3mm; }}
  .ls-txt {{ font-size: 5.15pt; line-height: 1.34; font-weight: 500; color: #0f172a; }}

  .az-tbl {{ width: 100%; border-collapse: collapse; font-size: 4.55pt; }}
  .az-tbl th {{ background: #115E59; color: #ffffff; padding: 0.7mm 0.85mm; text-align: left; font-weight: 900; }}
  .az-tbl td {{ padding: 0.52mm 0.85mm; border-bottom: 0.3pt solid #cbd5e1; color: #000000; font-weight: 600; line-height: 1.18; }}
  .az-tbl tr:nth-child(even) {{ background: #f8fafc; }}
  .c-s {{ text-align: center; color: #8B1313; }}
  .c-m {{ font-weight: 900; color: #0A2E52; white-space: nowrap; }}

  .sub-strip {{ font-size: 4.9pt; font-weight: 700; color: #1e293b; background: #f1f5f9; border: 0.5pt solid #cbd5e1; border-radius: 1.2mm; padding: 0.8mm 1.6mm; margin-bottom: 1.5mm; }}
  .chk-tbl {{ width: 100%; border-collapse: collapse; font-size: 4.75pt; }}
  .chk-tbl th {{ background: #0f172a; color: #ffffff; padding: 0.8mm 0.9mm; text-align: left; font-weight: 900; }}
  .chk-tbl td {{ padding: 0.72mm 0.9mm; border-bottom: 0.35pt solid #cbd5e1; color: #0f172a; font-weight: 500; line-height: 1.25; vertical-align: top; }}
  .chk-tbl tr:nth-child(even) {{ background: #f8fafc; }}
  .mini-note {{ margin-top: 1.5mm; padding: 1.2mm 1.8mm; background: #fffbeb; border: 0.6pt solid #f59e0b; border-left: 1.4mm solid #b45309; border-radius: 1.2mm; font-size: 4.8pt; line-height: 1.3; color: #0f172a; font-weight: 600; }}

  .page-foot {{ position: absolute; bottom: 1.8mm; left: 6mm; right: 6mm; font-size: 5pt; font-weight: 700; color: #0f172a; text-align: center; border-top: 0.45pt solid #94a3b8; padding-top: 0.5mm; }}

  .back-cover {{ display: flex; flex-direction: column; }}
  .back-center {{ flex: 1; display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 8mm; text-align: center; }}
  .back-logo {{ width: 24mm; height: 24mm; object-fit: contain; margin-bottom: 4mm; }}
  .back-inst {{ font-size: 9pt; font-weight: 900; color: #0A2E52; }}
  .back-branch {{ font-size: 7.5pt; font-weight: 800; color: #064E3B; margin-top: 1mm; margin-bottom: 5mm; }}
  .credit-box {{ width: 100%; border: 0.9pt solid #64748b; border-radius: 2.5mm; padding: 4mm 4.5mm; text-align: center; background: #ffffff; }}
  .credit-title {{ font-size: 6.4pt; font-weight: 900; color: #8B1313; letter-spacing: 0.5px; margin-bottom: 1.8mm; }}
  .credit-row {{ font-size: 8pt; color: #000000; font-weight: 800; }}
  .back-links {{ margin-top: 6mm; font-size: 5.5pt; font-weight: 600; color: #0f172a; }}
</style>
</head>
<body>
{''.join(p["html"] for p in pages)}
</body>
</html>"""

    return full_html, pages


def build_scaled_single_pdf(single_pdf_path, out_path, page_w, page_h):
    """Tek sayfalık PDF'i belirtilen hedef boyuta (örn. A6 veya A5 tam sayfa) sıralı olarak ölçekler."""
    src = fitz.open(single_pdf_path)
    out = fitz.open()
    for i in range(len(src)):
        p = out.new_page(width=page_w, height=page_h)
        p.show_pdf_page(fitz.Rect(0, 0, page_w, page_h), src, i)
    out.save(out_path, deflate=True)
    out.close()
    src.close()


def build_spread_booklet(single_pdf_path, out_path, page_w, page_h):
    """Tek sayfalık PDF'ten belirtilen yatay kağıt boyutunda (A5 Yatay veya A4 Yatay) 2'li tel dikiş kitapçık üretir."""
    src = fitz.open(single_pdf_path)
    n = len(src)
    padded = list(range(n))
    while len(padded) % 4 != 0:
        padded.insert(-1, None)

    out = fitz.open()
    half = page_w / 2

    total = len(padded)
    for i in range(0, total // 2):
        left_idx = padded[total - 1 - i] if i % 2 == 0 else padded[i]
        right_idx = padded[i] if i % 2 == 0 else padded[total - 1 - i]
        p = out.new_page(width=page_w, height=page_h)
        if left_idx is not None:
            p.show_pdf_page(fitz.Rect(0, 0, half, page_h), src, left_idx)
        if right_idx is not None:
            p.show_pdf_page(fitz.Rect(half, 0, page_w, page_h), src, right_idx)

    out.save(out_path, deflate=True)
    out.close()
    src.close()


def build_presentation(a6_pdf_path, pages_meta, out_pptx_path, year):
    src = fitz.open(a6_pdf_path)
    total_pages = len(src)
    tmp_dir = tempfile.mkdtemp(prefix="gysys_slides_")
    page_imgs = []
    for i in range(total_pages):
        pix = src[i].get_pixmap(dpi=220)
        img_p = os.path.join(tmp_dir, f"page_{i+1:02d}.png")
        pix.save(img_p)
        page_imgs.append(img_p)
    src.close()

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    C_BG = RGBColor(10, 74, 114)
    C_NAVY = RGBColor(11, 29, 54)
    C_BOX = RGBColor(18, 42, 74)
    C_RED = RGBColor(139, 19, 19)
    C_GREEN = RGBColor(6, 78, 59)
    C_GOLD = RGBColor(217, 155, 38)
    C_WHITE = RGBColor(255, 255, 255)
    C_LIGHT = RGBColor(226, 232, 240)
    C_MINT = RGBColor(110, 231, 183)
    C_MUTED = RGBColor(148, 163, 184)
    logo_path = os.path.join(ASSETS_DIR, "bakanlik_logo.png")

    def add_bg_chrome(slide, is_cover=False):
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(10, 46, 82) if is_cover else C_BG

        tb = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
        tb.fill.solid(); tb.fill.fore_color.rgb = C_RED if is_cover else C_GOLD; tb.line.fill.background()

        bb = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.42), Inches(13.333), Inches(0.08))
        bb.fill.solid(); bb.fill.fore_color.rgb = C_GREEN; bb.line.fill.background()

    # SLAYT 1: KAPAK
    s1 = prs.slides.add_slide(blank)
    add_bg_chrome(s1, is_cover=True)
    if os.path.exists(logo_path):
        s1.shapes.add_picture(logo_path, Inches(0.6), Inches(0.55), width=Inches(1.2), height=Inches(1.2))

    tb_i = s1.shapes.add_textbox(Inches(2.0), Inches(0.62), Inches(5.8), Inches(1.1))
    tf = tb_i.text_frame; tf.word_wrap = True
    p0 = tf.paragraphs[0]; p0.text = "T.C. SİNOP VALİLİĞİ"; p0.font.name = "Segoe UI"; p0.font.size = Pt(18); p0.font.bold = True; p0.font.color.rgb = C_WHITE
    p1 = tf.add_paragraph(); p1.text = "İl Tarım ve Orman Müdürlüğü"; p1.font.name = "Segoe UI"; p1.font.size = Pt(14); p1.font.color.rgb = C_LIGHT
    p2 = tf.add_paragraph(); p2.text = "Gıda ve Yem Şube Müdürlüğü"; p2.font.name = "Segoe UI"; p2.font.size = Pt(14); p2.font.bold = True; p2.font.color.rgb = C_MINT

    pill = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), Inches(2.1), Inches(2.0), Inches(0.44))
    pill.adjustments[0] = 0.5
    pill.fill.solid(); pill.fill.fore_color.rgb = C_RED; pill.line.fill.background()
    ptf = pill.text_frame; ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
    pp = ptf.paragraphs[0]; pp.text = f"{year} YILI"; pp.alignment = PP_ALIGN.CENTER; pp.font.name = "Segoe UI"; pp.font.size = Pt(13); pp.font.bold = True; pp.font.color.rgb = C_WHITE

    tbt = s1.shapes.add_textbox(Inches(0.6), Inches(2.75), Inches(7.2), Inches(1.8))
    ttf = tbt.text_frame; ttf.word_wrap = True
    tp = ttf.paragraphs[0]; tp.text = "GIDA VE YEM ŞUBESİ\nİDARİ PARA CEZASI İŞLEMLERİ\nEL KİTABI (5996•4733•4250•5977•5262)"; tp.font.name = "Segoe UI"; tp.font.size = Pt(24); tp.font.bold = True; tp.font.color.rgb = C_WHITE

    gold = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(4.75), Inches(2.5), Inches(0.06))
    gold.fill.solid(); gold.fill.fore_color.rgb = C_GOLD; gold.line.fill.background()

    for idx, sec in enumerate(SECTIONS):
        col, row = idx % 3, idx // 3
        btn = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6 + col * 2.35), Inches(5.1 + row * 0.65), Inches(2.2), Inches(0.46))
        btn.adjustments[0] = 0.15
        btn.fill.solid(); btn.fill.fore_color.rgb = RGBColor(*sec["rgb"])
        btn.line.color.rgb = C_WHITE; btn.line.width = Pt(0.5)
        btf = btn.text_frame; btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        bp = btf.paragraphs[0]; bp.text = sec["short"]; bp.alignment = PP_ALIGN.CENTER; bp.font.name = "Segoe UI"; bp.font.size = Pt(10); bp.font.bold = True; bp.font.color.rgb = C_WHITE

    ft1 = s1.shapes.add_textbox(Inches(0.6), Inches(6.88), Inches(5.0), Inches(0.32))
    fp1 = ft1.text_frame.paragraphs[0]; fp1.text = f"SİNOP • {year}  •  1 / {total_pages}"; fp1.font.name = "Segoe UI"; fp1.font.size = Pt(11); fp1.font.color.rgb = C_LIGHT

    fr1 = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.15), Inches(0.42), Inches(4.62), Inches(6.62))
    fr1.adjustments[0] = 0.03
    fr1.fill.solid(); fr1.fill.fore_color.rgb = C_WHITE; fr1.line.fill.background()
    s1.shapes.add_picture(page_imgs[0], Inches(8.28), Inches(0.55), width=Inches(4.36), height=Inches(6.36))

    # SLAYT 2..16
    for i in range(1, total_pages):
        meta = pages_meta[i]
        s = prs.slides.add_slide(blank)
        add_bg_chrome(s, is_cover=False)

        panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.45), Inches(0.35), Inches(6.85), Inches(6.75))
        panel.adjustments[0] = 0.04
        panel.fill.solid(); panel.fill.fore_color.rgb = C_NAVY
        panel.line.color.rgb = C_GOLD; panel.line.width = Pt(1.2)

        p_rgb = meta.get("pill_rgb", (217, 155, 38))
        bpill = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(0.62), Inches(4.4), Inches(0.42))
        bpill.adjustments[0] = 0.5
        bpill.fill.solid(); bpill.fill.fore_color.rgb = RGBColor(*p_rgb); bpill.line.fill.background()
        btf = bpill.text_frame; btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        bp = btf.paragraphs[0]; bp.text = meta.get("pill_text", ""); bp.alignment = PP_ALIGN.CENTER; bp.font.name = "Segoe UI"; bp.font.size = Pt(11); bp.font.bold = True; bp.font.color.rgb = C_WHITE

        tb = s.shapes.add_textbox(Inches(0.75), Inches(1.18), Inches(6.25), Inches(1.0))
        tf = tb.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.text = meta.get("slide_title", ""); p.font.name = "Segoe UI"; p.font.size = Pt(21); p.font.bold = True; p.font.color.rgb = C_WHITE

        hbox = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(2.25), Inches(6.25), Inches(1.28))
        hbox.adjustments[0] = 0.08
        hbox.fill.solid(); hbox.fill.fore_color.rgb = C_BOX
        hbox.line.color.rgb = C_GOLD; hbox.line.width = Pt(1.2)
        htf = hbox.text_frame; htf.vertical_anchor = MSO_ANCHOR.MIDDLE; htf.word_wrap = True
        hp0 = htf.paragraphs[0]; hp0.text = meta.get("hl_label", ""); hp0.alignment = PP_ALIGN.CENTER; hp0.font.name = "Segoe UI"; hp0.font.size = Pt(10.5); hp0.font.color.rgb = C_LIGHT
        hp1 = htf.add_paragraph(); hp1.text = meta.get("hl_val", ""); hp1.alignment = PP_ALIGN.CENTER; hp1.font.name = "Segoe UI"; hp1.font.size = Pt(18); hp1.font.bold = True; hp1.font.color.rgb = C_WHITE

        mbox = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(3.72), Inches(6.25), Inches(2.45))
        mbox.adjustments[0] = 0.05
        mbox.fill.solid(); mbox.fill.fore_color.rgb = C_BOX
        mbox.line.color.rgb = RGBColor(40, 72, 112); mbox.line.width = Pt(0.8)
        mtf = mbox.text_frame; mtf.word_wrap = True; mtf.margin_left = Inches(0.2); mtf.margin_right = Inches(0.2); mtf.margin_top = Inches(0.18)
        for b_idx, bullet in enumerate(meta.get("bullets", [])):
            mp = mtf.paragraphs[0] if b_idx == 0 else mtf.add_paragraph()
            mp.text = f"▸  {bullet}"
            mp.space_after = Pt(8)
            mp.font.name = "Segoe UI"; mp.font.size = Pt(12); mp.font.color.rgb = C_LIGHT

        bar_bg = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(6.38), Inches(6.25), Inches(0.08))
        bar_bg.fill.solid(); bar_bg.fill.fore_color.rgb = RGBColor(35, 62, 96); bar_bg.line.fill.background()
        prog_w = 6.25 * ((i + 1) / total_pages)
        bar_fg = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(6.38), Inches(prog_w), Inches(0.08))
        bar_fg.fill.solid(); bar_fg.fill.fore_color.rgb = C_GOLD; bar_fg.line.fill.background()

        fl = s.shapes.add_textbox(Inches(0.75), Inches(6.55), Inches(4.5), Inches(0.32))
        flp = fl.text_frame.paragraphs[0]; flp.text = "Sinop İl Tarım ve Orman Müdürlüğü • Gıda ve Yem Şube"; flp.font.name = "Segoe UI"; flp.font.size = Pt(10); flp.font.color.rgb = C_MUTED
        fr_n = s.shapes.add_textbox(Inches(5.6), Inches(6.55), Inches(1.4), Inches(0.32))
        frp = fr_n.text_frame.paragraphs[0]; frp.text = f"{i + 1} / {total_pages}"; frp.alignment = PP_ALIGN.RIGHT; frp.font.name = "Segoe UI"; frp.font.size = Pt(11); frp.font.bold = True; frp.font.color.rgb = C_WHITE

        fr = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.95), Inches(0.35), Inches(4.82), Inches(6.75))
        fr.adjustments[0] = 0.03
        fr.fill.solid(); fr.fill.fore_color.rgb = C_WHITE; fr.line.fill.background()
        s.shapes.add_picture(page_imgs[i], Inches(8.1), Inches(0.48), width=Inches(4.52), height=Inches(6.49))

    prs.save(out_pptx_path)
    shutil.rmtree(tmp_dir, ignore_errors=True)


def export_pptx_to_pdf(pptx_path, out_pdf_path):
    """PowerPoint COM ile .pptx dosyasını birebir 16:9 PDF'e dönüştürür (Ekranda Aç önizlemesi için)."""
    ps = (
        f"$ppt = New-Object -ComObject PowerPoint.Application; "
        f"try {{ "
        f"$pres = $ppt.Presentations.Open('{os.path.abspath(pptx_path)}', $true, $false, $false); "
        f"$pres.SaveAs('{os.path.abspath(out_pdf_path)}', 32); "
        f"$pres.Close(); "
        f"}} finally {{ $ppt.Quit(); }}"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--year", type=int, default=2026)
    args = parser.parse_args()
    year = args.year

    os.makedirs(DOCS_DIR, exist_ok=True)
    with open(EXCEL_JSON, "r", encoding="utf-8") as f:
        raw = json.load(f)
    fines = raw.get("TümCezalar", raw) if isinstance(raw, dict) else raw

    single_tmp_pdf = os.path.join(DOCS_DIR, "_single_temp.pdf")
    el_kitabi_pdf = os.path.join(DOCS_DIR, "IPC_El_Kitabi.pdf")      # A5/2 (A6 dikey 105x148 mm) tek sayfa sıralı
    kitapcik_pdf = os.path.join(DOCS_DIR, "IPC_Kitapcigi.pdf")       # A5 tam sayfa (148x210 mm) tek sayfa sıralı
    sunum_pptx = os.path.join(DOCS_DIR, "IPC_El_Kitabi_Sunumu.pptx")
    sunum_pdf = os.path.join(DOCS_DIR, "IPC_El_Kitabi_Sunumu.pdf")

    html, pages_meta = build_pages_and_slides_data(fines, year)
    render_html_to_pdf(html, single_tmp_pdf)
    build_scaled_single_pdf(single_tmp_pdf, el_kitabi_pdf, 297.64, 419.53)  # A6 (105x148 mm) tek sayfa sirali (36 sayfa)
    build_spread_booklet(single_tmp_pdf, kitapcik_pdf, 595.28, 419.53)      # A5 Yatay (210x148 mm) 2xA6 tel dikis kitapcik (18 yaprak)
    build_presentation(single_tmp_pdf, pages_meta, sunum_pptx, year)
    try:
        export_pptx_to_pdf(sunum_pptx, sunum_pdf)
    except Exception:
        pass
    try:
        os.remove(single_tmp_pdf)
    except OSError:
        pass

    meta = {
        "activeYear": year,
        "year": year,
        "docsYear": year,
        "recordCount": len(fines),
        "pages": len(pages_meta),
        "updatedAt": datetime.now().isoformat()
    }
    with open(META_JSON, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    print(json.dumps({"success": True, "year": year, "recordCount": len(fines), "pages": len(pages_meta)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
