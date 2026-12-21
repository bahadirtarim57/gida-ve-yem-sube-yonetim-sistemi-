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
              <div class="law-kicker">5996 • 4733 • 4250 • 5977 • 5262</div>
              <div class="cover-main-title">İDARİ PARA CEZASI<br/>İŞLEMLERİ<br/>EL KİTABI</div>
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

          <div class="toc-sec" style="background:#334155">USUL VE YETKİ</div>
          <div class="toc-row"><span>Süreler, Yetki, İtiraz (Sulh Ceza / İdare Mah.)</span><b>3</b></div>

          <div class="toc-sec" style="background:#0A2E52">BÖLÜM 1 — GIDA VE YEM GÜVENİLİRLİĞİ (5996 SK)</div>
          <div class="toc-row"><span>Sağlığa Zararlı Gıda (40/1-a) & Zararlı Yem (40/1-b)</span><b>4</b></div>
          <div class="toc-row"><span>Temas Eden Malzeme (40/1-c) & Kalıntı/Bulaşan (40/1-d)</span><b>5</b></div>
          <div class="toc-row"><span>Onaysız Özel Ürün (40/1-ğ) & Ek-1 Personel (40/1-ı)</span><b>6</b></div>
          <div class="toc-row"><span>Türk Gıda Kodeksi (40/1-j) & Yasaklama / RASFF (40/1-e, m)</span><b>7</b></div>
          <div class="toc-row"><span>Geri Çekme, Bildirim, Acil Durum & İthalat/İhracat (40/1-f,g,h,n,o • 41/1-ı)</span><b>8</b></div>

          <div class="toc-sec" style="background:#8B1313">BÖLÜM 2 — TAKLİT, TAĞŞİŞ VE ETİKET</div>
          <div class="toc-row"><span>Taklit ve Tağşiş — %1 Ciro (40/1-l)</span><b>9</b></div>
          <div class="toc-row"><span>Etiket–Analiz Uyuşmazlığı & Yanıltıcı Tanıtım (40/1-k)</span><b>10</b></div>

          <div class="toc-sec" style="background:#0B4F71">BÖLÜM 3 — HİJYEN VE HACCP</div>
          <div class="toc-row"><span>Hijyen Esasları ve HACCP Sistemi (41/1-a)</span><b>11</b></div>

          <div class="toc-sec" style="background:#9A3412">BÖLÜM 4 — ONAY, KAYIT VE KONTROL</div>
          <div class="toc-row"><span>Onaysız (41/1-b) ve Kayıtsız (41/1-c) Çalışma</span><b>12</b></div>
          <div class="toc-row"><span>Kontrolü Engelleme (41/1-ç) & Evrakta Sahtecilik (42/1)</span><b>13</b></div>

          <div class="toc-sec" style="background:#064E3B">BÖLÜM 5 — STT, KAREKOD VE İZLENEBİLİRLİK</div>
          <div class="toc-row"><span>Bozulmuş / STT Geçmiş Ürün (41/1-d) & Karekod (41/1-e)</span><b>14</b></div>
          <div class="toc-row"><span>İzlenebilirlik (40/1-ğ) & Ürün Tebliğleri</span><b>15</b></div>

          <div class="toc-sec" style="background:#115E59">BÖLÜM 6 — ALKOL, TÜTÜN, GDO, ORGANİK & FİHRİST</div>
          <div class="toc-row"><span>Alkol & Tütün Belgesiz, İnternet ve Nargile Satışı (4733 SK)</span><b>16</b></div>
          <div class="toc-row"><span>22:00–06:00 Alkol Satışı, Reklam & 18 Yaş Altı (4250 & 4207 SK)</span><b>17</b></div>
          <div class="toc-row"><span>Biyogüvenlik / GDO (5977 SK) & Organik Tarım (5262 SK)</span><b>18</b></div>
          <div class="toc-row"><span>Fihrist</span><b>19</b></div>

          <div class="page-foot">— 2 —</div>
        </section>
        """,
        "pill_text": "İÇİNDEKİLER",
        "pill_rgb": (17, 94, 89),
        "slide_title": "İçindekiler",
        "hl_label": f"{year} YILI GIDA VE YEM ŞUBESİ EL KİTABI",
        "hl_val": "5 KANUN  |  6 BÖLÜM  |  20 SAYFA",
        "bullets": [
            "Usul, Süreler ve Yetki (s. 3): Sulh Ceza vs. İdare Mahkemesi itiraz farkı dahil.",
            "Bölüm 1–5 (s. 4–15): 5996 SK tüm maddeleri (m. 40, 41, 42 — ithalat/ihracat ve geri çekme dahil).",
            "Bölüm 6 (s. 16–19): Alkol/Tütün (4733 & 4250), GDO (5977), Organik (5262) ve Fihrist."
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

    # SAYFA 4: BÖLÜM 1 — SAĞLIĞA ZARARLI GIDA (40/1-a) & ZARARLI YEM (40/1-b)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          {thumb_tab(4, 0)}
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
              ("5996 m. 21/2 & Yem Arzı Yön. m. 5 (40/1-b)", "Hayvan sağlığı için tehlike oluşturan, bozulmuş veya Aflatoksin B1 / ağır metal limitini aşan yemler arz edilemez; toplatılır, imha edilir ve İPC kesilir (3 yıl tekrarda 2×)."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 4 —</div>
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
          {thumb_tab(5, 0)}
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
              ("5996 m. 21/3 & TGK Temas Malz. Yön. m. 5 (40/1-c)", "Ambalaj, kap, ekipman ve gıda ile temas eden plastik/metal/seramik malzemeler insan sağlığını tehlikeye atacak miktarda madde geçişine (migrasyon) yol açamaz, gıdanın tadını/kokusunu/bileşimini bozamaz."),
              ("5996 m. 21/5 (40/1-d)", "Pestisit, veteriner ilacı kalıntısı veya bulaşan maksimum limitlerini aşan gıda/yem piyasaya arz edilemez. Aykırılık sadece şekli etiket bilgisindeyse alt kademe ceza uygulanır."),
              ("Bulaşanlar (2023) & Pestisit MRL (2021) m. 5", "Aflatoksin, okratoksin, kurşun, kadmiyum, cıva veya MRL üstü pestisit tespitinde (Talimat 23128520 / 18400054) hasat geciktirme, toplatma, imha ve İPC uygulanır."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 5 —</div>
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
          {thumb_tab(6, 0)}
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
              ("5996 m. 28/1 & Takviye Edici Gıdalar Yön. m. 5, 12 (40/1-ğ)", "Takviye edici gıdalar (vitamin, mineral, bitkisel kapsül/tablet vb.) ile özel tıbbi amaçlı/bebek beslenme ürünleri Bakanlıktan onay numarası alınmadan üretilemez, ithal edilemez ve satılamaz. Onaysız ürünlere el konulur."),
              ("5996 m. 22/7 & Kanun Ek-1 Listesi (40/1-ı)", "Et/süt/su ürünleri işleme, kesimhane, yemek fabrikası, 30 HP üzeri veya 10+ çalışanlı un/ekmek/yağ/şekerli mamul/içecek tesisleri ile yem fabrikaları; işin nev'ine göre Gıda/Ziraat/Su Ürünleri/Kimya Mühendisi veya Veteriner Hekim istihdam etmek zorundadır."),
              ("Tekerrür", "Her iki fiilin 3 yıl içinde tekrarında ceza 2 katı uygulanır."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 6 —</div>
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
          {thumb_tab(7, 0)}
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
              ("5996 m. 23/1 & TGK Katkı Maddeleri Yön. m. 5 (40/1-j)", "Gıda, katkı maddesi ve aroma vericiler Türk Gıda Kodeksi Yönetmeliği ile ilgili ürün tebliğlerindeki (tuz, nem, yağ, protein, katkı üst limiti, raf ömrü) kriterlere uymak zorundadır."),
              ("5996 m. 21/6 (40/1-e)", "Bakanlık tarafından insan, hayvan veya bitki sağlığı gerekçesiyle belirli ürün/bölgeler için getirilen geçici kısıtlama veya yasaklamalara aykırı hareket edilemez."),
              ("5996 m. 25/2 (40/1-m)", "Ulusal veya uluslararası Hızlı Uyarı Sistemi (RASFF) bildirimine istinaden Bakanlıkça verilen acil geri çağırma ve toplatma talimatlarına derhal uyulur."),
          ], "#0A2E52")}
          <div class="page-foot">Bölüm 1 — 7 —</div>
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
          {thumb_tab(8, 0)}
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
          <div class="page-foot">Bölüm 1 — 8 —</div>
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
          {thumb_tab(9, 1)}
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
              ("5996 m. 24/3 & Taklit–Tağşiş Yön. m. 5–7 (RG 16.04.2021)", "Ürünü şeklen başka ürüne benzetmek (taklit) veya değerini düşürecek yabancı madde katmak / öz unsurunu eksiltmek (tağşiş) yasaktır. Ceza = fiilden bir önceki mali yıl gayri safi geliri × %1. Yeni işletmede veya gelir tespit edilemezse doğrudan Alt Sınır kesilir."),
              ("Tekerrür ve Kamuoyu İfşası", "3 yıl içinde 1. tekrarda alt ve üst sınır 2 katına çıkar; 2. tekrarda 1–5 yıl hapis + sektörden men uygulanır. Kesinleşen firmalar guvenilirgida.tarimorman.gov.tr'de ifşa edilir."),
              ("Başlıca Tebliğ İhlalleri", "Et Teb. m. 5 (tek tırnaklı/kanatlı/MAE karıştırma, kasapta hazır kıyma) • Peynir 2015/6 m. 5 (bitkisel yağ/nişasta) • Zeytinyağı 2017/26 m. 5 (tohum yağı) • Bal Teb. m. 5 (C4/şeker şurubu) • Çay/Baharat (Sudan/gıda boyası)."),
          ], "#8B1313")}
          <div class="page-foot">Bölüm 2 — 9 —</div>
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
          {thumb_tab(10, 1)}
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
          <div class="page-foot">Bölüm 2 — 10 —</div>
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
          {thumb_tab(11, 2)}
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
              ("5996 m. 29/2 & Gıda Hijyeni Yön. m. 5–6 (RG 17.12.2011)", "İşletmeci üretim, işleme, depolama ve satışın her aşamasında zemin-duvar-ekipman temizliği, içilebilir su, haşere mücadelesi, atık yönetimi, soğuk zincir sıcaklığı ve personel hijyenini sağlamak zorundadır. Ağır hijyen ihlalinde faaliyet durdurulur."),
              ("5996 m. 29/3 & Gıda Hijyeni Yön. m. 7", "Birincil üretim hariç tüm gıda ve yem işletmecileri HACCP (Tehlike Analizi ve Kritik Kontrol Noktaları) prosedürlerini kurar, uygular ve kayıtlarını denetime hazır tutar."),
              ("Özel Hijyen Yönetmelikleri", "Hayvansal Gıdalar Özel Hijyen m. 5 (et/süt soğuk zincir) • Okul Kantinleri Yön. m. 5–6 (yasaklı gıda ve hijyen eğitimi) • Kızartma Yağları Yön. m. 5 (%25 polar madde üst sınırı)."),
          ], "#0B4F71")}
          <div class="page-foot">Bölüm 3 — 11 —</div>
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
          {thumb_tab(12, 3)}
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
              ("Onaya Tabi Tesisler (5996 m. 30/1 & Kayıt–Onay Yön. m. 5, 7)", "Kesimhaneler, parçalama tesisleri, et/kıyma/süt/yumurta/su ürünleri işleme tesisleri, soğuk hava depoları ve yem fabrikaları faaliyete geçmeden önce Bakanlıktan Şartlı Onay / İşletme Onay Belgesi almak zorundadır. Onaysız çalışmada faaliyet derhal durdurulur, ürünlere el konulur."),
              ("Kayda Tabi İşletmeler (5996 m. 30/1 & Kayıt–Onay Yön. m. 5, 6)", "Onay kapsamı dışındaki tüm market, bakkal, kasap, manav, fırın, pastane, lokanta, restoran, kafe, kantin, yemekhane, depo ve bitkisel üretim/paketleme yerleri İl/İlçe Müdürlüğünden İşletme Kayıt Belgesi almadan çalışamaz."),
          ], "#9A3412")}
          <div class="page-foot">Bölüm 4 — 12 —</div>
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
          {thumb_tab(13, 3)}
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
          <div class="page-foot">Bölüm 4 — 13 —</div>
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
          {thumb_tab(14, 4)}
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
          <div class="page-foot">Bölüm 5 — 14 —</div>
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
          {thumb_tab(15, 4)}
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
          <div class="page-foot">Bölüm 5 — 15 —</div>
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
          {thumb_tab(16, 5)}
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
          <div class="page-foot">Bölüm 6 — 16 —</div>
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
          {thumb_tab(17, 5)}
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
          <div class="page-foot">Bölüm 6 — 17 —</div>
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
          {thumb_tab(18, 5)}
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
              ("5262 m. 12 (Organik Tarım)", "Yetkilendirilmiş kuruluşça verilmiş geçerli Organik Tarım Sertifikası bulunmayan ürünleri 'organik, ekolojik, biyolojik' ibaresi veya logosuyla satan, etiketleyen ya da tanıtanlara 132.108 TL İPC uygulanır ve ürünler piyasadan toplatılır."),
          ], "#115E59")}
          <div class="page-foot">Bölüm 6 — 18 —</div>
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

    # SAYFA 19: BÖLÜM 6 — FİHRİST
    az_rows = [
        ("18 Yaş Altı Alkol / Tütün / Nargile", "17", "4250 / 4207", "TCK m. 194", "Savcılık"),
        ("22:00–06:00 Perakende Alkol Satışı", "17", "4250 m. 7", "Satış Sunum Yön.", "m. 6/5"),
        ("Acil Durum / Kriz / İhtiyati Tedbir", "8", "40/1-n, o", "Resmi Kont.", "m. 25–26"),
        ("Alkol Reklamı / Promosyonu", "17", "4250 m. 7", "Satış Sunum Yön.", "m. 6"),
        ("Alkol/Tütün Belgesiz Satış (TADAB)", "16", "4733 8/5-g", "İdare Mah.", "m. 8/5-g"),
        ("Alkol/Tütün İnternet / Posta Satışı", "16", "4733 8/5-k", "İdare Mah.", "m. 8/5-k"),
        ("Bakanlık Yasakları / Kısıtlamaları", "7", "40/1-e", "Resmi Kont.", "m. 21/6"),
        ("Bozulmuş / Kokuşmuş / STT Geçmiş Ürün", "14", "41/1-d", "Resmi Kont. m. 33", "m. 31/6"),
        ("Bulaşan & Pestisit Kalıntı Limit Aşımı", "5", "40/1-d", "Bulaşan/MRL m. 5", "m. 21/5"),
        ("Etiket–Analiz Uyuşmazlığı", "10", "40/1-k", "TGK Etiket m. 7, 9", "m. 24/4"),
        ("Evrakta Tahrifat / Sahtecilik", "13", "42/1", "Resmi Kont.", "Savcılık"),
        ("GDO İzinsiz İthalat / Üretim / Etiket", "18", "5977 m. 15", "GDO Yön.", "5–12 Yıl"),
        ("Geri Çekme / Bildirim / İşbirliği", "8", "40/1-f,g,h", "Resmi Kont.", "m. 22/2–5"),
        ("Gıda ile Temas Eden Madde/Malzeme", "5", "40/1-c", "TGK Temas m. 5", "m. 21/3"),
        ("Gıda İşletmesi Karekod Bulundurmama", "14", "41/1-e", "Resmi Kont.", "m. 31/6"),
        ("HACCP Sistemini Kurmama / Uygulamama", "11", "41/1-a", "Gıda Hijyeni m. 7", "m. 29/3"),
        ("Hijyen Esaslarına Aykırılık (3 Kademe)", "11", "41/1-a", "Gıda Hijyeni m. 5–6", "m. 29/2"),
        ("Hızlı Uyarı (RASFF) Tedbir İhlali", "7", "40/1-m", "Resmi Kont.", "m. 25/2"),
        ("İthalat / İhracat Kaçak Ürün Toplamama", "8", "41/1-ı", "İthalat Yön.", "m. 34"),
        ("İzlenebilirlik Kaydı Bulundurmama", "15", "40/1-ğ", "Resmi Kont.", "m. 24/2"),
        ("Kayıt Belgesi Olmadan Çalışma", "12", "41/1-c", "Kayıt–Onay m. 5, 6", "m. 30/1"),
        ("Nargile Belgesiz Sunum / Açık Tütün", "16", "4733 8/5-ı", "İdare Mah.", "m. 8/5-ı"),
        ("Onay Belgesi Olmadan Çalışma", "12", "41/1-b", "Kayıt–Onay m. 5, 7", "m. 30/1"),
        ("Onaysız Ürün (Takviye Edici Gıda vb.)", "6", "40/1-ğ", "Takviye m. 5, 12", "m. 28/1"),
        ("Organik Sertifikasız Satış / Etiket", "18", "5262 m. 12", "Organik Tarım Yön.", "m. 12"),
        ("Resmi Kontrolü Engelleme / Direnme", "13", "41/1-ç", "Resmi Kont. m. 5", "m. 31/3"),
        ("Sağlığı Tehlikeye Sokan Gıda (Adli)", "4", "40/1-a", "Mikrobiyoloji m. 5", "m. 21/1"),
        ("Taklit veya Tağşiş (%1 Ciro)", "9", "40/1-l", "Taklit Yön. m. 5–7", "m. 24/3"),
        ("Türk Gıda Kodeksine Aykırı Ürün", "7", "40/1-j", "TGK Katkı m. 5", "m. 23/1"),
        ("Yanıltıcı Tanıtım / Sağlık Beyanı", "10", "40/1-k", "Beslenme m. 5", "m. 24/4"),
        ("Zararlı Yem Üretimi / Piyasaya Arzı", "4", "40/1-b", "Yem Arzı m. 5", "m. 21/2"),
        ("Zorunlu Teknik Personel (Ek-1)", "6", "40/1-ı", "Kayıt–Onay Ek-1", "m. 22/7"),
    ]
    az_html = "".join(
        f'<tr><td>{k}</td><td class="c-s"><b>{s}</b></td><td class="c-m">{m}</td><td>{y}</td><td>{t}</td></tr>'
        for k, s, m, y, t in az_rows
    )
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          {thumb_tab(19, 5)}
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          {section_band(5, "FİHRİST")}
          <table class="az-tbl">
            <thead><tr><th>Konu / İhlal</th><th style="width:7%;text-align:center">S</th><th style="width:16%">Ceza</th><th style="width:22%">Yön. / Mercii</th><th style="width:14%">Dayanak</th></tr></thead>
            <tbody>{az_html}</tbody>
          </table>
          <div class="p-tekerrur" style="margin-top:1mm;">KAYSİS: <strong>kms.kaysis.gov.tr/Home/Kurum/24308110</strong></div>
          <div class="page-foot">Bölüm 6 — 19 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 6 • FİHRİST",
        "pill_rgb": (17, 94, 89),
        "slide_title": "Fihrist",
        "hl_label": "KAYSİS: 24308110",
        "hl_val": "32 KONU  |  5 KANUN  |  20 SAYFA",
        "bullets": [
            "5996, 4733, 4250, 5977 ve 5262 sayılı kanunların tamamı tek fihristte toplanmıştır.",
            "Konu, sayfa numarası, ceza bendi, dayanak yönetmelik/itiraz mercii ve kanun maddesi eşleştirmesi.",
            "Resmi arşiv: kms.kaysis.gov.tr/Home/Kurum/24308110"
        ]
    })

    # SAYFA 20: ARKA KAPAK (HAZIRLAYAN VE DERLEYEN: Bahadır ŞENOĞLU)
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
            f"Gıda ve Yem Şubesi İdari Para Cezası İşlemleri El Kitabı ({year} — 5996, 4733, 4250, 5977, 5262 SK).",
            "YDO güncellendiğinde tüm tutarlar, El Kitabı, Kitapçık ve Sunum tek tıkla yenilenir.",
            "KAYSİS (24308110) • GKGM • TADAB • guvenilirgida.tarimorman.gov.tr"
        ]
    })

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

  .az-tbl {{ width: 100%; border-collapse: collapse; font-size: 4.35pt; }}
  .az-tbl th {{ background: #115E59; color: #ffffff; padding: 0.65mm 0.8mm; text-align: left; font-weight: 900; }}
  .az-tbl td {{ padding: 0.42mm 0.8mm; border-bottom: 0.3pt solid #cbd5e1; color: #000000; font-weight: 600; line-height: 1.15; }}
  .az-tbl tr:nth-child(even) {{ background: #f8fafc; }}
  .c-s {{ text-align: center; color: #8B1313; }}
  .c-m {{ font-weight: 900; color: #0A2E52; white-space: nowrap; }}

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
    el_kitabi_pdf = os.path.join(DOCS_DIR, "IPC_El_Kitabi.pdf")      # A5 Yatay -> katlanınca A6
    kitapcik_pdf = os.path.join(DOCS_DIR, "IPC_Kitapcigi.pdf")       # A4 Yatay -> katlanınca A5
    sunum_pptx = os.path.join(DOCS_DIR, "IPC_El_Kitabi_Sunumu.pptx")

    html, pages_meta = build_pages_and_slides_data(fines, year)
    render_html_to_pdf(html, single_tmp_pdf)
    build_spread_booklet(single_tmp_pdf, el_kitabi_pdf, 595.28, 419.53)  # A5 Yatay (210x148 mm) -> 2xA6
    build_spread_booklet(single_tmp_pdf, kitapcik_pdf, 841.89, 595.28)   # A4 Yatay (297x210 mm) -> 2xA5
    build_presentation(single_tmp_pdf, pages_meta, sunum_pptx, year)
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
