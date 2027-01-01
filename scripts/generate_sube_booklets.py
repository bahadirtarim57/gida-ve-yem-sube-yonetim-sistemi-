import argparse
import os
import sys
import json
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from generate_booklets import (
    ASSETS_DIR,
    DOCS_DIR,
    EXCEL_JSON,
    build_presentation,
    build_scaled_single_pdf,
    build_spread_booklet,
    export_pptx_to_pdf,
    get_fine_map,
    img_to_data_uri,
    lim_of,
    render_html_to_pdf,
    tl_of,
)

SECTIONS_SUBE = [
    {"no": 1, "short": "1. GÖREV & KAYIT", "color": "#0F766E", "rgb": (15, 118, 110)},
    {"no": 2, "short": "2. ONAY & EK-1", "color": "#8B1313", "rgb": (139, 19, 19)},
    {"no": 3, "short": "3. ALO 174 & NUMUNE", "color": "#0A2E52", "rgb": (10, 46, 82)},
    {"no": 4, "short": "4. İTHALAT & TADAB", "color": "#9A3412", "rgb": (154, 52, 18)},
    {"no": 5, "short": "5. SAHA DENETİMİ", "color": "#1E3A8A", "rgb": (30, 58, 138)},
    {"no": 6, "short": "6. FORMLAR & EKLER", "color": "#064E3B", "rgb": (6, 78, 59)},
]


def build_sube_pages(fines, year):
    fmap = get_fine_map(fines)
    p_40b = tl_of(fmap, "gida-40-1-b", 132108)
    p_40d_ur = tl_of(fmap, "gida-40-1-d-uretici", 132108)
    p_40g_onay = tl_of(fmap, "gida-40-1-g-onaysiz-urun", 264309)
    p_40g_izl = tl_of(fmap, "gida-40-1-g-izlenebilirlik", 52801)
    p_40i = tl_of(fmap, "gida-40-1-i-personel", 79224)
    p_40j = tl_of(fmap, "gida-40-1-j-kodeks", 132108)
    p_40k_et = tl_of(fmap, "gida-40-1-k-etiket", 132108)
    p_40k_tan = tl_of(fmap, "gida-40-1-k-tanitim", 264309)
    p_40l_ur_alt = lim_of(fmap, "gida-40-1-l-uretici", "alt_sinir_tl", 474079)
    p_40l_pr_alt = lim_of(fmap, "gida-40-1-l-perakende", "alt_sinir_tl", 132108)
    p_40m = tl_of(fmap, "gida-40-1-m", 132108)
    p_41a_per = tl_of(fmap, "gida-41-1-a-perakende", 52801)
    p_41a_ur = tl_of(fmap, "gida-41-1-a-uretim", 132108)
    p_41a_haccp = tl_of(fmap, "gida-41-1-a-haccp", 52801)
    p_41b_dep = tl_of(fmap, "gida-41-1-b-depo", 132108)
    p_41b_ur = tl_of(fmap, "gida-41-1-b-uretim", 264309)
    p_41c_per = tl_of(fmap, "gida-41-1-c-perakende", 26360)
    p_41c_ur = tl_of(fmap, "gida-41-1-c-uretim", 52801)
    p_41c_eng = tl_of(fmap, "gida-41-1-c-engelleme", 132108)
    p_41d_stt = tl_of(fmap, "gida-41-1-d-stt", 26360)
    p_41e_qr = tl_of(fmap, "gida-41-1-e-karekod", 26360)
    p_41i_ith = tl_of(fmap, "gida-41-1-i-ithalat", 132108)
    p_4733_bel = tl_of(fmap, "tadab-4733-belgesiz", 302484)
    p_4733_int = tl_of(fmap, "tadab-4733-internet", 605070)
    p_4733_nar = tl_of(fmap, "tadab-4733-nargile", 302484)
    p_4250_gec = tl_of(fmap, "tadab-4250-gece", 616308)
    p_5262_org = tl_of(fmap, "organik-5262-sahte", 132108)

    logo_uri = img_to_data_uri(os.path.join(ASSETS_DIR, "bakanlik_logo.png"))
    banner_uri = img_to_data_uri(os.path.join(ASSETS_DIR, "cover_food_banner.jpg"))
    dots_html = "".join(f'<span class="dot-item"><i style="background:{s["color"]}"></i>{s["short"]}</span>' for s in SECTIONS_SUBE)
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
              <div class="law-kicker">ŞUBE REHBERİ</div>
              <div class="cover-main-title">ŞUBE İŞLEMLERİ<br/>VE SAHA DENETİM<br/>EL KİTABI</div>
            </div>
          </div>
          <div class="cover-dots">{dots_html}</div>
          <div class="cover-footer">GYSYS • SİNOP • {year}</div>
        </section>
        """,
    })

    # KAPAK ARKASI: NOTLAR (Sayfa numarası yok)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#334155"><span class="sec-band-badge">NOTLAR</span><div class="sec-band-title">ŞUBE &amp; SAHA NOTLARI</div></div>
          <div style="flex:1;border:0.35mm dashed #cbd5e1;border-radius:2mm;padding:3mm;display:flex;flex-direction:column;justify-content:space-between;">
            {''.join('<div style="border-bottom:0.25mm solid #e2e8f0;height:6.5mm;"></div>' for _ in range(13))}
          </div>
        </section>
        """,
        "pill_text": "NOTLAR",
        "pill_rgb": (51, 65, 85),
        "slide_title": "Şube ve Saha Notları",
        "hl_label": "GYSYS • SİNOP",
        "hl_val": "NOTLAR",
        "bullets": ["Saha denetimleri ve şube işlemleri için not alanı."]
    })

    # SAYFA 1 (İçindekiler)
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="toc-head">İÇİNDEKİLER</div>
          <div class="toc-sec" style="background:#0F766E">BÖLÜM 1 — GÖREVE BAŞLAMA, KAYIT &amp; ONAY</div>
          <div class="toc-row"><span>Göreve Başlama, Yetki, GGBS &amp; KAYSİS (5996 m. 31)</span><b>3</b></div>
          <div class="toc-row"><span>İşletme Kayıt Belgesi İşlemleri &amp; Ücret (m. 30/1)</span><b>4</b></div>
          <div class="toc-row"><span>İşletme Onay / Şartlı Onay Belgesi (m. 30/1)</span><b>5</b></div>
          <div class="toc-row"><span>Ek-1 Zorunlu Teknik Personel Tescili (m. 22/7)</span><b>6</b></div>
          <div class="toc-sec" style="background:#0A2E52">BÖLÜM 2 — ALO 174, İHRACAT, İTHALAT &amp; ÖZEL KANUNLAR</div>
          <div class="toc-row"><span>Alo 174, Numune Alma, Şahit &amp; 7 Gün İtiraz Usulü</span><b>7</b></div>
          <div class="toc-row"><span>İhracat Sağlık Sertifikası &amp; Geri Dönen Ürünler (GGBS)</span><b>8</b></div>
          <div class="toc-row"><span>İthalat, Takviye Edici Gıda Onayı &amp; Döner Sermaye</span><b>9</b></div>
          <div class="toc-row"><span>TADAB (4733/4250), Yem, GDO (5977) &amp; Organik (5262)</span><b>10</b></div>
          <div class="toc-row"><span>Resmi Kontrol Formları, Tutanaklar ve Ekleri</span><b>11</b></div>
          <div class="toc-sec" style="background:#1E3A8A">BÖLÜM 3 — 9 SEKTÖR SAHA DENETİM REHBERLERİ</div>
          <div class="toc-row"><span>Süt/Mandıra (12) • Kasap/Et/Balık (13) • İmalathaneler (14)</span><b>12–14</b></div>
          <div class="toc-row"><span>Fırın/Pastane (15) • Lokanta/Otel/Catering (16) • Market/Pazar (17)</span><b>15–17</b></div>
          <div class="toc-row"><span>Kantin/Aktar/E-Tic. (18) • Depo/Nakil/İth. (19) • Alkol &amp; Yem (20)</span><b>18–20</b></div>
          <div class="toc-sec" style="background:#115E59">BÖLÜM 4 — SAHA ÇİZELGELERİ &amp; FİHRİST</div>
          <div class="toc-row"><span>Çizelge A (Limitler) • Çizelge B (Tutanak Matrisi) • Fihrist</span><b>21–23</b></div>
          <div class="page-foot">— 2 —</div>
        </section>
        """,
        "pill_text": "İÇİNDEKİLER",
        "pill_rgb": (15, 118, 110),
        "slide_title": "Şube İşlemleri El Kitabı — İçindekiler",
        "hl_label": f"{year} YILI ŞUBE İŞLEMLERİ REHBERİ",
        "hl_val": "4 BÖLÜM  |  9 SEKTÖR  |  24 SAYFA",
        "bullets": [
            "Bölüm 1 (s. 3–6): Göreve başlama, GGBS, Kayıt, Onay/Şartlı Onay ve Ek-1 Personel işlemleri.",
            "Bölüm 2 (s. 7–11): Alo 174, Numune/İtiraz, İhracat/İthalat/Takviye, TADAB/Yem/GDO ve Resmi Formlar.",
            "Bölüm 3–4 (s. 12–23): 9 Sektör Saha Denetimi, Çizelge A–B ve Fihrist."
        ]
    })

    # SAYFA 3: GÖREVE BAŞLAMA, YETKİ & SİSTEMLER
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0F766E"><span class="sec-band-badge">BÖLÜM 1</span><div class="sec-band-title">YETKİ VE SİSTEMLER</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0F766E">1</span> YETKİ, SÜRE VE İPC (5996 m. 31/3 • Resmi Kont. Yön. m. 5)</div>
            <div class="tiers-grid" style="margin-bottom:1.5mm">
              <div class="tier-box"><div class="tier-lbl">Denetim Şekli</div><div class="tier-val" style="color:#0F766E">Habersiz</div></div>
              <div class="tier-box"><div class="tier-lbl">Numune</div><div class="tier-val" style="color:#0A2E52">Ücretsiz</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Engelleme (41/1-ç)</div><div class="tier-val" style="color:#8B1313">{p_41c_eng}</div></div>
            </div>
            <div class="p-tekerrur" style="margin-top:0">
              Denetimler habersiz yapılır; numune ücretsiz alınır. Engelleme veya tehditte kolluk kuvveti çağrılır, en az 2 görevliyle <strong>Engelleme Tutanağı</strong> tutulur.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">2</span> SAHA İŞ AKIŞI (ADIM ADIM)</div>
            <div class="p-tekerrur" style="margin-top:0">
              1) <strong>Kimlik Kartı İbrazı</strong> → 2) <strong>Kayıt/Onay, Karekod ve Ek-1</strong> kontrolü → 3) <strong>Hijyen, Sıcaklık, STT, Etiket, Fatura</strong> denetimi → 4) <strong>Tutanak &amp; Formlar:</strong> Uygun ise <em>Resmi Kontrol Raporu</em>; hafif eksikte <em>Süre Verme Tutanağı</em>; STT/tağşişte <em>El Koyma + İmha</em>; ağırda <em>Mühürleme</em>; kabahatte <em>İPC Kararı + 7201 Tebligat (imza/PTT/KEP ile resmî bildirim)</em> → 5) <strong>GGBS</strong> veri girişi.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#1D4ED8">3</span> GGBS, KAYSİS &amp; GÜVENİLİR GIDA SİSTEMLERİ</div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>GGBS:</strong> Kayıt/Onay, denetim, numune, İPC ve ihracat sertifikası işlemleri aynı gün işlenir.<br>
              • <strong>KAYSİS (24308110):</strong> Güncel kanun, yönetmelik ve TGK tebliğleri.<br>
              • <strong>guvenilirgida.tarimorman.gov.tr:</strong> Taklit/tağşiş kamuoyu duyuruları ve Karekod doğrulama.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 31/3: İşletmeci resmi kontrollerde gerekli kolaylığı göstermek, bina, depo, nakil aracı ve bilgisayar kayıtlarını açmak ve ücretsiz numune vermek zorundadır.<br/>
            <strong>Form:</strong> GGBS Resmi Kontrol Raporu; engellemede en az 2 görevli + kollukla Engelleme Tutanağı tutulur.<br/>
            <strong>41/1-ç:</strong> Resmi kontrolü engelleme veya bilgi-belge/numune vermeme cezası: <strong>{p_41c_eng}</strong> (7201 SK ile imza/PTT/KEP tebliğ).
          </div>
          <div class="page-foot">Bölüm 1 — 3 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • GÖREVE BAŞLAMA",
        "pill_rgb": (15, 118, 110),
        "slide_title": "Göreve Başlama, Yetki ve Resmi Sistemler",
        "hl_label": "5996 m. 31 • RESMİ KONTROLLER YÖN. m. 5",
        "hl_val": "GGBS  |  KAYSİS (24308110)  |  GÜVENİLİR GIDA",
        "bullets": [
            f"Denetimler habersiz yapılır; işletmeci kolaylık ve ücretsiz numune vermek zorundadır (Engelleme 41/1-ç: {p_41c_eng}).",
            "Saha sırası: Kimlik ibrazı → Kayıt/Onay/Karekod/Ek-1 → Hijyen/Sıcaklık/STT/Etiket/Fatura → Tutanak → GGBS girişi.",
            "Tüm güncel mevzuat KAYSİS (24308110), kayıt/denetim işlemleri ise GGBS üzerinden yürütülür."
        ]
    })

    # SAYFA 4: İŞLETME KAYIT BELGESİ İŞLEMLERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0F766E"><span class="sec-band-badge">BÖLÜM 1</span><div class="sec-band-title">İŞLETME KAYIT BELGESİ İŞLEMLERİ</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0F766E">1</span> KİMLER ALIR &amp; İPC (5996 m. 30/1 • Kayıt–Onay Yön. m. 5, 6)</div>
            <div class="tiers-grid" style="margin-bottom:1.5mm">
              <div class="tier-box"><div class="tier-lbl">Belge Kodu</div><div class="tier-val" style="color:#0F766E">TR-57-K-...</div></div>
              <div class="tier-box"><div class="tier-lbl">İlk Kontrol Süresi</div><div class="tier-val" style="color:#0A2E52">En Geç 3 Ay</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Kayıtsız (41/1-c)</div><div class="tier-val" style="color:#8B1313">{p_41c_per} / {p_41c_ur}</div></div>
            </div>
            <div class="p-tekerrur" style="margin-top:0">
              Onay kapsamı dışındaki tüm <strong>market, bakkal, kasap, manav, fırın, pastane, lokanta, restoran, kafe, kantin, yemekhane, aktar, yem bayii, e-ticaret</strong> ve <strong>bitkisel gıda üretim/paketleme</strong> yerleri faaliyete geçmeden önce İl/İlçe Müdürlüğünden Kayıt Belgesi almak zorundadır.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">2</span> NASIL YAPILIR? (GEREKLİ FORM, EKLER VE ÜCRET)</div>
            <div class="p-tekerrur" style="margin-top:0">
              1) <strong>Başvuru Formu:</strong> İşletme Kayıt Başvuru Formu ve Beyannamesi (Kayıt–Onay Yön. Ek-2/3) doldurulur.<br/>
              2) <strong>Zorunlu Ekler:</strong> Üretimde Kapasite/Ekspertiz Raporu; ≥30 HP veya ≥10 çalışanda Ek-1 Sözleşme; <strong>Döner Sermaye Makbuzu</strong> (İl Müdürlüğü Birim Fiyat Listesine göre).<br/>
              3) <strong>Belge &amp; Denetim:</strong> Evrak tamamsa GGBS'den Kayıt Belgesi kesilir; en geç <strong>3 ay içinde</strong> ilk Resmi Kontrol Raporu tutulur.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 30/1 ve Kayıt–Onay Yön. m. 5–6: Onay kapsamı dışındaki tüm gıda/yem işletmeleri Kayıt Belgesi almadan çalışamaz.<br/>
            <strong>Form:</strong> Denetimde Resmî Kontrol Raporu; belgesiz tespitte İPC Kararı düzenlenir ve 7201 SK ile imza/PTT/KEP tebliğ edilir.<br/>
            <strong>41/1-c:</strong> Kayıt Belgesi almadan çalışma cezası: <strong>Perakende/Toplu Tüketim {p_41c_per} • Üretim {p_41c_ur}</strong>.
          </div>
          <div class="page-foot">Bölüm 1 — 4 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • KAYIT BELGESİ",
        "pill_rgb": (15, 118, 110),
        "slide_title": "İşletme Kayıt Belgesi İşlemleri",
        "hl_label": "5996 m. 30/1 • KAYIT–ONAY YÖN. m. 5, 6",
        "hl_val": f"TR-57-K-...  |  Kayıtsız: {p_41c_per} / {p_41c_ur}",
        "bullets": [
            f"Market, kasap, fırın, lokanta, kafe, kantin, aktar, yem bayii ve bitkisel üretim yerleri Kayıt Belgesi alır (41/1-c: {p_41c_per}/{p_41c_ur}).",
            "Evraklar: Dilekçe/Beyanname, Döner Sermaye Makbuzu, üretimde Kapasite Raporu ve şartı varsa Ek-1 sözleşme.",
            "Belge GGBS'den düzenlenir; 3 ay içinde ilk resmi kontrol gerçekleştirilir."
        ]
    })

    # SAYFA 5: İŞLETME ONAY / ŞARTLI ONAY BELGESİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#8B1313"><span class="sec-band-badge">BÖLÜM 1</span><div class="sec-band-title">İŞLETME ONAY / ŞARTLI ONAY BELGESİ</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">1</span> KİMLER ALIR &amp; İPC (5996 m. 30/1 • Kayıt–Onay Yön. m. 5, 7)</div>
            <div class="tiers-grid" style="margin-bottom:1.5mm">
              <div class="tier-box"><div class="tier-lbl">Şartlı Onay</div><div class="tier-val" style="color:#0A2E52">3 + 3 Ay</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Onaysız Depo/Satış</div><div class="tier-val" style="color:#8B1313">{p_41b_dep}</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Onaysız Üretim</div><div class="tier-val" style="color:#8B1313">{p_41b_ur}</div></div>
            </div>
            <div class="p-tekerrur" style="margin-top:0">
              Kesimhane, parçalama, et/süt/su ürünleri/yumurta işleme, hayvansal soğuk depo ve yem fabrikaları Onay Belgesi almadan çalışamaz. Onaysız tespitte <strong>Faaliyet Durdurma + Mühürleme + El Koyma</strong> uygulanır.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">2</span> NASIL YAPILIR? (TEKNİK DOSYA, FORMLAR &amp; SÜREÇ)</div>
            <div class="p-tekerrur" style="margin-top:0">
              1) <strong>Dosya Ekleri:</strong> Onay Başvuru Formu, iş akış şeması, yerleşim krokisi, HACCP planı, su analiz raporu, kapasite raporu, Ek-1 sözleşme ve <strong>Döner Sermaye Makbuzu</strong>.<br/>
              2) <strong>Yerinde İnceleme:</strong> Resmi Kontrol Raporuyla alt yapı uygunsa <strong>3 ay Şartlı Onay (TR-57-...)</strong> verilir (+3 ay uzatılabilir); HACCP doğrulanınca <strong>Kesin Onay</strong> düzenlenir.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 30/1 ve Kayıt–Onay Yön. m. 5, 7: Onaya tabi tesisler Onay Belgesi almadan faaliyete geçemez.<br/>
            <strong>Form:</strong> Yerinde İnceleme Formu; onaysızda Mühürleme + El Koyma Tutanağı + İPC Kararı (7201 SK ile tebliğ).<br/>
            <strong>41/1-b:</strong> Onay Belgesi almadan çalışma cezası: <strong>Üretim {p_41b_ur} • Depo/Satış {p_41b_dep}</strong> + faaliyet durdurma.
          </div>
          <div class="page-foot">Bölüm 1 — 5 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • ONAY BELGESİ",
        "pill_rgb": (139, 19, 19),
        "slide_title": "İşletme Onay / Şartlı Onay Belgesi İşlemleri",
        "hl_label": "5996 m. 30/1 • KAYIT–ONAY YÖN. m. 5, 7",
        "hl_val": f"TR-57-...  |  Onaysız: {p_41b_ur} + Durdurma",
        "bullets": [
            f"Kesimhane, et/süt/su ürünleri/yumurta işleme, hayvansal soğuk depo ve yem fabrikaları Onay Belgesi alır (41/1-b: {p_41b_ur}).",
            "Teknik dosya + HACCP + Ek-1 sözleşme + Döner Sermaye makbuzu sonrası yerinde inceleme yapılır.",
            "Önce 3 aylık Şartlı Onay (+3 ay uzatma) verilir; üretim ve HACCP doğrulanınca Kesin Onay düzenlenir."
        ]
    })

    # SAYFA 6: EK-1 ZORUNLU TEKNİK PERSONEL TESCİLİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#8B1313"><span class="sec-band-badge">BÖLÜM 1</span><div class="sec-band-title">EK-1 ZORUNLU TEKNİK PERSONEL TESCİLİ</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">1</span> HANGİ İŞLETMELERDE ZORUNLU? (5996 m. 22/7 &amp; Ek-1)</div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>Kapasiteden Bağımsız:</strong> Kesimhane, et/süt/su ürünleri işleme, yemek fabrikası, takviye gıda, bebek maması, yem fabrikası.<br/>
              • <strong>≥ 30 HP (Beygir Gücü) kurulu motor gücü veya ≥ 10 Çalışan:</strong> Un, ekmek/unlu mamul, yağ, bal/şekerleme, içecek, meyve-sebze işleme tesisleri.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#064E3B">2</span> TESCİL EVRAKLARI &amp; 30 GÜN KURALI</div>
            <div class="p-tekerrur" style="margin-top:0">
              Diploma sureti, SGK işe giriş bildirgesi ve noter/oda onaylı sözleşme GGBS'ye işlenir. Personel ayrılırsa işletme <strong>30 gün içinde</strong> yenisini bildirmek zorundadır.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 22/7 ve Kanun Ek-1: Kapsamdaki işletmeler zorunlu teknik personel istihdam etmek zorundadır.<br/>
            <strong>Form:</strong> Denetimde Resmî Kontrol Raporu; eksikte İPC Kararı (7201 SK ile imza/PTT/KEP tebliğ).<br/>
            <strong>40/1-ı:</strong> Zorunlu teknik personel çalıştırmama veya 30 gün içinde bildirmeme cezası: <strong>{p_40i}</strong>.
          </div>
          <div class="page-foot">Bölüm 1 — 6 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 1 • EK-1 PERSONEL",
        "pill_rgb": (139, 19, 19),
        "slide_title": "Ek-1 Zorunlu Teknik Personel Tescili",
        "hl_label": "5996 m. 22/7 & KANUN EK-1",
        "hl_val": f"İhlal (40/1-ı): {p_40i}  |  30 Gün Bildirim",
        "bullets": [
            "Et/süt/su ürünleri/yemek/yem tesislerinde her zaman; diğer üretimlerde ≥ 30 HP veya ≥ 10 çalışanda Ek-1 personel zorunludur.",
            "Diploma, SGK işe giriş ve sözleşme dosyaya konup GGBS'ye işlenir; ayrılışta 30 gün içinde yenisi bildirilir.",
            f"Zorunlu teknik personel bulundurmama cezası 5996 m. 40/1-ı uyarınca {p_40i}'dir."
        ]
    })

    # SAYFA 7: ALO 174 & NUMUNE ALMA / ŞAHİT / İTİRAZ
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0A2E52"><span class="sec-band-badge">BÖLÜM 2</span><div class="sec-band-title">ALO 174 &amp; NUMUNE / ŞAHİT / İTİRAZ USULÜ</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">1</span> ALO 174 &amp; CİMER İHBARLARI</div>
            <div class="p-tekerrur" style="margin-top:0">
              Gıda zehirlenmesinde <strong>derhal</strong>, standart ihbarlarda en geç <strong>15 gün</strong> içinde sonuçlandırılır. İhbarcı kimliği gizli tutulur; sonuç GGBS'ye işlenir.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0B4F71">2</span> NUMUNE ALMA &amp; 7 GÜN İTİRAZ (Resmi Kont. Yön. m. 19–28)</div>
            <div class="p-tekerrur" style="margin-top:0">
              • Bedelsiz <strong>2 takım mühürlü numune</strong> (analiz + şahit) alınır; mikrobiyolojik/hızlı bozulanlarda şahit ayrılmaz.<br/>
              • İşletmeci sonucun tebliğinden itibaren <strong>7 gün içinde</strong> (ücreti kendisine ait) şahit numune analizi isteyebilir.<br/>
              • Yemek fabrikası/otel/okul yemekhanesinde her öğün <strong>250 g / 72 saat</strong> şahit numune saklanır.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> Resmi Kontroller Yön. m. 19–28: Numune 2 takım alınır; analiz sonucuna 7 gün içinde itiraz edilirse şahit numune UGRL'ye gönderilir.<br/>
            <strong>Form:</strong> Resmî Kontrol Raporu, Numune Alma Tutanağı; uygunsuzlukta İPC Kararı (7201 SK ile imza/PTT/KEP tebliğ).<br/>
            <strong>41/1-a:</strong> Hijyen/mikrobiyolojik ihlal cezası: <strong>Perakende {p_41a_per} • Üretim {p_41a_ur}</strong><br/>
            <strong>40/1-j:</strong> Türk Gıda Kodeksi ve katkı limitine aykırılık cezası: <strong>{p_40j}</strong><br/>
            <strong>40/1-d:</strong> Pestisit MRL, aflatoksin, ağır metal veya veteriner ilaç kalıntısı cezası: <strong>{p_40d_ur}</strong> (+ toplatma/imha)<br/>
            <strong>40/1-l:</strong> Taklit/tağşiş cezası: <strong>%1 Ciro (Alt {p_40l_ur_alt}+)</strong><br/>
            <strong>40/1-a:</strong> Sağlığa zararlı gıda: <strong>1–5 Yıl Hapis</strong>
          </div>
          <div class="page-foot">Bölüm 2 — 7 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 2 • ALO 174 & NUMUNE",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Alo 174, Numune Alma ve 7 Gün İtiraz Usulü",
        "hl_label": "RESMİ KONTROLLER YÖN. m. 19–28",
        "hl_val": "15 Gün İhbar  |  7 Gün İtiraz  |  72 Saat Şahit",
        "bullets": [
            "Alo 174 ihbarları gizlilikle en geç 15 günde (zehirlenmede derhal) sonuçlandırılıp GGBS'ye işlenir.",
            "Numune bedelsiz 2 takım mühürlü alınır; tebliğden itibaren 7 gün içinde şahit analiz itirazı yapılabilir.",
            "Toplu yemek üreticileri her öğün 250 g şahit numuneyi 72 saat ≤ +4°C'de saklamak zorundadır."
        ]
    })

    # SAYFA 8: İHRACAT SAĞLIK SERTİFİKASI & İHRACATTAN GERİ DÖNEN ÜRÜNLER
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0A2E52"><span class="sec-band-badge">BÖLÜM 2</span><div class="sec-band-title">İHRACAT SAĞLIK SERTİFİKASI &amp; GERİ DÖNEN ÜRÜN</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">1</span> İHRACAT SAĞLIK SERTİFİKASI SÜRECİ (GGBS)</div>
            <div class="tiers-grid" style="margin-bottom:1.5mm">
              <div class="tier-box"><div class="tier-lbl">1. Adım</div><div class="tier-val" style="color:#0A2E52">GGBS Ön Bildirim</div></div>
              <div class="tier-box"><div class="tier-lbl">2. Adım</div><div class="tier-val" style="color:#0F766E">Alıcı Ülke / Analiz</div></div>
              <div class="tier-box"><div class="tier-lbl">3. Adım</div><div class="tier-val" style="color:#8B1313">İmza + Mühür + Hologram</div></div>
            </div>
            <div class="p-tekerrur" style="margin-top:0">
              • <strong>Dayanak:</strong> 5996 m. 34 ve <em>Bitkisel Gıda ve Yemin İhracatında Sağlık Sertifikası Düzenlenmesi Yön.</em><br/>
              • <strong>İşlem:</strong> İhracatçı GGBS'den ön bildirim yapar; öncelikle <strong>alıcı ülke kriterleri</strong> (yoksa Türk mevzuatı) kontrol edilir. Risk/talep varsa numune alınıp yetkili laboratuvarda analiz edilir; uygun partiye yetkili kontrol görevlisince imzalı, mühürlü ve hologramlı <strong>İhracat Sağlık Sertifikası</strong> düzenlenir.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">2</span> İHRACATTAN GERİ DÖNEN ÜRÜNLER &amp; RASFF</div>
            <div class="p-tekerrur" style="margin-top:0">
              Sınırda reddedilen veya RASFF bildirimi alan ürünler gümrükte resmi kontrole alınır; analiz uygunsuz çıkarsa ürün <strong>imha edilir</strong> veya mevzuata uygunsa <strong>yem olarak değerlendirilir</strong>.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 34 ve İhracat Yön.: GGBS ön bildirimi, alıcı ülke/Türk mevzuatı kontrolü ve analiz sonrası sertifika düzenlenir.<br/>
            <strong>Form:</strong> İhracatta Numune Alma Tutanağı ve İhracat Sağlık Sertifikası; geri dönen üründe Resmî Kontrol Raporu, El Koyma ve İmha/Yem Tutanağı.<br/>
            <strong>40/1-m:</strong> Acil toplatma / RASFF kararına uymama cezası: <strong>{p_40m}</strong><br/>
            <strong>41/1-ı:</strong> Uygunsuz ürünü toplamama cezası: <strong>{p_41i_ith}</strong>
          </div>
          <div class="page-foot">Bölüm 2 — 8 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 2 • İHRACAT",
        "pill_rgb": (10, 46, 82),
        "slide_title": "İhracat Sağlık Sertifikası ve Geri Dönen Ürünler",
        "hl_label": "5996 m. 34 • GKGM İHRACAT YÖNETMELİĞİ",
        "hl_val": "GGBS Ön Bildirim  |  İmza + Mühür + Hologram",
        "bullets": [
            "İhracatçı GGBS üzerinden ön bildirim yapar; öncelikle alıcı ülke kriterleri, yoksa Türk mevzuatı esas alınır.",
            "Gerekli hallerde numune alınıp analiz edilir; uygun partiye imzalı, mühürlü ve hologramlı İhracat Sağlık Sertifikası verilir.",
            f"İhracattan geri dönen ürünler gümrükte resmi kontrole tabi tutulur; uygunsuzsa imha edilir (40/1-m: {p_40m} • 41/1-ı: {p_41i_ith})."
        ]
    })

    # SAYFA 9: İTHALAT, TAKVİYE GIDA & DÖNER SERMAYE
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#9A3412"><span class="sec-band-badge">BÖLÜM 2</span><div class="sec-band-title">İTHALAT, TAKVİYE GIDA &amp; DÖNER SERMAYE</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#9A3412">1</span> İTHALAT RESMİ KONTROLÜ (5996 m. 34 &amp; 41/1-ı)</div>
            <div class="p-tekerrur" style="margin-top:0">
              5996 m. 34 gereği ithalatta GGBS ön bildirim, gümrük beyannamesi ve analiz raporu incelenir; uygunsuz veya kaçak ithal ürünü piyasadan toplamayanlara <strong>41/1-ı İPC</strong> uygulanır ve ürün mahrecine iade edilir veya imha edilir.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#0A2E52">2</span> TAKVİYE EDİCİ GIDA ONAYI (5996 m. 28/1)</div>
            <div class="p-tekerrur" style="margin-top:0">
              5996 m. 28/1 gereği takviye edici gıdalar bileşen listesi, etken madde dozajı ve Türkçe etiketle GGBS'den onay numarası alınmadan piyasaya sürülemez; onaysız arzda <strong>40/1-ğ İPC</strong> uygulanır ve ürünlere el konulur.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#064E3B">3</span> DÖNER SERMAYE ÜCRET KURALI</div>
            <div class="p-tekerrur" style="margin-top:0">
              Kayıt, onay, sertifika ve analiz ücretleri yıllık <strong>Döner Sermaye Birim Fiyat Listesi</strong> üzerinden İl Müdürlüğü Döner Sermaye Saymanlığına yatırılır.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 34 (ithalat resmi kontrolü) ve m. 28/1 (takviye edici gıda onayı): Onaysız ürün piyasaya arz edilemez.<br/>
            <strong>Form:</strong> Resmî Kontrol Raporu; uygunsuzlukta El Koyma / Mahrecine İade / İmha Tutanağı + İPC Kararı (7201 SK ile tebliğ).<br/>
            <strong>41/1-ı:</strong> İthal ürünü toplamama cezası: <strong>{p_41i_ith}</strong><br/>
            <strong>40/1-ğ:</strong> Onaysız takviye edici gıda arzı cezası: <strong>{p_40g_onay}</strong>
          </div>
          <div class="page-foot">Bölüm 2 — 9 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 2 • İTHALAT & TAKVİYE",
        "pill_rgb": (154, 52, 18),
        "slide_title": "İthalat, Takviye Edici Gıda ve Döner Sermaye",
        "hl_label": "5996 m. 28, 34 • DÖNER SERMAYE",
        "hl_val": f"Onaysız Takviye: {p_40g_onay}  |  İthalat: {p_41i_ith}",
        "bullets": [
            f"İthalatta GGBS ön bildirim ve analiz kontrol edilir; kaçak/uygunsuz üründe 41/1-ı ({p_41i_ith}) + imha/iade uygulanır.",
            f"Takviye edici gıdalar onay numarası olmadan satılamaz (40/1-ğ: {p_40g_onay} + el koyma).",
            "Tüm belge, sertifika ve analiz ücretleri Bakanlık Döner Sermaye Birim Fiyat Listesine göre tahsil edilir."
        ]
    })

    # SAYFA 9: TADAB, YEM, GDO & ORGANİK
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#9A3412"><span class="sec-band-badge">BÖLÜM 2</span><div class="sec-band-title">TADAB, YEM, GDO &amp; ORGANİK İŞLEMLERİ</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#8B1313">1</span> ALKOL &amp; TÜTÜN — TADAB (4733 &amp; 4250 &amp; 4207 SK)</div>
            <div class="tiers-grid" style="margin-bottom:1.5mm">
              <div class="tier-box tier-red"><div class="tier-lbl">Belgesiz (4733 8/5-g)</div><div class="tier-val" style="color:#8B1313">{p_4733_bel}+</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">İnternet (4733 8/5-k)</div><div class="tier-val" style="color:#8B1313">{p_4733_int}+</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Gece (4250 m. 6/5)</div><div class="tier-val" style="color:#8B1313">{p_4250_gec}+</div></div>
            </div>
            <div class="p-tekerrur" style="margin-top:0">
              TADAB satış/nargile belgesi ve okul/ibadethane 100 m mesafe kontrol edilir. <strong>4733 SK itiraz:</strong> 15 gün <strong>İdare Mahkemesi</strong>; <strong>4250 SK itiraz:</strong> 15 gün <strong>Sulh Ceza</strong> (18 yaş altında TCK m. 194 Savcılık).
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#064E3B">2</span> YEM, GDO (5977 SK) &amp; ORGANİK (5262 SK)</div>
            <div class="tiers-grid" style="margin-bottom:1.5mm">
              <div class="tier-box"><div class="tier-lbl">Zararlı Yem (40/1-b)</div><div class="tier-val" style="color:#0A2E52">{p_40b}</div></div>
              <div class="tier-box tier-red"><div class="tier-lbl">Onaysız GDO (5977)</div><div class="tier-val" style="color:#8B1313">5–12 Yıl Hapis</div></div>
              <div class="tier-box"><div class="tier-lbl">Organik (5262 m. 12)</div><div class="tier-val" style="color:#064E3B">{p_5262_org}</div></div>
            </div>
            <div class="p-tekerrur" style="margin-top:0">
              Yetkili Kontrol ve Sertifikasyon Kuruluşu (KSK) sertifikası olmadan bir ürünü "organik", "ekolojik" veya "biyolojik" adıyla satanlar hakkında ürün toplatma ve İPC uygulanır. Onaysız GDO'lu yem veya gıdada ise ürüne el konulur ve Cumhuriyet Savcılığına suç duyurusunda bulunulur.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 4733 SK (tütün/alkol satış ve nargile belgesi), 4250 SK (gece/mesafe/reklam yasağı), 5977 SK (Biyogüvenlik/GDO), 5262 SK m. 12/1 (Organik Tarım).<br/>
            <strong>Form:</strong> TADAB Tespit + El Koyma Tutanağı, İPC Kararı, Savcılık Suç Duyurusu.<br/>
            <strong>4733 8/5-ı:</strong> Sunum Uygunluk Belgesiz nargile cezası: <strong>{p_4733_nar}</strong><br/>
            <strong>4250 m. 6/5:</strong> 22:00–06:00 gece alkol satışı cezası: <strong>{p_4250_gec}+</strong><br/>
            <strong>5262 m. 12/1:</strong> Sertifikasız organik satış cezası: <strong>{p_5262_org}</strong> + toplatma<br/>
            <strong>5977 m. 15:</strong> Onaysız GDO yem/gıda: <strong>5–12 Yıl Hapis</strong> + el koyma + Savcılık
          </div>
          <div class="page-foot">Bölüm 2 — 10 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 2 • TADAB, YEM & GDO",
        "pill_rgb": (154, 52, 18),
        "slide_title": "TADAB (4733/4250), Yem, GDO ve Organik İşlemleri",
        "hl_label": "4733 • 4250 • 5977 • 5262 SK",
        "hl_val": f"{p_4733_bel}+  |  {p_4250_gec}  |  {p_5262_org}",
        "bullets": [
            f"4733 SK (belgesiz {p_4733_bel}+, internet {p_4733_int}+, nargile {p_4733_nar}) cezalarına itiraz 15 gün İdare Mahkemesidir.",
            f"4250 SK (22:00–06:00 alkol {p_4250_gec}+, reklam, 18 yaş altı TCK 194) cezalarına itiraz 15 gün Sulh Ceza Hâkimliğidir.",
            f"Onaysız GDO'da 5977 m. 15 (5–12 yıl hapis), sertifikasız organikte 5262 m. 12 ({p_5262_org} + toplatma) uygulanır."
        ]
    })

    # SAYFA 10: RESMİ FORMLAR VE EKLER
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#064E3B"><span class="sec-band-badge">BÖLÜM 2</span><div class="sec-band-title">RESMİ KONTROL FORMLARI VE EKLERİ</div></div>
          <table class="chk-tbl">
            <thead><tr><th style="width:32%">Resmi Form / Tutanak</th><th style="width:42%">Ne Zaman Düzenlenir?</th><th style="width:26%">Zorunlu Ekler</th></tr></thead>
            <tbody>
              <tr><td><b>1. Resmi Kontrol Raporu</b></td><td>Her rutin, takip ve Alo 174 denetiminde (GGBS)</td><td>Kayıt/Onay, fotoğraf</td></tr>
              <tr><td><b>2. Süre Verme Tutanağı</b></td><td>Hafif teknik/hijyen eksikliğinde (makul süre)</td><td>Takip tarihi + imza</td></tr>
              <tr><td><b>3. Numune Alma Tutanağı</b></td><td>Analiz için ürün alındığında (m. 19–28)</td><td>Mühürlü Etiket + Şahit</td></tr>
              <tr><td><b>4. El Koyma / İmha Tutanağı</b></td><td>STT (41/1-d), tağşiş (40/1-l), onaysız/4733</td><td>Parti/lot/STT + İmha</td></tr>
              <tr><td><b>5. Faaliyet Durdurma / Mühür</b></td><td>Onaysız (41/1-b), ağır hijyen (41/1-a)</td><td>Mühür no, fotoğraf</td></tr>
              <tr><td><b>6. Mülkiyetin Kamuya Geç.</b></td><td>El konulan ürünün tasfiye/imhasında</td><td>El koyma + Müdür onayı</td></tr>
              <tr><td><b>7. İPC Kararı &amp; 7201 Tebligat</b></td><td>Tespit edilen her kabahatte</td><td>Tutanak, rapor, ciro</td></tr>
              <tr><td><b>8. Savcılık Suç Duyurusu</b></td><td>40/1-a, 42/1, 5977 GDO, 18 yaş altı (TCK 194)</td><td>Tutanak, rapor, kolluk</td></tr>
            </tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 SK, Resmi Kontroller Yön., 4733 SK, 5977 SK, 7201 SK.<br/>
            <strong>İmza İmtina:</strong> İşletmeci imzalamazsa <em>"İmzadan imtina etmiştir"</em> şerhiyle en az 2 görevli imzalar ve 7201 SK uyarınca tebliğ edilir.<br/>
            <strong>m. 19–28:</strong> Numune 2 takım alınır; 7 gün itirazda şahit UGRL'ye gider.<br/>
            <strong>41/1-a:</strong> Ağır hijyen ihlali (Perakende {p_41a_per} / Üretim {p_41a_ur}) + Mühürleme.<br/>
            <strong>41/1-b:</strong> Onay Belgesi almadan çalışma ({p_41b_ur}) + Faaliyet Durdurma.<br/>
            <strong>41/1-d:</strong> STT geçmiş/bozulmuş ürün satışı ({p_41d_stt}) + El Koyma/İmha.<br/>
            <strong>40/1-l:</strong> Taklit/tağşiş (%1 Ciro, Alt {p_40l_ur_alt}+) + El Koyma + İfşa.<br/>
            <strong>4733 SK:</strong> Belgesiz alkol/tütün/nargile satışı ({p_4733_bel}+) + El Koyma.<br/>
            <strong>40/1-a / 42/1 / 5977 / TCK 194:</strong> Sağlığa zararlı, sahte evrak, GDO, 18 yaş altı alkol → Savcılık Suç Duyurusu.
          </div>
          <div class="page-foot">Bölüm 2 — 11 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 2 • FORMLAR & EKLER",
        "pill_rgb": (6, 78, 59),
        "slide_title": "Resmi Kontrol Formları, Tutanaklar ve Ekleri",
        "hl_label": "GGBS • 5996 SK • 5326 SK • 7201 SK",
        "hl_val": "8 TEMEL RESMİ FORM VE TUTANAK",
        "bullets": [
            "Her denetimde Resmi Kontrol Raporu tutulur; hafif eksiklikte Süre Verme, ağır ihlalde Mühürleme yapılır.",
            "El koymada parti/lot/STT/miktar listesi + Mülkiyetin Kamuya Geçirilmesi Kararı eksiksiz düzenlenir.",
            "İmza imtinasında en az 2 görevli şerh düşüp imzalar ve 7201 SK gereği tebligat yapılır."
        ]
    })

    # SAYFA 11–19: 9 SEKTÖR SAHA DENETİM REHBERİ
    def sector_page(page_num, title, subtitle, rows, note_text, slide_title, hl_label, hl_val, bullets):
        side_cls = "p-odd" if page_num % 2 == 1 else "p-even"
        rows_html = "".join(f'<tr><td><b>{k}</b></td><td>{d}</td><td class="c-m">{m}</td></tr>' for k, d, m in rows)
        return {
            "html": f"""
            <section class="page inner-page {side_cls}">
              <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
              <div class="sec-band" style="background:#1E3A8A"><span class="sec-band-badge">SAHA {page_num - 11}</span><div class="sec-band-title">{title}</div></div>
              <div class="sub-strip">{subtitle}</div>
              <table class="chk-tbl">
                <thead><tr><th style="width:28%">Kontrol Noktası</th><th style="width:48%">Aranan Şart / Saha Tespiti</th><th style="width:24%">İhlal / 2026 İPC</th></tr></thead>
                <tbody>{rows_html}</tbody>
              </table>
              <div class="mini-note">{note_text}</div>
              <div class="page-foot">Saha Rehberi — {page_num} —</div>
            </section>
            """,
            "pill_text": f"SAHA REHBERİ • {page_num - 11} / 9",
            "pill_rgb": (30, 58, 138),
            "slide_title": slide_title,
            "hl_label": hl_label,
            "hl_val": hl_val,
            "bullets": bullets,
        }

    pages.append(sector_page(12, "Süt ve Süt Ürünleri / Mandıralar / Süt Toplama", "Özel Hijyen Yön. • Çiğ Süt, Peynir (2015/6) & Tereyağı Teb.", [
        ("Onay Belgesi", "Süt işleme/mandıra/toplama merkezi onaysız çalışamaz.", f"41/1-b: {p_41b_ur}"),
        ("Ek-1 Personel", "Gıda/Ziraat Müh. veya Veteriner Hekim zorunlu.", f"40/1-ı: {p_40i}"),
        ("Çiğ Süt Sıcaklık", "Tank ≤ +4°C (günlük ≤ +6°C), nakil ≤ +10°C.", f"41/1-a: {p_41a_ur}"),
        ("Pastörizasyon/HACCP", "72°C/15 sn, fosfataz ve HACCP kayıtları.", f"41/1-a: {p_41a_haccp}"),
        ("Antibiyotik / M1", "Antibiyotik, Aflatoksin M1, su katma kontrolü.", f"40/1-d: {p_40d_ur}"),
        ("Bitkisel Yağ/Nişasta", "Peynir/tereyağında bitkisel yağ veya nişasta tağşişi.", f"40/1-l: {p_40l_ur_alt}+"),
    ], f"<strong>İlgili Mevzuat:</strong> Özel Hijyen Yön. • Çiğ Süt, Peynir (2015/6) &amp; Tereyağı Teb.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + Ağır ihlalde Mühürleme Tutanağı + İPC Kararı (7201 SK).<br/><strong>41/1-b:</strong> Onay Belgesi almadan süt/mandıra işletme cezası ({p_41b_ur})<br/><strong>40/1-ı:</strong> Zorunlu teknik personel (Ek-1) çalıştırmama cezası ({p_40i})<br/><strong>41/1-a:</strong> Çiğ süt/hijyen ihlali (Üretim {p_41a_ur}) • HACCP/kayıt ihlali ({p_41a_haccp})<br/><strong>40/1-d:</strong> Antibiyotik/Aflatoksin M1 kalıntı ve bulaşan cezası ({p_40d_ur})<br/><strong>40/1-l:</strong> Bitkisel yağ/nişasta tağşişi (%1 Ciro, Alt {p_40l_ur_alt}+) + İfşa", "Süt, Mandıra ve Süt Toplama Denetimi", "ONAY • SOĞUK ZİNCİR • TAĞŞİŞ", f"{p_41a_ur} | {p_41b_ur} | %1 Ciro", [
        f"Onay Belgesi (41/1-b: {p_41b_ur}) ve Ek-1 Personel (40/1-ı: {p_40i}) ilk kontrol noktasıdır.",
        "Çiğ süt ≤ +4°C/+6°C, pastörizasyon (72°C/15 sn), antibiyotik ve Aflatoksin M1 kontrol edilir.",
        f"Peynir/tereyağında bitkisel yağ/nişasta tespiti 40/1-l (%1 ciro, Alt: {p_40l_ur_alt}) + ifşadır."
    ]))

    pages.append(sector_page(13, "Kasap, Et İşleme, Kesimhane & Balık / Su Ürünleri", "Özel Hijyen Yön. • Et Teb. (2019/1) • Su Ürünleri", [
        ("Onay / Kayıt", "Kesimhane/işleme → Onay; Kasap/balıkçı → Kayıt.", f"41/1-b,c: {p_41c_per}–{p_41b_ur}"),
        ("Hazır Kıyma Yasağı", "Kasapta önceden çekilmiş hazır kıyma bulundurulamaz.", f"40/1-j: {p_40j}"),
        ("Sağlık Damgası", "Kesimhane sağlık damgası ve fatura/rapor şart.", f"40/1-ğ: {p_40g_izl}"),
        ("Tür Tespiti & MAE", "Tek tırnaklı/kanatlı/MAE/soya tağşişi.", f"40/1-l: {p_40l_ur_alt}+"),
        ("Soğuk Zincir", "Kırmızı ≤ +7°C, kanatlı ≤ +4°C, kıyma ≤ +2°C, balık 0/+2°C.", f"41/1-a: {p_41a_per}/{p_41a_ur}"),
        ("Bozulmuş / Kaçak", "Kokuşmuş veya menşesiz et/balığa derhal el konulur.", f"41/1-d: {p_41d_stt}"),
    ], f"<strong>İlgili Mevzuat:</strong> Özel Hijyen Yön. • Et Teb. (2019/1) • Su Ürünleri.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + El Koyma/İmha Tutanağı + İPC Kararı (7201 SK).<br/><strong>41/1-b,c:</strong> Onaysız kesimhane ({p_41b_ur}) / Kayıtsız kasap-balıkçı ({p_41c_per})<br/><strong>40/1-j:</strong> Hazır kıyma ve et kodeksi aykırılığı ({p_40j})<br/><strong>40/1-ğ:</strong> Sağlık damgası ve fatura/izlenebilirlik eksikliği ({p_40g_izl})<br/><strong>40/1-l:</strong> Tür karıştırma/MAE tağşişi (%1 Ciro, Alt {p_40l_ur_alt}+)<br/><strong>41/1-a:</strong> Soğuk zincir/hijyen ihlali (Perakende {p_41a_per} / Üretim {p_41a_ur})<br/><strong>41/1-d:</strong> Kokuşmuş/bozulmuş et ve balık satışı ({p_41d_stt}) + El Koyma", "Kasap, Et İşleme, Kesimhane ve Balık Denetimi", "HAZIR KIYMA • DAMGA • TÜR TAĞŞİŞİ", f"{p_40j} | {p_41b_ur} | %1 Ciro", [
        f"Kasapta hazır kıyma (40/1-j: {p_40j}) ve kesimhane sağlık damgası/fatura (40/1-ğ: {p_40g_izl}) aranır.",
        f"Et/sucukta tür karıştırma veya MAE tespiti 40/1-l (%1 ciro, Alt: {p_40l_ur_alt}) + ifşadır.",
        f"Taze balık 0/+2°C buzlu olmalı; kokuşmuş ürüne el konulur (41/1-d: {p_41d_stt})."
    ]))

    pages.append(sector_page(14, "Gıda İmalathaneleri (Yağ, Bal, Tatlı, Baharat, İçecek)", "TGK Tebliğleri • Kayıt–Onay • Ek-1 • Taklit/Tağşiş", [
        ("Zeytinyağı / Yağ", "Tohum yağı karıştırma, asitlik, peroksit, UV.", f"40/1-l: {p_40l_ur_alt}+"),
        ("Bal / Tahin / Pekmez", "C4 şeker şurubu, yabancı yağ, glukoz, aflatoksin.", f"40/1-l: {p_40l_ur_alt}+ / 40/1-d: {p_40d_ur}"),
        ("Salça / Konserve", "Brix, yasaklı koruyucu, bombajlı kutu.", f"40/1-j: {p_40j} / 40/1-a: 1–5 Yıl"),
        ("Baklava / Çikolata", "Bezelye/yer fıstığı, margarin, ilaç etken maddesi.", f"40/1-l: {p_40l_ur_alt}+ / 40/1-a: Adli"),
        ("Baharat / Çay", "Sudan boyası/gıda boyası, aflatoksin, ağır metal.", f"40/1-a: 1–5 Yıl / 40/1-l: {p_40l_ur_alt}+"),
        ("Ek-1 & HACCP", "≥ 30 HP veya ≥ 10 çalışanda Ek-1 + Kayıt + HACCP.", f"40/1-ı: {p_40i}"),
    ], f"<strong>İlgili Mevzuat:</strong> TGK Ürün Tebliğleri • Kayıt–Onay Yön. • 5996 SK.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + İPC Kararı (7201 SK) + Yasaklı boya/ilaçta Savcılık Suç Duyurusu.<br/><strong>40/1-l:</strong> Taklit/tağşiş — hileli madde katma (%1 Ciro, Alt {p_40l_ur_alt}+) + İfşa<br/><strong>40/1-d:</strong> Pestisit, aflatoksin veya ağır metal kalıntısı ({p_40d_ur})<br/><strong>40/1-j:</strong> Türk Gıda Kodeksi ve katkı limitine aykırılık ({p_40j})<br/><strong>40/1-a:</strong> Sağlığa zararlı gıda/boya/ilaç etkeni (1–5 Yıl Hapis)<br/><strong>40/1-ı:</strong> Zorunlu teknik personel (Ek-1) çalıştırmama ({p_40i})", "Gıda İmalathaneleri Saha Denetim Rehberi", "YAĞ • BAL • TAHİN • TATLI • BAHARAT", f"{p_40j} | {p_40l_ur_alt}+ | Adli", [
        "Zeytinyağında tohum yağı, balda C4/şurup, tahinde yabancı yağ, baharatta boya öncelikli tağşiş alanlarıdır.",
        "İlaç etken maddesi (sildenafil vb.) veya Sudan boyası tespitinde 40/1-a (1–5 yıl hapis + Savcılık) uygulanır.",
        f"≥ 30 HP veya ≥ 10 çalışanlı imalathanede Ek-1 (40/1-ı: {p_40i}) ve HACCP (41/1-a: {p_41a_haccp}) şarttır."
    ]))

    pages.append(sector_page(15, "Fırın, Pastane ve Unlu Mamuller Denetimi", "Ekmek Teb. (2012/2) • Hijyen • Kızartma Yağı • Ek-1", [
        ("Kayıt & Ek-1", "Kayıt Belgesi; ≥ 30 HP veya ≥ 10 çalışanda Ek-1.", f"41/1-c: {p_41c_ur} / 40/1-ı: {p_40i}"),
        ("Ekmek Dolabı", "Ambalajsız ekmek kapalı dolapta maşa/eldivenle satılır.", f"41/1-a: {p_41a_per}"),
        ("Tuz & Kasa Hijyeni", "Tuz ≤ %1,5; taşıma kasaları ve nakil aracı temiz.", f"40/1-j: {p_40j}"),
        ("Pasta Soğuk Zincir", "Yaş pasta/sütlü tatlı ≤ +4°C dolapta tutulmalı.", f"41/1-a: {p_41a_ur}"),
        ("Kızartma Yağı", "Lokma/tulumba yağında polar madde ≤ %25.", f"41/1-a: {p_41a_ur}"),
        ("Karekod & Alerjen", "Karekod görünür; gluten/süt/fındık alerjen bilgisi.", f"41/1-e: {p_41e_qr}"),
    ], f"<strong>İlgili Mevzuat:</strong> Ekmek Teb. (2012/2) • Gıda Hijyeni Yön. • 5996 SK.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Süre Verme Tutanağı + Ağır ihlalde Mühürleme Tutanağı + İPC Kararı (7201 SK).<br/><strong>41/1-c:</strong> Kayıt Belgesi almadan fırın/pastane işletme ({p_41c_ur})<br/><strong>40/1-ı:</strong> Zorunlu teknik personel (Ek-1) çalıştırmama ({p_40i})<br/><strong>41/1-a:</strong> Hijyen, soğuk zincir ve kızartma yağı (%25 polar) ihlali (Perakende {p_41a_per} / Üretim {p_41a_ur})<br/><strong>40/1-j:</strong> Ekmek tuz oranı (≤ %1,5) ve kodeks aykırılığı ({p_40j})<br/><strong>41/1-e:</strong> İşletmede Karekod bulundurmama ({p_41e_qr})", "Fırın, Pastane ve Unlu Mamuller Denetimi", "EKMEK TEB. (2012/2) • POLAR %25", f"{p_41a_per} | {p_41a_ur} | {p_40i}", [
        f"Ambalajsız ekmek kapalı dolap ve maşa/eldivenle satılmalı, tuz ≤ %1,5 olmalı (40/1-j: {p_40j}).",
        f"Kremalı pasta ≤ +4°C, kızartma yağı polar madde ≤ %25 olmalıdır (41/1-a: {p_41a_ur}).",
        f"≥ 30 HP veya ≥ 10 çalışanda Ek-1 personel (40/1-ı: {p_40i}) ve Karekod (41/1-e: {p_41e_qr}) kontrol edilir."
    ]))

    pages.append(sector_page(16, "Lokanta, Restoran, Otel, Kafe & Yemek Fabrikaları", "Gıda Hijyeni Yön. • Kızartma Yağları • Şahit Numune", [
        ("Kayıt & Karekod", "Kayıt Belgesi ve görünür Karekod zorunludur.", f"41/1-c,e: {p_41e_qr}"),
        ("72 Saat Şahit", "Otel/yemek fabrikası her öğün 250 g / 72 saat saklar.", f"41/1-a: {p_41a_ur}"),
        ("Sıcak/Soğuk Zincir", "Sıcak ≥ +63°C, soğuk ≤ +4°C, donmuş ≤ -18°C.", f"41/1-a: {p_41a_ur}"),
        ("Kızartma Yağı", "Fritöz yağında polar madde ≤ %25.", f"41/1-a: {p_41a_ur}"),
        ("Menü / Tağşiş", "Menüdeki et/tereyağı ile sunulan ürün uyumlu olmalı.", f"40/1-l: {p_40l_pr_alt}+"),
        ("Yemek Fab. Ek-1", "Yemek fabrikalarında kapasiteden bağımsız Ek-1 + HACCP.", f"40/1-ı: {p_40i}"),
    ], f"<strong>İlgili Mevzuat:</strong> Gıda Hijyeni Yön. • Kızartma Yağları • 5996 SK.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Numune Alma Tutanağı + STT/tağşişte El Koyma Tutanağı + İPC Kararı (7201 SK).<br/><strong>41/1-c,e:</strong> Kayıt Belgesi almadan çalışma ve Karekod bulundurmama ({p_41e_qr})<br/><strong>41/1-a:</strong> 72 saat şahit numune, sıcaklık (≥+63°C/≤+4°C) ve kızartma yağı (%25 polar) ihlali ({p_41a_ur})<br/><strong>40/1-l:</strong> Menüdeki ürünle sunulan ürünün uyumsuzluğu/tağşişi (%1 Ciro, Alt {p_40l_pr_alt}+) + İfşa<br/><strong>40/1-ı:</strong> Yemek fabrikalarında zorunlu teknik personel (Ek-1) çalıştırmama ({p_40i})", "Lokanta, Otel, Kafe ve Yemek Fabrikaları Denetimi", "72 SAAT ŞAHİT • ≥ +63°C / ≤ +4°C", f"{p_41e_qr} | {p_41a_ur} | {p_40i}", [
        "Otel ve yemek fabrikalarında 72 saat şahit numune, sıcak ≥ +63°C, soğuk ≤ +4°C ve ≤ %25 polar şarttır.",
        f"Yemek fabrikalarında kapasiteden bağımsız Ek-1 (40/1-ı: {p_40i}) ve HACCP (41/1-a: {p_41a_haccp}) zorunludur.",
        f"Karekod (41/1-e: {p_41e_qr}) görünür olmalı; menü-ürün uyumsuzluğu 40/1-l tağşiş kapsamındadır."
    ]))

    pages.append(sector_page(17, "Market, Bakkal, Manav, Şarküteri, Pazar & Yumurta", "Resmi Kont. m. 33 • Etiket • Yumurta Teb. (2014/55)", [
        ("Kayıt & Karekod", "Kayıt Belgesi ve görünür Karekod zorunludur.", f"41/1-c,e: {p_41e_qr}"),
        ("STT / Bozulmuş", "STT geçmiş, küflü, şişmiş, yırtık ürün satılamaz.", f"41/1-d: {p_41d_stt}"),
        ("Şarküteri Dolabı", "Açık peynir/zeytin/sucuk ≤ +4°C ve etiketli.", f"41/1-a: {p_41a_per}"),
        ("Yumurta (2014/55)", "Yetiştirme kodu (0–3) + işletme no damgası ve 28 gün.", f"40/1-j: {p_40j}"),
        ("Manav & Pazar", "Pestisit kalıntısı; pazarda ambalajsız süt/et yasak.", f"40/1-d: {p_40d_ur} / 41/1-a: {p_41a_per}"),
        ("Organik & Fatura", "Sertifikasız 'organik' yasak; alış faturası ibrazı şart.", f"5262: {p_5262_org} / 40/1-ğ: {p_40g_izl}"),
    ], f"<strong>İlgili Mevzuat:</strong> Resmi Kont. Yön. m. 33 • Etiketleme Yön. • Yumurta Teb. (2014/55) • 5262 SK.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + STT'de El Koyma/İmha Tutanağı + Mülkiyetin Kamuya Geçirilmesi + İPC Kararı (7201 SK).<br/><strong>41/1-c,e:</strong> Kayıt Belgesi ve Karekod bulundurmama ({p_41e_qr})<br/><strong>41/1-d:</strong> Son tüketim tarihi geçmiş/bozulmuş ürün satışı ({p_41d_stt}) + El Koyma<br/><strong>41/1-a:</strong> Şarküteri dolabı (≤+4°C) ve pazar hijyen ihlali ({p_41a_per})<br/><strong>40/1-j:</strong> Yumurta 28 gün/damga ve kodeks aykırılığı ({p_40j})<br/><strong>40/1-d / 40/1-ğ:</strong> Manavda pestisit kalıntısı ({p_40d_ur}) / Alış faturası eksikliği ({p_40g_izl})<br/><strong>5262 m. 12/1:</strong> Sertifikasız organik satış ({p_5262_org}) + toplatma", "Market, Bakkal, Manav, Şarküteri ve Semt Pazarı", "STT • KAREKOD • YUMURTA 28 GÜN", f"{p_41d_stt} | {p_41a_per} | {p_40g_izl}", [
        f"STT geçmiş/bozulmuş üründe 41/1-d ({p_41d_stt}) + el koyma, mülkiyetin kamuya geçirilmesi ve imha uygulanır.",
        f"Yumurtada 0–3 yetiştirme kodu damgası ve 28 gün raf ömrü; alış faturası (40/1-ğ: {p_40g_izl}) kontrol edilir.",
        f"Sertifikasız ürünü 'organik' diye satana 5262 m. 12 ({p_5262_org}) + toplatma uygulanır."
    ]))

    pages.append(sector_page(18, "Okul Kantinleri + Aktar, Takviye Gıda & E-Ticaret", "Okul Kantinleri Yön. • Takviye Yön. • Beslenme Beyanı", [
        ("Kantin Yasakları", "Enerji içeceği, kolalı içecek, cips, kızartma yasak.", f"41/1-a: {p_41a_per}"),
        ("Kantin Eğitim/Karekod", "Hijyen eğitimi belgesi, Kayıt Belgesi ve Karekod şart.", f"41/1-a,c,e: {p_41e_qr}"),
        ("Aktar Takviye Onay", "Kapsül/tablet/macunlarda Takviye Onay No şart.", f"40/1-ğ: {p_40g_onay}"),
        ("Sağlık Beyanı", "'Zayıflatır, kansere/şekere iyi gelir' beyanı yasak.", f"40/1-k: {p_40k_tan}"),
        ("İlaç Etken Madde", "Macun/çay/kahvede sildenafil vb. tespiti adli suçtur.", f"40/1-a: 1–5 Yıl"),
        ("E-Ticaret Satışı", "İnternet/sosyal medya gıda satıcısı Kayıt Belgesi alır.", f"41/1-c: {p_41c_per} / 4733: {p_4733_bel}+"),
    ], f"<strong>İlgili Mevzuat:</strong> Okul Kantinleri Yön. • Takviye Gıda Yön. • 5996 SK • 4733 SK.<br/><strong>Formlar:</strong> Okul Kantini Denetim Formu (Resmî Kontrol Raporu) + El Koyma Tutanağı + İPC Kararı (7201 SK) + İlaç etkende Savcılık Suç Duyurusu.<br/><strong>41/1-a:</strong> Kantinde yasaklı gıda/hijyen ihlali ({p_41a_per})<br/><strong>41/1-c,e:</strong> Kayıtsız e-ticaret/kantin &amp; Karekod eksikliği ({p_41c_per})<br/><strong>40/1-ğ:</strong> Onay numarasız takviye edici gıda satışı ({p_40g_onay}) + El Koyma<br/><strong>40/1-k:</strong> Hastalık tedavi/sağlık beyanı yasağı ({p_40k_tan})<br/><strong>40/1-a:</strong> Macun/çay/kahvede ilaç etken maddesi (1–5 Yıl Hapis + Savcılık)<br/><strong>4733 SK:</strong> İnternet/sosyal medya alkol-tütün satışı ({p_4733_bel}+)", "Okul Kantinleri, Aktarlar ve E-Ticaret Denetimi", "KANTİN • TAKVİYE ONAY • SAĞLIK BEYANI", f"{p_41a_per} | {p_40g_onay} | {p_40k_tan}", [
        f"Okul kantinlerinde yasaklı gıda ve eğitim eksikliği 41/1-a ({p_41a_per}); Karekod (41/1-e: {p_41e_qr}) zorunludur.",
        f"Onaysız takviye edici gıda satışı 40/1-ğ ({p_40g_onay}) + el koymadır.",
        f"Hastalık tedavi beyanı 40/1-k ({p_40k_tan}); ilaç etken maddesi 40/1-a (1–5 yıl hapis + Savcılık) kapsamındadır."
    ]))

    pages.append(sector_page(19, "Soğuk Hava Depoları, Nakil Araçları & İthalat–İhracat", "Kayıt–Onay Yön. • Gıda Hijyeni Yön. • 5996 m. 34", [
        ("Depo Onay / Kayıt", "Hayvansal depo → Onay (41/1-b); Bitkisel → Kayıt.", f"41/1-b: {p_41b_dep}"),
        ("Termograf Kayıtları", "+4°C ve -18°C kalibreli sıcaklık kayıtları tutulur.", f"41/1-a: {p_41a_ur}"),
        ("İstifleme / Bulaşma", "Palet üstü istif, çiğ-pişmiş ve kimyasal ayrımı.", f"41/1-a: {p_41a_ur}"),
        ("Gıda Nakil Araçları", "Frigorifik kasa, sıcaklık ve sevk irsaliyesi (yol).", f"41/1-a: {p_41a_ur} / 40/1-ğ: {p_40g_izl}"),
        ("İthalat / Geri Dönen", "Kaçak/uygunsuz ithal ürünü toplamama (m. 34).", f"41/1-ı: {p_41i_ith}"),
        ("RASFF / Acil Durum", "Hızlı uyarı ve acil toplatma kararına uymama.", f"40/1-m: {p_40m}"),
    ], f"<strong>İlgili Mevzuat:</strong> Kayıt–Onay Yön. • Gıda Hijyeni Yön. • 5996 m. 34.<br/><strong>Formlar:</strong> Resmî Kontrol Raporu + Kolluk destekli Yol Denetim Tutanağı + İade/İmha Tutanağı + İPC Kararı (7201 SK).<br/><strong>41/1-b:</strong> Hayvansal soğuk hava deposunu Onay Belgesiz işletme ({p_41b_dep})<br/><strong>41/1-a:</strong> Termograf/sıcaklık, istifleme ve nakil aracı hijyen ihlali ({p_41a_ur})<br/><strong>40/1-ğ:</strong> Sevk irsaliyesi ve izlenebilirlik eksikliği ({p_40g_izl})<br/><strong>41/1-ı:</strong> Kaçak/uygunsuz ithal ürünü piyasadan toplamama ({p_41i_ith})<br/><strong>40/1-m:</strong> RASFF ve acil toplatma kararına uymama ({p_40m})", "Soğuk Hava Depoları, Nakil ve İthalat/İhracat", "ONAY • TERMOGRAF • YOL DENETİMİ", f"{p_41a_ur} | {p_41b_dep} | {p_41i_ith}", [
        f"Hayvansal soğuk hava depoları Onay Belgesine tabidir (41/1-b: {p_41b_dep}); +4°C/-18°C termograf kayıtları incelenir.",
        f"Nakil araçlarında frigorifik kasa, sıcaklık ve sevk irsaliyesi kontrol edilir (41/1-a: {p_41a_ur} • 40/1-ğ: {p_40g_izl}).",
        f"Kaçak/uygunsuz ithal ürünü toplamayanlara 41/1-ı ({p_41i_ith}) + mahrecine iade veya imha uygulanır."
    ]))

    pages.append(sector_page(20, "Alkol–Tütün–Nargile Yerleri & Yem Fabrikaları / Bayileri", "4733 & 4250 & 4207 SK • Yem Hijyeni • 5977 GDO", [
        ("TADAB Belgesi", "Belgesiz alkol/tütün satışı ve internet satışı yasak.", f"4733: {p_4733_bel}+"),
        ("Nargile / Açık Tütün", "Sunum Uygunluk Belgesiz nargile ve açık tütün.", f"4733 8/5-ı: {p_4733_nar}"),
        ("Gece & 18 Yaş Altı", "22:00–06:00 alkol yasağı; 18 yaş altında TCK 194.", f"4250: {p_4250_gec}+"),
        ("Yem Fab. Onay/Ek-1", "Yem fabrikası Onay, HACCP ve Ek-1 Ziraat/Vet. şart.", f"41/1-b: {p_41b_ur} / 40/1-ı: {p_40i}"),
        ("Yem Bayisi & Etiket", "Kayıt Belgesi, onay no, SKT ve protein/kül beyanı.", f"41/1-c: {p_41c_per} / 40/1-k: {p_40k_tan}"),
        ("Zararlı Yem & GDO", "Aflatoksin B1/zararlı yem (40/1-b); onaysız GDO (5977).", f"{p_40b} / 5–12 Yıl"),
    ], f"<strong>İlgili Mevzuat:</strong> 4733 SK • 4250 SK • 5996 SK (Yem Hijyeni) • 5977 SK (Biyogüvenlik/GDO).<br/><strong>Formlar:</strong> TADAB Tespit Tutanağı + Resmî Kontrol Raporu + El Koyma Tutanağı + İPC Kararı (7201 SK) + Savcılık Suç Duyurusu.<br/><strong>İtiraz Farkı:</strong> 4733 SK → 15 gün İdare Mahkemesi • 4250 &amp; 5996 SK → 15 gün Sulh Ceza<br/><strong>4733 SK (8/5-g,ı,k):</strong> Belgesiz ({p_4733_bel}+), nargile belgesiz ({p_4733_nar}), internet ({p_4733_int}+)<br/><strong>4250 SK (m. 6–7):</strong> Gece alkol satışı ({p_4250_gec}+); 18 yaş altında TCK 194 (Savcılık)<br/><strong>41/1-b / 41/1-c:</strong> Onaysız yem fabrikası ({p_41b_ur}) / Kayıtsız yem bayisi ({p_41c_per})<br/><strong>40/1-ı / 40/1-k:</strong> Yem fabrikasında Ek-1 eksikliği ({p_40i}) / Yem etiket-beyan ({p_40k_tan})<br/><strong>40/1-b / 5977 m. 15:</strong> Zararlı yem ({p_40b}) / Onaysız GDO (5–12 Yıl Hapis)", "Alkol–Tütün–Nargile ve Yem İşletmeleri Denetimi", "TADAB (4733/4250) • YEM • GDO (5977)", f"{p_4733_bel}+ | {p_4250_gec} | {p_40b}", [
        f"TADAB belgesiz satış ({p_4733_bel}+) ve nargile ({p_4733_nar}) cezalarına itiraz 15 gün İdare Mahkemesidir.",
        f"22:00–06:00 alkol satışı ({p_4250_gec}+) ve 18 yaş altı satış (TCK 194) Sulh Ceza / Savcılık kapsamındadır.",
        f"Yem fabrikalarında Onay (41/1-b: {p_41b_ur}), Ek-1 ({p_40i}), zararlı yem ({p_40b}) ve GDO (5977) denetlenir."
    ]))

    # SAYFA 21: LABORATUVAR SEVK & NUMUNE SÜREÇLERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0F766E"><span class="sec-band-badge">BÖLÜM 4</span><div class="sec-band-title">LABORATUVAR SEVK &amp; ANALİZ SÜREÇLERİ</div></div>
          <table class="chk-tbl">
            <thead><tr><th style="width:32%">Laboratuvar</th><th style="width:42%">Gönderilen Numuneler</th><th style="width:26%">Sevk / Dayanak</th></tr></thead>
            <tbody>
              <tr><td><b>İl Gıda Kontrol Lab.</b></td><td>Rutin resmi kontrol, Alo 174, ithalat/ihracat, yem, kalıntı</td><td>GGBS + Numune Tutanağı</td></tr>
              <tr><td><b>Ulusal Ref. Lab. (UGRL)</b></td><td>7 gün itirazlı <b>şahit numune</b>, GDO, ileri kalıntı/tağşiş</td><td>Resmi Kont. Yön. m. 28</td></tr>
              <tr><td><b>Veteriner Kont. Enst.</b></td><td>Hayvansal hastalık, patoloji/viroloji, et tür/mikrobiyoloji</td><td>Soğuk zincir (3±2°C / -18°C)</td></tr>
              <tr><td><b>Yetkili Özel Lab.</b></td><td>Özel istek / otokontrol / ihracat ön analizleri</td><td>Döner Sermaye / Dekont</td></tr>
            </tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> Resmi Kontroller Yön. m. 19–28.<br/>
            <strong>Form:</strong> Numune Alma Tutanağı (3 nüsha) + GGBS Numune Kaydı + Uygunsuzlukta İPC Kararı (7201 SK).<br/>
            <strong>Sevk &amp; Soğuk Zincir:</strong> Numune 2 takım (asıl + şahit) alınır; 3±2°C / ≤ -18°C kapta, tatil öncesi beklemeyecek şekilde sevk edilir.<br/>
            <strong>m. 28 (7 Gün İtiraz):</strong> İşletmeci sonucun tebliğinden itibaren <strong>7 gün içinde</strong> (ücreti kendisine ait) şahit numuneye itiraz edebilir; şahit UGRL'ye gider ve UGRL sonucu kesindir.
          </div>
          <div class="page-foot">Laboratuvar &amp; Analiz — 21 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 4 • LABORATUVAR SEVK",
        "pill_rgb": (15, 118, 110),
        "slide_title": "Laboratuvar Sevk ve Analiz Süreçleri",
        "hl_label": "RESMİ KONT. YÖN. m. 19–28 • GGBS",
        "hl_val": "İL GIDA LAB  |  UGRL (ŞAHİT)  |  VKE",
        "bullets": [
            "Rutin, Alo 174, yem ve ithalat/ihracat numuneleri İl Gıda Kontrol Laboratuvarına gönderilir.",
            "7 gün itiraz edilen şahit numuneler ve ileri GDO/kalıntı analizleri Ulusal Gıda Referans Laboratuvarına (UGRL) sevk edilir.",
            "Soğuk zincir (3±2°C / -18°C) ve mühür bütünlüğü bozulan numuneler laboratuvarca reddedilir."
        ]
    })

    # SAYFA 22: KATKI MADDELERİ, YAN ÜRÜNLER & TAĞŞİŞ LİMİTLERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#8B1313"><span class="sec-band-badge">BÖLÜM 4</span><div class="sec-band-title">KATKI, YAN ÜRÜN &amp; TAĞŞİŞ LİMİTLERİ (TGK)</div></div>
          <table class="chk-tbl">
            <thead><tr><th style="width:28%">Ürün / Katkı</th><th style="width:46%">Yasal Oran / Yan Ürün Kuralı</th><th style="width:26%">Tebliğ / İhlal</th></tr></thead>
            <tbody>
              <tr><td><b>Nitrit (E249–250)</b></td><td>Et ürünlerinde max <b>150 mg/kg</b>; hazır kıymada yasak</td><td>Katkı Yön. • 40/1-j ({p_40j})</td></tr>
              <tr><td><b>Sorbat / Benzoat</b></td><td>E200/202 &amp; E210/211 sos/içecekte <b>200–2000 mg/kg</b></td><td>Katkı Yön. • 40/1-j ({p_40j})</td></tr>
              <tr><td><b>Sülfit (E220–228)</b></td><td>Kuru meyvede <b>500–2000 mg/kg</b>; ette yasak</td><td>Katkı Yön. • 40/1-a/j</td></tr>
              <tr><td><b>Et / Sucuk / Salam</b></td><td>MAE, soya, nişasta, tek tırnaklı/kanatlı karıştırma yasak</td><td>Et Teb. • 40/1-l ({p_40l_ur_alt}+)</td></tr>
              <tr><td><b>Süt / Peynir / Yağ</b></td><td>Bitkisel yağ, nişasta, jelatin katma yasak</td><td>Süt Teb. • 40/1-l ({p_40l_ur_alt}+)</td></tr>
              <tr><td><b>Ekmek / Salça / Bal</b></td><td>Ekmek tuz ≤ %1,5; salçada boya/nişasta, balda C4 (şeker şurubu) yasak</td><td>40/1-j ({p_40j}) / 40/1-l</td></tr>
            </tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 m. 23/1 &amp; TGK Katkı Maddeleri Yön. m. 5 • 5996 m. 24/3 &amp; Taklit–Tağşiş Yön. m. 5–7.<br/>
            <strong>Form:</strong> Numune Alma Tutanağı + El Koyma/İmha Tutanağı + İPC Kararı (7201 SK) + 40/1-a'da Savcılık Suç Duyurusu.<br/>
            <strong>40/1-j:</strong> Türk Gıda Kodeksi ve katkı maddesi limitine aykırılık cezası: <strong>{p_40j}</strong><br/>
            <strong>40/1-a:</strong> İnsan sağlığına zararlı gıda/katkı üretimi ve satışı: <strong>1–5 Yıl Hapis + Savcılık</strong><br/>
            <strong>40/1-l:</strong> Taklit/tağşiş (hileli madde katma/özellik değiştirme): <strong>%1 Ciro (Alt {p_40l_ur_alt}+) + İfşa</strong>
          </div>
          <div class="page-foot">Katkı &amp; Tağşiş — 22 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 4 • KATKI & TAĞŞİŞ",
        "pill_rgb": (139, 19, 19),
        "slide_title": "Katkı Maddeleri, Yan Ürünler ve Tağşiş Limitleri",
        "hl_label": "TGK KATKI MADDELERİ YÖN. • 5996 m. 40/1-l",
        "hl_val": f"NİTRİT 150 mg/kg  |  40/1-j: {p_40j}  |  40/1-l: %1 CİRO",
        "bullets": [
            f"Nitrit (150 mg/kg), sorbat/benzoat (200–2000 mg/kg) ve sülfit limitleri TGK Katkı Yönetmeliği Ek-II'ye göre denetlenir (40/1-j: {p_40j}).",
            f"Ette MAE/soya/tür, sütte bitkisel yağ, balda C4 şurubu ve zeytinyağında tohum yağı 40/1-l (%1 ciro, Alt: {p_40l_ur_alt}) + ifşadır.",
            "Etiket ve alerjen (gluten, süt, fındık vb.) bildirimleri TGK Etiketleme Yönetmeliğine göre kontrol edilir."
        ]
    })

    # SAYFA 23: ORGANİK TARIM, COĞRAFİ İŞARET & TRGM
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#064E3B"><span class="sec-band-badge">BÖLÜM 4</span><div class="sec-band-title">ORGANİK (5262), COĞRAFİ İŞARET (6769) &amp; TRGM</div></div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#064E3B">1</span> ORGANİK TARIM DENETİMİ (5262 SK • TRGM / GKGM)</div>
            <div class="p-tekerrur" style="margin-top:0">
              Organik ürünlerde Bakanlıkça yetkilendirilmiş <b>Kontrol ve Sertifikasyon Kuruluşu (KSK)</b> sertifikası, TR-OT kodu ve organik logosu zorunludur. Sertifikasız ürünü "organik/ekolojik" adıyla satana <b>5262 m. 12 ({p_5262_org})</b> + ürün toplatma uygulanır.
            </div>
          </div>
          <div class="ref-card">
            <div class="ref-h"><span class="nb" style="background:#1E3A8A">2</span> COĞRAFİ İŞARET &amp; GELENEKSEL ÜRÜN ADI (6769 SK)</div>
            <div class="p-tekerrur" style="margin-top:0">
              <b>TRGM</b> ve TÜRKPATENT koordinasyonunda tescilli coğrafi işaretli ürünlerin (menşe/mahreç) tescil belgesindeki coğrafi sınır, hammadde ve üretim metoduna uygunluğu denetim komisyonlarınca denetlenir; aykırılıkta <b>5996 m. 40/1-l</b> ve 6769 SK yaptırımları uygulanır.
            </div>
          </div>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5262 SK (Organik Tarım Kanunu) • 6769 SK (Sınai Mülkiyet Kanunu) • 5996 SK (Gıda ve Yem Kanunu).<br/>
            <strong>Form:</strong> Resmî Kontrol Raporu + El Koyma/Toplatma Tutanağı + İPC Kararı (7201 SK ile tebliğ).<br/>
            <strong>5262 SK m. 12/1:</strong> KSK sertifikasız ürünü organik/ekolojik adıyla satma cezası: <strong>{p_5262_org}</strong> + toplatma<br/>
            <strong>6769 SK m. 49:</strong> Tescilli coğrafi işaretli ürünlerin üretim/pazarlama şartlarına uygunluk denetimi<br/>
            <strong>5996 SK m. 40/1-l:</strong> Coğrafi işaretli üründe hammadde/üretim tağşişi cezası: <strong>%1 Ciro (Alt {p_40l_ur_alt}+) + İfşa</strong>
          </div>
          <div class="page-foot">Organik &amp; Coğrafi İşaret — 23 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 4 • ORGANİK & COĞRAFİ İŞARET",
        "pill_rgb": (6, 78, 59),
        "slide_title": "Organik Tarım (5262), Coğrafi İşaret (6769) ve TRGM",
        "hl_label": "5262 SK • 6769 SMK m. 49 • TRGM KOORDİNASYONU",
        "hl_val": f"ORGANİK: {p_5262_org}  |  COĞRAFİ İŞARET: 6769 & 40/1-l",
        "bullets": [
            f"Organik ürünlerde KSK sertifikası ve organik logo şarttır; sertifikasız satışta 5262 m. 12 ({p_5262_org}) + toplatma uygulanır.",
            "Coğrafi işaretli (menşe/mahreç) ürünlerde TRGM–TÜRKPATENT tescil şartlarına uygunluk denetlenir.",
            "Sahte coğrafi işaret veya hammadde tağşişi 6769 SK ve 5996 m. 40/1-l kapsamındadır."
        ]
    })

    # SAYFA 24: ŞUBE İDARİ, MALİ İŞLEYİŞ & YAZIŞMA SÜRELERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0A2E52"><span class="sec-band-badge">BÖLÜM 4</span><div class="sec-band-title">ŞUBE İDARİ, MALİ İŞLEYİŞ &amp; SÜRELER</div></div>
          <table class="chk-tbl">
            <thead><tr><th style="width:32%">İşlem / Süreç</th><th style="width:42%">Yasal Süre / Usul</th><th style="width:26%">Dayanak / Sistem</th></tr></thead>
            <tbody>
              <tr><td><b>Alo 174 &amp; CİMER</b></td><td>Alo 174 ≤ <b>15 gün</b> • CİMER ≤ <b>15–30 gün</b></td><td>EBYS • GGBS</td></tr>
              <tr><td><b>Risk Esaslı Plan</b></td><td>Yıllık program + numune hedefi GGBS'den takip</td><td>GKGM Yıllık Plan</td></tr>
              <tr><td><b>İPC Tebligat &amp; İndirim</b></td><td>7201 SK tebliğ • 15 gün itiraz • Peşin <b>1/4 indirim</b></td><td>5326 SK m. 17, 27</td></tr>
              <tr><td><b>Kesinleşme &amp; Tahsilat</b></td><td>Ödenmeyen İPC kesinleşince <b>Vergi Dairesine</b> bildirim</td><td>6183 SK • EBYS</td></tr>
              <tr><td><b>İmha / Tasfiye</b></td><td>Mülkiyetin Kamuya Geçirilmesi + İmha Komisyonu</td><td>5996 m. 42 • Tutanağı</td></tr>
            </tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 SK • 5326 SK (Kabahatler) • 7201 SK (Tebligat) • 6183 SK (Tahsilat).<br/>
            <strong>5996 m. 31:</strong> Kontrol görevlisi tarafsızdır; bilgi-belge ve ücretsiz numune alır.<br/>
            <strong>5326 SK m. 17, 27:</strong> 15 gün itiraz süresi; peşin ödemede 1/4 indirim uygulanır.<br/>
            <strong>6183 SK:</strong> Kesinleşip ödenmeyen İPC'ler tahsil için Vergi Dairesine bildirilir.<br/>
            <strong>5996 m. 42:</strong> Mülkiyetin kamuya geçirilmesi ve İmha Komisyonu kararı.
          </div>
          <div class="page-foot">İdari &amp; Mali İşleyiş — 24 —</div>
        </section>
        """,
        "pill_text": "BÖLÜM 4 • İDARİ & MALİ İŞLEYİŞ",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Şube İdari, Mali İşleyiş ve Yazışma Süreleri",
        "hl_label": "7201 TEBLİGAT • 5326 KABAHATLER • 6183 TAHSİLAT",
        "hl_val": "ALO 174: 15 GÜN  |  PEŞİN: 1/4 İNDİRİM  |  VERGİ DAİRESİ",
        "bullets": [
            "Alo 174 ihbarları 15 gün içinde sonuçlandırılıp GGBS ve EBYS'ye işlenir.",
            "İPC kararları 7201 SK'ya göre tebliğ edilir; 15 gün içinde peşin ödemede 1/4 indirim uygulanır (5326 SK m. 17).",
            "Kesinleşen ve ödenmeyen İPC'ler 6183 SK kapsamında tahsil için Vergi Dairesine bildirilir."
        ]
    })

    # SAYFA 25: ÇİZELGE A — KRİTİK SAHA LİMİTLERİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#115E59"><span class="sec-band-badge">ÇİZELGE A</span><div class="sec-band-title">KRİTİK SAHA LİMİTLERİ &amp; SICAKLIKLAR</div></div>
          <table class="chk-tbl">
            <thead><tr><th style="width:36%">Konu / Parametre</th><th style="width:38%">Yasal Limit / Kural</th><th style="width:26%">Dayanak / İhlal</th></tr></thead>
            <tbody>
              <tr><td><b>Dondurulmuş Gıda</b></td><td>≤ -18°C (çözdürülen tekrar donmaz)</td><td>Hijyen Yön. • 41/1-a</td></tr>
              <tr><td><b>Taze Balık / Kıyma</b></td><td>Balık 0/+2°C • Kıyma ≤ +2°C • Sakatat ≤ +3°C</td><td>Özel Hijyen • 41/1-a</td></tr>
              <tr><td><b>Kanatlı / Süt / Şarküteri</b></td><td>≤ +4°C (Çiğ süt günlük alımda ≤ +6°C)</td><td>Özel Hijyen • 41/1-a</td></tr>
              <tr><td><b>Sıcak Yemek / Kızartma</b></td><td>Sıcak ≥ +63°C • Kızartma yağı ≤ %25 polar</td><td>Gıda Hijyeni • 41/1-a</td></tr>
              <tr><td><b>Şahit Numune / Yumurta</b></td><td>Yemek şahit 72 saat • Yumurta ≤ 28 gün</td><td>41/1-a / 40/1-j</td></tr>
              <tr><td><b>Ekmek Tuz / Enerji İç.</b></td><td>Ekmek tuzu ≤ %1,5 • Kafein ≤ 150 mg/L</td><td>40/1-j</td></tr>
              <tr><td><b>Alkol Gece / Mesafe</b></td><td>22:00–06:00 yasak • Okul/Camii 100 m</td><td>4250 m. 6–7</td></tr>
              <tr><td><b>Alo 174 / İtiraz Süresi</b></td><td>İhbar ≤ 15 gün • Şahit analiz itirazı 7 gün</td><td>Resmi Kont. Yön.</td></tr>
            </tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 SK • Gıda Hijyeni Yön. • Özel Hijyen Yön. • 4250 SK • Resmi Kont. Yön.<br/>
            <strong>41/1-a:</strong> Hijyen, sıcaklık, polar ve şahit numune ihlali: <strong>Perakende {p_41a_per} / Üretim {p_41a_ur}</strong><br/>
            <strong>40/1-j:</strong> Yumurta 28 gün, ekmek tuzu, enerji içeceği kodeks ihlali: <strong>{p_40j}</strong><br/>
            <strong>4250 m. 6–7:</strong> Gece alkol satışı (<strong>{p_4250_gec}+</strong>) ve 100 m mesafe kuralı.<br/>
            <strong>Resmi Kont. Yön. m. 19–28:</strong> Alo 174 ≤ 15 gün; şahit numune itirazı 7 gün.
          </div>
          <div class="page-foot">Çizelge A — 25 —</div>
        </section>
        """,
        "pill_text": "ÇİZELGE A • LİMİTLER",
        "pill_rgb": (17, 94, 89),
        "slide_title": "Çizelge A — Kritik Saha Sıcaklık ve Limitler",
        "hl_label": "SOĞUK ZİNCİR • POLAR • SÜRELER",
        "hl_val": "-18°C  |  +4°C  |  ≥ +63°C  |  %25 Polar",
        "bullets": [
            "Donmuş ≤ -18°C, Balık 0/+2°C, Kıyma ≤ +2°C, Kanatlı/Süt/Şarküteri ≤ +4°C, Sıcak Servis ≥ +63°C.",
            "Kızartma yağı ≤ %25 polar, Ekmek tuzu ≤ %1,5, Enerji içeceği ≤ 150 mg/L, Yumurta ≤ 28 gün.",
            "Yemek şahit 72 saat, Analiz itiraz 7 gün, Alo 174 sonuç 15 gün, Alkol gece yasağı 22:00–06:00."
        ]
    })

    # SAYFA 22: ÇİZELGE B — TUTANAK & EKLER MATRİSİ
    pages.append({
        "html": f"""
        <section class="page inner-page p-even">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#0A2E52"><span class="sec-band-badge">ÇİZELGE B</span><div class="sec-band-title">İHLALE GÖRE TUTANAK &amp; EKLER MATRİSİ</div></div>
          <table class="chk-tbl">
            <thead><tr><th style="width:28%">İhlal Türü</th><th style="width:36%">Zorunlu Tutanak / Karar</th><th style="width:36%">Dosya Ekleri</th></tr></thead>
            <tbody>
              <tr><td><b>Sağlığa Zararlı (40/1-a)</b></td><td>Numune + El Koyma + İmha + Savcılık</td><td>Analiz raporu, toplatma, mühür</td></tr>
              <tr><td><b>Taklit / Tağşiş (40/1-l)</b></td><td>Numune + El Koyma + Mülk. Kamuya + İPC</td><td>Analiz + Vergi dairesi ciro yazısı</td></tr>
              <tr><td><b>Hijyen / HACCP (41/1-a)</b></td><td>Resmi Kontrol + Süre Verme / İPC</td><td>Fotoğraf; ağırda Mühürleme Tutanağı</td></tr>
              <tr><td><b>Onaysız (41/1-b)</b></td><td>Faaliyet Durdurma + El Koyma + İPC</td><td>Mühür no, fotoğraf, Mülk. Kamuya</td></tr>
              <tr><td><b>Kayıtsız / Karekod (41/1-c,e)</b></td><td>Resmi Kontrol Raporu + İPC Kararı</td><td>Vergi levhası/kimlik, 7201 Tebligat</td></tr>
              <tr><td><b>STT / Bozulmuş (41/1-d)</b></td><td>El Koyma + Yediemin/İmha + İPC</td><td>Ürün/parti/lot/STT listesi</td></tr>
              <tr><td><b>Kontrol Engelleme (41/1-ç)</b></td><td>Engelleme Tutanağı + Kolluk + İPC</td><td>2 görevli + Kolluk imzası (+ Savcılık)</td></tr>
              <tr><td><b>Alkol / Tütün (4733 SK)</b></td><td>Tespit + El Koyma + İPC (İdare Mah.)</td><td>Kolluk tutanağı + Mülk. Kamuya</td></tr>
            </tbody>
          </table>
          <div class="mini-note">
            <strong>İlgili Mevzuat:</strong> 5996 SK • 4733 SK • 7201 SK.<br/>
            <strong>40/1-a:</strong> Sağlığa zararlı gıda üretimi/satışı (<strong>1–5 Yıl Hapis + Savcılık</strong>)<br/>
            <strong>40/1-l:</strong> Taklit/tağşiş — hileli madde katma (<strong>%1 Ciro, Alt {p_40l_ur_alt}+ + İfşa</strong>)<br/>
            <strong>41/1-a:</strong> Hijyen/sıcaklık/HACCP ihlali (<strong>Perakende {p_41a_per} / Üretim {p_41a_ur}</strong>)<br/>
            <strong>41/1-b:</strong> Onay Belgesi almadan çalışma (<strong>{p_41b_ur}</strong>) + Mühürleme<br/>
            <strong>41/1-c,e:</strong> Kayıtsız/Karekod eksikliği (<strong>{p_41c_per}</strong>)<br/>
            <strong>41/1-d:</strong> STT geçmiş/bozulmuş gıda (<strong>{p_41d_stt}</strong>) + El Koyma<br/>
            <strong>41/1-ç:</strong> Kontrolü engelleme (<strong>{p_41c_eng}</strong>)<br/>
            <strong>4733 SK:</strong> Belgesiz alkol/tütün satışı (<strong>{p_4733_bel}+</strong>) + El Koyma (15 gün İdare Mah.)
          </div>
          <div class="page-foot">Çizelge B — 26 —</div>
        </section>
        """,
        "pill_text": "ÇİZELGE B • TUTANAK MATRİSİ",
        "pill_rgb": (10, 46, 82),
        "slide_title": "Çizelge B — İhlale Göre Tutanak ve Ekler",
        "hl_label": "GGBS • 5996 SK • 7201 SK",
        "hl_val": "HER İHLALDE EKSİKSİZ DOSYA",
        "bullets": [
            "Taklit/tağşişte analiz raporu + vergi dairesi ciro yazısı + el koyma/mülkiyet kararı zorunludur.",
            "STT geçmiş/bozulmuş üründe parti/lot/miktar listesi + yediemin/imha tutanağı düzenlenir.",
            "4733 SK tutanaklarında itiraz mercii İdare Mahkemesi; 5996 ve 4250 SK'da Sulh Ceza Hâkimliğidir."
        ]
    })

    # SAYFA 27: HIZLI FİHRİST
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#115E59"><span class="sec-band-badge">FİHRİST</span><div class="sec-band-title">ŞUBE İŞLEMLERİ HIZLI FİHRİSTİ</div></div>
          <table class="az-tbl">
            <thead><tr><th>Konu / İşlem</th><th style="width:12%;text-align:center">S</th><th style="width:36%">Dayanak / Sistem</th></tr></thead>
            <tbody>
              <tr><td>Alo 174, Numune Alma &amp; 7 Gün İtiraz</td><td class="c-s"><b>7</b></td><td>Resmi Kont. Yön. m. 19–28</td></tr>
              <tr><td>Ek-1 Zorunlu Teknik Personel Tescili</td><td class="c-s"><b>6</b></td><td>5996 m. 22/7 • 40/1-ı ({p_40i})</td></tr>
              <tr><td>Yetki, Sistemler &amp; Saha İş Akışı</td><td class="c-s"><b>3</b></td><td>5996 m. 31/3 • GGBS / KAYSİS</td></tr>
              <tr><td>İhracat Sağlık Sertifikası &amp; Geri Dönen Ürün</td><td class="c-s"><b>8</b></td><td>5996 m. 34 • GGBS Ön Bildirim</td></tr>
              <tr><td>İşletme Kayıt Belgesi İşlemleri &amp; Ücret</td><td class="c-s"><b>4</b></td><td>5996 m. 30/1 • 41/1-c ({p_41c_per})</td></tr>
              <tr><td>İşletme Onay / Şartlı Onay (3+3 Ay)</td><td class="c-s"><b>5</b></td><td>5996 m. 30/1 • 41/1-b ({p_41b_ur})</td></tr>
              <tr><td>İthalat, Takviye Gıda &amp; Döner Sermaye</td><td class="c-s"><b>9</b></td><td>5996 m. 28, 34 • 40/1-ğ ({p_40g_onay})</td></tr>
              <tr><td>Resmi Kontrol Formları, Tutanaklar &amp; Ekleri</td><td class="c-s"><b>11</b></td><td>GGBS • 7201 SK Tebligat</td></tr>
              <tr><td>Saha Denetim Rehberleri (9 Sektör)</td><td class="c-s"><b>12–20</b></td><td>Süt, Et, İmalat, Fırın, Lokanta, Market, Kantin, Depo, Alkol/Yem</td></tr>
              <tr><td>TADAB (4733/4250), Yem, GDO &amp; Organik</td><td class="c-s"><b>10</b></td><td>4733, 4250, 5977, 5262 SK</td></tr>
              <tr><td>Laboratuvar Sevk &amp; Analiz Süreçleri</td><td class="c-s"><b>21</b></td><td>İl Lab • UGRL • VKE</td></tr>
              <tr><td>Katkı, Yan Ürün &amp; Tağşiş Limitleri</td><td class="c-s"><b>22</b></td><td>TGK Katkı Yön. • 40/1-j,l</td></tr>
              <tr><td>Organik (5262), Coğrafi İşaret &amp; TRGM</td><td class="c-s"><b>23</b></td><td>5262 SK • 6769 SMK</td></tr>
              <tr><td>Şube İdari, Mali İşleyiş &amp; Süreler</td><td class="c-s"><b>24</b></td><td>7201, 5326, 6183 SK</td></tr>
            </tbody>
          </table>
          <div class="page-foot">Fihrist — 27 —</div>
        </section>
        """,
        "pill_text": "FİHRİST",
        "pill_rgb": (17, 94, 89),
        "slide_title": "Şube İşlemleri Hızlı Fihristi",
        "hl_label": "KAYSİS: 24308110 • GGBS",
        "hl_val": "28 SAYFA  |  TÜM ŞUBE İŞLEMLERİ",
        "bullets": [
            "Yeni atanan personelin tüm şube işlemlerine ve 9 sektör saha denetimine tek sayfadan hızlı erişimi.",
            "YDO güncellendiğinde bu kitapçıktaki tüm İPC tutarları otomatik olarak yenilenir.",
            "Resmi arşiv: kms.kaysis.gov.tr/Home/Kurum/24308110"
        ]
    })

    # ARKA KAPAK İÇİ: NOTLAR (Sayfa numarası yok — toplam 28 sayfa / 14 yaprak)
    pages.append({
        "html": f"""
        <section class="page inner-page p-odd">
          <div class="page-head">Sinop İl Tarım ve Orman Müdürlüğü — Gıda ve Yem Şube Müdürlüğü</div>
          <div class="sec-band" style="background:#334155"><span class="sec-band-badge">NOTLAR</span><div class="sec-band-title">ŞUBE &amp; SAHA NOTLARI</div></div>
          <div style="flex:1;border:0.35mm dashed #cbd5e1;border-radius:2mm;padding:3mm;display:flex;flex-direction:column;justify-content:space-between;">
            {''.join('<div style="border-bottom:0.25mm solid #e2e8f0;height:6.5mm;"></div>' for _ in range(13))}
          </div>
        </section>
        """,
        "pill_text": "NOTLAR",
        "pill_rgb": (51, 65, 85),
        "slide_title": "Şube ve Saha Notları",
        "hl_label": "GYSYS • SİNOP",
        "hl_val": "NOTLAR",
        "bullets": ["Saha denetimleri ve şube işlemleri için not alanı."]
    })

    # SAYFA 28: ARKA KAPAK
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
            <div class="back-links">KAYSİS (24308110) • GGBS • GKGM • TADAB • guvenilirgida.tarimorman.gov.tr</div>
          </div>
          <div class="cover-footer">GYSYS • ŞUBE İŞLEMLERİ • {year}</div>
        </section>
        """,
        "pill_text": "KÜNYE",
        "pill_rgb": (15, 118, 110),
        "slide_title": "Sinop İl Tarım ve Orman Müdürlüğü",
        "hl_label": "HAZIRLAYAN VE DERLEYEN",
        "hl_val": "Bahadır ŞENOĞLU",
        "bullets": [
            f"Gıda ve Yem Şubesi — Şube İşlemleri ve Saha Denetim El Kitabı ({year} — 20 Sayfa).",
            "Yeni atanan personelin tüm şube işlemlerini ve saha denetimlerini tek başına yürütebilmesi için hazırlanmıştır.",
            "KAYSİS (24308110) • GGBS • GKGM • TADAB • guvenilirgida.tarimorman.gov.tr"
        ]
    })

    # CSS'i generate_booklets.py'den alalım
    from generate_booklets import build_pages_and_slides_data
    ref_html, _ = build_pages_and_slides_data(fines, year)
    css_start = ref_html.index("<style>")
    css_end = ref_html.index("</style>") + len("</style>")
    style_block = ref_html[css_start:css_end]
    sube_css = """<style>
  .inner-page { padding: 4.5mm 6mm 6.5mm 6mm !important; }
  .sec-band { padding: 2.2mm 3mm !important; margin-bottom: 2.6mm !important; }
  .sec-band-title { font-size: 8.4pt !important; }
  .ref-card { padding: 2.5mm 2.8mm !important; margin-bottom: 2.6mm !important; }
  .ref-h { font-size: 7.4pt !important; margin-bottom: 1.6mm !important; }
  .p-tekerrur { font-size: 6.2pt !important; line-height: 1.46 !important; text-align: justify !important; text-indent: 3.5mm !important; }
  .tier-lbl { font-size: 5.4pt !important; }
  .tier-val { font-size: 7.3pt !important; }
  .sub-strip { font-size: 5.6pt !important; padding: 1.1mm 1.9mm !important; margin-bottom: 2mm !important; }
  .chk-tbl { font-size: 5.7pt !important; }
  .chk-tbl th { padding: 1.25mm 1.1mm !important; }
  .chk-tbl td { padding: 1.25mm 1.1mm !important; line-height: 1.36 !important; }
  .mini-note { margin-top: 2.2mm !important; padding: 1.8mm 2.2mm !important; font-size: 5.7pt !important; line-height: 1.42 !important; text-align: justify !important; text-indent: 3.5mm !important; }
  .toc-sec { font-size: 5.8pt !important; padding: 0.9mm 2mm !important; margin-top: 1.5mm !important; }
  .toc-row { font-size: 5.5pt !important; padding: 0.55mm 1mm !important; }
</style>"""

    import re as _re
    # 28 sayfa (1 Ön Kapak, 2 Ön Kapak Arkası, 3..26 İçerik [1..24], 27 Arka Kapak İçi, 28 Arka Kapak)
    if len(pages) > 28:
        del pages[26:len(pages)-2]
    for _idx in range(2, len(pages) - 2):
        _pnum = _idx - 1
        pages[_idx]["html"] = _re.sub(r'<div class="page-foot">[^<]*— \d+ —</div>', f'<div class="page-foot">— {_pnum} —</div>', pages[_idx]["html"])

    full_html = f"""<!doctype html>
<html lang="tr">
<head>
<meta charset="utf-8" />
<title>GYSYS {year} — Şube İşlemleri El Kitabı</title>
{style_block}
{sube_css}
</head>
<body>
{''.join(p["html"] for p in pages)}
</body>
</html>"""
    return full_html, pages


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--year", type=int, default=2026)
    args = parser.parse_args()
    year = args.year

    os.makedirs(DOCS_DIR, exist_ok=True)
    with open(EXCEL_JSON, "r", encoding="utf-8") as f:
        raw = json.load(f)
    fines = raw.get("TümCezalar", raw) if isinstance(raw, dict) else raw

    single_tmp_pdf = os.path.join(DOCS_DIR, "_sube_single_temp.pdf")
    el_kitabi_pdf = os.path.join(DOCS_DIR, "Sube_Islemleri_El_Kitabi.pdf")
    kitapcik_pdf = os.path.join(DOCS_DIR, "Sube_Islemleri_Kitapcigi.pdf")
    kitapcik_a6_2_pdf = os.path.join(DOCS_DIR, "Sube_Islemleri_Kitapcigi_A6_2.pdf")
    sunum_pptx = os.path.join(DOCS_DIR, "Sube_Islemleri_Sunumu.pptx")
    sunum_pdf = os.path.join(DOCS_DIR, "Sube_Islemleri_Sunumu.pdf")

    html, pages_meta = build_sube_pages(fines, year)
    render_html_to_pdf(html, single_tmp_pdf)
    build_scaled_single_pdf(single_tmp_pdf, el_kitabi_pdf, 297.64, 419.53)  # A6 (105x148 mm)
    build_spread_booklet(single_tmp_pdf, kitapcik_pdf, 595.28, 419.53)      # A5 Yatay (210x148 mm) 2xA6
    build_spread_booklet(single_tmp_pdf, kitapcik_a6_2_pdf, 419.53, 297.64) # A6 Yatay (148x105 mm) 2xA7
    build_presentation(single_tmp_pdf, pages_meta, sunum_pptx, year)
    try:
        export_pptx_to_pdf(sunum_pptx, sunum_pdf)
    except Exception:
        pass
    try:
        os.remove(single_tmp_pdf)
    except OSError:
        pass

    print(json.dumps({"success": True, "year": year, "pages": len(pages_meta), "updatedAt": datetime.now().isoformat()}, ensure_ascii=False))


if __name__ == "__main__":
    main()
