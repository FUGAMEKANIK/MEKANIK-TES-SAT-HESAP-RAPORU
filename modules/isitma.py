# 8. ISITMA TESİSATI - 8.1 GENEL BİLGİLER
import streamlit as st

with st.expander("8.1 GENEL BİLGİLER", expanded=False):
    st.subheader("8.1 GENEL BİLGİLER")
    st.caption("Isıtma tesisatı genel esasları. Seçimler rapora otomatik aktarılır; otomatik gelen değerler değiştirilebilir.")

    # İlk eşleştirmede 4. bölümdeki seçim 8. bölüme aktarılır.
    # Sonraki çalıştırmalarda 8. bölümde kullanıcının yaptığı değişiklik korunur;
    # 8. bölüm callback'i aynı anda 4. bölüm anahtarını da günceller.
    _kalorifer_secimleri = st.session_state.get("sec_kalorifer_akiskan_v1", ["80/60"])
    _kalorifer_rejim = next(
        (x for x in _kalorifer_secimleri if x in ["80/60", "70/50", "60/40", "50/30", "50/40"]),
        "80/60",
    )
    if "isitma_4_8_eslesme_v1" not in st.session_state:
        st.session_state["isitma_rejim_v1"] = _kalorifer_rejim
    _gunes_rejim = st.session_state.get("rej_gunes_ist_v68", "60/40")
    if _gunes_rejim not in ["80/60", "70/50", "60/40", "50/30", "50/40"]:
        _gunes_rejim = "60/40"

    # 8. bölümden 4. bölüme geri aktarım. Streamlit callback'leri
    # rerun başlamadan çalıştığı için diğer bölümün widget anahtarları güvenle güncellenir.
    def _8den_4e_rejim_aktar():
        _rejim = st.session_state.get("isitma_rejim_v1", "80/60")
        _secimler = list(st.session_state.get("sec_kalorifer_akiskan_v1", []))
        _secimler = [x for x in _secimler if x not in ["80/60", "70/50", "60/40", "50/30", "50/40"]]
        _secimler.insert(0, _rejim)
        st.session_state["sec_kalorifer_akiskan_v1"] = _secimler

    def _8den_4e_eleman_aktar():
        _secimler = set(st.session_state.get("isitma_isitici_elemanlar_v1", []))
        for _anahtar, _eleman in [
            ("chk_kalorifer", "PKKP panel radyatör"),
            ("chk_fco_ist", "Fan-coil"),
            ("chk_doseme", "Döşemeden ısıtma tesisatı"),
            ("chk_ks_ist", "Klima santrali"),
        ]:
            st.session_state[_anahtar] = _eleman in _secimler

    # Varsayılan ısıtıcı listesi, kullanılmadan önce hazırlanır.
    _isitici_varsayilan = []
    if st.session_state.get("chk_kalorifer", True):
        _isitici_varsayilan.append("PKKP panel radyatör")
    if st.session_state.get("chk_fco_ist", False):
        _isitici_varsayilan.append("Fan-coil")
    if st.session_state.get("chk_doseme", False):
        _isitici_varsayilan.append("Döşemeden ısıtma tesisatı")
    if st.session_state.get("chk_ks_ist", False):
        _isitici_varsayilan.append("Klima santrali")

    st.markdown("**Isıtma ve güneş enerjisi rejimleri**")
    _r1, _r2 = st.columns(2)
    with _r1:
        st.selectbox("Isıtma sistemi sıcaklık rejimi (°C)", ["80/60", "70/50", "60/40", "50/30", "50/40"], index=["80/60", "70/50", "60/40", "50/30", "50/40"].index(st.session_state.get("isitma_rejim_v1", _kalorifer_rejim)) if st.session_state.get("isitma_rejim_v1", _kalorifer_rejim) in ["80/60", "70/50", "60/40", "50/30", "50/40"] else 0, key="isitma_rejim_v1", on_change=_8den_4e_rejim_aktar)
    with _r2:
        st.selectbox("Güneş enerjisi sıcaklık rejimi (°C)", ["60/50", "60/40", "50/40", "80/60"], index=["60/50", "60/40", "50/40", "80/60"].index(st.session_state.get("isitma_gunes_rejim_v1", "60/50")), key="isitma_gunes_rejim_v1")

    # Radyatör tipi ve yüksekliği proje bazında saklanır. Başlangıçta
    # Mahall Listesi'nden aktarım varsa bu değerler kullanılabilir; yoksa
    # güvenli varsayılan 22 PKKP / 600 mm'dir.
    st.markdown("**Radyatör kapasite hesabı**")
    _rad_c1, _rad_c2 = st.columns(2)
    _rad_tipler = ["10 P", "11 PK", "21 PKP", "22 PKKP", "33 PKKPKP"]
    _rad_yukseklikler = [300, 400, 500, 600, 750, 900]
    with _rad_c1:
        st.selectbox("Radyatör tipi", _rad_tipler, index=_rad_tipler.index(st.session_state.get("isitma_radyator_tipi_v1", "22 PKKP")) if st.session_state.get("isitma_radyator_tipi_v1", "22 PKKP") in _rad_tipler else 3, key="isitma_radyator_tipi_v1")
    with _rad_c2:
        st.selectbox("Radyatör yüksekliği (mm)", _rad_yukseklikler, index=_rad_yukseklikler.index(st.session_state.get("isitma_radyator_yukseklik_v1", 600)) if st.session_state.get("isitma_radyator_yukseklik_v1", 600) in _rad_yukseklikler else 3, key="isitma_radyator_yukseklik_v1")
    st.caption("Kapasite tablosu, seçilen radyatör tipi, yüksekliği ve ısıtma rejimine göre raporda otomatik hesaplanır.")

    st.text_input("Isıtma sıcak suyunun hazırlandığı bölüm / mahal adı", key="isitma_hazirlandigi_yer_v1", placeholder="Örn. Kazan Dairesi - B1 Kat")
    st.multiselect("Isı merkezi / cihazların bulunduğu hacim", ["Isı merkezi", "Teknik hacim", "Kazan dairesi"], default=st.session_state.get("isitma_kaynak_hacim_v1", ["Kazan dairesi"]), key="isitma_kaynak_hacim_v1")
    st.multiselect("Kazan tipi", ["Yer tipi premix brülörlü gaz yakıtlı yoğuşmalı", "Duvar tipi premix brülörlü gaz yakıtlı yoğuşmalı", "Gaz yakıtlı yer tipi üç geçişli skoç tip", "Sıvı yakıtlı yer tipi üç geçişli skoç tip", "Katı yakıtlı yer tipi üç geçişli skoç tip"], default=st.session_state.get("isitma_kazan_tipleri_v1", ["Yer tipi premix brülörlü gaz yakıtlı yoğuşmalı"]), key="isitma_kazan_tipleri_v1")
    _ekipman_varsayilan = st.session_state.get(
        "isitma_kazan_kollektor_ekipmanlari_v2",
        [st.session_state.get("isitma_kazan_kollektor_ekipmani_v1", "Plakalı eşanjör")],
    )
    if isinstance(_ekipman_varsayilan, str):
        _ekipman_varsayilan = [_ekipman_varsayilan]
    st.multiselect(
        "Kazanlar ile genel basma kollektörü arasındaki ekipman",
        ["Plakalı eşanjör", "Denge tankı"],
        default=_ekipman_varsayilan,
        key="isitma_kazan_kollektor_ekipmanlari_v2",
        help="Plakalı eşanjör ve denge tankını ayrı ayrı veya birlikte seçebilirsiniz.",
    )
    # İlk eşleştirmede 4. bölüm seçimleri 8. bölüme başlangıç değeri olur.
    # Sonraki rerun'larda 8. bölümde elle yapılan seçimler ezilmez.
    if "isitma_4_8_eslesme_v1" not in st.session_state:
        _yonetilen_elemanlar = {
            "PKKP panel radyatör", "Fan-coil",
            "Döşemeden ısıtma tesisatı", "Klima santrali",
        }
        _kayitli_elemanlar = list(
            st.session_state.get("isitma_isitici_elemanlar_v1", [])
        )
        _korunacak_elemanlar = [
            x for x in _kayitli_elemanlar if x not in _yonetilen_elemanlar
        ]
        st.session_state["isitma_isitici_elemanlar_v1"] = (
            _korunacak_elemanlar + _isitici_varsayilan
        )
        st.session_state["isitma_4_8_eslesme_v1"] = True
    st.multiselect("Isıtıcı elemanlar", ["PKKP panel radyatör", "Döküm radyatör", "Elektrikli panel radyatör", "Döşemeden ısıtma tesisatı", "Sıcak hava apareyi", "Fan-coil", "VRF klima tesisatı", "Klima santrali", "Split klima"], default=st.session_state.get("isitma_isitici_elemanlar_v1", _isitici_varsayilan), key="isitma_isitici_elemanlar_v1", on_change=_8den_4e_eleman_aktar)
    st.multiselect(
        "Zonlar",
        [
            "PKKP panel radyatör",
            "Döküm radyatör",
            "Elektrikli panel radyatör",
            "Döşemeden ısıtma tesisatı",
            "Sıcak hava apareyi",
            "Fan-Coil",
            "Klima santrali",
        ],
        default=st.session_state.get("isitma_zonlari_v1", []),
        key="isitma_zonlari_v1",
        help="Isıtma tesisatında kullanılacak zonları seçiniz. Birden fazla zon seçilebilir.",
    )
    st.multiselect("Kapalı / açık genleşme sistemi", ["Kapalı genleşme sistemi", "Açık genleşme sistemi"], default=st.session_state.get("isitma_genlesme_tipi_v1", ["Kapalı genleşme sistemi"]), key="isitma_genlesme_tipi_v1")
    st.multiselect("Yakıt türü", ["Doğalgaz", "Fuel-oil", "Motorin", "Kömür"], default=st.session_state.get("isitma_yakit_turleri_v1", ["Doğalgaz"]), key="isitma_yakit_turleri_v1")

    st.markdown("**Kat istasyonu eşanjör kapasiteleri**")
    _k1, _k2, _k3 = st.columns(3)
    with _k1: st.number_input("3 banyolu daire (kW)", min_value=0.0, value=float(st.session_state.get("isitma_kat_ist_3_banyo_v1", 55.0)), key="isitma_kat_ist_3_banyo_v1")
    with _k2: st.number_input("2 banyolu daire (kW)", min_value=0.0, value=float(st.session_state.get("isitma_kat_ist_2_banyo_v1", 45.0)), key="isitma_kat_ist_2_banyo_v1")
    with _k3: st.number_input("1 banyolu daire (kW)", min_value=0.0, value=float(st.session_state.get("isitma_kat_ist_1_banyo_v1", 35.0)), key="isitma_kat_ist_1_banyo_v1")


    st.session_state.setdefault("isitma_genel_notlar_v1", [True] * 15)
    _maddeler = [
        "Binanın ısı yalıtım ve enerji etütleri TS 825'te belirtilen kurallara uygun şekilde hazırlanacaktır.",
        "Binada mevcut, ısı kaybeden tüm yapı elemanlarında yalıtım şartları kontrol edilecek; Binalarda Enerji Performansı Yönetmeliği şartları sağlanacaktır.",
        "Isıtma sistemi sıcak sulu, pompalı, alttan dağıtıp alttan toplamalı olarak tasarlanacaktır.",
        "Güneş enerjisi sistemi sıcak sulu olarak tasarlanacaktır.",
        "Isıtıcı verimleri DIN 4703'e uygun olarak seçilecektir.",
        "Yapının ihtiyacı olan ısıtma sıcak suyu, belirtilen ısı merkezinde / teknik hacimde / kazan dairesinde bulunan kazanlar vasıtasıyla hazırlanacaktır.",
        "Isıtma sistemi kazanları ile genel basma kollektörü arasına, mekanik tesisatı korumak ve yüksek basınca karşı önlem almak amacıyla plakalı eşanjör planlanacaktır.",
        "Isıtıcı eleman olarak seçilen radyatör, döşemeden ısıtma, sıcak hava apareyi, fan-coil ve diğer ısıtıcı sistemler kullanılacaktır.",
        "Tesisat dağılım ve toplamaları ısı santralinden başlayarak mekanik odalara ulaştırılacak; ilgili ısıtıcı zonlarına pompa ile sirkülasyon sağlanacaktır.",
        "Radyatör sistemi döşemeden kılıflı boru ve kat kollektörleriyle dağıtılacaktır.",
        "Radyatör kılıflı boru kollektörleri girişinde debi, sıcaklık ve basıncı dengelemek için akış limitlemeli fark basınç kontrol vanası kullanılacaktır.",
        "Her daire girişinde ultrasonik kalorimetre planlanacaktır.",
        "Tüm radyatör girişlerine termostatik vana konulacaktır.",
        "Fan-coil ve klima santrali ısıtma dönüş hatlarında kombine diyaframlı denge vanaları kullanılacaktır.",
        "Kazan dairesindeki sirkülasyon pompalarının girişlerinde üç yollu motorlu vanalar kullanılacak; otomatik kontrol ekipmanları ve dış / iç hava kompanzasyonu ile enerji ekonomisi sağlayacak şekilde düzenlenecektir.",
        "Kolon uç noktalarına hava tüpleri konularak otomatik hava atma cihazları ile sistemin havası alınacaktır.",
        "Isıtma vanaları üzerinde izolasyon ceketleri oluşturulacaktır.",
        "Tüm sirkülasyon pompaları frekans kontrollü seçilecektir.",
        "Kapalı genleşme sistemi uygulanacaktır.",
        "Yakıt olarak seçilen yakıt türü / türleri kullanılacaktır.",
        "Kat istasyonu kapasiteleri daire banyo sayıları ve ısıtma sıcak suyu rejimine göre belirlenecektir.",
        "Kazan dairesinde kullanılan tüm cihaz ve ekipmanlar için maksimum %10 emniyet uygulanacaktır.",
        "Tüm ısıtma tesisatı imalatı bittikten sonra flushing (boru içi partikül temizleme işlemi) yapılacaktır.",
        "Bina tüm yönlerde açık ve serbest kabul edilmiştir.",
    ]
    _varsayilan = list(st.session_state.get("isitma_genel_notlar_v1", [True] * len(_maddeler)))
    if len(_varsayilan) < len(_maddeler):
        # Yeni maddeleri varsayılan seçili ekle; mevcut kullanıcı seçimlerini koru.
        _varsayilan.extend([True] * (len(_maddeler) - len(_varsayilan)))
    elif len(_varsayilan) > len(_maddeler):
        _varsayilan = _varsayilan[:len(_maddeler)]

    # Güneş enerjisi (indeks 3) ve ultrasonik kalorimetre (indeks 11)
    # maddeleri ilk açılışta seçili gelmesin. Eski widget durumlarını
    # bir defaya mahsus sıfırla.
    if not st.session_state.get("isitma_secim_varsayilanlari_guncellendi_v2", False):
        _varsayilan[3] = False
        _varsayilan[11] = False
        _varsayilan[20] = False
        st.session_state["isitma_genel_madde_3_v1"] = False
        st.session_state["isitma_genel_madde_11_v1"] = False
        st.session_state["isitma_genel_madde_20_v1"] = False
        st.session_state["isitma_secim_varsayilanlari_guncellendi_v2"] = True
    _secimler = []
    with st.expander("Rapor maddelerini seç", expanded=False):
        # Tüm rapor maddeleri tek sütunda, alt alta gösterilir.
        for _i, _madde in enumerate(_maddeler):
            _secimler.append(
                st.checkbox(
                    _madde,
                    value=bool(_varsayilan[_i]),
                    key=f"isitma_genel_madde_{_i}_v1",
                )
            )
    st.session_state["isitma_genel_notlar_v1"] = _secimler


# -----------------------------------------------------------------------
# 8.2 ISIL YÜKLER
# -----------------------------------------------------------------------
def _isil_yuk_zon_ekle(state_key, devre_key, devre_adi):
    """Zon ekleme callback'i; widget çiziminden önce çalışır."""
    zonlar = st.session_state.get(state_key, [])
    yeni_no = len(zonlar) + 1
    yeni_id = f"{devre_key}_{yeni_no}_{len(zonlar)}"
    zonlar.append({"id": yeni_id, "ad": f"ZON-{yeni_no:02d} {devre_adi}", "w": 0.0})
    st.session_state[state_key] = zonlar


def _isil_yuk_zon_editor(devre_key, devre_adi):
    """Devre zonlarını proje oturumunda saklar; ad ve yük elle düzenlenebilir."""
    state_key = f"isil_yuk_zonlari_{devre_key}_v1"
    if state_key not in st.session_state:
        st.session_state[state_key] = []

    st.markdown(f"**{devre_adi}**")
    zonlar = st.session_state[state_key]
    silinecek_id = None

    # Önce mevcut zon widget'larını çiz; silme kararını sadece yerel değişkende tut.
    for i, zon in enumerate(list(zonlar)):
        zon_id = str(zon.get("id", i))
        ad_key = f"{state_key}_ad_{zon_id}"
        w_key = f"{state_key}_w_{zon_id}"

        if ad_key not in st.session_state:
            st.session_state[ad_key] = str(zon.get("ad", ""))
        if w_key not in st.session_state:
            st.session_state[w_key] = float(zon.get("w", 0.0) or 0.0)

        c1, c2, c3 = st.columns([5, 2, 1])
        with c1:
            st.text_input(
                f"Zon adı {i+1}", key=ad_key,
                label_visibility="collapsed", placeholder="Zon açıklamasını yazınız"
            )
        with c2:
            st.number_input(
                f"Isıl yük (W) {i+1}", min_value=0.0, step=100.0,
                key=w_key, label_visibility="collapsed", format="%.0f"
            )
        with c3:
            # Özel key kaldırıldı; eski oturum anahtarlarıyla çakışma önlenir.
            if st.button(f"Sil {devre_key} {i+1}"):
                silinecek_id = zon_id

        # Widget değerlerini zon kaydına aktar.
        zon["ad"] = st.session_state[ad_key]
        zon["w"] = float(st.session_state[w_key])

    # Tüm widget'lar çizildikten sonra veri listesini güncelle.
    if silinecek_id is not None:
        st.session_state[state_key] = [
            z for z in st.session_state[state_key]
            if str(z.get("id")) != str(silinecek_id)
        ]
        st.rerun()

    # Session state ile çakışmayı önlemek için bu butonda özel key kullanılmaz.
    if st.button(f"+ {devre_adi} zonu ekle"):
        mevcut = st.session_state[state_key]
        yeni_no = len(mevcut) + 1
        yeni_id = f"{devre_key}_{yeni_no}_{len(mevcut)}"
        mevcut.append({
            "id": yeni_id,
            "ad": f"ZON-{yeni_no:02d} {devre_adi}",
            "w": 0.0
        })
        st.session_state[state_key] = mevcut
        st.rerun()

with st.expander("8.2 ISIL YÜKLER", expanded=False):
    st.subheader("8.2 ISIL YÜKLER")
    with st.expander("8.2.1 ISITMA YÜKLERİ", expanded=False):
        st.subheader("8.2.1 ISITMA YÜKLERİ")
        st.caption("Boyler ve plakalı eşanjör yükleri sıhhi tesisattan otomatik alınır. Diğer devrelerin zonlarını aşağıdan ekleyebilirsiniz.")
        _boyler_tip_82 = str(st.session_state.get("boyler_secili_tip_v57", "TEK SERPANTİNLİ BOYLER") or "").strip().upper()
        _boyler_kw_82 = float(st.session_state.get("boyler_q_kw_final_v63", 0) or 0)
        if _boyler_kw_82 <= 0:
            _boyler_kw_82 = float(st.session_state.get("boyler_q_kcal_h_v97", 0) or 0) * 0.001163
        _plaka_sonuc_82 = st.session_state.get("plakali_esanjör_secim_sonucu_v75", {}) or {}
        _plaka_kcal_82 = float(_plaka_sonuc_82.get("q_toplam_kcal_h", 0) or 0)
        if _plaka_kcal_82 <= 0:
            _plaka_kcal_82 = float(st.session_state.get("boyler_q_kcal_h_v97", 0) or 0)
        _plaka_kw_82 = _plaka_kcal_82 * 0.001163
        if "PLAKALI" in _boyler_tip_82 or "EŞANJÖR" in _boyler_tip_82 or "ESANJÖR" in _boyler_tip_82:
            st.markdown("**KULLANMA SICAK SUYU PLAKALI EŞANJÖR ISITMA DEVRESİ**")
            _plaka_otomatik_w_82 = max(0.0, _plaka_kw_82 * 1000)
            _plaka_manuel_aktif_key = "isil_yuk_plakali_manuel_aktif_v1"
            _plaka_manuel_w_key = "isil_yuk_plakali_manuel_w_v1"
            if _plaka_manuel_w_key not in st.session_state:
                st.session_state[_plaka_manuel_w_key] = float(_plaka_otomatik_w_82)
            st.checkbox(
                "Plakalı eşanjör ısıl yükünü elle değiştirmek istiyorum",
                key=_plaka_manuel_aktif_key,
            )
            if st.session_state.get(_plaka_manuel_aktif_key, False):
                st.number_input(
                    "Plakalı eşanjör ısıl yükü (W)",
                    min_value=0.0,
                    step=100.0,
                    key=_plaka_manuel_w_key,
                    format="%.0f",
                )
                st.caption(f"Otomatik hesaplanan değer: {_plaka_otomatik_w_82:,.0f} W".replace(",", "."))
            else:
                st.caption(f"Sıhhi tesisat 6.3.3 bölümünden otomatik alınan ısıl yük: {_plaka_otomatik_w_82:,.0f} W".replace(",", "."))
        elif _boyler_kw_82 > 0:
            st.markdown("**KULLANMA SICAK SUYU BOYLER ISITMA DEVRESİ**")
            _boyler_otomatik_w_82 = max(0.0, _boyler_kw_82 * 1000)
            _boyler_manuel_aktif_key = "isil_yuk_boyler_manuel_aktif_v1"
            _boyler_manuel_w_key = "isil_yuk_boyler_manuel_w_v1"
            if _boyler_manuel_w_key not in st.session_state:
                st.session_state[_boyler_manuel_w_key] = float(_boyler_otomatik_w_82)
            st.checkbox(
                "Boyler ısıl yükünü elle değiştirmek istiyorum",
                key=_boyler_manuel_aktif_key,
            )
            if st.session_state.get(_boyler_manuel_aktif_key, False):
                st.number_input(
                    "Boyler ısıl yükü (W)",
                    min_value=0.0,
                    step=100.0,
                    key=_boyler_manuel_w_key,
                    format="%.0f",
                )
                st.caption(f"Otomatik hesaplanan değer: {_boyler_otomatik_w_82:,.0f} W".replace(",", "."))
            else:
                st.caption(f"Sıhhi tesisat 6.3.3 bölümünden otomatik alınan ısıl yük: {_boyler_otomatik_w_82:,.0f} W".replace(",", "."))
        _isil_yuk_zon_editor("radyator", "RADYATÖR ISITMA DEVRESİ")
        _isil_yuk_zon_editor("fan_coil", "FAN COIL ISITMA DEVRESİ")
        _isil_yuk_zon_editor("sicak_hava", "SICAK HAVA APAREYİ DEVRESİ")
        _isil_yuk_zon_editor("klima_santrali", "KLİMA SANTRALİ DEVRESİ")
        # Havuz plakalı ısıtma devresi standart ana devre olarak burada yer alır.
        _isil_yuk_zon_editor("havuz_plakali", "HAVUZ PLAKALI ISITMA DEVRESİ")

        # İsteğe bağlı özel ana başlıklar: varsayılan olarak tamamen boş başlar.
        st.divider()
        st.markdown("**ÖZEL ISITMA YÜKLERİ**")
        st.caption("Standart devrelerin dışında kalan yükler için kendi başlığınızı oluşturabilirsiniz. Boş bırakılan başlıklar rapora aktarılmaz.")
        _ozel_key = "isil_yuk_ozel_basliklar_v1"
        if _ozel_key not in st.session_state:
            st.session_state[_ozel_key] = []

        if st.button("+ Özel ısıtma başlığı oluştur"):
            _ozel_liste = st.session_state.get(_ozel_key, [])
            _ozel_no = len(_ozel_liste) + 1
            _ozel_id = f"ozel_{_ozel_no}_{len(_ozel_liste)}"
            _ozel_liste.append({"id": _ozel_id, "ad": ""})
            st.session_state[_ozel_key] = _ozel_liste
            st.rerun()

        _ozel_silinecek = None
        for _oi, _ozel in enumerate(list(st.session_state.get(_ozel_key, []))):
            _oid = str(_ozel.get("id", _oi))
            _oad_key = f"{_ozel_key}_ad_{_oid}"
            if _oad_key not in st.session_state:
                st.session_state[_oad_key] = str(_ozel.get("ad", ""))
            _oc1, _oc2 = st.columns([5, 1])
            with _oc1:
                st.text_input(
                    f"Özel ana başlık {_oi+1}",
                    key=_oad_key,
                    placeholder="Örn. A ZONU / B ZONU / ÖZEL ISITMA DEVRESİ",
                )
            with _oc2:
                if st.button(f"Başlığı sil {_oi+1}"):
                    _ozel_silinecek = _oid
            _ozel["ad"] = str(st.session_state.get(_oad_key, "")).strip()
            if _ozel["ad"]:
                st.caption("Bu ana başlığın altına istediğiniz kadar alt zon ekleyebilirsiniz.")
                _isil_yuk_zon_editor(f"ozel_{_oid}", _ozel["ad"].upper())

        if _ozel_silinecek is not None:
            st.session_state[_ozel_key] = [
                _z for _z in st.session_state.get(_ozel_key, [])
                if str(_z.get("id")) != str(_ozel_silinecek)
            ]
            st.rerun()
    with st.expander("8.2.2 SOĞUTMA TESİSATI", expanded=False):
        st.subheader("8.2.2 SOĞUTMA TESİSATI")
        st.caption("Soğutma devrelerinin zonlarını ekleyebilir, zon adlarını ve soğutma yüklerini elle düzenleyebilirsiniz.")
        _isil_yuk_zon_editor("sogutma_fan_coil", "FAN COIL SOĞUTMA DEVRESİ")
        _isil_yuk_zon_editor("sogutma_klima_santrali", "KLİMA SANTRALİ SOĞUTMA DEVRESİ")
        _isil_yuk_zon_editor("sogutma_vrf", "VRF SOĞUTMA DEVRESİ")

        # İsteğe bağlı özel soğutma yükleri: ayrı ana başlık ve zonlar.
        st.divider()
        st.markdown("**ÖZEL SOĞUTMA YÜKLERİ**")
        st.caption("Standart soğutma devrelerinin dışında kalan yükler için özel başlık oluşturabilirsiniz. Boş başlıklar ve sıfır yükler rapora aktarılmaz.")
        _sog_ozel_key = "sogutma_ozel_basliklar_v1"
        if _sog_ozel_key not in st.session_state:
            st.session_state[_sog_ozel_key] = []

        if st.button("+ Özel soğutma başlığı oluştur"):
            _sog_ozel_liste = st.session_state.get(_sog_ozel_key, [])
            _sog_ozel_no = len(_sog_ozel_liste) + 1
            _sog_ozel_id = f"sog_ozel_{_sog_ozel_no}_{len(_sog_ozel_liste)}"
            _sog_ozel_liste.append({"id": _sog_ozel_id, "ad": ""})
            st.session_state[_sog_ozel_key] = _sog_ozel_liste
            st.rerun()

        _sog_ozel_silinecek = None
        for _soi, _sog_ozel in enumerate(list(st.session_state.get(_sog_ozel_key, []))):
            _soid = str(_sog_ozel.get("id", _soi))
            _soad_key = f"{_sog_ozel_key}_ad_{_soid}"
            if _soad_key not in st.session_state:
                st.session_state[_soad_key] = str(_sog_ozel.get("ad", ""))
            _soc1, _soc2 = st.columns([5, 1])
            with _soc1:
                st.text_input(f"Özel soğutma ana başlığı {_soi+1}", key=_soad_key, placeholder="Örn. PROSES SOĞUTMA DEVRESİ")
            with _soc2:
                if st.button(f"Başlığı sil {_soi+1}"):
                    _sog_ozel_silinecek = _soid
            _sog_ozel["ad"] = str(st.session_state.get(_soad_key, "")).strip()
            if _sog_ozel["ad"]:
                st.caption("Bu başlığın altına istediğiniz kadar zon ekleyebilirsiniz.")
                _isil_yuk_zon_editor(f"sog_ozel_{_soid}", _sog_ozel["ad"].upper())

        if _sog_ozel_silinecek is not None:
            st.session_state[_sog_ozel_key] = [x for x in st.session_state.get(_sog_ozel_key, []) if str(x.get("id")) != str(_sog_ozel_silinecek)]
            st.rerun()
