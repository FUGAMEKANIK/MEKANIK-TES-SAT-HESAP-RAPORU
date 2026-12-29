# 8. ISITMA TESİSATI - 8.1 GENEL BİLGİLER
import streamlit as st

with st.expander("8.1 GENEL BİLGİLER", expanded=False):
    st.subheader("8.1 GENEL BİLGİLER")
    st.caption("Isıtma tesisatı genel esasları. Seçimler rapora otomatik aktarılır; otomatik gelen değerler değiştirilebilir.")

    # Bölüm 4'te seçilen rejimleri varsayılan olarak getir; kullanıcı bu alanda değiştirebilir.
    _kalorifer_secimleri = st.session_state.get("sec_kalorifer_akiskan_v1", ["80/60"])
    _kalorifer_rejim = next((x for x in _kalorifer_secimleri if x in ["80/60", "70/50", "60/40", "50/30", "50/40"]), "80/60")
    _gunes_rejim = st.session_state.get("rej_gunes_ist_v68", "60/40")
    if _gunes_rejim not in ["80/60", "70/50", "60/40", "50/30", "50/40"]:
        _gunes_rejim = "60/40"

    # İlk açılışta 4. bölümde kayıtlı rejim esas alınır.
    if st.session_state.get("_isitma_rejim_son_kaynak_v1") != "bolum8":
        st.session_state["isitma_rejim_v1"] = _kalorifer_rejim

    def _8den_bolum4e_kalorifer_rejimi_aktar():
        _mevcut = list(st.session_state.get("sec_kalorifer_akiskan_v1", []))
        _sicakliklar = ["80/60", "70/50", "60/40", "50/30", "50/40"]
        _mevcut = [x for x in _mevcut if x not in _sicakliklar]
        _mevcut.insert(0, st.session_state.get("isitma_rejim_v1", "80/60"))
        st.session_state["sec_kalorifer_akiskan_v1"] = _mevcut
        st.session_state["_isitma_rejim_son_kaynak_v1"] = "bolum8"

    def _8den_bolum4e_isitici_secimlerini_aktar():
        _secimler = st.session_state.get("isitma_isitici_elemanlar_v1", [])
        for _key, _eleman in [("chk_kalorifer", "PKKP panel radyatör"),
                              ("chk_fco_ist", "Fan-coil"),
                              ("chk_doseme", "Döşemeden ısıtma tesisatı"),
                              ("chk_ks_ist", "Klima santrali")]:
            st.session_state[_key] = _eleman in _secimler
        st.session_state["_isitma_eleman_son_kaynak_v1"] = "bolum8"

    _isitici_varsayilan = []
    if st.session_state.get("chk_kalorifer", True): _isitici_varsayilan.append("PKKP panel radyatör")
    if st.session_state.get("chk_fco_ist", False): _isitici_varsayilan.append("Fan-coil")
    if st.session_state.get("chk_doseme", False): _isitici_varsayilan.append("Döşemeden ısıtma tesisatı")
    if st.session_state.get("chk_ks_ist", False): _isitici_varsayilan.append("Klima santrali")
    if not _isitici_varsayilan: _isitici_varsayilan = ["PKKP panel radyatör"]

    # İlk açılışta ve 4. bölümden değişiklik geldiğinde, ilgili dört eleman
    # 4. bölümdeki seçimlerle eşitlenir; diğer elle eklenmiş elemanlar korunur.
    if st.session_state.get("_isitma_eleman_son_kaynak_v1") != "bolum8":
        _mevcut_elemanlar = list(st.session_state.get("isitma_isitici_elemanlar_v1", _isitici_varsayilan))
        for _key, _eleman in [("chk_kalorifer", "PKKP panel radyatör"),
                              ("chk_fco_ist", "Fan-coil"),
                              ("chk_doseme", "Döşemeden ısıtma tesisatı"),
                              ("chk_ks_ist", "Klima santrali")]:
            if st.session_state.get(_key, False) and _eleman not in _mevcut_elemanlar:
                _mevcut_elemanlar.append(_eleman)
            elif not st.session_state.get(_key, False) and _eleman in _mevcut_elemanlar:
                _mevcut_elemanlar.remove(_eleman)
        st.session_state["isitma_isitici_elemanlar_v1"] = _mevcut_elemanlar

    st.markdown("**Isıtma ve güneş enerjisi rejimleri**")
    _r1, _r2 = st.columns(2)
    with _r1:
        st.selectbox("Isıtma sistemi sıcaklık rejimi (°C)", ["80/60", "70/50", "60/40", "50/30", "50/40"], index=["80/60", "70/50", "60/40", "50/30", "50/40"].index(st.session_state.get("isitma_rejim_v1", _kalorifer_rejim)) if st.session_state.get("isitma_rejim_v1", _kalorifer_rejim) in ["80/60", "70/50", "60/40", "50/30", "50/40"] else 0, key="isitma_rejim_v1", on_change=_8den_bolum4e_kalorifer_rejimi_aktar)
    with _r2:
        st.selectbox("Güneş enerjisi sıcaklık rejimi (°C)", ["60/50", "60/40", "50/40", "80/60"], index=["60/50", "60/40", "50/40", "80/60"].index(st.session_state.get("isitma_gunes_rejim_v1", "60/50")), key="isitma_gunes_rejim_v1")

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
    st.multiselect("Isıtıcı elemanlar", ["PKKP panel radyatör", "Döküm radyatör", "Elektrikli panel radyatör", "Döşemeden ısıtma tesisatı", "Sıcak hava apareyi", "Fan-coil", "VRF klima tesisatı", "Klima santrali", "Split klima"], default=st.session_state.get("isitma_isitici_elemanlar_v1", _isitici_varsayilan), key="isitma_isitici_elemanlar_v1", on_change=_8den_bolum4e_isitici_secimlerini_aktar)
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
