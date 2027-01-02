import re
import base64
from io import BytesIO

def _yangin_mevzuat_atiflarini_kaldir(metin):
    """Metindeki parantez içindeki BYKHY/yönetmelik madde atıflarını kaldırır."""
    return re.sub(
        r"\s*\((?:BYKHY|Binaların Yangından Korunması Hakkında Yönetmelik|Madde \d|İlgili yönetmelik)[^)]*\)",
        "",
        str(metin or ""),
        flags=re.IGNORECASE,
    ).strip()

import re
# Rapor Oluştur Butonu

_rapor_olustur_sidebar = st.session_state.pop("_rapor_olustur_istegi_v134", False)
if _rapor_olustur_sidebar:
  # Önceki raporu temizle; yeni rapor başarısız olursa eski dosya yanlışlıkla
  # "hazır" görünmesin.
  st.session_state.pop("_rapor_hazir_docx_v134", None)
  st.session_state.pop("_rapor_hazir_adi_v134", None)
  try:
  
    _re_sirk_rapor_kontrol = st.session_state.get("re_sirkulasyon_pompa_sonucu_v99", {})
    gecersiz_var = any(
        str(p.get("poz_durumu", "")).strip().upper() in {"UYGUN DEĞİL", "UYGUN DEGIL", "GEÇERSİZ", "GECERSIZ"}
        for p in (psp_parametreleri or {}).values()
        if isinstance(p, dict)
    ) or (
        bolum_634_aktif
        and isinstance(_re_sirk_rapor_kontrol, dict)
        and str(_re_sirk_rapor_kontrol.get("poz_durumu", "")).strip().upper() in {"UYGUN DEĞİL", "UYGUN DEGIL", "GEÇERSİZ", "GECERSIZ"}
    )
    if gecersiz_var:
      st.error(
          "❌ Rapor oluşturulamadı! Seçilen pompalardan biri veya daha fazlasının"
          " tek pompa debisi poz sınırları dışındadır."
      )
    else:
      if not is_adi:
        st.warning(
            "⚠️ Dikkat: İşin Adı / Proje Başlığı girilmedi. Rapor oluşturuluyor"
            " ancak kapak başlığı boş bırakılacak."
        )
  
      aktif_sirket = (
          sirket_adi
          if sirket_adi
          else "FUGA MEKANİK MÜHENDİSLİK MÜŞAVİRLİK İNŞ.SAN.TİC.LTD.ŞTİ"
      )
      aktif_is = is_adi if is_adi else ""
  
      # Rapor belgesi: KAPAK.doc örneği doğrudan şablon olarak kullanılır.
      # Böylece punto, karakter aralığı, çizgi, boşluklar ve sayfa yerleşimi
      # örnek dosyayla aynı kalır. Şablon bulunamazsa program bozulmasın diye
      # güvenli bir Word belgesi oluşturulur.
      _kapak_sablon_yolu = Path(__file__).resolve().parent / "KAPAK_SABLON.docx"
      _kapak_sablon_kullanildi = _kapak_sablon_yolu.exists()
      doc = Document(str(_kapak_sablon_yolu)) if _kapak_sablon_kullanildi else Document()

      def ana_baslik_ekle(metin):
          """Ana bölüm başlığını yeni sayfadan başlatır ve altındaki içerikle birlikte tutar."""
          p = doc.add_heading(metin, level=1)
          p.paragraph_format.page_break_before = True
          p.paragraph_format.keep_with_next = True
          p.paragraph_format.keep_together = True
          p.paragraph_format.widow_control = True
          return p

      _kurum_adi = str(
          st.session_state.get("isveren_adi", "")
          or st.session_state.get("isveren", "")
          or aktif_sirket
          or "KURUM ADI"
      ).strip()

      # Kapak üzerinde mühendis adı istenen yazım biçimiyle gösterilir.
      _hazirlayan_gorunen = str(hazirlayan or "").replace(
          "Mehmet Küçük", "Mehmet KÜÇÜK"
      )

      if _kapak_sablon_kullanildi:
          # KAPAK: Şablonun genel sırası korunur. Ancak FUGA metni yerine
          # kullanıcının verdiği gerçek logo resmi yerleştirilir ve boş
          # paragraflar otomatik sıkıştırılarak kapağın tamamı A4 tek sayfaya
          # sığdırılır.
          _kapak_paragraflari = doc.paragraphs

          def _kapak_otomatik_punto(metin, temel=18, alt=10):
              _uzunluk = len(str(metin or '').strip())
              if _uzunluk <= 35:
                  return temel
              if _uzunluk <= 50:
                  return 16
              if _uzunluk <= 70:
                  return 14
              if _uzunluk <= 95:
                  return 12
              return alt

          def _kapak_run_ayarla(_p, _metin, _punto, _bold=True):
              _p.clear()
              _r = _p.add_run(str(_metin or ''))
              _r.font.size = Pt(_punto)
              _r.font.name = 'Times New Roman'
              _r._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), 'Times New Roman')
              _r.font.bold = _bold
              _r.font.italic = False
              return _r

          def _kapak_bosluk(_p, _pt):
              # Boş paragrafı gerçek bir boş satır olmaktan çıkarıp yalnızca
              # kontrollü dikey mesafe olarak kullan.
              _p.clear()
              _p.paragraph_format.space_before = Pt(0)
              _p.paragraph_format.space_after = Pt(0)
              _p.paragraph_format.line_spacing = Pt(max(0.5, _pt))
              _p.paragraph_format.keep_together = False
              _p.paragraph_format.keep_with_next = False
              _p.paragraph_format.widow_control = False
              _r = _p.add_run(' ')
              _r.font.size = Pt(1)
              _r.font.name = 'Times New Roman'

          if len(_kapak_paragraflari) >= 34:
              _kurum_metni = (_kurum_adi or 'KURUM ADI').upper()
              _is_metni = (aktif_is or 'İŞİN ADI').upper()
              _toplam_uzunluk = len(_kurum_metni) + len(_is_metni)

              # -----------------------------------------------------------
              # 1) FUGA YERİNE SADECE VERİLEN LOGO
              # -----------------------------------------------------------
              _logo_yolu = Path(__file__).resolve().parent / 'LOGO.png'
              # Logo dosyası dağıtım klasöründe olmasa bile eski FUGA logosu
              # rapor kapağında görünsün diye görsel uygulamanın içine gömülüdür.
              _FUGA_LOGO_B64 = (
                  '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'
              )
              _p_logo = _kapak_paragraflari[0]
              _p_logo.clear()
              _p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
              _p_logo.paragraph_format.space_before = Pt(0)
              _p_logo.paragraph_format.space_after = Pt(0)
              _p_logo.paragraph_format.line_spacing = Pt(1)
              _logo_run = _p_logo.add_run()
              _logo_genislik = Inches(2.35 if _toplam_uzunluk <= 110 else 2.15)
              if _logo_yolu.exists():
                  _logo_run.add_picture(str(_logo_yolu), width=_logo_genislik)
              else:
                  _logo_run.add_picture(
                      BytesIO(base64.b64decode(_FUGA_LOGO_B64)),
                      width=_logo_genislik
                  )

              # -----------------------------------------------------------
              # 2) ALTTAKİ MEVCUT YAZILAR KALIR
              # -----------------------------------------------------------
              _kapak_run_ayarla(_kapak_paragraflari[1], 'mekanik müşavİrlİk mühendİslİk', 11, True)
              _kapak_paragraflari[1].alignment = WD_ALIGN_PARAGRAPH.CENTER
              _kapak_run_ayarla(_kapak_paragraflari[2], 'TİCARET LİMİTED ŞİRKETİ', 11, True)
              _kapak_paragraflari[2].alignment = WD_ALIGN_PARAGRAPH.CENTER

              # Uzun metinlerde punto küçültme + boşlukların kademeli azaltılması.
              _kurum_punto = _kapak_otomatik_punto(_kurum_metni, 18, 10)
              _is_punto = _kapak_otomatik_punto(_is_metni, 18, 10)

              if _toplam_uzunluk <= 100:
                  _ust_gap = 4.0
                  _orta_gap = 5.0
                  _alt_gap = 4.0
                  _baslik_punto = 16
                  _haz_punto = 10
              elif _toplam_uzunluk <= 150:
                  _ust_gap = 3.0
                  _orta_gap = 3.0
                  _alt_gap = 2.5
                  _baslik_punto = 15
                  _haz_punto = 9.5
              elif _toplam_uzunluk <= 220:
                  _ust_gap = 2.0
                  _orta_gap = 2.0
                  _alt_gap = 1.5
                  _baslik_punto = 14
                  _haz_punto = 9
              else:
                  _ust_gap = 1.0
                  _orta_gap = 1.0
                  _alt_gap = 0.8
                  _baslik_punto = 12
                  _haz_punto = 8.5

              # İlk 3 paragrafın hemen altındaki boşluklar.
              for _i in range(3, 11):
                  _kapak_bosluk(_kapak_paragraflari[_i], _ust_gap)

              # -----------------------------------------------------------
              # 3) KURUM ADI / İŞİN ADI
              # -----------------------------------------------------------
              _kapak_run_ayarla(_kapak_paragraflari[11], _kurum_metni, _kurum_punto, True)
              _kapak_paragraflari[11].alignment = WD_ALIGN_PARAGRAPH.CENTER
              _kapak_paragraflari[11].paragraph_format.space_before = Pt(0)
              _kapak_paragraflari[11].paragraph_format.space_after = Pt(0)
              _kapak_paragraflari[11].paragraph_format.line_spacing = Pt(_kurum_punto + 1)
              _kapak_paragraflari[11].paragraph_format.keep_together = True

              for _i in range(12, 15):
                  _kapak_bosluk(_kapak_paragraflari[_i], _orta_gap)

              _kapak_run_ayarla(_kapak_paragraflari[15], _is_metni, _is_punto, True)
              _kapak_paragraflari[15].alignment = WD_ALIGN_PARAGRAPH.CENTER
              _kapak_paragraflari[15].paragraph_format.space_before = Pt(0)
              _kapak_paragraflari[15].paragraph_format.space_after = Pt(0)
              _kapak_paragraflari[15].paragraph_format.line_spacing = Pt(_is_punto + 1)
              _kapak_paragraflari[15].paragraph_format.keep_together = True

              _kapak_bosluk(_kapak_paragraflari[16], _alt_gap)

              # -----------------------------------------------------------
              # 4) RAPOR BAŞLIĞI
              # -----------------------------------------------------------
              _kapak_run_ayarla(_kapak_paragraflari[17], 'MEKANİK TESİSAT UYGULAMA PROJESİ', _baslik_punto, True)
              _kapak_run_ayarla(_kapak_paragraflari[18], 'HESAP RAPORU', _baslik_punto, True)
              for _i in (17, 18):
                  _kapak_paragraflari[_i].alignment = WD_ALIGN_PARAGRAPH.CENTER
                  _kapak_paragraflari[_i].paragraph_format.space_before = Pt(0)
                  _kapak_paragraflari[_i].paragraph_format.space_after = Pt(0)
                  _kapak_paragraflari[_i].paragraph_format.line_spacing = Pt(_baslik_punto + 1)
                  _kapak_paragraflari[_i].paragraph_format.keep_together = True
                  _kapak_paragraflari[_i].paragraph_format.keep_with_next = (_i == 17)

              # -----------------------------------------------------------
              # 5) ALT BOŞLUKLAR + HAZIRLAYAN BLOĞU
              # -----------------------------------------------------------
              for _i in range(19, 33):
                  _kapak_bosluk(_kapak_paragraflari[_i], _alt_gap)

              _hazirlayan_metni = (
                  f'Hazırlayan:\n{_hazirlayan_gorunen} (Makine Mühendisi)\n'
                  f'MMO Oda No: {mmo_no}\n\nTarih:\n{tarih}'
              )
              _kapak_run_ayarla(_kapak_paragraflari[33], _hazirlayan_metni, _haz_punto, False)
              _kapak_paragraflari[33].alignment = WD_ALIGN_PARAGRAPH.CENTER
              _kapak_paragraflari[33].paragraph_format.space_before = Pt(0)
              _kapak_paragraflari[33].paragraph_format.space_after = Pt(0)
              _kapak_paragraflari[33].paragraph_format.line_spacing = Pt(_haz_punto + 1)
              _kapak_paragraflari[33].paragraph_format.keep_together = True

              # -----------------------------------------------------------
              # 6) A4 SAYFA AYARI
              # -----------------------------------------------------------
              _cover_section = doc.sections[0]
              _cover_section.page_width = Inches(8.267716535)
              _cover_section.page_height = Inches(11.692913386)
              _cover_section.top_margin = Inches(0.55)
              _cover_section.bottom_margin = Inches(0.55)
              _cover_section.left_margin = Inches(0.75)
              _cover_section.right_margin = Inches(0.75)
              _cover_section.header_distance = Inches(0.2)
              _cover_section.footer_distance = Inches(0.2)

              # Tüm kapak paragrafları bölünmez; fakat boşluklar küçüldüğü için
              # toplam kapak yüksekliği metin uzunluğundan bağımsız olarak tek
              # A4 sayfada kalacak şekilde kontrol edilir.
              for _kp in _kapak_paragraflari[:34]:
                  _kp.paragraph_format.widow_control = False

      if not _kapak_sablon_kullanildi:
          # Şablon dosyası taşınmamışsa rapor yine üretilebilsin. Bu bölüm
          # yalnızca güvenli geri dönüş yoludur; normal kullanımda çalışmaz.
          cover_section = doc.sections[0]
          cover_section.top_margin = Inches(0.8861111111)
          cover_section.bottom_margin = Inches(0.7875)
          cover_section.left_margin = Inches(0.9847222222)
          cover_section.right_margin = Inches(0.6881944444)
          cover_section.header_distance = Inches(0.25)
          cover_section.footer_distance = Inches(0.25)

          def _kapak_fallback_paragraf(metin='', boyut=12, bold=True, hizalama=WD_ALIGN_PARAGRAPH.CENTER):
              _p = doc.add_paragraph()
              _p.alignment = hizalama
              _r = _p.add_run(str(metin))
              _r.font.name = "Times New Roman"
              _r._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
              _r.font.size = Pt(boyut)
              _r.bold = bold
              return _p

          _p_logo_fb = doc.add_paragraph()
          _p_logo_fb.alignment = WD_ALIGN_PARAGRAPH.CENTER
          _logo_fb = Path(__file__).resolve().parent / 'LOGO.png'
          _FUGA_LOGO_FB_B64 = (
              'iVBORw0KGgoAAAANSUhEUgAAAe8AAAFwCAIAAAAe22QMAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAADEqSURBVHhe7djRsuuoDkXR/v+fvrdq51gRUwLjxNiGrPEUCyGEYbtO93//ExGR+f3HgIiITEhfcxGRFehrLiKyAn3NRURWoK+5iMgK9DUXEVmBvuYiIivQ11xEZAX6mouIrEBfcxGRFehrLiKyAn3NRURWoK+5iMgK9DUXEVmBvuYiIivQ11xEZAX6mouIrEBfcxGRFehrLiKyAn3NRURWoK+5iMgK9DUXEVmBvuYiIivQ11xEZAX6mouIrEBfcxGRFehrLiKyAn3NRURWoK+5iMgK9DUXEVmBvuYiIivQ11xEZAX6mouIrEBfcxGRFehrLiKyAn3NRURWoK+5iMgK9DUXEVmBvuYiIivQ11xEZAX6mouIrEBfcxGRFehrLiKyAn3NRURWoK+5iMgK9DUXEVmBvuYiIivQ11xEZAX6mouIrEBfcxGRFehrPsR/fxgVERlGX5xvvT7c/vMdIyIio+lzc4L0a65/oYvIlfSt+ZZ9yuNH3H6IiIymb82+4msdvs4YffFDyBcRGUHfmn38VD8M2xWRn6RvwQ7/xeR39MG4DRFZnf7sW3Y/jsUXtIJzTsXFSswWkXXpD74l/Sbyk/lg6FxEFqY/+Cp+Gmdju+DGRGRF+lMv8Iv4ne8Lsr8/TDqI5URkCfrbLvDLV377OBb05Dyf37KIzEJ/ugV+2A76vsIT8KWIyAz0p/vGr9olsPRdbXh8LyIyA/3p/sNP2u/hGxGRqehvuPiOc6zCT8HEGEH8G6j5AVbMcI6IzEB/ul0fuJdGfizoI8DJR7DWp1jXYaqIzEB/uq3vWr9Y0EfOcrRy0WI3VhGRGehPtxe/eaWY6SNn4arfYXURmZn+pA/jR7GC007CZfZwvtTpjcnUdHcP4/eyjjPl8XRwMi9d3MP4za7jTHk8HZzMSxf3AH6t93C+PJ7OTualW3tA8anuwPnyeDo7mZdu7QHFp7oD58vj6exkXrq1BxSf6g6cL8+m45Op6coegL/2XZwvz6bjk6npyh6Av/ZdnC/PZqem45MZ6coeUHyqO3C+PJudmo5PZqQre0Dxqe7A+fJgPLzK8bVHRW6kS3lA8bfegfPlwXh42fG1R0XupUvZy/6G/Z90G0vIg/lTS4/vfa7ZqMjtdCl72d8wfjSwhDwYD688Ph+MoyJPoEvZK/4x2194DUvIg/Hwsq95/C3yHLqUvexvGD8aWEIezB8Zjq/9KPIQupS97G8YPxpYQh7MHxmOr/0o8hC6lL3sbxg/GlhCngrn5R/t9/tc3ajIc+hS9sJfdfzzjlhCniqel48Uh7rxySJPoEvZy/6G8aOBJeQ7495qPDUfMT7OEiJ306XsFf+ed7GEfGfci42n5iMplpDHW/7gVt7buewqFH/TTSwh3xn0Yn1Z+90Ont6DXGD5g1t5b+eyq1D8TTexhHxn0Iv1Ze13GhzXg4z2Cwe38t7OFf+ed7GEfGfQi/Vl7Xc7eHoPMtovnN2yGzud3QN/LdpYQr5z7ostjmo23Iw0/cjbW3Zjp7N7gJvRwBLynRNfbHFO3T6eeDruR5r4+hZ9gWvuagS7BLwXdSwh3znxxfo6/kenotZIXHjDPKmzN7b8C1xzVyOkd6KNJeQ7577YWOp9cm4IwRc/63RczGGqNOHV4XE9a+5qhPROtLGEfOfcF1scVb1mmlDM7ODnAlMDTpAj/Gtc/q2uuasR0jvRxhLyndNfbDysuESMHLoDn/FryTf4Zt2fMFPnt+CWBsFVSKUfCDnLiBfra9rvD4KjsW/pw/eor7n448ed8PQ1H+r7F+tPp6YnjXW/xgW6sZCU+L70NZf2R9zoaz7O9y/WV1geN/+r+F70NZc1vubP7KrT9y+2NtdXXgY3+av4XvQ1l5W+5g9srMcpLzZO92X7h3Zh7gdYUT7C16qvuehrfrvvX6yvAI2/cJ8TvUtcjq1Ihm+tedazW3BLg+AqpE756Izz2MZ6fPxi/cSaxl+4z0HkyYo9/DC+l+ZZz27BLQ2Cq5D65qNzgcc21uPjF9ue6EfbCTEytWKT6+K29TUXfc1v9/GL9RPj3NqoPdaGVmJbWw+3qq+5pH/e0TcfnQs8trEeX75YP90X6Qm+NEqdxZY4HVfqxkKz4X70NRd9zW93yov1RVKNzMbQXaylFLM/wqKz4X70NRd9zW937ov11Uxj6ANcshSTEXkI9j0b7kdfc9HX/Hanv9i0lF9lJdjm7+CL0Ndc9DW/3ekvNi3lV/Gj9oiEWRSb/CV8EfqaS8/fs0/zked4bGM9Tn+xVspXBiQ/QbEH2cPXp6+59Pzx+zQfeY7HNtbj9BfrC36A5eSReGz6msvu1xxpCD7EYxvrcfqL9QU/wHLySDw2fc1l92ueYom7PbaxHqe/WF+w0+zv8AcV57cdnP1YzIJbGgRXoQdL3O2xjfU4/cX6gh9gOXkkHpu+5qKv+e1Of7G+4AdYTh6Jx6avuex+zZGG4EM8trFd1vaJ/dvbqIk5U7/D35Qe3KonuOCWBolXwe6HRR7+1/7k3tqs7RP7t7fxGZaTR7LD8ge36gkuuKVB4rVo4/wHeHJvbdY2+v9mO/Y2PsNy8hj+gOy3P7hVT3DBLQ0Sr0Ub5z+A7+2xTaZqbX+zi3/v4gi8w7UVOx+Py3/HauJH/BPmzJkttZmhcBV2rzvn13Hmp1g38Jn9s54Abcd4I1Lzb/+fYrmFcKuXYBPfsZr4kf7lcvK01tnJaLgK8U7cjh0HPrN/1hOg7RhHpGdflvkZllvIxRscsVxxVOHCF2NnL32jdXYyWrwBiDwHW9/4hN3kR0HbMY5Iz74ss3aaadCw3EIu3uCI5YqjChe+GDt76Ruts5PR4g2IkTTzFkXrGz/aznwatB3jiPTsyzJr2jkst5CLNzhiueKowoUvxs5e+kbr7GS0eAPww67FO+k+7P6PH21nPg3a9kFsIQ2mLLOmncNyC8EGufM7FP11iNPj77jT2a2zk9HsNrT1Z56Fjdb5KR9MvxHa9sErv+aH6s8LG3zv/1ZFi3tsCn6kQU6e1jo7Gc1uQ+rQFSlmHlEr4uMNPv/o3HuhbR80CBbzM8XkTDuH5RbCrV6CTTi7CZFNwY/dY02x+lNN0+iNeLaZ9N58jB2UmF1Xm3joq/cEaNsHvUP7KmZm2jkstxBudR7xqsTHzzbId/RIc3R5JR7jQZ0VuOoRvgLrHsfqj2St+p6LbWxx/7utmJmJOYfqT6rY8NJwndovgRmPNEeX5+JBfSqtFj89DYMaOwQ9PJO16nsutrHF/e+2YmYm5hyqP86gBt77nAQ38OkW2hX86MPN1OspeFaZnkzWdZj6DLXG2P0jWav4AYe+tsXMTDuH5S40qIfOmu9XsDRuewZTNv2ND06rOOQSU/8w6Ty79dlKidl/mPRI1ip+tLFKCZn+sRE0LHeh2EOMfOCDCrbuSrjJeUzc+me+PDlMf6nlIN6pKD0el38kaxU/drGQgzSfj6D5/nBPEXuIkQ98X2Eo22On/ilcaVrr7OQQnud3asW//wt5rzEMl3wkaxU/drGQgzSfj2CK5S4Uezilsc7pfq0vsXQFp/XpnMjFZrbUZo7iwX5qRM3L+OYfy1rFj10s5CDN5yOYYrkLxR6Kzj7trTYXxS8wbt1GWW57QivsYQQeddNns27X+AN+mtjwextNLOQgzecjaHyE5S4Ue0B7RXY3K/vL+FKmMnf34/CQ6z6bdQqs6zvxOG2zO/E5YsPvbTSxkIM0/NhdheUuFHvwj2l7NkVM+n58cDpzdz9IceZ9die2Rzux0U3PaLQ78Tliw+9tNLGQgzT/2AgalrtQbKP22/gpv6nzbfi06czd/Qg8XufL0Z4l2nwRr2c02p34HLHh9zaaWMhhahBzfITlLlT05PhRzgk4eSrcTMnncGZ2rC+sMqEV9nABf968BRVx4jjtVYq2nN2JzxEbfm+jiYUcpgbtHJa7EFvZIKGY04cVv8YFNu3RF8vxyf0Ta9IElpjTItsYzR85L0JFnDgIVozePZWuae8UaDh9TLGQw9SgncNyF2IrGyQUc87A9W7CtgJO+JPeonHv6haLbGM0f+R2FdrixEGwYvTuqXRNe6dAw+ljioUcpgYxp+dtX6DoyUFCMecO7O8kXCbghD9p/Dnv6hSLbGM0f+TFdaiLEwfBitG7p9I17Z0CDaePKRZymBq0c1juQmxlg4RizsOw9VuxuWmts5Oh/KnzLlTEiYNgxejdU+ma9r7nm0z7b2Ath6lBO4flLsRWNkgo5jwMW78Vm5vWOjsZyp8670JFnDgIVozePZWuae97vsm0/wbWcpgaxJyetz2aX/3d2Sbm/Cy+mjrOnNY6OxnKnzrvQkWcOAhWjN49lXrmPoHv8N199rWNWMthatDOYbmr+NXZ04W37vn4auo4c1rr7GQof+q8CxVx4iBYMXr3VIofx2fy7aFh/5hiLYepQTuH5a7iV2dPrmdO+z18NXWcOa11djKUP3XehYo4cRCsGL17KsWP4zP59tCwf0yxlsPUIOb0vO3R/OrvzjbXXLkpNN5MHFrDOjsZyp86rkJNnDgIVozePZUwxGmP4dtDw/6xhuU2yPGPjaBhuav41e13Gvxx/85pEyOGM6e1zk6G8qfOu1ARJw6CFaN3T6X4RXsm3x4a9o81LLdBjk9GMMVyV/Gr2+80+OP+ndMeTpvZUpsZxx88r0NFnDgIVozePZXiF+2ZfHto2D/WsNwGOfF3uz7LXcWvbr+Lzu7r7VHwTmo4bWZLbWYcf/DxNiDyEicOghWjd0+l+EW7puGjYnsW8Y+wu5c0GRPfGQHLXcWvzp42nPOT+FIqOG1mS21mHH/w8TYg8hInDoIVo3dPpfhFu6bho2J7FvGPsLuXNBkT3xkBy13Fr86eNpzzk/hSKjhtZkttZhx/8PE2IPISJw6CFaN3T6X2F+05fEvvdkP/sPvy02RMfGcELHcVvzp7+sMJm92ExRQvpY7TZrbUZsbxB8/rEMTPAcudyq+bsgRof9Gew7f0bjf0D7svP01Ojy8ONcqO5lePXTUa201YjH8njWPltJkttZlx/MH7q5CK94blTuXXTVkCtIeew7eEJv0j7L78NDk9vhTLXcWvbr97GuvJWYnfb+NYOW1mS21mnPQe1MR8ljsP1k35HK899By+JTTpH2H35afJ6fGlWO4qfnX29IcT/thQI2cxxUupHyunzWypzYyT3oNaMOaz3HmwbsrneHHIR1jlPr6fd69Z/97uy0+T0+OLQ42yo8VOIs4Jszi8ouKN1N8Yp81sqc2MYwfPu5CJ+Sx3Hqyb8jleHHrC1yry/bx7zfr3dl9+mrwbNCx3Fb86e3Jqs9LRJRWvo47TZrbUZsaxg+ddyMR8ljsP1k35HC8O+Qir3Mf38+4169/bfflp8m7QsNxV/Or2Gz9MnIX4wooXUcdpM1tqM+PYwfMuZGI+y50H60Y+AXZHH8L3gw79I+y+/DS5HfQRlhugWLsU79guX5MrrShuHz/scRlLbWac9B7UxHyWOw/WjXwC7I4+hO8HHfpH2H35afJu0LDcSbhMhSWnU9JSPvheb11x+/hhj8tYajPjpPegJuaz3HmwbuQToDHKKrfyLaFJ/wi7Lz9N3g0alvsOq++pTalVw0LvhdcV3wAiL5w2s6U2M44dPO9C0wV/PFgu8gnQGGWVW/mW0KR/hN2Xnya3gz7CcnuKQpfraaNod37cXgWnzWypzYxjB8+7UAm+7H5QvoflIp8AjVFWuZVvCU36R9h9+WnybtCwXBMn13FmwAl/MJr+aFfwfPK8uKsKTpvZUpsZxw6ed6ES9FjrVLsL+QRIp/vfDxHbs4h/hN29pMm7QcNyTZz8Z7fDFKv8aY++FFUCZm+YNw/upILTZrbUZsaxg+ddqPCZrHUqLBr5BGiMssqtfEto0j/C7reylhyDaYTl+hTlztNTv+ij7rNZD4SN1HDazJbazDh28LwLGT9l9HWJ64JPgMYoq9zKt4Qmex5ZblNLjsEUyx3Ech9h0T9M2uwmpIrSU+FOKjhtZkttZhw7eN6FjJ8y+rrEdcEnQJzufz+Hb+ndbugfMDGqJcdgiuW6sdAXWHrDvD/tUSjKzYlbquC0mS21mXHs4HkXMpgyVFwXfIKl4UfEKrfyLaFJ/wi7R1BLjsE0wnJBMXMYrvqHSZvGUIp1p8LNVHDazJbazDh28LwLGU4eaXddn2Bp+BGxyq18S2jSPwImRrXkGEyxXMAJgU/jZAdT/GNjInLwI31Mse48uJMKTpvZUpsZxw6edyHDySPtrusTLA0/4iOr3Mq39G632T+2maolx2CK5QJO+FMb4mQHaf6xMRFpL+1qaQUEJ+K3VjviqTcYLbWZcdJ7UMPJI+2u6xMsDT8iVrmVbwkdvjsOdr9HteQYTCMsV1eUGINLVhat7doe49yi6FT8LmpHPPUGo6U2M056D4zP8ZEL7C7qEywNPyJWuZVvCU36R8DEqJYcgymW68AS5+FKJ63FolOJe8EPe1zGUpsZB8fvH2sfmmvsLuoTLA0/Ila5lW8JTfpHwMSolhyDKZar4LQKJLNK1p7H7Mru+rHchOKO8MMel7HUZsbB8TceLXiN3UV9gqUxFLDKrXxLaNI/AiZGteQYTLHchnkZzvnDpEwjs7/Oe8mlxV3jhz0uY6nNjIPj948pzh9md1GfYGkMBaxyK98Smux5ZLlNLTkG0wjLbYoJHQ5N7M9sePd6xDdzbxF3jR/2uIylNjMOjt8/1iIXwOoc/lO0taUxFLDKrXxLaNI/Qvu11Er5od36Kead7dAqaWM+2KlW88l8zzhixJex1GbGwfH7xxTnj2FrNRYt2trSGApY5Va+JTTpH6H9Wmql/NBu/e+x6NnStXywU63mk/meccSIL2OpzYyD4/ePKc4fw9ZqLFq0taUxFLDKrXxLaNI/Qvu11Er5oVjfR1huvKKVCiSn032w03uBj6bfwvecnuYLp81sqc2Mg+NvPFrwArZWY9GirS2NoYBVbuVbQpP+sYblNsjxyQimWG48dpBBcpzuI51s4scVbvHvjezhtJkttZlxcPz+McX5Y9hajUWLtrY0hgJWuZVvCU36xxqW2yDHJyOYYrnx2EEGyXG6j0Rpgp/YU+Qh/r2RPZw2s6U2Mw6O3z+mOH8MW6uxaNHWlsbQpl3qLr6ltNs2ltsgxycjaHyE5cYrWqlAcpzuI4A6/jG+medD/zWcNrOlNjMOjt8/pjh/DFursWjR1pbG0KZd6i6+pbTbNpbbIMcnI5hiufHYQWg7JsdImvxiCZaGx7Tsw6UNx32tYanNjIPj948pzh/D1mosWrS1pTG0aZe6i28p7baN5TbI8ckIplhuPHaQQXI63QfhXSioVSiSLuFX35VO+bjawy21mXFw/P4xxflj2FqNRYu2tjSGAla5lW8JTfrHGpbbIMcnI2h8hOXGK1qpQPKhuf0GlT1XfA/M+GN7WcBSmxkHx+8fU5w/hq3VWLRoa0tjKGCVW/mW0KR/rGG5DXLwY7c+y43HDvY6HKfR0omKzW+YVOfzGxO5wMyW2sw4OH7/mOL8MWytxqJFW1saQyWWuJvvCn36xxqW2yDHP/ZgufHYwUdtA9f4uuAzxT8Wj69gWuvsZCgcfHEXMpw/hq3VWLRoa0tjqMQSd/NdoU//WMNyG+T4x5p4E65UtLL1wFCpMVdeilc8uaU2Mw7OvrgOGc4fw9ZqLFq0taUxVGKJu/mu0Kd/rGG5DXL8Yw+WG48dVNqO1zVN61Gb++6pidOu1dMDO57cavsZBMdf3IgM549hazUWLdra0hgKWOVWviU06R9rWG6DHPzYrc9y47GDMdJXEbG5kBwjF0vbi+e+ktX2MwiO31+IFOePYWs1Fi3a2tIYCljlVr4lNOkfa1hugxz8SOvHm3ClohVx0lNL314895Wstp9BcPz+QqQ4fwxbq7Fo0daWxlDAKrfyLaFJ/1jDchvk4MdufZYbjx10i5s9pewC8Cpmt9p+BsHxFzciw/lj2FqNRYu2tjSGSixxN98V+vSPNSy3QQ5+7NZnufHYQbe42bSy/+3FYPq6ZsQXMbnV9jMIjr+4ERnOH8PWaixatLWlMVRiibv5rtCnf6xhuQ1y8COtH2/ClYpWth7sR5qQYt0/NsRsJ47GyAPhLd17iEOttp9BcPz2WMP5Y9hajUWLtrY0hgJWuZVvCU36xxqW2yDHP9bEm3ClopWgPxmZL0jwjyZm3oKt11k+ph+tM4sFtzSCvwo9F5rzx7C1GosWbW1pDAWscivfEpr0jzUst0GOf+zBcuOxg6Az2ad5PgH5/geST8FWHKZ265nLxSa32n4GwfEXNyLD+WPYWo1Fi7a2NIYCVrmVbwlN+scaltsgxz/2YLnx2EGmJ7koumFSxQdT7tLZod/R7JbazDg4++I6ZDh/DFursWjR1pbGUIkl7ua7Qp/+sYblNsjBj7R+vAlXKlqp6Ekuiu4lw9H8G3GToe32H86M1tnJUP4GxGsRcf4YtlZj0aKtLY2hEkvczXeFPv1jDcttkIMfu/VZbjx2EHQm+zTDpD9xKEYOKZb8wmfVYjOf1XmsdXYylL8B8VpEnD+GrdVYtGhrS2MoYJVbsblNY8hjuQ1y8GO3PsuNxw6CDzLb+Y2hJ8Au2jh57w9nRuvsZCh/A9KbAZw/hq3VWLRoa0tjKGCVW7G5TWPIY7kNcvAjrR9vwpWKVr7D0n+YtOeDKefiBuo480/7D2dG6+xkKJx6cSkyxeRhbK3GokVbWxpDJZa4m3UV+0QkxXIb5ODHbn2WG48dfIGlNzbKCRlOvlWjNwyZ9h/OjNbZyZV4LwJOGMPWaixatLWlMVRiibuxv01jyGO5DXLwY7c+y43HDip6Mlm6xOw51Y44Rrj/aa2zkyvhWkScMIat1Vi0aGtLY6jEEndjf5vGkMdyG+TgR1ofoxcrWvkOS5d8WjHt2dB/7YhjpNj8zNbZyZXihQBOGMPWaixatLWlMRSwyq3Y3KYx5LHcBjn4sVuf5cZjB19g6ZJPK6YFnPkM1hta9Y+7fzgzWmcnV4oXAjhhDFursWjR1pbGUMAqt7KWYpPpb2C5DXLwo12zUXYcdpC1XcsEli4xu44zn8F6Q6v+Mb60BayzkyvFCwGcMIat1Vi0aGtLY6jEEndjf5vGkMdyG+TgR1ofoxcrWqnozGTpErPrOPMZrDe06h93/3BmtM5OrhQvBHDCGLZWY9GirS2NoRJL3I39bRpDHsttkIMfu/VZbjx2kOnMZOkSs+s48xmsN7TqH3f/cGa0zk6uFC8EcMIYtlZj0aKtLY2hgFVuZS3FJhFJsdwGOfixW5/lxmMHmc5Mli75tGJawJnPYL2x3VL7D2dG6+zkSvFCACeMYWs1Fi3a2tIYCljlVmxu0xjyWG6DHP9Yg6O/WNFKRWcmS5d8WjEt4MxnsN7YboaTZ7bUZi7jr0JxNTacMIat1Vi0aGtLYyhglfuwM6c9alhxgxz/2IPlxmMHmc5Mli4xu44zn8F6Y7sZTp7ZUpu5DG9EwAlj2FqNRYu2tjSGSixxK3SFPv1jDStukOMfe7DceOzgCyxdYnYdZz6D9cZ2M5w8s6U2cxl/FYqrseGEMWytxqJFW1saQyWWuBWbc9qjhhU3yPGPNTj6ixWtfIelSz6tmBZw5jNYb2w3w8kzW2ozl/FXobgaG04Yw9ZqLFq0taUxVGKJW7E5pz1qWHGDHP/Yg+XGYwcVPZksXfJpxbSAM5/BemO7AWdObrX9XMPfhuJ2bDhhjJ4VfY5lMhSwyn18S0WLWSTFihvk4MdufZYbjx18gaVLPq2YFnDmM1hvbDfgzMmttp9r+NtQ3I4NJ4zRs6LPsUyGAla5Dztz2qOGFTfIwY+0PkYvVrSy9cBQH5YuMbuOM5/BemO7AWdObrX9XMPfhuJ2bDhhjJ4VfY5lMlRiiVuxOac9alhxgxz8SOHoL1a0svUQIzEYsXSJ2XWc+QzWG9stcdr8FtzSBfyFKC7IhhPG6FnR51gmQyWWuBWbc9qjhhU3yMGPXSw3HjvIuq1lAkuXfFoxLeDMZ7De2K7DOUtYc1ej+TtR3JENJ4zRs6LPsUyGSixxKzbntEcNK26Qgx+7X0aWG48dZG8gZsac3eZ9WjEt4MxnsN7YrsM5S1hzV6P5O1HckQ0njNGzos+xTIYCVrkPO3Pao4YVN8jBj/TRY7nx2EHWXsyMObvNM7uOM5/BemO7DucsYc1djebvRHFHNpwwRs+KPscyGQpY5T7szGmPGlbcIAc/0keP5cZjB6G9NLM2sYHZdZz5DNYb23U4Zwlr7mo0fyeKO7LhhDF6VvQ5lslQwCr3YWdOe9Sw4gY5+JE+eiw3Hjso26tl1iY2MLuOM5/BemO7JU6b34JbuoC/EMUF2XDCGD0r+hzLZKjEErdic0571LDiBjn4sfvIcuP5TvqlE1m65NOKaQFnPoP1xnZLnDa/Bbd0Ad6LgBPG6FnR51gmQyWWuBWbc9qjhhU3yMGP9NFjufHYQZ90IkuXfFoxLeDMZ7De2G6J0+a34JYu4C9EcUE2nDBGz4o+xzIZCljlPuzMaY8aVtwgBz/SR4/lxmMHzfZMmsPSJWbXceYzWG9sN+DMya22n2v421Dcjg0njNGzos+xTIYCVrlV7Moe3x3XFbUcG0Wyf4S0mcsUrWw94DFm1iY2MLuOM5/BemO7AWdObrX9XMPfhuJ2bDhhjJ4VfY5lMhSwyq1iV/b47riuqOXYKJL9YwPLjccOQrdpZm1ig08rpgWc+QzWG9sNOHNyq+3nGv42FLdjwwlj9KzocyyToRJL3C12ZZGi7wo/0bNRJPvHBpYbjx30dZvmsHTJpxXTAs58BuuN7QacObnV9nMNfxuK27HhhDNwjZG49q1iSxYpmu7TLtKuiaO/WNHK1gNDQZrD0iVm13HmM1hvbDfgzMmttp9r+NtQ3I4NJ3yNCwzG5W8VW7JI0XS3WNYPvfOafD/XYAd93aY5LF1idh1nPoP1xnYDzpzcavu5hr8Nxe3YcMJ3amWLJcPoC3J+UPo28DVf40V9vBebeHQ6Jj6E9cZ2A86c3Gr7uYa/DcXt2HDCFxo1iyWzhBek/Zr0bXz2Ne9Mu0v/RuDQS5hFz3Zs42tYbT/X8LehuB0bTvgOanIxOS5+1u13fOeWYNLgBRq9/bscmff8yi2KER9PpzxfT8PY4OxW2881/G0obseGE77GBc4ztPgzjX6ld+GlKaUbjzkppM2C2wg4YXKr7eca/jYUt2PDCWeI9e03FvWZtSbT5BiZWrqXj/eIN2aP12A3Gc7J7Ob7BA+jjcyPsZWvcYHNXYc42mr7uUa8FsAJY9haWNS3Yb+9mOmHGHqqxi5eLKGR0w+lfPFvdJZiNxnOKX2WOQVuYMO8gBMmt9p+rsFLEXDCGLaWX7Too6lWxI/uepc7D9dw0kwEB7lyrc/EF4XHmJbyyUexVjcWOoK1NswLOGFyq+3nGv42FLdjwwlj2Fr48Y3vi7DLgBO6fTn9S/eu/pm04eIwKjgnczSzjXO+1lOTTUxutf1cw9+G4nZsOGEYrJj24INtH0yRW/RcQoi3paGYuS5ue3Kr7eca/jYUt2PDCcNgxaKJulomq2+Y94dJf5h0ldsbeCnexVXNfLAW+mywfEwsyt2qaHfDJCf+1Sxjtf1cI70ZHieMxLU71Gb1VEbOLs4f47KFHujH955i3gajnDa51fZzDX8b7LfHCWNw1c1uTi0hRoyf0sBpV7lx6efgYWQ458fgJfDtTG61/VzD3wb77XHCqbhYfTkb7U8WM9dr4XH+de5/H/LZrOfz+7KXs4wFt3QBfzneN6XEOV/jAiNdvNwF+DY7NtiZ9kC+83l3McL7+Fe0+PYG8ZejuCwlTvsOqw9w2UInGtdzrPzBQu/za+K0pp4vdU/Ox04veLrau/Xx9Sy+vUH85fB3BTjtcmjGP6birHHY63GowwW+Fsumq6RB8273uFgKEQQbCbWanzmrziE9Z+F9sN/3q5/T9Bu4hT/++AO/r2EtfebEUhdL246RXXFKjDxcT7c9ObtOvOEsXXcoeQS2/jwTtPhA6THXfvcoyt0EzRT9dWC52WAXj93XLV3hbXx8Sb5U9BTsJnyJ3TzPBC0+UHrMtd89inI3eVQz1yvOI9Of6RVrHMdyTsxMf1vEzyoKOZhlkLBb5wkmavUsP7HJ0/274xsfjL+PKkoHh5LbMP3LardL30nxsjo2WDs75p0Ka3ViFac2WttdChN98FCdu0zU6ll+YpOn+3fHy7uCH6dcICs1F27jCNbaMG+TJhQzj3tViKU+q+wbOxGXOYK1Mpbpp6TBZ5qo1bP8xCZP97ofuCvxx+ls3Qdir1dp9OCHPtAugrWux4b+1OLAWhnL9FPS4DNN1OpZfmKTp3vdj/SP57G3B32mzZ+LHYzBVc/Trs8+LseG/tTiwFoZy/RT0uAzTdTqWX5ik6d73Y/0D/6xt8c3aR0y5HB+EydnOOcMXKOJk4M0HxGM3sg3ZmpxYK2MZfopafCZJmr1LD+xydO97oe/Ij7yzNtjHdZ68wnXYAcfObdgrOYjHmdejg39qcWBtSriFPt9qM4tJmr1LD+xydP9u+DlFXn47bGeY29+6Epo4zOnF4xHmeKcy7GhP7W4x0J1cZb9PlrqehO1epaf2OTp/l3wpb/myHmsET1bNV8cEc65XNHZphb3WKguzvKRQ6WuZx0+v9Wz/MQmT5fe5offHus59uaH0oQnG9G2r1nDOZdjQ39qcY+F6tJZMfJM1uQU3Z7iJzZ5uvRCP/z2WM+N3nYTHqhnX0f5mjWcczk29KcW91io7rNZzzF7/0f9xCZPl14Ri8ShJ7CeG73tJjxQz76O8gVR3/++l2/sEBZq+mzWQ3y860n9xCZPV7si+ppfr2dfR/mCqG8/bucbs64YyrBQ02eznmP2/g/5iU2ernZFnvYH71nPjd52Ex6oZ19HoZpfAkM3Yk99X3NW2fPxxIeYvf9DfmKTp0uviEXi0O06e/u3q3rCA1nP49r2Swxd6BD2NOZrvntn5Dl0SJ+o/W3U4rezrtrtPbb/ttFtW/3RCx3CnvqwSoePJ8rFdEifqP1t1OK3s67a7T22/7bRPdtrMcy4A3vqwyodPp4oF9MhfeKbv41bWLfttqfb1zXstTzq/bCnPqwiC9HpfmK6vw3rtt32dPu6jL2Z57wf6wS9tbGKLESn+4np/jas23bb7dFfZif+nFdknaC3NlaRheh0PzHj30bnn3R79Gf5t/eQV2SdoLcGlpC16IA/MeOfh/6qv/HMt+e76sH5shYd8Cdm/PPQX/WXHvj2/Jn24HxZiw74EzP+eeiv+ksPfHv+THtwvqxFB/yJGf889Ff9pQe+OmvJH24D58tadMCHTfrnMWnb0mCn6Q+3gfNlLTrgwyb985i0bWmw0/SH28D5shYd8GGT/nlM2rY02Gn6w23gfFmLDviwSf88Jm1bGuw0/eE2cL6sRQd82KR/HpO2LQ12mv5wGzhf1qIDPmzSP49J25YGO814uD5iOF/WogM+bNI/j0nblgY7zXi4PuLjsjCd8WGT/oVM2rY02GnGw/URw/myFh3wYZP+eUzatjTYacbD9RHD+bIWHfAx9lcx3Z+H/qrXg9voD9dHDOfLWnTAh0365zFp29JgpxkP10cM58tadMCHTfrnMWnb0mCnGQ/XRwzny1p0wIdN+ucxadvSgDP1h9sYklXpgA/D38ksZuxZ2nAV/fk2hmRVOuDD8Hcyixl7ljZcRX++jSFZlQ74MPydzGLGnqUtXkX7jSGfI6vSAR+Gv5NZzNiztMUztUcb0on/Dp30YZP+nczYs7TFM7WIV8yRdemkPzHj38mMPUtbPFOLeMUcWZdO+hMz/p1M17DsimdqN9PzCbIwnfQn9Hciz1R8xTdMkkXppD+hPxJ5Jn7IdUt/iQ57Pg/8Q40txcgTXNPVNaukbOna/4FpROY1ei+j65/l6f1J9MC7FVuKkSe4pqtrVknZ0vqan2h0/bM8vT+JHni3Yksx8gTXdHXNKjXp6jEYI/MavZfR9c/y9P5E5JBZPj1yOh25yFL0Nf9Zax55+yrHUfsDSCGtmNmMmy9H0/9q9pFasBGvaSfH0Xb92ugrbjhcqiX0zEVanPJuouRzTGPIS9PSYCNe007+172r2a4fR2PEi6P/FqvwaX4WILlW1id4jdF2hTQYpWlpsBG/wD2rjtZ4oenQK1iDtGJmJejFOnB0NEYOBdsaU9KhNGji6CsS+RyvndAYekFCzLf6KZ+ZTk+laf3BtsaU15DxQaZu4miMeHH032IVjYleHC2qlHyaT06DUczxkVSa1h+8zG0LD9V4p+lQGoxi2ivSnrub006IQzGSBttlaxpT0qE0aDD6r6HQp3+EdIppDL0gIebHSGPRNBilaTFYW6WtMcUK+pxGfjoaI14cjZHUK62WGYdipFEkBtPMnompNC0G00WvdNvC47TfaToaI6mYFiNRuqLXTohDMZIGY2TXvz4qs9LRGPEw2k5OpYuaxtDLbgMxYuJQjKTStBiMkV2vKbVZNtreshdHY8SLozGSeqXVMuNQjPj4bnKMpL5Ji8EYudidaw/yeqfpm60NxUgKaT2zLKeR/BqqJcR4jMRgmrPrXxPZ3NpQjHgYbSdHlt+YeGioJ2LiUIyk0jQE05xdr1np3NpQjHhxNEa8OBojqVdaLTnGY8TEoZ5I6ps0BNOci928/Aiv15q+3NpQjKSQ1jPLchrJ7ZwYjJEYTHN2vWalc2tDMeJhtJ0cWX5j4qGhnoiJQzGSStMQTHN2vWalc2tDMeLF0Rjx4miMpCwtzY/BGPEwGpNjJPVN2m4P17t5+RF6Ls33Z98zJeanUyye5vRE0rWQ0OP0V4fR12Mj3/OZ7YnpUGcwRkwcipFUmuaDaUIPO4I43YKHeo6jMeLF0RhJWdrrx26RGPEwGpP/rVGv8NKTU0vzwTThevd3cLrapfGR2tmDz/FnVksA5NSm+HjM6Yl80FuqVsFHepoxcdRKNWa9IKcxJR3qDMZI+gZ8HMEoTbNgrXiPWgUf6dmgiaNWqqEn3+dgoZjQE/Ewmia/gumQaY+aNM2Cu6tc5v4OTld7xT6SXp3I53xwfsipTWmnxVkx8kFvqVoFH+lpxqSjVi0dNRhtJKdDncFXJOXTfDKjQZpmwUb9XbUKPpJu0Ee8OGqlGnryfU5cqP2YRrzd6T5uOFyfCGmaBRv1L3Z/B+fyrxWvuHOo4ZXmMcNJE3qCKB6nxMjR3lJ+Fip0DkWN0ddQLSGNp8EXDNUyY/wVAZ/gtUdNmlYskCXs8rNQoXMoiqMx4sXRGEkh7fVY6zmNeGm1IsP5t1KWkwajNM2XTROud38H5/Kv1b9lvHH/Oz7WWBGPSZt0tDPoI+1RBAE5bX6Kr4Bq/nd8hPZoLI54T/AFQ7XMGE8npnNjck2aZpU95LT5Kb4Cqvnf8RHiaIx4cTRGUjHNR9qjEUbbyS+vnEOrmDTNCnrIudjNy58O79Qea/H0seaV1riCXjqUTmkH42iMHO0thSn2WIunj9AefXnlxD36RwumcRRJC/q0nkjn9FSahrJpThum2GMtnj5CHI0RL47GSCpNs2AcjREPo+1k80r7eGIatHiac7Gblz8d3qk91uLpY01MixEfb4jJPhIrxCEfSYMx0oZ8e6zF00doj5q0ZkMxeWNDPTmNSC3YiEOaFoMx0oZ8e6zF00eIozHixdEYSaVpr6CJQz5i4lCM1CCzc2KaFoMxcrE71x4hPS3TTrPHmpgWKyNeE5N9xMfjaIykwXRuA5JtehqvPUJ71KQ1G4rJGxvqyWlEGq8uDUZpWgzWVqlBsk1P47VHiKMx4sXRGEnV0l7xOBojJg7FSA0yOyemaTH4isTMy9y28CDxVdZe8ehD9RFAQiP/NdRTvz9YEzPT1dNXF3PaQ+DTdqc0EnZXjKMx4uOdyZCm9QdrYua/FrO4/53m1IZixIujMZJqpP1roq/soeQImZ0T07T+4GVuW3iE9FW+grV4/N2QpsX6aZrXnx+L1/IbwRiP0rTadATTtDT4isdIrFZklBoJtUVNHI0RE4diJJWmNYIxHqVptekIpmlpMM6FOBojqUbavz46yqaZjeQY6VklStMawRi/xj2rDpK+x9r79UHLSaVTvM40cyg/jsZILdiIQ5r2CtbiMRL5nEZa/9toJ8RqEEdjxMOo1U/VZjWCjTikaf8WrsRjJPI5PpPRTRwtygWNiV4cLaqUfJpPjpFUZ9pu82mwEb/APasOUnuPtaDFX79r0ilgQ40cz6ftTkmvoI/Ugi+NIVPLqQVj/BX0kPDCpI6tRY20WvwlTowR8Amv3zXplHbwpTFkajm1YIy/gh4SXhpD6WhRMWhMhJ6yPsFLRzk5JKQ5HtKKmZXgS2NoqBuWFBGR0+lrLje46x8vIgvTX5TcQx90kXPpz0nuoa+5yLn05yRXe33H9SkXOZf+okREVqCvuYjICvQ1FxFZgb7mIiIr0NdcRGQF+pqLiKxAX3MRkRXoay4isgJ9zUVEVqCvuYjICvQ1FxFZgb7mIiIr0NdcRGQF+pqLiKxAX3MRkRXoay4isgJ9zUVEVqCvuYjICvQ1FxFZgb7mIiIr0NdcRGQF+pqLiKxAX3MRkRXoay4isgJ9zUVEVqCvuYjICvQ1FxFZgb7mIiIr0NdcRGQF+pqLiKxAX3MRkRXoay4isgJ9zUVEVqCvuYjICvQ1FxFZgb7mIiIr0NdcRGQF+pqLiKxAX3MRkRXoay4isoL/A+3MA0+3Rh1jAAAAAElFTkSuQmCC'
          )
          _logo_fb_run = _p_logo_fb.add_run()
          if _logo_fb.exists():
              _logo_fb_run.add_picture(str(_logo_fb), width=Inches(2.35))
          else:
              _logo_fb_run.add_picture(
                  BytesIO(base64.b64decode(_FUGA_LOGO_FB_B64)),
                  width=Inches(2.35)
              )
          _kapak_fallback_paragraf("MEKANİK MÜŞAVİRLİK MÜHENDİSLİK", 11, True, WD_ALIGN_PARAGRAPH.CENTER)
          _kapak_fallback_paragraf("TİCARET LİMİTED ŞİRKETİ", 11, True, WD_ALIGN_PARAGRAPH.CENTER)
          for _ in range(5): _kapak_fallback_paragraf("", 11)
          for _ in range(3): _kapak_fallback_paragraf("", 25)
          _kapak_fallback_paragraf(_kurum_adi.upper(), 18)
          for _ in range(3): _kapak_fallback_paragraf("", 25)
          _kapak_fallback_paragraf((aktif_is or "İŞİN ADI").upper(), 18)
          for _ in range(1): _kapak_fallback_paragraf("", 11)
          _p_rapor = _kapak_fallback_paragraf("MEKANİK TESİSAT UYGULAMA PROJESİ", 18, True)
          _tcpr = _p_rapor._p.get_or_add_pPr()
          _pbdr = OxmlElement("w:pBdr")
          _ptop = OxmlElement("w:top")
          _ptop.set(qn("w:val"), "single"); _ptop.set(qn("w:sz"), "6"); _ptop.set(qn("w:space"), "13"); _ptop.set(qn("w:color"), "808080")
          _pbdr.append(_ptop); _tcpr.append(_pbdr)
          _kapak_fallback_paragraf("HESAP RAPORU", 18, True)
          for _ in range(9): _kapak_fallback_paragraf("", 13, True, WD_ALIGN_PARAGRAPH.LEFT)
          _kapak_fallback_paragraf(
              f"Hazırlayan:\n{_hazirlayan_gorunen} (Makine Mühendisi)\nMMO Oda No: {mmo_no}\n\nTarih:\n{tarih}",
              11, False
          )

      # Word açılışında başlık alanları ve içindekiler otomatik güncellensin
      enable_update_fields_on_open(doc)
  
      # 2. SAYFA: İÇİNDEKİLER
      doc.add_page_break()
      doc.add_heading("İÇİNDEKİLER", level=1)
      p_toc = doc.add_paragraph()
      add_toc(p_toc)
  
  
      # 3. SAYFA: GÖVDE
      doc.add_page_break()
      body_section = doc.add_section()
      body_section.top_margin = Inches(0.85)
      body_section.bottom_margin = Inches(0.75)
      body_section.left_margin = Inches(1.0)
      body_section.right_margin = Inches(1.0)
      body_section.header_distance = Inches(0.25)
      body_section.footer_distance = Inches(0.25)
  
      # --- 1. GENEL BİLGİLER ---
      ana_baslik_ekle("1. GENEL BİLGİLER")
      # Genel Bilgiler içindeki proje ifadesi: tırnaksız, siyah, kalın ve italik.
      p_giris = doc.add_paragraph()
      p_giris.add_run("Bu raporda ")
      if aktif_is:
          _genel_proje_ifade = str(aktif_is).strip().strip("'‘’").strip()
          _r_proje = p_giris.add_run(_genel_proje_ifade)
          _r_proje.font.name = "Times New Roman"
          _r_proje._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
          _r_proje.font.bold = True
          _r_proje.font.italic = True
          _r_proje.font.color.rgb = RGBColor(0, 0, 0)
      else:
          p_giris.add_run("ilgili proje")
      p_giris.add_run(
          " için tasarlanan mekanik tesisatlar açıklanmış ve tüm uygulama ve "
          "detay projelerine esas teşkil eden tasarım kriterleri ve mekanik "
          "tesisat sistem çözümleri tespit edilmiştir."
      )
      yapi_metni = (
          f"Yapı {secilen_il} ili {secilen_ilce} ilçesinde inşa edilecektir. "
          "Binada aşağıdaki mahaller bulunmaktadır."
      )
      doc.add_paragraph(yapi_metni)

      # Mahal listesi Excel'den okunur. Mahal No=A, Mahal Adı=B, Kat=F.
      # Boş satırlardaki NaN değerleri metin dönüşümünden önce ayıklanır;
      # F sütunundaki sayısal kat değeri metin temizleme işlemine sokulmaz.
      _mahal_kayitlari = []
      _mahal_excel_bytes = st.session_state.get("_mahal_excel_bytes_v1")
      if _mahal_excel_bytes:
          try:
              import unicodedata as _mahal_ud
              _mahal_dosya_adi = str(st.session_state.get("_mahal_excel_adi_v1", "")).lower()
              _mahal_engine = (
                  "xlrd"
                  if _mahal_dosya_adi.endswith(".xls") and not _mahal_dosya_adi.endswith(".xlsx")
                  else "openpyxl"
              )
              _mahal_df = pd.read_excel(
                  io.BytesIO(bytes(_mahal_excel_bytes)),
                  header=None,
                  dtype=object,
                  engine=_mahal_engine,
              )

              def _mahal_bos_mu(_v):
                  try:
                      return _v is None or bool(pd.isna(_v)) or str(_v).strip() == ""
                  except Exception:
                      return _v is None or str(_v).strip() == ""

              def _mahal_metin(_v):
                  if _mahal_bos_mu(_v):
                      return ""
                  _t = str(_v).strip()
                  _fix = {"Ý":"İ", "ý":"ı", "Þ":"Ş", "þ":"ş", "Ð":"Ğ", "ð":"ğ"}
                  for _a, _b in _fix.items():
                      _t = _t.replace(_a, _b)
                  return _t

              def _mahal_norm(_v):
                  _t = _mahal_metin(_v).casefold()
                  _t = "".join(
                      _c for _c in _mahal_ud.normalize("NFKD", _t)
                      if not _mahal_ud.combining(_c)
                  )
                  return " ".join(_t.split())

              # Başlık satırını bul; kullanıcının tarif ettiği Kat bilgisi F sütunu.
              _mahal_baslik_satiri = None
              _mahal_no_sutun, _mahal_ad_sutun, _mahal_kat_sutun = 0, 1, 5
              for _ri, _rr in _mahal_df.iterrows():
                  _h = [_mahal_norm(_x) for _x in _rr.tolist()]
                  _ni = next((i for i, x in enumerate(_h) if "mahal" in x and "no" in x), None)
                  _ai = next((i for i, x in enumerate(_h) if "mahal" in x and ("ad" in x or "adi" in x)), None)
                  if _ni is not None and _ai is not None:
                      _mahal_baslik_satiri = _ri
                      _mahal_no_sutun, _mahal_ad_sutun = _ni, _ai
                      break

              def _mahal_kat_bilgisi(_v):
                  if _mahal_bos_mu(_v):
                      return None
                  try:
                      _sayi = float(str(_v).strip().replace(",", "."))
                      _kat = int(_sayi)
                      if abs(_sayi - _kat) > 1e-9:
                          return None
                      if _kat < 0:
                          return (_kat, f"-{abs(_kat)}. BODRUM KAT")
                      if _kat == 0:
                          return (0, "-ZEMİN KAT")
                      return (_kat, f"{_kat}. KAT")
                  except (TypeError, ValueError):
                      return None

              _veri_baslangic = (_mahal_baslik_satiri + 1) if _mahal_baslik_satiri is not None else 0
              for _, _mr in _mahal_df.iloc[_veri_baslangic:].iterrows():
                  if len(_mr) <= max(_mahal_no_sutun, _mahal_ad_sutun, _mahal_kat_sutun):
                      continue
                  _mn = _mahal_metin(_mr.iloc[_mahal_no_sutun])
                  _ma = _mahal_metin(_mr.iloc[_mahal_ad_sutun])
                  _kat_bilgisi = _mahal_kat_bilgisi(_mr.iloc[_mahal_kat_sutun])

                  # Başlık, boş satır, toplam satırı ve katı olmayan kayıtları atla.
                  if not _mn or not _ma or _kat_bilgisi is None:
                      continue
                  if _mahal_norm(_mn) in {"mahal no", "nan"}:
                      continue
                  if _mahal_norm(_ma) in {"mahal adi", "nan", "genel toplam", "toplam"}:
                      continue

                  _kat_sira, _kat_baslik = _kat_bilgisi
                  _mahal_kayitlari.append((_kat_sira, _kat_baslik, _mn, _ma))

          except Exception as _mahal_excel_hata:
              st.warning(
                  f"Yüklenen mahal Excel dosyası okunamadı: {_mahal_excel_hata}. "
                  "Orijinal .xls dosyaları için requirements.txt içinde xlrd>=2.0.1 bulunmalıdır."
              )
      else:
          st.info("Mahal listesini rapora eklemek için sol menüden Mahal Listesi Excel dosyasını yükleyin.")

      if _mahal_kayitlari:
          # Katları bodrumdan yukarı doğru sırala; her kat kendi başlığı altında listelenir.
          _gruplar = {}
          for _ks, _ka, _mn, _ma in _mahal_kayitlari:
              _gruplar.setdefault((_ks, _ka), []).append((_mn, _ma))

          for (_ks, _ka), _liste in sorted(_gruplar.items(), key=lambda _x: _x[0][0]):
              _baslik = doc.add_paragraph()
              _baslik.paragraph_format.space_before = Pt(10)
              _baslik.paragraph_format.space_after = Pt(6)
              _br = _baslik.add_run(_ka)
              _br.bold = True
              _br.italic = True
              _br.font.name = "Times New Roman"
              _br._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Times New Roman")
              _br.font.size = Pt(11)

              # Her katın kendi listesi, örnek görseldeki gibi iki yan yana grup.
              _nsol = (len(_liste) + 1) // 2
              _sol, _sag = _liste[:_nsol], _liste[_nsol:]
              _tab = doc.add_table(rows=max(len(_sol), len(_sag)), cols=4)
              _tab.autofit = False
              _gen = [Inches(0.72), Inches(2.15), Inches(0.72), Inches(2.15)]
              for _i, _row in enumerate(_tab.rows):
                  for _j, _cell in enumerate(_row.cells):
                      _cell.width = _gen[_j]
                      _cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                      _vals = (
                          (_sol[_i] if _i < len(_sol) else ("", ""))
                          + (_sag[_i] if _i < len(_sag) else ("", ""))
                      )
                      _cell.text = str(_vals[_j])
                      for _par in _cell.paragraphs:
                          _par.paragraph_format.space_before = Pt(0)
                          _par.paragraph_format.space_after = Pt(0)
                          _par.paragraph_format.line_spacing = 1.0
                          for _run in _par.runs:
                              _run.font.name = "Times New Roman"
                              _run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Times New Roman")
                              _run.font.size = Pt(12)
                  _row.height = Pt(12)

              _pr = _tab._tbl.tblPr
              _b = OxmlElement("w:tblBorders")
              for _edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                  _e = OxmlElement(f"w:{_edge}")
                  _e.set(qn("w:val"), "nil")
                  _b.append(_e)
              _pr.append(_b)
      else:
          st.warning(
              "Yüklenen Excel'de A sütununda Mahal No, B sütununda Mahal Adı "
              "ve F sütununda sayısal Kat bilgisi bulunamadı. Mahal listesi eklenmedi."
          )


      if bolum_2_aktif:
              # --- 2. UYGULANACAK STANDART VE YÖNETMELİKLER ---
              ana_baslik_ekle("2. UYGULANACAK STANDART VE YÖNETMELİKLER")
              standart_giris = (
                  "Bu projenin tasarım ve uygulamasında seçilen ulusal ve uluslararası"
                  " standartlar ile yönetmelikler esas alınmıştır:"
              )
              doc.add_paragraph(standart_giris)
  
              secilen_standartlar = []
              if std_ts_825:
                secilen_standartlar.append("TS 825 - BİNALARDA ISI YALITIM KURALLARI")
              if std_yangin:
                secilen_standartlar.append(
                    '09 Eylül 2009 tarih ve 27344 numaralı sayısında yayımlanan " BİNALARIN'
                    ' YANGINDAN KORUNMASI HAKKINDA YÖNETMELİK"'
                )
              if std_bep_2008_2010:
                secilen_standartlar.append(
                    "5 Aralık 2008 tarih, 27075 sayılı resmi gazetede yayımlanan “BİNALARDA"
                    " ENERJİ PERFORMANSI YÖNETMELİĞİ” ve 1 Nisan 2010 tarih, 27539 sayılı"
                    " resmi gazetede yayımlanan “BİNALARDA ENERJİ PERFORMANSI YÖNETMELİĞİ”"
                )
              if std_ts_1258:
                secilen_standartlar.append("TS 1258 – TEMİZSU TESİSATI HESAP KURALLARI")
              if std_ts_826:
                secilen_standartlar.append(
                    "TS 826 – BİNALARDA PİSSU TESİSATI HESAPLAMA KURALLARI"
                )
              if std_ts_2164:
                secilen_standartlar.append(
                    "TS 2164 - KALORİFER TESİSATI PROJELENDİRME KURALLARI"
                )
              if std_ts_3419:
                secilen_standartlar.append(
                    "TS 3419 – HAVALANDIRMA VE İKLİMLENDİRME TESİSLERİ PROJELENDİRME"
                    " KURALLARI"
                )
              if std_ts_en_12056_2:
                secilen_standartlar.append(
                    "TS EN 12056-2 – CAZİBELİ DRENAJ SİSTEMLERİ -BİNA İÇİ- TASARIM VE"
                    " HESAPLAMA"
                )
              if std_ts_en_12845:
                secilen_standartlar.append(
                    "TS EN 12845 – SABİT YANGIN SÖNDÜRME SİSTEMLERİ – OTOMATİK SPRİNKLER"
                    " SİSTEMLERİ- TASARIM, MONTAJ VE BAKIM"
                )
              if std_mmo_84:
                secilen_standartlar.append(
                    "MMO KALORİFER TESİSATI PROJE HAZIRLAMA ESASLARI(Y.NO:84)"
                )
              if std_mmo_352_5:
                secilen_standartlar.append("MMO KALORİFER TESİSATI (Y.NO:352/5)")
              if std_mmo_122:
                secilen_standartlar.append(
                    "MMO SIHHİ TESİSAT PROJE HAZIRLAMA ESASLARI(Y.NO:122)"
                )
              if std_mmo_133:
                secilen_standartlar.append(
                    "MMO GAZ TESİSATI PROJE HAZIRLAMA ESASLARI(Y.NO:133)"
                )
              if std_mmo_155:
                secilen_standartlar.append("MMO KAZAN VE BACA(Y.NO:155)")
              if std_ashrae:
                secilen_standartlar.append("ASHRAE Standartları")
              if std_su:
                secilen_standartlar.append(
                    "İçmesuyu Temizleme ve Dağıtım Sistemleri Standartları"
                )
              if std_klima:
                secilen_standartlar.append(
                    "Klima ve Havalandırma Tesisatı Yönetmelikleri"
                )
              if std_tesisat:
                secilen_standartlar.append(
                    "Merkezi Isıtma ve Sıhhi Sıcak Su Sistemlerinde Isı Maliyetlerinin"
                    " Paylaştırılmasına İlişkin Yönetmelik"
                )
              if std_kanal:
                secilen_standartlar.append(
                    "Kanalizasyon Şebekesi Olmayan Yerlerde Yapılacak Çukurlar"
                )
              if std_asansor:
                secilen_standartlar.append(
                    "Asansör Yönetmeliği ve İlgili Standartlar"
                )
              if std_deprem:
                secilen_standartlar.append(
                    "Türkiye Bina Deprem Yönetmeliği (Mekanik Ekipman Askı ve Destekleri)"
                )
              if std_akustik:
                secilen_standartlar.append(
                    "Binaların Gürültüye Karşı Korunması Yönetmeliği"
                )
              if std_isg:
                secilen_standartlar.append(
                    "İş Sağlığı ve Güvenliği Kanunu ve İlgili Yönetmelikler"
                )
  
              if ek_standartlar.strip():
                for ek in ek_standartlar.split("\n"):
                  if ek.strip():
                    secilen_standartlar.append(ek.strip())
  
              secilen_standartlar.sort()
  
              if secilen_standartlar:
                for std in secilen_standartlar:
                  doc.add_paragraph(std, style="List Bullet")
              else:
                doc.add_paragraph("Herhangi bir standart seçilmemiştir.", style="Italic")
  
      if bolum_3_aktif:
              # --- 3. MEKANİK TESİSAT PROJE KAPSAMI ---
              ana_baslik_ekle("3. MEKANİK TESİSAT PROJE KAPSAMI")
              doc.add_paragraph(
                  "Yapılarda aşağıdaki mekanik tesisat sistemleri uygulanacaktır."
              )
  
              secilen_kapsam = []
              if kapsam_isitma:
                secilen_kapsam.append("Isıtma tesisatı,")
              if kapsam_sogutma:
                secilen_kapsam.append("Soğutma tesisatı,")
              if kapsam_soguk_su:
                secilen_kapsam.append("Kullanma soğuk suyu tesisatı,")
              if kapsam_sicak_su:
                secilen_kapsam.append("Kullanma sıcak suyu tesisatı,")
              if kapsam_yangin_depo:
                secilen_kapsam.append("Yangın ve kullanma suyu depolaması ve dağıtımı,")
              if kapsam_atik_su:
                secilen_kapsam.append("Yapı içinde atık su tesisatı (Yapı çıkış rögarına),")
              if kapsam_yangin_dagitim:
                secilen_kapsam.append("Yangın suyu iç ve dış dağıtım sistemleri,")
              if kapsam_kazan_dairesi:
                secilen_kapsam.append(
                    "Merkezi ısıtma kazan dairesi ve tali teknik hacimler,"
                )
              if kapsam_havalandirma:
                secilen_kapsam.append("Havalandırma Tesisatı")
              if kapsam_basinc_hava:
                secilen_kapsam.append("Basınçlı hava tesisatı,")
              if kapsam_medikal_gaz:
                secilen_kapsam.append("Medikal gaz tesisatı")
              if kapsam_otomatik:
                secilen_kapsam.append("Otomatik kontrol sistemi kavramı tanımı,")
  
              if ek_kapsam.strip():
                for ekk in ek_kapsam.split("\n"):
                  if ekk.strip():
                    secilen_kapsam.append(ekk.strip())
  
              if secilen_kapsam:
                for k in secilen_kapsam:
                  doc.add_paragraph(k, style="List Bullet")
              else:
                doc.add_paragraph(
                    "Herhangi bir proje kapsam maddesi seçilmemiştir.", style="Italic"
                )
  
      if bolum_4_aktif:
              # --- 4. TESİSTE KULLANILACAK ISI İLETİM AKIŞKANLARI ---
              ana_baslik_ekle("4. TESİSTE KULLANILACAK ISI İLETİM AKIŞKANLARI")
              doc.add_paragraph(
                  "Tesisat sistemlerinde aşağıdaki ısı iletim akışkanları ve sıcaklık"
                  " rejimleri kullanılacaktır:"
              )
  
              akiskan_maddeleri = []
              if chk_kalorifer:
                akiskan_maddeleri.append(
                    f"Kalorifer tesisatında {rej_kalorifer} °C sıcak su."
                )
              if chk_kalorifer and st.session_state.get("akiskan_kalorifer_klima_gazi", True):
                akiskan_maddeleri.append(
                    "Kalorifer tesisatında Klima Gazı (R134A ve/veya R410A ve/veya R52)."
                )
              if chk_kalorifer and st.session_state.get("akiskan_kalorifer_elektrik", True):
                akiskan_maddeleri.append("Kalorifer tesisatında elektrik.")
              if chk_fco_ist:
                akiskan_maddeleri.append(
                    f"Fan-Coil ısıtma tesisatında {rej_fco_ist} °C sıcak su."
                )
              if chk_fco_sog:
                akiskan_maddeleri.append(
                    f"Fan-Coil Soğutma tesisatında {rej_fco_sog} °C soğuk su."
                )
              if chk_ks_ist:
                akiskan_maddeleri.append(
                    f"Klima santrali ısıtma tesisatında {rej_ks_ist} °C sıcak su."
                )
              if chk_ks_ist and st.session_state.get("akiskan_ks_ist_klima_gazi", True):
                akiskan_maddeleri.append(
                    "Klima santrali ısıtma tesisatında Klima Gazı (R134A ve/veya R410A ve/veya R52)."
                )
              if chk_ks_ist and st.session_state.get("akiskan_ks_ist_elektrik", True):
                akiskan_maddeleri.append("Klima santrali ısıtma tesisatında elektrik.")
              if chk_ks_sog:
                akiskan_maddeleri.append(
                    f"Klima santrali Soğutma tesisatında {rej_ks_sog} °C soğuk su."
                )
              if chk_ks_sog and st.session_state.get("akiskan_ks_sog_klima_gazi", True):
                akiskan_maddeleri.append(
                    "Klima santrali soğutma tesisatında Klima Gazı (R134A ve/veya R410A ve/veya R52)."
                )
              if chk_ks_sog and st.session_state.get("akiskan_ks_sog_elektrik", True):
                akiskan_maddeleri.append("Klima santrali soğutma tesisatında elektrik.")
              if chk_boyler:
                akiskan_maddeleri.append(
                    f"Boyler ısıtma tesisatında {rej_boyler} °C sıcak su."
                )
              if chk_boyler and st.session_state.get("akiskan_boyler_klima_gazi", True):
                akiskan_maddeleri.append(
                    "Boyler ısıtma tesisatında Klima Gazı (R134A ve/veya R410A ve/veya R52)."
                )
              if chk_boyler and st.session_state.get("akiskan_boyler_elektrik", True):
                akiskan_maddeleri.append("Boyler ısıtma tesisatında elektrik.")
              if chk_k_sicak:
                akiskan_maddeleri.append(
                    f"Kullanma sıcak suyunda {rej_k_sicak} °C sıcak su."
                )
              if chk_k_sicak and st.session_state.get("akiskan_k_sicak_klima_gazi", True):
                akiskan_maddeleri.append(
                    "Kullanma sıcak suyunda Klima Gazı (R134A ve/veya R410A ve/veya R52)."
                )
              if chk_k_sicak and st.session_state.get("akiskan_k_sicak_elektrik", True):
                akiskan_maddeleri.append("Kullanma sıcak suyunda elektrik.")
              if chk_doseme:
                akiskan_maddeleri.append(
                    f"Döşemeden ısıtma tesisatında {rej_doseme} °C sıcak su."
                )
              if chk_buhar:
                akiskan_maddeleri.append(f"Buhar tesisatında {rej_buhar} buhar.")
              if chk_kizgin:
                akiskan_maddeleri.append(
                    f"Kızgın su tesisatında {rej_kizgin} °C sıcak su."
                )
  
              if akiskan_maddeleri:
                for akiskan in akiskan_maddeleri:
                  doc.add_paragraph(akiskan, style="List Bullet")
              else:
                doc.add_paragraph(
                    "Herhangi bir ısı iletim akışkanı seçilmemiştir.", style="Italic"
                )
  
      if bolum_5_aktif:
              # --- 5. İKLİM, KONFOR ŞARTLARI VE TASARIM KRİTERLERİ ---
              ana_baslik_ekle("5. İKLİM, KONFOR ŞARTLARI VE TASARIM KRİTERLERİ")
              doc.add_heading("5.1 DIŞ HAVA TASARIM KRİTERLERİ", level=2)
              doc.add_paragraph(
                  f"Yapının inşa edileceği ''{secilen_il}'' için kabul edilen dış hava"
                  " koşulları aşağıdaki gibidir:"
              )
              doc.add_paragraph(
                  f"• KIŞ: {iklim_veri['kis_kt']} °C Kuru Termometre (KT) ,"
                  f" {iklim_veri['kis_yt']} °C Yaş Termometre (YT)"
              )
              doc.add_paragraph(
                  f"• YAZ: {iklim_veri['yaz_kt']} °C Kuru Termometre (KT) ,"
                  f" {iklim_veri['yaz_yt']} °C Yaş Termometre (YT)"
              )
              doc.add_paragraph(f"• Enlem: {iklim_veri['enlem']}")
              doc.add_paragraph(f"• Boylam: {iklim_veri['boylam']}")
              doc.add_paragraph(
                  f"• Deniz seviyesinden yüksekliği (Rakım): {iklim_veri['rakim']} m."
              )
              doc.add_paragraph(f"• Günlük Sıcaklık Farkı (GSF): {iklim_veri['gsf']} °C")
  
      if bolum_6_aktif:
        # --- 6. SIHHİ TESİSAT ---
        ana_baslik_ekle("6. SIHHİ TESİSAT")
        if bolum_61_aktif:
          doc.add_heading("6.1 SIHHİ TESİSAT ÖN BİLGİLER", level=2)
  
          sihhi_maddeler = []
          if sih_sec_1:
            sihhi_maddeler.append(
                "Bütün tesisin kullanma soğuk su ihtiyacı şehir şebekesinden"
                " sağlanacaktır."
            )
          if sih_sec_2:
            sihhi_maddeler.append(
                "Bütün tesisin kullanma soğuk su ihtiyacı kampüs içi su deposu dağıtım"
                " hattından sağlanacaktır."
            )
          if sih_sec_3:
            sihhi_maddeler.append(
                "Temiz su boru çapları yükleme birimine verilmiştir. 3/8” ’lik bir"
                " musluğun su verimi olan 0.25 lt/sn yükleme birimi olarak"
                " alınacaktır. Diğer bütün sarfiyatlar bu birime tamamlanacaktır."
            )
  
          if sih_sec_4 and sih_depo_konumlari:
            if len(sih_depo_konumlari) == 1:
              konum_str = sih_depo_konumlari[0].lower()
            elif len(sih_depo_konumlari) == 2:
              konum_str = (
                  f"{sih_depo_konumlari[0].lower()} ve"
                  f" {sih_depo_konumlari[1].lower()}"
              )
            else:
              ilkler = ", ".join([k.lower() for k in sih_depo_konumlari[:-1]])
              son = sih_depo_konumlari[-1].lower()
              konum_str = f"{ilkler} ve {son}"
  
            sihhi_maddeler.append(
                f"Bütün binanın kullanma soğuk su ihtiyacı {konum_str} soğuk"
                " su deposundan sağlanacaktır. Basıncın yetersizliği ve su"
                " kesilmelerine karşın depo hidrofor sistemi uygulanmıştır. TS 1258 ve"
                " ilgili standartlar esas alınacaktır."
            )
  
          if sih_sec_depo_tipi and sih_depo_tipleri:
            if len(sih_depo_tipleri) == 1:
              tip_str = sih_depo_tipleri[0].lower()
            elif len(sih_depo_tipleri) == 2:
              tip_str = (
                  f"{sih_depo_tipleri[0].lower()} ve {sih_depo_tipleri[1].lower()}"
              )
            else:
              ilkler = ", ".join([t.lower() for t in sih_depo_tipleri[:-1]])
              son = sih_depo_tipleri[-1].lower()
              tip_str = f"{ilkler} ve {son}"
  
            sihhi_maddeler.append(
                "Binada kullanım soğuk su depolaması için "
                f"{tip_str} tipinde su deposu kullanılmıştır."
            )
  
          if sih_sec_yagmur_depo_tipi and sih_yagmur_depo_tipleri:
            if len(sih_yagmur_depo_tipleri) == 1:
              yagmur_tip_str = sih_yagmur_depo_tipleri[0].lower()
            elif len(sih_yagmur_depo_tipleri) == 2:
              yagmur_tip_str = (
                  f"{sih_yagmur_depo_tipleri[0].lower()} ve "
                  f"{sih_yagmur_depo_tipleri[1].lower()}"
              )
            else:
              ilkler = ", ".join([t.lower() for t in sih_yagmur_depo_tipleri[:-1]])
              son = sih_yagmur_depo_tipleri[-1].lower()
              yagmur_tip_str = f"{ilkler} ve {son}"
  
            sihhi_maddeler.append(
                "Binada yağmur suyu depolaması için "
                f"{yagmur_tip_str} tipinde su deposu kullanılmıştır."
            )
  
          if sih_sec_5:
            sihhi_maddeler.append(
                "Binada kullanılacak sıhhi tesisat elemanları birinci sınıf beyaz"
                " vitrifiye seramik olacaktır."
            )
          if sih_sec_6:
            sihhi_maddeler.append(
                "Tesisatta kullanılacak malzemeler ekstra sınıf olacak ve mimari"
                " projede belirtilen yerlere techiz edilecektir."
            )
  
          if sih_sec_7 and sih_sicak_su_yontemleri:
            if len(sih_sicak_su_yontemleri) == 1:
              secilenler_str = sih_sicak_su_yontemleri[0].lower()
            elif len(sih_sicak_su_yontemleri) == 2:
              secilenler_str = (
                  f"{sih_sicak_su_yontemleri[0].lower()} ve"
                  f" {sih_sicak_su_yontemleri[1].lower()}"
              )
            else:
              ilkler = ", ".join([y.lower() for y in sih_sicak_su_yontemleri[:-1]])
              son = sih_sicak_su_yontemleri[-1].lower()
              secilenler_str = f"{ilkler} ve {son}"
  
            sihhi_maddeler.append(
                "Kullanma Sıcak suyu üretimi ısı merkezindeki "
                f"{secilenler_str} vasıtasıyla yapılacaktır."
            )
  
          if sih_sec_8:
            sihhi_maddeler.append(
                "Sıhhi tesisat işlerinde ana dağıtım boruları galvaniz çelik, mahal"
                " içi dağıtım boruları PPRC tipte seçilecektir."
            )
  
          if sih_sec_9:
            secilen_mahaller = [
                m.lower() for m in sih_yumusak_su_mahalleri if m != "Diğer"
            ]
            if sih_yumusak_su_diger.strip():
              secilen_mahaller.append(sih_yumusak_su_diger.strip().lower())
  
            if secilen_mahaller:
              if len(secilen_mahaller) == 1:
                mahal_str = secilen_mahaller[0]
              elif len(secilen_mahaller) == 2:
                mahal_str = f"{secilen_mahaller[0]} ve {secilen_mahaller[1]}"
              else:
                ilkler = ", ".join(secilen_mahaller[:-1])
                son = secilen_mahaller[-1]
                mahal_str = f"{ilkler} ve {son}"
  
              sihhi_maddeler.append(
                  f"{mahal_str.capitalize()} mahallerinde yumuşak su kullanılacaktır."
              )
  
          if sih_sec_10 and sih_sicak_su_isitma_sistemleri:
            if len(sih_sicak_su_isitma_sistemleri) == 1:
              isitma_str = sih_sicak_su_isitma_sistemleri[0].lower()
            elif len(sih_sicak_su_isitma_sistemleri) == 2:
              isitma_str = (
                  f"{sih_sicak_su_isitma_sistemleri[0].lower()} ve"
                  f" {sih_sicak_su_isitma_sistemleri[1].lower()}"
              )
            else:
              ilkler = ", ".join(
                  [s.lower() for s in sih_sicak_su_isitma_sistemleri[:-1]]
              )
              son = sih_sicak_su_isitma_sistemleri[-1].lower()
              isitma_str = f"{ilkler} ve {son}"
  
            sihhi_maddeler.append(
                f"Kullanım sıcak suyunun ısıtılması {isitma_str} vasıtasıyla"
                " yapılacaktır."
            )
  
          if sih_sec_12:
            sihhi_maddeler.append(
                "Yağmur suyu toplama yönetmeliğine göre 2 bin metrekareden büyük"
                " parsellerde inşa edilecek tüm binaların çatılarında toplanan yağmur"
                " sularının, bahçe sulama veya arıtılarak bina ihtiyacında kullanılmak"
                " üzere bahçe zemini altında bir depoda toplaması amacıyla 'yağmur"
                " suyu toplama sistemi' yapılması zorunluluğu getirildiği için yağmur"
                " hasadı tesisatı yapılmıştır."
            )
  
          if ek_sihhi_on_bilgi.strip():
            for es in ek_sihhi_on_bilgi.split("\n"):
              if es.strip():
                sihhi_maddeler.append(es.strip())
  
          for sm in sihhi_maddeler:
            doc.add_paragraph(sm, style="List Bullet")
  
          # --- 6.1.1 TEMİZ SU SARFİYAT YÜKLEME BİRİMLERİ VE ÇAP TAYİNİ ---
          doc.add_heading(
              "6.1.1 Temiz Su Sarfiyat Yükleme Birimleri ve Çap Tayini", level=2
          )
          doc.add_paragraph(
              "Sıhhi tesisat boru çaplarının tespitinde ve kullanım yerlerine ait"
              " yükleme birimleri ile debi değerlerinde aşağıdaki tablolar esas"
              " alınmıştır."
          )
  
          t1_data = [
              ("DN", "PLASTİK", "ÇELİK", "Yükleme Birimi"),
              ("15", "Ø20", '1/2"', "(0-3.0)"),
              ("20", "Ø25", '3/4"', "(3.0-8.0)"),
              ("25", "Ø32", '1"', "(8.0-20.0)"),
              ("32", "Ø40", '1 1/4"', "(20.0-35.0)"),
              ("40", "Ø50", '1 1/2"', "(35.0-50.0)"),
              ("50", "Ø63", '2"', "(50.0-144.0)"),
              ("65", "Ø75", '2 1/2"', "(144.0-368.0)"),
              ("80", "Ø90", '3"', "(368.0-1156.0)"),
              ("100", "Ø125", '4"', "(1156-4900)"),
              ("125", "-", '5"', "(4.900-14.400)"),
              ("150", "-", '6"', "(14.400-40.000)"),
              ("200", "-", '8"', "(40.000-484.000)"),
              ("250", "-", '10"', "(484.000-518.400)"),
              ("300", "-", '12"', "(518.400-1.440.000)"),
          ]
          t1 = doc.add_table(rows=len(t1_data), cols=4)
          t1.style = "Table Grid"
          for r_idx, row in enumerate(t1_data):
            for c_idx, val in enumerate(row):
              t1.cell(r_idx, c_idx).text = val
  
          doc.add_paragraph()
  
          # --- 6.2 PİS SU TESİSATI ---
        if bolum_62_aktif:
          doc.add_heading("6.2 PİS SU TESİSATI", level=2)
  
          pis_su_maddeleri = []
  
          if pissu_sec_1 and pis_su_konumlari and pis_su_gecisler:
            if len(pis_su_konumlari) == 1:
              konum_s = pis_su_konumlari[0].lower()
            else:
              konum_s = (
                  f"{', '.join([k.lower() for k in pis_su_konumlari[:-1]])} ve"
                  f" {pis_su_konumlari[-1].lower()}"
              )
  
            if len(pis_su_gecisler) == 1:
              gecis_s = pis_su_gecisler[0].lower()
            else:
              gecis_s = (
                  f"{', '.join([g.lower() for g in pis_su_gecisler[:-1]])} ve"
                  f" {pis_su_gecisler[-1].lower()}"
              )
  
            pis_su_maddeleri.append(
                f"Yapının atık suları binanın pik kolonlarla toplanarak {konum_s}"
                f" {gecis_s} rögarlara iletilecektir."
            )
  
          if pissu_sec_2:
            pis_su_maddeleri.append(
                "Pis su kolonları üzerinde gerekli yerlere temizleme kapakları"
                " yerleştirilmiştir."
            )
  
          if pissu_sec_3:
            pis_su_maddeleri.append(
                "Tüm teknik hacimlerde, su tahliyesi için ızgaralı kanallar"
                " yapılacaktır."
            )
  
          if pissu_sec_4:
            pis_su_maddeleri.append(
                "Atık su boruları sessiz PVC boru gibi son teknoloji ürünü borular"
                " kullanılacaktır."
            )
  
          if pissu_sec_5:
            pis_su_maddeleri.append(
                "Pis su boru çapları yükleme birimi yöntemine göre belirlenmiştir."
            )
  
          if pissu_sec_6:
            pis_su_maddeleri.append(
                "Pis su akar kotunun kurtarmayan katları bodrum katta pis su çukurunda"
                " toplanıp, pompa vasıtasıyla yol kotundaki rögara aktarılacaktır."
            )
  
          if pissu_sec_7:
            pis_su_maddeleri.append(
                "Pis su vaziyette de görüldüğü gibi rögarlar vasıtasıyla yoldan geçen"
                " pis su kanalına bağlanacaktır."
            )
  
          if ek_pissu_on_bilgi.strip():
            for ep in ek_pissu_on_bilgi.split("\n"):
              if ep.strip():
                pis_su_maddeleri.append(ep.strip())
  
          for psm in pis_su_maddeleri:
            doc.add_paragraph(psm, style="List Bullet")
  
          # --- 6.2.1 PİS SU SARFİYAT YÜKLEME BİRİMLERİ VE ÇAP TAYİNİ ---
          doc.add_heading("6.2.1 Pis Su Sarfiyat Yükleme Birimleri", level=2)
          doc.add_paragraph(
              "TS 826'ya göre pis su sarfiyat ve yükleme birimleri ile boru çapı"
              " tayinlerinde aşağıdaki tablolar esas alınmıştır."
          )
  
          doc.add_paragraph(
              "Tablo: TS 826'ya göre Pis Su Sarfiyat ve Yükleme Birimleri Cetveli"
          )
          t_pissu1 = doc.add_table(rows=len(pissu_t1_data), cols=2)
          t_pissu1.style = "Table Grid"
          for r_idx, row in enumerate(pissu_t1_data):
            for c_idx, val in enumerate(row):
              t_pissu1.cell(r_idx, c_idx).text = val
  
          doc.add_paragraph()
          doc.add_paragraph("Tablo: Yükleme Birimi ve Boru Çapı Esasları")
          t_pissu2 = doc.add_table(rows=len(pissu_t2_data), cols=3)
          t_pissu2.style = "Table Grid"
          for r_idx, row in enumerate(pissu_t2_data):
            for c_idx, val in enumerate(row):
              t_pissu2.cell(r_idx, c_idx).text = val
  
          doc.add_paragraph()
          doc.add_paragraph(
              "NOT: Lavabo yatay hatları Ø70, Lavabo inişleri Ø"
              " 50,her tuvalet çıkışı Ø100 olacaktır."
          )
  
          # --- 6.2.2 PİS SU TERFİ POMPALARI SEÇİM RAPORU ---
          if psp_parametreleri:
            doc.add_heading("6.2.2 PİS SU TERFİ POMPALARI SEÇİMİ", level=2)
  
            doc.add_paragraph(
                "Pis Su Terfi Pompası Genel Esasları ve Tasarım Kriterleri:"
            )
            terfi_maddeleri = []
            if terfi_sec_1:
              terfi_maddeleri.append(
                  "Kot kurtarmayan bodrum kat atık suları için paslanmaz gövdeli,"
                  " parçalayıcı bıçaklı pis su atık su terfi pompaları seçilmiştir."
              )
            if terfi_sec_2:
              terfi_maddeleri.append(
                  "Pompalar yedekli çalışacak şekilde otomasyona bağlanacaktır."
              )
            if terfi_sec_3:
              terfi_maddeleri.append(
                  "Terfi çukurunda sıvı seviye şalterleri (şamandıra) bulunacak, su"
                  " seviyesine göre pompalar otomatik devreye girip çıkacaktır."
              )
            if terfi_sec_4:
              terfi_maddeleri.append(
                  "Pompa basma hatlarında geri akışı önlemek için çekvalf ve bakım"
                  " kolaylığı için sürgülü/kelebek vana kullanılacaktır."
              )
  
            if ek_terfi_notu.strip():
              for etn in ek_terfi_notu.split("\n"):
                if etn.strip():
                  terfi_maddeleri.append(etn.strip())
  
            if terfi_maddeleri:
              for tm in terfi_maddeleri:
                doc.add_paragraph(tm, style="List Bullet")
  
            doc.add_paragraph(
                "Pis su terfi pompalarının çalışma noktaları; bina kullanım türü,"
                " armatür yükleme birimleri ve asıl pompa sayılarına göre ayrı ayrı"
                " hesaplanmıştır."
            )
  
            for idx, (psp, pp) in enumerate(psp_parametreleri.items(), start=1):
              doc.add_heading(f"6.2.2.{idx} {psp} TERFİ POMPASI SEÇİMİ", level=3)
  
              doc.add_paragraph(f"• Bina Kullanım Türü: {pp['bina_tipi']}")
              doc.add_paragraph(
                  "• Seçilen Armatür Adetleri ve Yükleme Birimleri (Tablo):"
              )
  
              arm_tablo = doc.add_table(rows=1, cols=4)
              arm_tablo.style = "Table Grid"
              arm_tablo.rows[0].cells[0].text = "Armatür Cinsi"
              arm_tablo.rows[0].cells[1].text = "Yükleme Birimi (Y.B.)"
              arm_tablo.rows[0].cells[2].text = "Adet"
              arm_tablo.rows[0].cells[3].text = "Toplam Çarpım (Y.B.)"
  
              for satirlik in pp["tablo_satirlari"]:
                cinsi, birim_yb, adet_sayisi, carpim_yb = satirlik
                row_cells = arm_tablo.add_row().cells
                row_cells[0].text = cinsi
                row_cells[1].text = str(birim_yb)
                row_cells[2].text = str(adet_sayisi)
                row_cells[3].text = str(carpim_yb)
  
              doc.add_paragraph(
                  f"• Toplam Yükleme Birimi (Y.B.) Toplamı = {pp['toplam_yb']} Y.B."
              )
  
              net_satir = (
                  f"• Toplam Sistem Debisi Q_toplam = k * √Y.B ="
                  f" {pp['k_katsayisi']} * √{pp['toplam_yb']} ="
                  f" {pp['net_q_m3h']:.2f} m³/h ({pp['net_q_lps']:.2f} L/s)"
              )
              doc.add_paragraph(net_satir)
  
              if pp["emniyet_katsayisi"] > 1.0:
                yuzde_str = pp["emniyet_etiket"].split(" ")[0]
                emniyet_satir = (
                    f"  (%{yuzde_str.replace('%','')} Emniyet Oranı Alınmıştır."
                    f" Emniyetli Toplam Debi = {pp['v_toplam']:.2f} m³/h"
                    f" [{pp['q_lps_toplam']:.2f} L/s])"
                )
                p_emn = doc.add_paragraph(emniyet_satir)
                p_emn.runs[0].font.italic = True
  
              doc.add_heading(f"-Seçilen Pompa: {psp}", level=4)
              doc.add_paragraph(
                  f"V           = {pp['v_tek']:.2f} m3/h - {pp['q_lps_tek']:.2f} L/s"
              )
              doc.add_paragraph(f"H           = {pp['h']:.2f} mSS")
              doc.add_paragraph(f"Güç         = {pp['guc']:.2f} kW")
              doc.add_paragraph(f"Adet        = {pp['adet_str']}")
              doc.add_paragraph(
                  f"Tip         = Dalgıç Tip, Parçalayıcı Bıçaklı, Kesme Düzenekli"
                  " Pis Su Terfi Pompası"
              )
              if poz_rapora_eklensin_mi:
                doc.add_paragraph(f"Cihaz Poz No: {pp['poz']}")
  
              curve = pp.get("pompa_curve", [])
              if curve:
                q_curve = [p[0] for p in curve]
                h_curve = [p[1] for p in curve]
                grafik_buf = pompa_grafigi_png(
                    q_curve, h_curve, pp["v_tek"], pp["h"],
                    pp.get("pompa_egrisi_basligi", "Pompa Performans Eğrisi"),
                    anonim=True,
                )
                doc.add_paragraph("Pompa Performans Eğrisi:")
                doc.add_picture(grafik_buf, width=Inches(6.2))
                doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
  
            # --- PİS SU POMPALARI GENEL ÇALIŞMA NOTU ---
            # Tüm pompa seçimleri rapora aktarıldıktan sonra yalnızca BİR KEZ eklenir.
            if psp_parametreleri:
              not_basligi = doc.add_paragraph()
              not_basligi.paragraph_format.space_before = Pt(8)
              not_basligi.paragraph_format.space_after = Pt(3)
              run = not_basligi.add_run(
                  "Pis su pompaları ilgili genel çalışma notu:"
              )
              run.bold = True
  
              doc.add_paragraph(
                  "İki pompalı terfi istasyonunda pompalardan birincisi, normal "
                  "tüketim zamanında çalışacak, ikinci pompa yedek. üç pompalı "
                  "terfi istasyonunda pompalardan birincisi ve ikincisi, normal "
                  "tüketim zamanında çalışacak, üçüncü pompa yedek konumunda "
                  "olacaktır. Pompaların yedeklemesi otomatik olarak münavebe ile "
                  "sağlanacaktır. Pompaların elektrik panosu bu işlevleri "
                  "sağlayacak şekilde imal ve monte edilecektir."
              )
  
          # --- 6.2.3 YAĞ AYIRICI SEÇİMLERİ ---
          if bolum_623_aktif:
            doc.add_heading("6.2.3 YAĞ AYIRICI SEÇİMLERİ", level=2)
            yag_rapor_maddeleri = []
            for i, madde in enumerate(yag_ayirici_maddeleri, start=1):
              if i <= len(yag_ayirici_secimler) and yag_ayirici_secimler[i - 1]:
                yag_rapor_maddeleri.append(madde)
  
            if ek_yag_ayirici_notu.strip():
              for _not in ek_yag_ayirici_notu.split("\n"):
                if _not.strip():
                  yag_rapor_maddeleri.append(_not.strip())
  
            if yag_rapor_maddeleri:
              _genel_esas_p = doc.add_paragraph()
              _genel_esas_r = _genel_esas_p.add_run("Yağ Ayırıcı Genel Esasları")
              _genel_esas_r.bold = True
              _genel_esas_r.italic = True
              _genel_esas_r.font.size = Pt(12)
              _genel_esas_r.font.color.rgb = RGBColor(68, 114, 196)
              for yam in yag_rapor_maddeleri:
                doc.add_paragraph(yam, style="List Bullet")
  
            # Excel'deki her YA sayfası için bağımsız hesap raporu.
            for _ya_index, (_ya, _hesap) in enumerate(yag_ayirici_hesaplari.items(), start=1):
              doc.add_heading(f"6.2.3.{_ya_index} {_ya} YAĞ AYIRICISI KAPASİTE HESAPLARI:", level=3)
              doc.add_paragraph("Hesap yöntemi: EN 1825-2 standardına göre cihaz sayısına bağlı eşzamanlılık yöntemi.")
  
              # Eşzamanlılık faktörlerini Excel şablonundaki gibi ayrı ayrı göster.
              # Kullanılan adet hangi kademeye denk geliyorsa o Zi hücresi sarı vurgulanır.
              _tab = doc.add_table(rows=1, cols=10)
              _tab.style = "Table Grid"
              _hdr = _tab.rows[0].cells
              _basliklar = [
                  "Ekipman", "Adet n", "qi [L/s]", "n × qi",
                  "Zi – 1 adet", "Zi – 2 adet", "Zi – 3 adet",
                  "Zi – 4 adet", "Zi – 5+ adet", "Pis su debisi [L/s]"
              ]
              for _cell, _baslik in zip(_hdr, _basliklar):
                _cell.text = _baslik
  
              for _satir in _hesap["satirlar"]:
                _cells = _tab.add_row().cells
                _cells[0].text = _satir["ekipman"]
                _cells[1].text = str(_satir["adet"])
                _cells[2].text = f"{_satir['qi']:.2f}"
                _cells[3].text = f"{_satir['n_x_qi']:.2f}"
  
                # Excel'deki Zi(n) değerleri: 1/2/3/4/5+ adet.
                _zi_tip = next((e[2] for e in YAG_AYIRICI_EKIPMANLARI if e[0] == _satir["ekipman"]), "normal")
                _zi_degerleri = [
                    _yag_ayirici_zi(1, _zi_tip),
                    _yag_ayirici_zi(2, _zi_tip),
                    _yag_ayirici_zi(3, _zi_tip),
                    _yag_ayirici_zi(4, _zi_tip),
                    _yag_ayirici_zi(5, _zi_tip),
                ]
                for _zi_index, _zi_deger in enumerate(_zi_degerleri):
                  _zi_cell = _cells[4 + _zi_index]
                  _zi_cell.text = f"{_zi_deger:.2f}"
                  # Adet 1,2,3,4 veya 5+ kademesinin aktif olanını sarı boya.
                  _adet = int(_satir["adet"])
                  _aktif_index = min(_adet, 5) - 1
                  if _aktif_index == _zi_index:
                    for _par in _zi_cell.paragraphs:
                      for _run in _par.runs:
                        _run.font.highlight_color = WD_COLOR_INDEX.YELLOW
  
                _cells[9].text = f"{_satir['pis_su_debisi']:.2f}"
  
              _p = doc.add_paragraph()
              _r = _p.add_run(f"TOPLAM Qs = { _hesap['qs']:.2f} L/s")
              _r.bold = True
  
              # Faktörlerin seçilme nedeni raporda açıkça gösterilir.
              # Açıklamalar, YAĞ AYIRICI HESABI.xlsx şablonundaki faktör
              # eşiklerine göre oluşturulur.
              _fd_deger = _hesap["fd"]
              if abs(_fd_deger - 1.0) < 1e-9:
                  _fd_aciklama = "Yağ yoğunluğu ≤ 0.94 g/cm³ olduğu için fd = 1.00 seçilmiştir."
              else:
                  _fd_aciklama = "Yağ yoğunluğu > 0.94 g/cm³ olduğu için fd = 1.30 seçilmiştir."
  
              _ft_deger = _hesap["ft"]
              if abs(_ft_deger - 1.0) < 1e-9:
                  _ft_aciklama = "Su sıcaklığı ≤ 60 °C olduğu için ft = 1.00 seçilmiştir."
              else:
                  _ft_aciklama = "Su sıcaklığı > 60 °C olduğu için ft = 1.30 seçilmiştir."
  
              _fr_deger = _hesap["fr"]
              if abs(_fr_deger - 1.0) < 1e-9:
                  _fr_aciklama = "Temizlik malzemesi kullanılmadığı için fr = 1.00 seçilmiştir."
              elif abs(_fr_deger - 1.3) < 1e-9:
                  _fr_aciklama = "Temizlik malzemesi kullanıldığı için fr = 1.30 seçilmiştir."
              else:
                  _fr_aciklama = "Hastane kullanımı için fr = 1.50 seçilmiştir."
  
              _p = doc.add_paragraph()
              _r = _p.add_run(f"Yoğunluk Faktörü (fd): {_fd_deger:.2f}")
              _r.bold = True
              _p.add_run(f" — {_fd_aciklama}")
  
              _p = doc.add_paragraph()
              _r = _p.add_run(f"Sıcaklık Faktörü (ft): {_ft_deger:.2f}")
              _r.bold = True
              _p.add_run(f" — {_ft_aciklama}")
  
              _p = doc.add_paragraph()
              _r = _p.add_run(f"Deterjan Faktörü (fr): {_fr_deger:.2f}")
              _r.bold = True
              _p.add_run(f" — {_fr_aciklama}")
  
              _p = doc.add_paragraph()
              _r = _p.add_run(
                  "NS (Nominal Kapasite) = Qs × fd × ft × fr = "
                  f"{_hesap['qs']:.2f} × { _hesap['fd']:.2f} × { _hesap['ft']:.2f} × { _hesap['fr']:.2f} "
                  f"= { _hesap['ns']:.2f} L/s"
              )
              _r.bold = True
  
              _p = doc.add_paragraph()
              _r = _p.add_run(
                  f"Seçilen yağ ayırıcı kapasitesi: {_hesap['secilen_kapasite']:.2f} L/s"
              )
              _r.bold = True
  
              if _hesap.get("poz_rapora_aktar") and _hesap.get("secilen_poz"):
                _p = doc.add_paragraph()
                _r = _p.add_run(f"Cihaz Poz No: {_hesap['secilen_poz']['poz']}")
                _r.bold = True
                doc.add_paragraph(f"Yağ Ayırıcı Özelliği: {_hesap['secilen_poz']['tanim']}")
  
          # --- 6.3 SIHHİ TESİSAT CİHAZ SEÇİMLERİ ---
        if bolum_63_aktif:
          doc.add_heading("6.3 SIHHİ TESİSAT CİHAZ SEÇİMLERİ", level=1)
          if bolum_631_aktif:
            doc.add_heading(_63_dinamik_baslik("rapor_bolum_631"), level=2)
            doc.add_heading("6.3.1.1 KULLANMA SUYU DEPOSU SEÇİMİ:", level=3)
            doc.add_heading("Genel Bilgiler", level=4)
  
            # Dinamik Depo Tipi Metni Oluşturma (6.1'deki seçime bağlı)
            if sih_sec_depo_tipi and sih_depo_tipleri:
              if len(sih_depo_tipleri) == 1:
                dinamik_tip_str = sih_depo_tipleri[0].lower()
              elif len(sih_depo_tipleri) == 2:
                dinamik_tip_str = (
                    f"{sih_depo_tipleri[0].lower()} ve {sih_depo_tipleri[1].lower()}"
                )
              else:
                ilkler = ", ".join([t.lower() for t in sih_depo_tipleri[:-1]])
                son = sih_depo_tipleri[-1].lower()
                dinamik_tip_str = f"{ilkler} ve {son}"
            else:
              dinamik_tip_str = "modüler su deposu"
  
            depo_maddeleri = []
  
            # Dinamik Cümle
            depo_maddeleri.append(
                "Binanın kullanma soğuk suyu ihtiyacının karşılanması ve kesintilere"
                f" karşı güvence altına alınması amacıyla {dinamik_tip_str}"
                " tasarlanmıştır."
            )
  
            if depo_sec_1:
              depo_maddeleri.append(
                  "Kullanma soğuk suyu deposu hacmi; binanın kullanım amacı, kullanıcı "
                  "sayısı, kişi başına günlük su tüketimi, kullanım sürekliliği ve ihtiyaç "
                  "duyulan su rezervi dikkate alınarak belirlenecektir. Depo kapasitesi, "
                  "binanın günlük su ihtiyacını karşılayacak ve işletme koşullarında yeterli "
                  "su rezervi sağlayacak şekilde tasarlanacaktır."
              )
            if depo_sec_2:
              depo_maddeleri.append(
                  "Su deposu içerisinde su kalitesinin korunması ve ölü hacim oluşumunun"
                  " önlenmesi için bölme perdeleri yer alacaktır."
              )
            if depo_sec_3:
              depo_maddeleri.append(
                  "Su deposunda taşma, deşarj, havalandırma boruları ile bakım ve temizlik"
                  " için adam geçiş kapağı (manhole) bulunacaktır."
              )
  
            if ek_depo_notu.strip():
              for ed in ek_depo_notu.split("\n"):
                if ed.strip():
                  depo_maddeleri.append(ed.strip())
  
            # Seçili depo notları Genel Bilgiler başlığı altında gösterilir.
            for dm in depo_maddeleri:
              doc.add_paragraph(dm, style="List Bullet")
  
            # Su ihtiyacı hesabı, seçili depo notlarından sonra ayrı alt başlık olarak verilir.
            doc.add_heading(
                f"6.3.{_63_dinamik_no("rapor_bolum_631")}.1 KULLANMA SUYU İHTİYACININ BELİRLENMESİ",
                level=3,
            )
            doc.add_heading("Su Tüketim Değerleri Tablosu", level=4)
            su_tuketim_word_tablosu = doc.add_table(rows=1, cols=3)
            su_tuketim_word_tablosu.style = "Table Grid"
            baslik_hucreleri = su_tuketim_word_tablosu.rows[0].cells
            baslik_hucreleri[0].text = "Kullanım amacı"
            baslik_hucreleri[1].text = "Birim"
            baslik_hucreleri[2].text = "Birim tüketim değeri"
            for kategori, (birim, deger) in su_tuketim_secenekleri.items():
                hucreler = su_tuketim_word_tablosu.add_row().cells
                hucreler[0].text = kategori
                hucreler[1].text = birim
                hucreler[2].text = f"{deger:g} L/{birim}/gün"
  
            doc.add_paragraph(
                "Not: Birim tüketim değerleri, kullanıcı tarafından yüklenen "
                "dokümanda belirtilen TS-1258 kaynaklı değerler esas alınarak "
                "uygulamaya aktarılmıştır."
            )
  
            doc.add_heading("Su İhtiyacı Hesabı", level=4)
            doc.add_paragraph(
                "Kullanım amacı / su tüketim kategorileri: "
                f"{su_tuketim_tipi}"
            )
            if su_hesap_detaylari:
                konut_raporu_mu = hesap_modu == "Konutlar"
                hastane_raporu_mu = hesap_modu == "Hastaneler"
                hesap_tablosu = doc.add_table(
                    rows=1,
                    cols=8 if konut_raporu_mu else (6 if hastane_raporu_mu else 5)
                )
                hesap_tablosu.style = "Table Grid"
                hesap_basliklari = hesap_tablosu.rows[0].cells
                if konut_raporu_mu:
                    basliklar = [
                        "Kategori", "Hane başına kişi", "Hane sayısı", "Toplam kişi",
                        "Birim", "Birim tüketimi", "Günlük ihtiyaç", "Açıklama"
                    ]
                elif hastane_raporu_mu:
                    basliklar = [
                        "CİHAZ", "Yatak sayısı", "Katsayı", "Toplam kişi sayısı",
                        "Tüketim [L/kişi-gün]", "Toplam [L/gün]"
                    ]
                else:
                    basliklar = ["Kategori", "Miktar", "Birim", "Birim tüketimi", "Günlük ihtiyaç"]
                for i, baslik in enumerate(basliklar):
                    hesap_basliklari[i].text = baslik
  
                for detay in su_hesap_detaylari:
                    hucreler = hesap_tablosu.add_row().cells
                    hucreler[0].text = detay["kategori"]
                    if konut_raporu_mu:
                        hucreler[1].text = f"{hane_kisi_sayisi:g}"
                        hucreler[2].text = f"{toplam_hane_sayisi:g}"
                        hucreler[3].text = f"{toplam_kisi_sayisi:g}"
                        hucreler[4].text = detay["birim"]
                        hucreler[5].text = f"{detay['birim_degeri']:g} L/{detay['birim']}/gün"
                        hucreler[6].text = f"{detay['ihtiyac_litre']:g} L/gün"
                        hucreler[7].text = f"{toplam_hane_sayisi:g} hane × {hane_kisi_sayisi:g} kişi"
                    elif hastane_raporu_mu:
                        hucreler[1].text = f"{detay['yatak_sayisi']:g}"
                        hucreler[2].text = f"{detay['katsayi']:g}"
                        hucreler[3].text = f"{detay['miktar']:g}"
                        hucreler[4].text = f"{detay['birim_degeri']:g} L/kişi-gün"
                        hucreler[5].text = f"{detay['ihtiyac_litre']:g} L/gün"
                    else:
                        hucreler[1].text = f"{detay['miktar']:g}"
                        hucreler[2].text = detay["birim"]
                        hucreler[3].text = f"{detay['birim_degeri']:g} L/{detay['birim']}/gün"
                        hucreler[4].text = f"{detay['ihtiyac_litre']:g} L/gün"
  
                if hastane_raporu_mu:
                    toplam_hucreler = hesap_tablosu.add_row().cells
                    toplam_hucreler[0].text = "GENEL TOPLAM"
                    toplam_hucreler[1].text = ""
                    toplam_hucreler[2].text = ""
                    toplam_hucreler[3].text = f"{sum(detay['miktar'] for detay in su_hesap_detaylari):g}"
                    toplam_hucreler[4].text = ""
                    toplam_hucreler[5].text = f"{su_gunluk_ihtiyac_litre:g} L/gün"
            else:
                doc.add_paragraph("Herhangi bir su tüketim kategorisi seçilmemiştir.")
            doc.add_paragraph(
                f"Günlük toplam su ihtiyacı: {su_gunluk_ihtiyac_litre:g} L/gün "
                f"({su_gunluk_ihtiyac_m3:g} m³/gün)"
            )
            doc.add_heading("Su Deposu Depolama Süresi ve Gerekli Hacim", level=4)
            doc.add_paragraph(f"Seçilen depolama süresi: {depo_sure_gun:g} gün")
            depo_hacmi_paragrafi = doc.add_paragraph()
            depo_hacmi_paragrafi.add_run(
                f'Yapının kullanım soğuk suyu ihtiyacını karşılamak için seçilen "{secilen_depo_tipi_metni}" hacmi: '
                if secilen_depo_tipi_metni
                else "Yapının kullanım soğuk suyu ihtiyacını karşılamak için seçilen su deposu hacmi: "
            )
            rapor_kapasite_m3 = otomatik_poz_kayitlari[0][1] if otomatik_poz_kayitlari else depo_gerekli_hacim_m3
            rapor_kapasite_litre = rapor_kapasite_m3 * 1000.0
            depo_hacmi_kalin = depo_hacmi_paragrafi.add_run(
                f"{rapor_kapasite_litre:g} L ({rapor_kapasite_m3:g} m³)"
            )
            depo_hacmi_kalin.bold = True
            depo_hacmi_paragrafi.add_run("'dir.")
            for run in depo_hacmi_paragrafi.runs:
                run.font.color.rgb = RGBColor(0, 0, 0)
            if poz_gosterilsin_mi and poz_numarasi:
                poz_paragrafi = doc.add_paragraph()
                poz_paragrafi.add_run("Cihaz Poz No: ")
                poz_kalin = poz_paragrafi.add_run(
                    f"{poz_numarasi}"
                )
                poz_kalin.bold = True
                for run in poz_paragrafi.runs:
                    run.font.color.rgb = RGBColor(0, 0, 0)
  
          # 6.3.1.2 Yağmur suyu deposu seçimi
          _yagmur_rapor = locals().get("yagmur_hesap", {}) or st.session_state.get("yagmur_hesap", {})
          _yagmur_aktif_rapor = bool(st.session_state.get("yagmur_suyu_aktif", False)) and bool(_yagmur_rapor)
          if _yagmur_aktif_rapor:
            doc.add_heading("6.3.1.2 YAĞMUR SUYU DEPOSU SEÇİMİ:", level=3)
            _yr = _yagmur_rapor
            doc.add_heading("• YAĞMUR SUYU TOPLAMA HESABI", level=4)
            doc.add_paragraph(f"Seçilen İl: {_yr.get('mgm_il', '')}")
            _yr_yontem = _yr.get("yagis_yontemi", "Günlük Toplam En Yüksek Yağış Miktarı")
            if _yr_yontem == "Günlük Toplam En Yüksek Yağış Miktarı":
                if _yr.get("mgm_yagis_mm") is not None:
                    doc.add_paragraph(
                        f"Tasarım yağış verisi: {_yr_yontem}. "
                        f"{_yr.get('mgm_il', '')} ili için P = {float(_yr.get('mgm_yagis_mm', 0) or 0):.1f} mm "
                        f"({_yr.get('mgm_yagis_tarih', '')})."
                    )
            elif _yr_yontem == "Ortalama Aylık Yağış Miktarı":
                doc.add_paragraph(
                    f"Tasarım yağış verisi: {_yr_yontem}. "
                    f"12 aylık ortalama yağış değerlerinin aritmetik ortalaması ile P = "
                    f"{float(_yr.get('mgm_ortalama_aylik_yagis', 0) or 0):.1f} mm alınmıştır."
                )
            else:
                doc.add_paragraph(
                    f"Tasarım yağış verisi: {_yr_yontem}. "
                    f"{_yr.get('mgm_en_yuksek_ay', '')} ayındaki en yüksek aylık ortalama yağış değeri "
                    f"P = {float(_yr.get('mgm_en_yuksek_ay_yagis', 0) or 0):.1f} mm alınmıştır."
                )
  
            # MGM meteorolojik verileri: RAPORDA YALNIZCA SEÇİLEN HESAP YÖNTEMİ GÖSTERİLİR.
            # Günlük seçildiyse yalnız günlük tablo; aylık yöntemlerden biri seçildiyse
            # yalnız seçilen aylık yöntem tablosu rapora eklenir.
            _secili_il_rapor = str(_yr.get("mgm_il", "")).strip()
            _mgm_gunluk = _yr.get("mgm_yagis_mm")
            _mgm_tarih = _yr.get("mgm_yagis_tarih", "")
            _mgm_aylik_rapor = _yr.get("mgm_aylik_yagis", {}) or {}
            _mgm_periyot = _yr.get("mgm_aylik_periyot", "") or ""
            _mgm_kaynak_url = (
                _yr.get("mgm_url", "")
                if _yr_yontem == "Günlük Toplam En Yüksek Yağış Miktarı"
                else _yr.get("mgm_aylik_url", "")
            )

            doc.add_heading("SEÇİLEN İL METEOROLOJİK VERİLERİ", level=5)

            if _yr_yontem == "Günlük Toplam En Yüksek Yağış Miktarı":
                _met_tbl = doc.add_table(rows=1, cols=3)
                _met_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                _met_tbl.autofit = True
                _mh = _met_tbl.rows[0].cells
                for _i, _baslik in enumerate(["İL", "GÜNLÜK TOPLAM EN YÜKSEK YAĞIŞ (mm)", "GERÇEKLEŞME TARİHİ"]):
                    _mh[_i].text = _baslik
                    _mh[_i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    _tcPr = _mh[_i]._tc.get_or_add_tcPr()
                    _shd = OxmlElement("w:shd")
                    _shd.set(qn("w:fill"), "D9E2F3")
                    _tcPr.append(_shd)
                    for _p in _mh[_i].paragraphs:
                        _p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for _r in _p.runs:
                            _r.bold = True
                            _r.font.size = Pt(8.5)
                _mc = _met_tbl.add_row().cells
                _mc[0].text = _secili_il_rapor or "-"
                _mc[1].text = f"{float(_mgm_gunluk):.1f}" if _mgm_gunluk is not None else "Veri alınamadı"
                _mc[2].text = _mgm_tarih or "-"
                for _cell in _mc:
                    _cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    for _p in _cell.paragraphs:
                        _p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for _r in _p.runs:
                            _r.font.size = Pt(8.5)

            elif _yr_yontem == "Ortalama Aylık Yağış Miktarı":
                _ay_tbl = doc.add_table(rows=1, cols=3)
                _ay_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                _ay_tbl.autofit = True
                _ay_hdr = _ay_tbl.rows[0].cells
                for _i, _baslik in enumerate(["İL", "AY", "AYLIK TOPLAM YAĞIŞ ORTALAMASI (mm)"]):
                    _ay_hdr[_i].text = _baslik
                    _ay_hdr[_i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    _tcPr = _ay_hdr[_i]._tc.get_or_add_tcPr()
                    _shd = OxmlElement("w:shd")
                    _shd.set(qn("w:fill"), "D9E2F3")
                    _tcPr.append(_shd)
                    for _p in _ay_hdr[_i].paragraphs:
                        _p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for _r in _p.runs:
                            _r.bold = True
                            _r.font.size = Pt(8.5)
                _aylar_sirali = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
                for _ay in _aylar_sirali:
                    if _ay not in _mgm_aylik_rapor:
                        continue
                    _c = _ay_tbl.add_row().cells
                    _c[0].text = _secili_il_rapor or "-"
                    _c[1].text = _ay
                    _c[2].text = f"{float(_mgm_aylik_rapor[_ay]):.1f}"
                    for _cell in _c:
                        _cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                        for _p in _cell.paragraphs:
                            _p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            for _r in _p.runs:
                                _r.font.size = Pt(8.5)
                doc.add_paragraph(
                    f"Ölçüm periyodu: {_mgm_periyot or 'MGM verisinde belirtilmemiş'}. "
                    f"12 aylık değerlerin aritmetik ortalaması: "
                    f"{float(_yr.get('mgm_ortalama_aylik_yagis', 0) or 0):.1f} mm."
                )

            else:  # En Yüksek Aylık Ortalama Yağış Miktarı
                _ay_tbl = doc.add_table(rows=1, cols=4)
                _ay_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                _ay_tbl.autofit = True
                _ay_hdr = _ay_tbl.rows[0].cells
                for _i, _baslik in enumerate(["İL", "AY", "AYLIK ORTALAMA YAĞIŞ (mm)", "DURUM"]):
                    _ay_hdr[_i].text = _baslik
                    _ay_hdr[_i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    _tcPr = _ay_hdr[_i]._tc.get_or_add_tcPr()
                    _shd = OxmlElement("w:shd")
                    _shd.set(qn("w:fill"), "D9E2F3")
                    _tcPr.append(_shd)
                    for _p in _ay_hdr[_i].paragraphs:
                        _p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for _r in _p.runs:
                            _r.bold = True
                            _r.font.size = Pt(8.5)
                _aylar_sirali = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]
                _en_ay = _yr.get("mgm_en_yuksek_ay", "")
                for _ay in _aylar_sirali:
                    if _ay not in _mgm_aylik_rapor:
                        continue
                    _c = _ay_tbl.add_row().cells
                    _c[0].text = _secili_il_rapor or "-"
                    _c[1].text = _ay
                    _c[2].text = f"{float(_mgm_aylik_rapor[_ay]):.1f}"
                    _c[3].text = "SEÇİLEN / EN YÜKSEK AY" if _ay == _en_ay else ""
                    for _cell in _c:
                        _cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                        for _p in _cell.paragraphs:
                            _p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            for _r in _p.runs:
                                _r.font.size = Pt(8.5)
                    if _ay == _en_ay:
                        for _cell in _c:
                            _tcPr = _cell._tc.get_or_add_tcPr()
                            _shd = OxmlElement("w:shd")
                            _shd.set(qn("w:fill"), "FFF2CC")
                            _tcPr.append(_shd)
                            for _p in _cell.paragraphs:
                                for _r in _p.runs:
                                    _r.bold = True
                doc.add_paragraph(
                    f"Ölçüm periyodu: {_mgm_periyot or 'MGM verisinde belirtilmemiş'}. "
                    f"Seçilen en yüksek aylık ortalama yağış: {_en_ay or '-'} = "
                    f"{float(_yr.get('mgm_en_yuksek_ay_yagis', 0) or 0):.1f} mm."
                )

            # Kaynak linki: raporu inceleyen kişi doğrudan kullanılan MGM sayfasına gidebilir.
            if _mgm_kaynak_url:
                _p_kaynak = doc.add_paragraph()
                _p_kaynak.add_run("Veri kaynağı: ")
                _part = _p_kaynak.part
                _rid = _part.relate_to(_mgm_kaynak_url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
                _hyperlink = OxmlElement("w:hyperlink")
                _hyperlink.set(qn("r:id"), _rid)
                _run = OxmlElement("w:r")
                _rPr = OxmlElement("w:rPr")
                _color = OxmlElement("w:color")
                _color.set(qn("w:val"), "0563C1")
                _rPr.append(_color)
                _u = OxmlElement("w:u")
                _u.set(qn("w:val"), "single")
                _rPr.append(_u)
                _run.append(_rPr)
                _text = OxmlElement("w:t")
                _text.text = "Meteoroloji Genel Müdürlüğü (MGM) – Resmi İklim İstatistikleri"
                _run.append(_text)
                _hyperlink.append(_run)
                _p_kaynak._p.append(_hyperlink)
            else:
                doc.add_paragraph(
                    "Veri kaynağı: Meteoroloji Genel Müdürlüğü (MGM), Resmi İklim İstatistikleri."
                )

            # Hesap girdileri ve yüzde parametreleri.
            _yr_A = float(_yr.get('cati_alani', 0) or 0)
            _yr_P = float(_yr.get('yagis', 0) or 0)
            _yr_C = float(_yr.get('akis_katsayisi', 0) or 0)
            _yr_sarnic_orani = float(_yr.get('sarnic_orani', 80) or 0)
            _yr_filtre_etkinlik = float(_yr.get('filtre_etkinlik', 90) or 0)
  
            # Hesap girdileri, MGM kaynak bilgisinin hemen altında gösterilir.
            doc.add_paragraph(
                f"Toplama alanı: A = {_yr_A:.2f} m²; "
                f"tasarım yağış yüksekliği: P = {_yr_P:.2f} mm; "
                f"akış katsayısı: C = {_yr_C:.2f}"
            )
  
            doc.add_paragraph(
                f"Sarnıca alınacak yağmur suyu oranı: %{_yr_sarnic_orani:.0f}; "
                f"filtre etkinlik katsayısı: %{_yr_filtre_etkinlik:.0f}."
            )
  
            # Ham yağış hacmi ve iki yüzde parametresi uygulanarak sarnıca alınacak hacim.
            _yr_ham_V = float(_yr.get('ham_toplanabilir_m3', _yr_A * _yr_P * _yr_C / 1000.0) or 0)
            _yr_V = float(_yr.get('toplanabilir_m3', _yr_ham_V * _yr_sarnic_orani / 100.0 * _yr_filtre_etkinlik / 100.0) or 0)
            doc.add_paragraph("Toplanabilir yağmur suyu ve sarnıca alınacak su hesabı:")
            doc.add_paragraph("V_ham = A × P × C / 1000")
            doc.add_paragraph(
                f"V_ham = {_yr_A:.2f} × {_yr_P:.2f} × {_yr_C:.2f} / 1000 = {_yr_ham_V:.2f} m³"
            )
            doc.add_paragraph(
                f"V_sarnıç = V_ham × %{_yr_sarnic_orani:.0f} × %{_yr_filtre_etkinlik:.0f}"
            )
            doc.add_paragraph(
                f"V_sarnıç = {_yr_ham_V:.2f} × %{_yr_sarnic_orani:.0f} × %{_yr_filtre_etkinlik:.0f} = {_yr_V:.2f} m³"
            )
  
            doc.add_heading("• YAĞMUR SUYU DEPOSU HACİM HESABI", level=4)
            doc.add_paragraph(
                f"Yağmur suyu deposu tipi: {_yr.get('yagmur_depo_tipi', sih_yagmur_depo_tipi)}"
            )
            doc.add_paragraph(
                f"Yıllık toplam yağış: {float(_yr.get('mgm_yillik_yagis_mm', 0) or 0):.2f} mm "
                "(MGM aylık ortalama yağışlarının toplamı)"
            )
            doc.add_paragraph(
                f"Yıllık toplanabilir yağış hacmi: {float(_yr.get('yillik_toplam_hacim_m3', 0) or 0):.2f} m³/yıl"
            )
            doc.add_paragraph(
                f"Depolanacak oran: %{float(_yr.get('depolama_orani', 6) or 0):.0f}"
            )
            doc.add_paragraph(
                "V_yıllık = A × P_yıllık × C / 1000"
            )
            doc.add_paragraph(
                f"V_yıllık = {float(_yr.get('cati_alani', 0) or 0):.2f} × "
                f"{float(_yr.get('mgm_yillik_yagis_mm', 0) or 0):.2f} × "
                f"{float(_yr.get('akis_katsayisi', 0) or 0):.2f} / 1000 = "
                f"{float(_yr.get('yillik_toplam_hacim_m3', 0) or 0):.2f} m³/yıl"
            )
            doc.add_paragraph(
                f"V_depo = V_yıllık × %{float(_yr.get('depolama_orani', 6) or 0):.0f} = "
                f"{float(_yr.get('yillik_toplam_hacim_m3', 0) or 0):.2f} × "
                f"%{float(_yr.get('depolama_orani', 6) or 0):.0f} = "
                f"{float(_yr.get('gerekli_depo', 0) or 0):.2f} m³"
            )
            doc.add_paragraph(f"Hesaplanan gerekli depo hacmi: {float(_yr.get('gerekli_depo', 0) or 0):.2f} m³")
            _rapor_secilen_depo = float(_yr.get('secilen_depo', 0) or 0)
            _rapor_depo_tipi = str(_yr.get('yagmur_depo_tipi', sih_yagmur_depo_tipi) or '').strip()
            if _rapor_depo_tipi:
                doc.add_paragraph(
                    f'Seçilen "{_rapor_depo_tipi}" depo hacmi (Emniyetle): {_rapor_secilen_depo:.2f} m³'
                )
            else:
                doc.add_paragraph(
                    f"Seçilen depo hacmi (Emniyetle): {_rapor_secilen_depo:.2f} m³"
                )
            _rapor_yagmur_depo_poz = str(_yr.get("yagmur_depo_poz", "") or "").strip()
            if _yr.get("yagmur_depo_poz_rapora_eklensin", True) and _rapor_yagmur_depo_poz:
                doc.add_paragraph(f"Cihaz Poz No: {_rapor_yagmur_depo_poz}")
  
            doc.add_heading("• YAĞMUR SUYU FİLTRESİ SEÇİMİ", level=4)
            doc.add_paragraph(f"Filtre tipi: {_yr.get('filtre_tipi', '')}")
            doc.add_paragraph(
                f"Yağmur suyu toplama alanı: {float(_yr.get('cati_alani', 0) or 0):.2f} m²"
            )
            doc.add_paragraph(
                f"Filtre adedi: {float(_yr.get('filtre_adet', 1) or 0):.0f} adet"
            )
            doc.add_paragraph(
                f"Filtre başına düşen toplama alanı: {float(_yr.get('filtre_basina_alan_m2', 0) or 0):.2f} m²"
            )
            doc.add_paragraph(
                f"Tek filtre kapasitesi: {float(_yr.get('filtre_kapasite_m2', 0) or 0):.0f} m²/adet"
            )
            doc.add_paragraph(
                f"Toplam filtre kapasitesi: {_yr.get('filtre_toplam_kapasite_m2', _yr.get('filtre_kapasite_m2', 0)):,.0f} m²"
            )
            doc.add_paragraph(
                f"Tek filtre maksimum debisi: {float(_yr.get('filtre_debisi_ls', 0) or 0):.0f} L/s; "
                f"toplam maksimum debi: {_yr.get('filtre_toplam_debisi_ls', _yr.get('filtre_debisi_ls', 0)):,.0f} L/s"
            )
            if _yr.get('filtre_poz_rapora_eklensin', True):
                doc.add_paragraph(
                    f"Cihaz Poz No: {_yr.get('filtre_poz', '')}"
                )
            if _yr.get('filtre_kapasite_yetersiz', False):
                doc.add_paragraph(
                    "UYARI: Seçilen filtre tipi için mevcut en büyük poz kapasitesi, "
                    "toplama alanını karşılamamaktadır."
                )
  
            doc.add_heading("• TAŞMA HATTI HESABI", level=4)
            _tasma_A = _yr.get('cati_alani', 0)
            _tasma_P = _yr.get('yagis', 0)
            _tasma_C = _yr.get('akis_katsayisi', 0)
            _tasma_Vham = _yr.get('ham_toplanabilir_m3', 0)
            _tasma_t = _yr.get('sure_dk', 0)
            _tasma_Q = _yr.get('debi_m3h', 0)
            _tasma_E = _yr.get('tasma_emniyet', 0)
            _tasma_Qson = _yr.get('tasma_debisi', 0)
            _tasma_DN = _yr.get('tasma_cap', 0)
            _tasma_Q_lps = _yr.get('tasma_Q_lps', _tasma_Qson / 3.6)
            _tasma_hesaplanan_Q_lps = _yr.get('tasma_hesaplanan_Q_lps', _tasma_Qson / 3.6)
            _tasma_tasarim_Q_lps = _yr.get('tasma_tasarim_Q_lps', _tasma_Q_lps)
            _tasma_tasarim_debisi_m3h = _yr.get('tasma_tasarim_debisi_m3h', _tasma_tasarim_Q_lps * 3.6)
            _tasma_debi_sinirlandi = _yr.get('tasma_debi_sinirlandi', False)
            _tasma_maks_tasarim_Q_lps = _yr.get('tasma_maks_tasarim_Q_lps', 200.0)
            _tasma_n = _yr.get('tasma_manning_n', 0.011)
            _tasma_malzeme = _yr.get('tasma_malzeme', 'PVC')
            _tasma_egim = _yr.get('tasma_egim_yuzde', 1.0)
            _tasma_max_hiz = _yr.get('tasma_max_hiz', 3.0)
            _tasma_kapasite = _yr.get('tasma_hidrolik_kapasite_lps', 0.0)
            _tasma_hiz = _yr.get('tasma_hidrolik_hiz_ms', 0.0)
            _tasma_uygun = _yr.get('tasma_hidrolik_uygun', False)
            _tasma_hat_adedi = int(_yr.get('tasma_hat_adedi', 1) or 1)
            _tasma_hat_Q_lps = float(_yr.get('tasma_hat_Q_lps', _tasma_tasarim_Q_lps / _tasma_hat_adedi) or 0)
            _tasma_toplam_kapasite_lps = float(_yr.get('tasma_toplam_kapasite_lps', _tasma_kapasite * _tasma_hat_adedi) or 0)
            _tasma_onerilen_hat_adedi = _yr.get('tasma_onerilen_hat_adedi')
            _tasma_oneri_cap = _yr.get('tasma_oneri_cap')
  
            doc.add_paragraph("Taşma hattı hesabında çatıdan oluşan ham yağmur suyu hacmi, tasarım yağış süresine dağıtılmış ve ardından emniyet katsayısı uygulanmıştır.")
            doc.add_paragraph("1. Ham yağmur suyu hacmi:")
            doc.add_paragraph("Vham = A × P × C / 1000")
            doc.add_paragraph(
                f"Vham = {_tasma_A:,.2f} m² × {_tasma_P:,.2f} mm × {_tasma_C:.2f} / 1000 = {_tasma_Vham:,.2f} m³"
            )
            doc.add_paragraph("2. Tasarım yağış debisi:")
            doc.add_paragraph("Qyağış = Vham / (t / 60)")
            doc.add_paragraph(
                f"Qyağış = {_tasma_Vham:,.2f} m³ / ({_tasma_t:,.2f} / 60) = {_tasma_Q:,.2f} m³/h"
            )
            doc.add_paragraph("3. Emniyet katsayısı uygulanmış taşma debisi:")
            doc.add_paragraph("Qtaşma = Qyağış × (1 + E / 100)")
            doc.add_paragraph(
                f"Qtaşma = {_tasma_Q:,.2f} × (1 + {_tasma_E:.2f} / 100) = {_tasma_Qson:,.2f} m³/h = {_tasma_hesaplanan_Q_lps:,.2f} L/s"
            )
            doc.add_paragraph(
                f"Proje tasarım kriteri: taşma hattı tasarım debisi maksimum {_tasma_maks_tasarim_Q_lps:,.0f} L/s olarak sınırlandırılmıştır."
            )
            doc.add_paragraph(
                f"Tasarım taşma debisi = min({_tasma_hesaplanan_Q_lps:,.2f}, {_tasma_maks_tasarim_Q_lps:,.0f}) = {_tasma_tasarim_Q_lps:,.2f} L/s = {_tasma_tasarim_debisi_m3h:,.2f} m³/h"
            )
            if _tasma_debi_sinirlandi:
                doc.add_paragraph(
                    "Not: Hesaplanan taşma debisi 200 L/s üst sınırını aştığı için hidrolik ön boyutlandırmada "
                    "tasarım debisi 200 L/s alınmıştır. Hesaplanan gerçek debi ayrıca yukarıda gösterilmiştir."
                )
            doc.add_paragraph(
                f"Taşma hattı adedi: {_tasma_hat_adedi} adet; her hatta düşen tasarım debisi = "
                f"{_tasma_tasarim_Q_lps:,.2f} / {_tasma_hat_adedi} = {_tasma_hat_Q_lps:,.2f} L/s"
            )
            if _tasma_onerilen_hat_adedi is not None:
                doc.add_paragraph(
                    f"DN250 sınırı altında tasarım debisini karşılayan önerilen minimum düzen: "
                    f"{int(_tasma_onerilen_hat_adedi)} hat × DN {int(_tasma_oneri_cap)}."
                )
            doc.add_paragraph("4. Taşma hattı hidrolik kontrolü (Manning yöntemi):")
            doc.add_paragraph(
                f"Boru malzemesi: {_tasma_malzeme}; Manning katsayısı n = {_tasma_n:.3f}; boru eğimi = %{_tasma_egim:.2f}; "
                f"izin verilen maksimum hız = {_tasma_max_hiz:.2f} m/s"
            )
            doc.add_paragraph("Q gerekli = Qtaşma / 3,6")
            doc.add_paragraph(
                f"Q gerekli = {_tasma_tasarim_debisi_m3h:,.2f} m³/h / 3,6 = {_tasma_hat_Q_lps:,.2f} L/s/hat = {_tasma_hat_Q_lps/1000.0:,.4f} m³/s/hat"
            )
            doc.add_paragraph("Manning formülü:")
            doc.add_paragraph("Q = (1/n) × A × R^(2/3) × S^(1/2)")
            _rep_secili_manning = next((x for x in _yr.get('tasma_hidrolik_tablo', []) if int(x.get('dn', 0)) == int(_tasma_DN)), None)
            if _rep_secili_manning:
                _rep_D = float(_rep_secili_manning.get('dn', 0)) / 1000.0
                _rep_A = float(_rep_secili_manning.get('alan_m2', 0.0))
                _rep_R = _rep_D / 4.0
                _rep_Qm3s = float(_rep_secili_manning.get('q_manning_lps', 0.0)) / 1000.0
                _rep_V = float(_rep_secili_manning.get('hiz_ms', 0.0))
                doc.add_paragraph(
                    f"D = {_rep_D:.3f} m; A = π × D² / 4 = π × {_rep_D:.3f}² / 4 = {_rep_A:.5f} m²; "
                    f"R = D / 4 = {_rep_D:.3f} / 4 = {_rep_R:.5f} m; S = {_tasma_egim/100:.4f}."
                )
                doc.add_paragraph(
                    f"Q = (1 / {_tasma_n:.3f}) × {_rep_A:.5f} × ({_rep_R:.5f})^(2/3) × "
                    f"({_tasma_egim/100:.4f})^(1/2) = {_rep_Qm3s:.5f} m³/s = {_rep_Qm3s*1000:.2f} L/s."
                )
                doc.add_paragraph(
                    f"V = Q / A = {_rep_Qm3s:.5f} / {_rep_A:.5f} = {_rep_V:.2f} m/s; "
                    f"kabul edilen maksimum hız = {_tasma_max_hiz:.2f} m/s."
                )
            doc.add_paragraph(
                f"Seçilen minimum taşma hattı: {_tasma_hat_adedi} hat × DN {_tasma_DN}; "
                f"tek hat tasarım kapasitesi = {_tasma_kapasite:,.2f} L/s; "
                f"toplam tasarım kapasitesi = {_tasma_toplam_kapasite_lps:,.2f} L/s; "
                f"Manning hızı = {_tasma_hiz:.2f} m/s"
            )
            # Hidrolik kontrol tablosu rapor bölümünde kullanılmadan önce alınmalıdır.
            # Aksi halde DN200/DN250 kapasite satırında değişken tanımsız kalır ve
            # rapor oluşturma işlemi NameError ile durur.
            _hidrolik_tablo = _yr.get('tasma_hidrolik_tablo', [])
            if _tasma_DN in (200, 250):
                _rep_secili = next((x for x in _hidrolik_tablo if int(x.get('dn', 0)) == int(_tasma_DN)), None)
                if _rep_secili and _rep_secili.get('q_hiz_lps') is not None:
                    doc.add_paragraph(
                        f"DN {_tasma_DN} için {_tasma_max_hiz:.2f} m/s tasarım hızına göre kapasite: "
                        f"Q = A × V = {_rep_secili.get('alan_m2', 0):.5f} × {_tasma_max_hiz:.2f} "
                        f"= {_rep_secili.get('q_hiz_lps', 0):.2f} L/s."
                    )
            doc.add_paragraph(
                f"Hidrolik kontrol sonucu: {'UYGUN' if _tasma_uygun else 'YETERSİZ'}"
            )
            # TAŞMA HATTI HİDROLİK KONTROL TABLOSU
            # Kullanıcı tarafından onaylanan sabit referans değerleri raporda
            # metin/paragraf yerine gerçek Word tablosu olarak gösterilir.
            _tasma_rapor_tablo = [
                ("DN 50", "0.96", "0.96", "0.49", "YETERSİZ"),
                ("DN 65", "1.94", "1.94", "0.58", "YETERSİZ"),
                ("DN 80", "3.37", "3.37", "0.67", "YETERSİZ"),
                ("DN 100", "6.10", "6.10", "0.78", "YETERSİZ"),
                ("DN 125", "11.07", "11.07", "0.90", "YETERSİZ"),
                ("DN 150", "18.00", "18.00", "1.02", "YETERSİZ"),
                ("DN 200", "94.25", "38.76", "1.23", "YETERSİZ"),
                ("DN 250", "147.26", "70.28", "1.43", "YETERSİZ"),
            ]
            doc.add_paragraph("Kontrol edilen çaplar:")
            _tasma_tbl = doc.add_table(rows=1, cols=5)
            _tasma_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            _tasma_tbl.autofit = True
            _hdr = _tasma_tbl.rows[0].cells
            for _i, _baslik in enumerate([
                "BORU ÇAPI", "TASARIM KAPASİTESİ (L/s)",
                "MANNING KAPASİTESİ (L/s)", "MANNING HIZI (m/s)", "SONUÇ"
            ]):
                _hdr[_i].text = _baslik
                _hdr[_i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                _tcPr = _hdr[_i]._tc.get_or_add_tcPr()
                _shd = OxmlElement("w:shd")
                _shd.set(qn("w:fill"), "D9E2F3")
                _tcPr.append(_shd)
                for _p in _hdr[_i].paragraphs:
                    _p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for _r in _p.runs:
                        _r.bold = True
                        _r.font.size = Pt(8.5)
            for _satir in _tasma_rapor_tablo:
                _cells = _tasma_tbl.add_row().cells
                for _i, _deger in enumerate(_satir):
                    _cells[_i].text = _deger
                    _cells[_i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                    for _p in _cells[_i].paragraphs:
                        _p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for _r in _p.runs:
                            _r.font.size = Pt(8.5)
            doc.add_paragraph(
                "Not: Bu kontrol, taşma hattını cazibeli ve tam dolu dairesel boru kabulüyle Manning kapasitesi üzerinden ön boyutlandırır. "
                "Son proje kontrolünde gerçek kotlar, çıkış koşulu ve akış rejimi ayrıca doğrulanmalıdır."
            )
  
            doc.add_heading("• TAŞKAN SİFONU / KOKU KAPANI SEÇİMİ", level=4)
            doc.add_paragraph(
                "Taşkan sifonu / koku kapanı kullanılacaktır." if _yr.get("sifon") else
                "Taşkan sifonu / koku kapanı öngörülmemiştir."
            )
            if _yr.get("sifon"):
                _sifon_poz = str(_yr.get("tasma_sifonu_poz", "") or "").strip()
                _sifon_dn = int(_yr.get("tasma_sifonu_dn", 0) or 0)
                _sifon_tanim = str(_yr.get("tasma_sifonu_tanim", "") or "").strip()
                _sifon_ozellik = str(_yr.get("tasma_sifonu_ozellik", "") or "").strip()
                _sifon_adedi = int(_yr.get("tasma_sifonu_adedi", _tasma_hat_adedi) or _tasma_hat_adedi)
                doc.add_paragraph(
                    f"Hidrolik hesapta kullanılan toplam tasarım taşma debisi: {_tasma_tasarim_Q_lps:,.2f} L/s "
                    f"(üst sınır {_tasma_maks_tasarim_Q_lps:,.0f} L/s)."
                )
                doc.add_paragraph(
                    f"Taşma hattı düzeni: {_tasma_hat_adedi} paralel hat; her hat için tasarım debisi = "
                    f"{_tasma_hat_Q_lps:,.2f} L/s."
                )
                doc.add_paragraph(
                    f"Hidrolik hesap sonucu her hat için gerekli minimum taşma hattı: DN {_tasma_DN}."
                )
                if _sifon_tanim:
                    doc.add_paragraph(f"Seçilen Taşkan Sifonu: {_sifon_adedi} adet × {_sifon_tanim}")
                if _sifon_ozellik:
                    doc.add_paragraph(f"Taşkan Sifonu Özelliği: {_sifon_ozellik}")
                if _yr.get("tasma_sifonu_poz_rapora_eklensin") and _sifon_poz:
                    doc.add_paragraph(f"Taşkan Sifonu Cihaz Poz No: {_sifon_poz}")
                elif _sifon_poz:
                    doc.add_paragraph("Taşkan Sifonu Cihaz Poz No rapora eklenmemiştir.")
            if _yr.get("kanal_baglanti"):
                doc.add_paragraph("Taşma hattı kanalizasyona bağlanacaktır; geri tepme koruması sağlanacaktır.")
            else:
                doc.add_paragraph("Taşma hattı kanalizasyona bağlanmayacaktır.")
            if _yr.get("geri_tepme"):
                doc.add_paragraph("Geri tepme önleyici düzenek öngörülmüştür.")
  
            doc.add_heading("• AKIŞ DÜZENLEYİCİ (CAZİBE YAVAŞLATICI / SAKİNLEŞTİRİCİ GİRİŞ) SEÇİMİ", level=4)
            if _yr.get("sakin_giris"):
                doc.add_paragraph("Akış düzenleyici (cazibe yavaşlatıcı / sakinleştirici giriş) kullanılacaktır.")
                doc.add_paragraph(f"Malzeme / Özellik: {_yr.get('sakin_giris_malzeme_ozellik', '')}")
                doc.add_paragraph(f"Fonksiyonu: {_yr.get('sakin_giris_fonksiyonu', '')}")
                if _yr.get("sakin_giris_poz_rapora_eklensin"):
                    doc.add_paragraph(f"Cihaz Poz No: {_yr.get('sakin_giris_poz', '25.181.5300')}")
            else:
                doc.add_paragraph("Akış düzenleyici (cazibe yavaşlatıcı / sakinleştirici giriş) öngörülmemiştir.")
  
            doc.add_heading("• HAVALANDIRMA VE HAŞERE KORUMASI", level=4)
            doc.add_paragraph(
                "Depo havalandırması yapılacaktır." if _yr.get("havalandirma") else
                "Depo havalandırması ayrıca belirtilmemiştir."
            )
            doc.add_paragraph(
                "Havalandırma açıklıkları haşere girişine karşı korunacaktır." if _yr.get("hasere") else
                "Havalandırma açıklıkları için ayrıca haşere koruması belirtilmemiştir."
            )
  
            doc.add_paragraph(
                "Not: Yağmur suyu pompası bu bölümde seçilmemiştir. Gerekli pompa/hidrofor seçimi "
                "ilgili hidrofor-pompa seçim modülünde yapılacaktır."
            )
  
          # 6.3.2 başlığı, 6.3.1 bölümünün tamamından sonra eklenir.
  
          # 6.3.2 başlığı, 6.3.1 bölümünün tamamından sonra eklenir.
          if bolum_632_aktif:
            doc.add_heading(_63_dinamik_baslik("rapor_bolum_632"), level=2)
  
            genel_bilgiler_basligi = doc.add_paragraph()
            genel_bilgiler_run = genel_bilgiler_basligi.add_run(
                "• Genel Bilgiler ve Hidrofor Seçim Esasları"
            )
            genel_bilgiler_run.bold = False
            genel_bilgiler_run.italic = True
            genel_bilgiler_run.font.size = Pt(12)
            genel_bilgiler_run.font.color.rgb = RGBColor(68, 114, 196)
  
            hidrofor_genel_secimler_rapor = locals().get(
                "hidrofor_genel_secimler", [True] * 15
            )
            hidrofor_genel_maddeleri_rapor = locals().get(
                "hidrofor_genel_maddeleri", []
            )
            for secili, madde in zip(
                hidrofor_genel_secimler_rapor, hidrofor_genel_maddeleri_rapor
            ):
                if secili:
                    doc.add_paragraph(madde, style="List Bullet")
  
            # Yalnızca seçilen hidroforlar, boşluk bırakmadan sıralanır.
            for hesap in locals().get("hidrofor_hesaplari", []):
                i = hesap["index"]
                ad = hesap["baslik"]
                doc.add_heading(f"6.3.{_63_dinamik_no("rapor_bolum_632")}.{i} {ad}", level=3)
  
                    # Alt başlık: Genel Bilgiler başlığı ile aynı görünüm
                if hesap.get("hesaplama_aktif", True):
                  hidrofor_hesap_basligi = doc.add_paragraph()
                  hidrofor_hesap_basligi.paragraph_format.space_before = Pt(4)
                  hidrofor_hesap_basligi.paragraph_format.space_after = Pt(4)
                  hidrofor_hesap_run = hidrofor_hesap_basligi.add_run(
                      "• Hidrofor Hesaplamaları"
                  )
                  hidrofor_hesap_run.bold = False
                  hidrofor_hesap_run.italic = True
                  hidrofor_hesap_run.font.name = "Arial"
                  hidrofor_hesap_run.font.size = Pt(12)
                  hidrofor_hesap_run.font.color.rgb = RGBColor(68, 114, 196)
                  doc.add_paragraph(
                      f"Toplam yükleme birimi: Z = {hesap['toplam_yb']:.0f} YB"
                  )
                  doc.add_paragraph(
                      "Saatlik maksimum su tüketimi: Vm = 3600 × (0,25 × √Z)"
                  )
                  doc.add_paragraph(
                      f"Vm = 3600 × (0,25 × √{hesap['toplam_yb']:.0f}) = "
                      f"{hesap['vm_lph']:.0f} L/h = {hesap['vm_m3h']:.2f} m³/h"
                  )
                  doc.add_paragraph(
                      f"Pompa debisi: Vp = {hesap['vm_m3h']:.2f} × "
                      f"(1 + %{hesap['emniyet_orani']:.0f}) = {hesap['vp_m3h']:.2f} m³/h"
                  )
                  doc.add_paragraph(
                      f"Asıl pompa adedi: {hesap['asil_pompa']} adet; "
                      f"bir pompa debisi: {hesap['vp_pompa_m3h']:.2f} m³/h"
                  )
  
                  doc.add_paragraph("İşletme basınçları:")
                  doc.add_paragraph(f"Kot Farkı: hp = {hesap['hp']:.0f} mSS")
                  doc.add_paragraph(f"Akma Basıncı: ha = {hesap['ha']:.0f} mSS")
                  doc.add_paragraph(f"Boru Kayıpları: hb = {hesap['hb']:.1f} mSS")
                  doc.add_paragraph(f"Sayaç Kayıpları: hc = {hesap['hc']:.0f} mSS")
                  doc.add_paragraph("İşletme alt basıncı: Pa = (hp + ha + hb+ hc )")
                  doc.add_paragraph(
                      f"İşletme alt basıncı: Pa = ( {hesap['hp']:.0f} + {hesap['ha']:.0f} + "
                      f"{hesap['hb']:.1f} + {hesap['hc']:.0f}) = {hesap['p_alt_mss']:.1f} mSS"
                  )
                  doc.add_paragraph(
                      f"İşletme alt basıncı: Pa = {hesap['p_alt_atu']:.1f} atü seçildi."
                  )
                  doc.add_paragraph(
                      f"İşletme üst basıncı: Pu = {hesap['p_ust_atu']:.1f} atü seçildi."
                  )
                if hesap.get("tank_hesabi_aktif", True):
                  rapor_hidrofor_alt_basligi_ekle(doc, "Hidrofor Tankı Hesabı")
                  doc.add_paragraph("VN : Hidrofor tankı nominal hacmi (m3)")
                  doc.add_paragraph("QP : Bir pompanın PALT basınçta verdiği max debi miktarı (m3 / h)")
                  doc.add_paragraph("S : Şalt sayısı (Motorun saatte devreye girip çıkma sayısı) 1/S")
                  doc.add_paragraph("- 2 veya 3 kW lık motor güçlerine kadar şalt sayısı 40'a kadar çıkabilir.")
                  doc.add_paragraph("- Büyük motorlarda şalt sayısı 20'ye çekildi.")
                  doc.add_paragraph(
                      "VN = 0,33 × QP × (PÜST + 1) / ((PÜST − PALT) × S)"
                  )
                  doc.add_paragraph(
                      f"VN = 0,33 × {hesap['vp_pompa_m3h']:.2f} × "
                      f"({hesap['p_ust_atu']:.2f} + 1) / "
                      f"(({hesap['p_ust_atu']:.2f} − {hesap['p_alt_atu']:.2f}) × {hesap['schalt']:.0f}) = "
                      f"{hesap['vn_m3']:.3f} m³ = {hesap['vn_m3']*1000:.0f} L"
                  )
                  doc.add_paragraph(
                      f"Her tank için gerekli hacim: {hesap.get('tank_birim_gerekli_litre', 0):.0f} L"
                  )
                  doc.add_paragraph(
                      f"Seçilen tank: {hesap['tank_adedi']} × {hesap['tank_birim_litre']:.0f} L = "
                      f"{hesap['tank_toplam_litre']:.0f} L"
                  )
                  if hesap.get("tank_poz"):
                      doc.add_paragraph(f"Genleşme Tankı Cihaz Poz No: {hesap['tank_poz']}")
                if hesap.get("karakteristik_aktif", True):
                  rapor_hidrofor_alt_basligi_ekle(doc, "Hidroforun Karakteristikleri")
                  doc.add_paragraph(
                      f"Tank hacmi: Vt = {hesap['tank_adedi']} x {hesap['tank_birim_litre']:.0f} lt."
                  )
                  doc.add_paragraph(
                      f"Pompa debisi: Vp = {hesap['asil_pompa']} ad x {hesap['vp_pompa_m3h']:.0f} m3/h"
                  )
                  doc.add_paragraph(f"İşletme alt basıncı: H a = {hesap['p_alt_mss']:.0f} mSS")
                  doc.add_paragraph(f"İşletme üst basıncı: H ü = {hesap['p_ust_mss']:.0f} mSS")
                  doc.add_paragraph(
                      f"Pompa gücü: Np = {hesap['toplam_pompa']} ad x {hesap['guc']:.1f} KW."
                  )
                  tip_metni = hesap.get("poz_aciklama", "")
                  if not tip_metni or tip_metni.startswith("Birim Poziyat") or tip_metni.startswith("Seçilen debi"):
                      tip_metni = HIDROFOR_TIP_METINLERI.get(hesap['toplam_pompa'], "Hidrofor")
                  doc.add_paragraph(f"Tipi: {tip_metni}")
                  if hesap.get("poz_rapora_eklensin_mi", True):
                      if hesap.get("poz"):
                          doc.add_paragraph(f"Cihaz Poz No: {hesap['poz']}")
                      else:
                          doc.add_paragraph(
                              "Cihaz Poz No: Birim Poziyat verisi bu pompa adedi için henüz tanımlanmamıştır."
                          )
                if hesap.get("egrisi_aktif", True):
                  curve = hesap.get("pompa_curve", [])
                  if curve:
                      q_curve = [p[0] for p in curve]
                      h_curve = [p[1] for p in curve]
                      grafik_buf = pompa_grafigi_png(
                          q_curve, h_curve, hesap["vp_pompa_m3h"], hesap["h"],
                          hesap.get("pompa_egrisi_basligi", "Pompa Performans Eğrisi"),
                          anonim=True,
                      )
                      rapor_hidrofor_alt_basligi_ekle(doc, "Pompa Performans Eğrisi:")
                      doc.add_picture(grafik_buf, width=Inches(6.2))
                      doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
      # 6.3.3 Kullanma Sıcak Suyu İhtiyacı Hesapları
      if bolum_633_aktif:
          doc.add_heading(_63_dinamik_baslik("rapor_bolum_633"), level=2)
          if sicak_su_hesap_detaylari:
              yapi_tip_par = doc.add_paragraph()
              yapi_tip_run = yapi_tip_par.add_run(f"Yapı / kullanım tipi: {sicak_su_yapi_tipi}")
              yapi_tip_run.bold = True
              yapi_tip_run.font.color.rgb = RGBColor(0, 0, 0)
              t_sicak = doc.add_table(rows=1, cols=5)
              t_sicak.style = "Table Grid"
              basliklar = ["Kullanım yeri", "Standart aralığı [L]", "Hesapta kullanılan [L]", "Adet", "Toplam [L]"]
              for i, baslik in enumerate(basliklar):
                  t_sicak.rows[0].cells[i].text = baslik
              for detay in sicak_su_hesap_detaylari:
                  hucre = t_sicak.add_row().cells
                  hucre[0].text = detay["kullanim"]
                  hucre[1].text = str(detay["kaynak_aralik"])
                  hucre[2].text = f"{detay['birim_degeri']:.0f}"
                  hucre[3].text = f"{detay['miktar']:.0f}"
                  hucre[4].text = f"{detay['toplam_litre']:.0f}"
              toplam = t_sicak.add_row().cells
              toplam[0].text = "GENEL TOPLAM"
              toplam[4].text = f"{sicak_su_gunluk_toplam_litre:,.0f} L/gün".replace(",", ".")
  
              # Tablonun bir satır altında Ortalama Ani Sıcak Su İhtiyacı başlığı
              doc.add_paragraph("")
              ortalama_ani_baslik = doc.add_paragraph()
              run = ortalama_ani_baslik.add_run("Ortalama Ani Sıcak Su İhtiyacı:")
              run.bold = True
              run.font.color.rgb = RGBColor(0, 0, 0)
  
              faktor_par = doc.add_paragraph()
              faktor_par.add_run("Kullanma Eş Zaman Faktörü = ")
              run = faktor_par.add_run(f"{kullanma_es_faktoru:.2f}")
              run.bold = True
  
              faktor_par = doc.add_paragraph()
              faktor_par.add_run("Depolama Faktörü = ")
              run = faktor_par.add_run(f"{depolama_faktoru:.2f}")
              run.bold = True
  
              toplam_litre_fmt = str(int(round(sicak_su_gunluk_toplam_litre)))
              hesaplanan_fmt = str(int(round(hesaplanan_boyler_hacmi)))
              formula_par = doc.add_paragraph()
              formula_par.add_run(
                  f"V = {depolama_faktoru:.2f} × {kullanma_es_faktoru:.2f} × {toplam_litre_fmt} = "
              )
              run = formula_par.add_run(f"{hesaplanan_fmt} L")
              run.bold = True
  
              emniyet_par = doc.add_paragraph()
              emniyet_par.add_run("V = ")
              run = emniyet_par.add_run(f"{secilen_boyler_hacmi} L")
              run.bold = True
              emniyet_par.add_run(" (Emniyetle)")
              if es_zaman_faktoru is not None:
                  doc.add_paragraph(f"Excel eş zaman faktörü ({konut_sayisi} konut): {es_zaman_faktoru:.2f}")
  
              # Boyler / eşanjör ısıtma kapasite hesabı başlığı
              # Seçilen sisteme göre raporda da otomatik değişir.
              _rapor_hesap_tip = str(
                  st.session_state.get("boyler_secili_tip_v57", "TEK SERPANTİNLİ BOYLER")
              )
              _rapor_hesap_basligi = (
                  "PLAKALI EŞANJÖR ISITMA KAPASİTE HESABI:"
                  if _rapor_hesap_tip == "PLAKALI EŞANJÖR"
                  else "BOYLER ISITMA KAPASİTE HESABI:"
              )
              boyler_baslik = doc.add_paragraph()
              boyler_baslik_run = boyler_baslik.add_run(_rapor_hesap_basligi)
              boyler_baslik_run.bold = True
              boyler_baslik_run.font.color.rgb = RGBColor(0, 0, 0)
  
              doc.add_paragraph("Q = ms × c × Δts = mp × c × Δtp")
              doc.add_paragraph("Q : İletilmesi gereken toplam ısı miktarı. (kCal/h)")
              doc.add_paragraph("ms : Sekonder su debisi (lt/h)")
              doc.add_paragraph("mp : Primer su debisi (lt/h)")
              doc.add_paragraph("c : Suyun özgül ısısı. (°C) [1 kCal/kg.°C]")
              doc.add_paragraph("Δts : Sekonder devre giriş-çıkış suyu sıcaklık farkı. (°C)")
              doc.add_paragraph("Δtp : Primer devre giriş-çıkış suyu sıcaklık farkı. (°C)")
              doc.add_paragraph(
                  f"Q = {boyler_ms:.0f} lt/h × 1 kCal/kg.°C × "
                  f"({boyler_ts_cikis:.0f}-{boyler_ts_giris:.0f}) °C"
              )
              q_par = doc.add_paragraph()
              q_par.add_run(
                  f"Q = {boyler_q_kcal_h:.0f} kcal/h ≈ {int(boyler_q_kw)} kW"
              ).bold = True
  
              # Boyler / eşanjör seçimi
              # Kullanıcının istediği rapor formatı:
              # Q, primer/sekonder rejim, adet, tip, hacim, debi ve Cihaz Poz No.
              secili_tip = st.session_state.get(
                  "boyler_secili_tip_v57",
                  "TEK SERPANTİNLİ BOYLER",
              )
  
              # Rapor oluşturulurken de poz seçimini yeniden doğrula. Böylece
              # Streamlit oturumunda seçim sonucu henüz oluşmamış olsa bile
              # Cihaz Poz No rapora mutlaka aktarılır.
              boyler_secim_sonucu = st.session_state.get(
                  "boyler_secim_sonucu_v59",
                  None,
              )
  
              if secili_tip == "TEK SERPANTİNLİ BOYLER":
                  rapor_adet = max(1, int(st.session_state.get("boyler_adet_tek_serpantin_v59", 3)))
                  if isinstance(boyler_secim_sonucu, dict) and int(boyler_secim_sonucu.get("adet", 0)) == rapor_adet and boyler_secim_sonucu.get("poz"):
                      _rapor_poz_kaydi = boyler_secim_sonucu
                  else:
                      _rapor_poz_kaydi, _, _, _ = _boyler_poz_sec(secilen_boyler_hacmi, boyler_ms, rapor_adet)
                  rapor_poz = _rapor_poz_kaydi["poz"]
                  rapor_hacim = int(_rapor_poz_kaydi["hacim"])
                  rapor_debi = int(_rapor_poz_kaydi.get("debi", _rapor_poz_kaydi.get("debi_80_60", 0)))
                  # Tek serpantinli boylerin min./maks. debileri seçilen
                  # kapasite ve kullanım sıcak suyu rejimine göre rapora aktarılır.
                  _rapor_debi_rejimi = str(
                      _rapor_poz_kaydi.get(
                          "debi_rejimi",
                          st.session_state.get("boyler_debi_rejimi_tek_v101", "10/60 °C"),
                      )
                  )
                  if "debi_min" in _rapor_poz_kaydi and "debi_max" in _rapor_poz_kaydi:
                      rapor_min_debi = float(_rapor_poz_kaydi["debi_min"])
                      rapor_max_debi = float(_rapor_poz_kaydi["debi_max"])
                  else:
                      rapor_min_debi, rapor_max_debi = _boyler_debi_alanlari(
                          _rapor_poz_kaydi, _rapor_debi_rejimi
                      )
                  rapor_tip = (
                      "Tek Bakır Boru Serpantinli, Dik Tip, Gövdesi İzolasyonlu, "
                      "Elektrostatik Toz Boyalı ( TS EN 13445-3, TS EN 12897, TS 736 )"
                  )
                  rapor_gunes_satiri = False
                  rapor_alt_debi = rapor_ust_debi = 0
                  rapor_gunes_rejimi = ""
              elif secili_tip == "ÇİFT SERPANTİNLİ BOYLER":
                  rapor_adet = max(1, int(st.session_state.get("boyler_adet_cift_serpantin_v59", 3)))
                  _cift_kayit = st.session_state.get("boyler_cift_secim_sonucu_v66")
                  if not (isinstance(_cift_kayit, dict) and int(_cift_kayit.get("adet", 0)) == rapor_adet and _cift_kayit.get("poz")):
                      _cift_poz, _, _, _ = _cift_boyler_poz_sec(secilen_boyler_hacmi, boyler_ms, rapor_adet)
                      _cift_kayit = {"poz":_cift_poz["poz"], "hacim":_cift_poz["hacim"], "alt_debi":_cift_poz["alt_debi"], "ust_debi":_cift_poz["ust_debi"], "adet":rapor_adet, "gunes_rejimi":st.session_state.get("boyler_gunes_rejimi_v66", "60/40")}
                  rapor_poz = _cift_kayit["poz"]
                  rapor_hacim = int(_cift_kayit["hacim"])
                  rapor_debi = int(_cift_kayit["alt_debi"] + _cift_kayit["ust_debi"])
                  rapor_alt_debi = int(_cift_kayit["alt_debi"])
                  rapor_ust_debi = int(_cift_kayit["ust_debi"])
                  rapor_gunes_rejimi = str(
                      st.session_state.get(
                          "rej_gunes_ist_v68",
                          _cift_kayit.get("gunes_rejimi", "60/40"),
                      )
                  )
                  rapor_gunes_satiri = True
                  rapor_tip = (
                      "Çift Bakır Boru Serpantinli, Dik Tip, Gövdesi İzolasyonlu, "
                      "Elektrostatik Toz Boyalı ( TS EN 13445-3, TS EN 12897, TS 736 )"
                  )
              else:
                  rapor_adet = max(1, int(st.session_state.get("boyler_adet_plakali_esanjör_v59", 2)))
                  _plaka_kayit = st.session_state.get("plakali_esanjör_secim_sonucu_v75")
                  if not (isinstance(_plaka_kayit, dict) and _plaka_kayit.get("poz")):
                      _plaka_q_birim_rapor = float(boyler_q_kcal_h) / float(max(1, rapor_adet))
                      _plaka_poz_rapor = _plakali_esanjör_poz_sec(_plaka_q_birim_rapor)
                      _plaka_kayit = {
                          "poz": _plaka_poz_rapor["poz"],
                          "q_kcal_h": _plaka_poz_rapor["q_kcal_h"],
                          "q_kw": _plaka_poz_rapor["q_kcal_h"] * 0.001163,
                          "primer_dp_mss": _plaka_poz_rapor["primer_dp_mss"],
                          "sekonder_dp_mss": float(_plaka_poz_rapor["primer_dp_mss"]),
                          "calisma_adet": rapor_adet,
                          "yedek_adet": 1,
                          "adet": rapor_adet + 1,
                      }
                  rapor_poz = _plaka_kayit["poz"]
                  rapor_hacim = int(round(secilen_boyler_hacmi / rapor_adet))
                  rapor_debi = int(round(boyler_ms / rapor_adet))
                  rapor_tip = "Plakalı eşanjör"
                  rapor_gunes_satiri = False
                  rapor_alt_debi = rapor_ust_debi = 0
                  rapor_gunes_rejimi = ""
  
              # İstenen rapor formatı: etiket / iki nokta / değer şeklinde
              # üç sütunlu, sabit genişlikli ve hizalı tablo. Böylece etiket
              # uzunlukları değişse bile iki nokta üst üste ve değerler kaymaz.
              doc.add_paragraph("")
              boyler_rapor_baslik = doc.add_paragraph()
              boyler_rapor_baslik.paragraph_format.space_after = Pt(4)
              boyler_rapor_baslik_run = boyler_rapor_baslik.add_run(
                  "Kullanma Sıcak Suyu Boyleri:" if secili_tip != "PLAKALI EŞANJÖR" else ""
              )
              boyler_rapor_baslik_run.bold = True
              boyler_rapor_baslik_run.font.color.rgb = RGBColor(0, 0, 0)
              boyler_rapor_baslik_run.font.name = "Times New Roman"
              boyler_rapor_baslik_run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
              boyler_rapor_baslik_run.font.size = Pt(11)
              boyler_rapor_baslik_run.font.bold = True
              boyler_rapor_baslik_run.font.italic = False
              boyler_rapor_baslik_run.font.color.rgb = RGBColor(0, 0, 0)
  
              # Q BOYLER burada kullanıcı tarafından elle değiştirilmiş nihai tam sayıdır.
              # Rapor her zaman bu değeri kullanır; küsüratlı hesap ayrıca yukarıda gösterilir.
              if secili_tip == "PLAKALI EŞANJÖR":
                  _plaka_rapor = st.session_state.get("plakali_esanjör_secim_sonucu_v75", {})
                  _plaka_poz_rapor = _plaka_rapor.get("poz", rapor_poz)
                  # Rapor oluşturulurken çalışma adedi doğrudan kayıtlı seçimden
                  # alınır; böylece önceki oturumdan kalan/olmayan bir değişken
                  # nedeniyle NameError oluşmaz. Yedek eşanjör kapasite hesabına
                  # hiçbir zaman dahil edilmez.
                  _plaka_calisma_adet_rapor = max(
                      1,
                      int(_plaka_rapor.get("calisma_adet", rapor_adet - 1 if rapor_adet > 1 else rapor_adet))
                  )
                  _plaka_q_birim_rapor = float(boyler_q_kcal_h) / float(_plaka_calisma_adet_rapor)
                  _plaka_q_rapor = int(_plaka_rapor.get("q_kcal_h", round(_plaka_q_birim_rapor)))
                  _plaka_kw_rapor = _plaka_rapor.get("q_kw", _plaka_q_rapor * 0.001163)
                  _plaka_primer_dp = float(_plaka_rapor.get("primer_dp_mss", 4.0))
                  _plaka_sekonder_dp = _plaka_primer_dp
  
                  _akum_rapor = st.session_state.get("plakali_akumulasyon_secim_sonucu_v75", {})
                  _akum_katsayi_rapor = float(st.session_state.get("plakali_akumulasyon_katsayisi_v75", 1.0))
                  _akum_gerekli_rapor = float(_akum_rapor.get("gerekli_hacim", toplam_tuketim * _akum_katsayi_rapor))
                  _akum_hacim_rapor = int(_akum_rapor.get("hacim", 100))
                  _akum_adet_rapor = int(_akum_rapor.get("adet", 1))
                  _akum_toplam_rapor = int(_akum_rapor.get("toplam_hacim", _akum_adet_rapor * _akum_hacim_rapor))
                  _akum_tip_rapor = _akum_rapor.get("tip", AKUMULASYON_TANKI_TIP)
  
                  _plaka_calisma_adet_rapor = int(_plaka_rapor.get("calisma_adet", max(1, rapor_adet - 1)))
                  _plaka_yedek_adet_rapor = int(_plaka_rapor.get("yedek_adet", 1))
                  _plaka_toplam_adet_rapor = int(_plaka_rapor.get("adet", _plaka_calisma_adet_rapor + _plaka_yedek_adet_rapor))
  
                  # 1. ekipman: Akümülasyon tankı
                  # Önceki boş paragraf kaldırıldı; başlık Q hesabına daha yakın konumlanır.
                  akum_baslik = doc.add_paragraph()
                  akum_baslik_run = akum_baslik.add_run("SICAK SU AKÜMÜLASYON TANKI SEÇİMİ:")
                  akum_baslik_run.bold = True
                  akum_baslik_run.font.color.rgb = RGBColor(0, 0, 0)
                  akum_baslik_run.font.name = "Arial"
                  akum_baslik_run.font.size = Pt(11)
                  boyler_rapor_satirlari = [
                      ("Tank hacmi", f"{_akum_hacim_rapor} L (PN 10)"),
                      ("Adet", str(_akum_adet_rapor)),
                      ("Tip", _akum_tip_rapor),
                  ]
                  if bool(st.session_state.get("boyler_poz_rapora_eklensin_v72", True)):
                      boyler_rapor_satirlari.append(("Cihaz Poz No", _akum_rapor.get("poz", "")))
  
                  # 2. ekipman: Plakalı eşanjör
                  # Raporda ayrı, tam genişlikte bir seçim başlığı olarak gösterilir.
                  boyler_rapor_satirlari.extend([
                      ("__PLAKALI_ESANJOR_BASLIK__", ""),
                      ("Q", f"{_plaka_q_rapor:.0f} kcal/h ≈ {int(_plaka_kw_rapor)} kW (eşanjör başına)"),
                      ("Primer Devre", "80 / 60 °C sıcak su (Kazan)"),
                      ("Seconder Devre", "10 / 60 °C sıcak su"),
                      ("Primer Devre Basınç Kaybı", f"{_plaka_primer_dp:g} mSS"),
                      ("Seconder Devre Basınç Kaybı", f"{_plaka_sekonder_dp:g} mSS"),
                      ("Tip", "Plakalı eşanjör."),
                      ("Adet", f"{_plaka_toplam_adet_rapor} ({_plaka_yedek_adet_rapor} adet Yedek)"),
                  ])
                  if bool(st.session_state.get("boyler_poz_rapora_eklensin_v72", True)):
                      boyler_rapor_satirlari.append(("Cihaz Poz No", _plaka_poz_rapor))
              else:
                  boyler_rapor_satirlari = [
                      ("Q BOYLER", f"{int(boyler_q_kw)} kW"),
                      (
                          "Isıtıcı Akışkan (Kazan)",
                          f"{boyler_tp_giris:.0f}/{boyler_tp_cikis:.0f} ºC sıcak su (4,0 mSS, basınç kaybı) (Kabul)",
                      ),
                  ]
                  if rapor_gunes_satiri:
                      boyler_rapor_satirlari.append((
                          "Isıtıcı Akışkan (Güneş)",
                          f"{rapor_gunes_rejimi.replace('/', '/')} ºC sıcak su (4,0 mSS, basınç kaybı) (Kabul)",
                      ))
                  boyler_rapor_satirlari.extend([
                      ("Isıtılan Akışkan", f"{boyler_ts_cikis:.0f}/{boyler_ts_giris:.0f} ºC sıcak su (4,0 mSS, basınç kaybı) (Kabul)"),
                      ("Adet", str(rapor_adet)),
                      ("Tip", rapor_tip),
                      ("Boyler hacmi", f"{rapor_hacim} lt"),
                  ])
                  if rapor_gunes_satiri:
                      # Çift serpantinli boylerde iki serpantin debisi ayrı ayrı rapora aktarılır.
                      boyler_rapor_satirlari.extend([
                          ("Alt serpantin debisi", f"{rapor_alt_debi} lt/h"),
                          ("Üst serpantin debisi", f"{rapor_ust_debi} lt/h"),
                      ])
                  else:
                      # Tek serpantinli boylerde seçilen kapasiteye ait
                      # minimum ve maksimum debi ayrı sonuç satırlarında gösterilir.
                      boyler_rapor_satirlari.extend([
                          ("Minimum Boyler Debisi", f"{rapor_min_debi:.0f} lt/h"),
                          ("Maksimum Boyler Debisi", f"{rapor_max_debi:.0f} lt/h"),
                      ])
                  if bool(st.session_state.get("boyler_poz_rapora_eklensin_v72", True)):
                      boyler_rapor_satirlari.append(("Cihaz Poz No", rapor_poz))
  
              # Word tablosu kullanıyoruz; kenarlıkları kaldırarak düz metin
              # görünümü korunur, ancak üç kolon sayesinde tüm satırlar simetrik
              # ve profesyonel biçimde hizalanır.
              boyler_tablo = doc.add_table(
                  rows=len(boyler_rapor_satirlari), cols=3
              )
              boyler_tablo.autofit = False
              boyler_tablo.allow_autofit = False
  
              # Sayfa genişliğine göre: etiket 2.15", iki nokta 0.18", değer kalan alan.
              kolon_genislikleri = [Inches(2.15), Inches(0.18), Inches(4.65)]
              kalin_etiketler = {
                  "Q BOYLER", "Adet", "Boyler hacmi",
                  "Boyler Debisi", "Minimum Boyler Debisi", "Maksimum Boyler Debisi",
                  "Alt serpantin debisi", "Üst serpantin debisi", "Cihaz Poz No", "Q",
                  "Primer Devre", "Seconder Devre", "Primer Devre Basınç Kaybı",
                  "Seconder Devre Basınç Kaybı", "SICAK SU AKÜMÜLASYON TANKI",
                  "Gerekli akümülasyon hacmi", "Tank hacmi"
              }
  
              for satir_no, (etiket, deger) in enumerate(boyler_rapor_satirlari):
                  hucreler = boyler_tablo.rows[satir_no].cells
  
                  # Plakalı eşanjör seçim başlığı: üç hücre birleştirilir,
                  # böylece başlık sayfa genişliğine yayılır.
                  if etiket == "__PLAKALI_ESANJOR_BASLIK__":
                      hucre = hucreler[0].merge(hucreler[1]).merge(hucreler[2])
                      hucre.width = sum(kolon_genislikleri)
                      hucre.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
  
                      tcPr = hucre._tc.get_or_add_tcPr()
                      tcBorders = tcPr.first_child_found_in("w:tcBorders")
                      if tcBorders is None:
                          tcBorders = OxmlElement("w:tcBorders")
                          tcPr.append(tcBorders)
                      for kenar in ("top", "left", "bottom", "right", "insideH", "insideV"):
                          el = tcBorders.find(qn(f"w:{kenar}"))
                          if el is None:
                              el = OxmlElement(f"w:{kenar}")
                              tcBorders.append(el)
                          el.set(qn("w:val"), "nil")
  
                      p_baslik = hucre.paragraphs[0]
                      p_baslik.alignment = WD_ALIGN_PARAGRAPH.LEFT
                      p_baslik.paragraph_format.space_before = Pt(12)
                      p_baslik.paragraph_format.space_after = Pt(8)
                      run_baslik = p_baslik.add_run(
                          "KULLANMA SICAK SU SİSTEMİ PLAKALI EŞANJÖRÜ SEÇİMİ:"
                      )
                      run_baslik.font.name = "Times New Roman"
                      run_baslik._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                      run_baslik.font.size = Pt(12)
                      run_baslik.bold = True
                      run_baslik.font.italic = False
                      run_baslik.font.color.rgb = RGBColor(0, 0, 0)
                      continue
  
                  for hucre, genislik in zip(hucreler, kolon_genislikleri):
                      hucre.width = genislik
                      hucre.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                      # Tablo kenarlıklarını tamamen kaldır.
                      tcPr = hucre._tc.get_or_add_tcPr()
                      tcBorders = tcPr.first_child_found_in("w:tcBorders")
                      if tcBorders is None:
                          tcBorders = OxmlElement("w:tcBorders")
                          tcPr.append(tcBorders)
                      for kenar in ("top", "left", "bottom", "right", "insideH", "insideV"):
                          el = tcBorders.find(qn(f"w:{kenar}"))
                          if el is None:
                              el = OxmlElement(f"w:{kenar}")
                              tcBorders.append(el)
                          el.set(qn("w:val"), "nil")
  
                  p_etiket = hucreler[0].paragraphs[0]
                  p_etiket.alignment = WD_ALIGN_PARAGRAPH.LEFT
                  p_etiket.paragraph_format.space_after = Pt(3)
                  p_etiket.paragraph_format.space_before = Pt(3)
                  run_etiket = p_etiket.add_run(etiket)
                  run_etiket.font.name = "Times New Roman"
                  run_etiket._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                  run_etiket.font.size = Pt(10.5)
                  run_etiket.font.bold = False
                  run_etiket.font.italic = False
                  run_etiket.font.color.rgb = RGBColor(0, 0, 0)
  
                  p_iki_nokta = hucreler[1].paragraphs[0]
                  p_iki_nokta.alignment = WD_ALIGN_PARAGRAPH.CENTER
                  p_iki_nokta.paragraph_format.space_after = Pt(3)
                  p_iki_nokta.paragraph_format.space_before = Pt(3)
                  run_iki_nokta = p_iki_nokta.add_run(":")
                  run_iki_nokta.font.name = "Times New Roman"
                  run_iki_nokta._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                  run_iki_nokta.font.size = Pt(10.5)
                  run_iki_nokta.font.bold = False
                  run_iki_nokta.font.italic = False
                  run_iki_nokta.font.color.rgb = RGBColor(0, 0, 0)
  
                  p_deger = hucreler[2].paragraphs[0]
                  p_deger.alignment = WD_ALIGN_PARAGRAPH.LEFT
                  p_deger.paragraph_format.space_after = Pt(3)
                  p_deger.paragraph_format.space_before = Pt(3)
                  run_deger = p_deger.add_run(deger)
                  run_deger.font.name = "Times New Roman"
                  run_deger._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                  run_deger.font.size = Pt(10.5)
                  run_deger.font.color.rgb = RGBColor(0, 0, 0)
                  run_deger.bold = False
                  run_deger.italic = False
  
              doc.add_paragraph("").paragraph_format.space_after = Pt(0)
  
          else:
              doc.add_paragraph("Herhangi bir kullanma sıcak suyu kullanım yeri seçilmemiştir.")
  
      # --- 6.3.4 KULLANMA SICAK SU TESİSATI RE-SİRKULASYON POMPASI SEÇİMİ ---
      if bolum_634_aktif:
          _rs_rapor = st.session_state.get("re_sirkulasyon_pompa_sonucu_v99", {})
          if _rs_rapor:
              doc.add_heading(_63_dinamik_baslik("rapor_bolum_634"), level=2)
  
              _rs_qb = float(_rs_rapor.get("q_boyler_kcal_h", 0.0))
              _rs_qb_kw = float(_rs_rapor.get("q_boyler_kw", _rs_qb * 0.001163))
              _rs_qh = float(_rs_rapor.get("q_hesap_m3h", 0.0))
              _rs_q_txt = f"{_rs_qb:,.0f}"
              _rs_kw_txt = f"{_rs_qb_kw:.0f}".replace(".", ",")
              _rs_factor = 1.0 + float(_rs_rapor.get("emniyet_orani", 15.0)) / 100.0
              _rs_factor_txt = f"{_rs_factor:.2f}".replace(".", ",")
              _rs_qh_txt = f"{_rs_qh:.2f}"
  
              # TÜM 6.3.4 ÇIKTISINI TEK BİR ÇERÇEVESİZ HÜCREDE TOPLA.
              # Böylece Word'deki ayrı paragraf/table akışlarından kaynaklanan
              # büyük boşluklar oluşmaz; formül ve pompa bilgileri tek blok halinde kalır.
              _rs_tbl = doc.add_table(rows=1, cols=1)
              _rs_tbl.autofit = False
              _rs_tbl.allow_autofit = False
              _rs_cell = _rs_tbl.cell(0, 0)
              _rs_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
              _rs_tbl.columns[0].width = Inches(6.9)
  
              # Tablo kenarlıklarını tamamen kaldır.
              _tbl_pr = _rs_tbl._tbl.tblPr
              _tbl_borders = _tbl_pr.first_child_found_in("w:tblBorders")
              if _tbl_borders is None:
                  _tbl_borders = OxmlElement("w:tblBorders")
                  _tbl_pr.append(_tbl_borders)
              for _edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                  _el = _tbl_borders.find(qn(f"w:{_edge}"))
                  if _el is None:
                      _el = OxmlElement(f"w:{_edge}")
                      _tbl_borders.append(_el)
                  _el.set(qn("w:val"), "nil")
  
              def _rs_cell_paragraph(alignment=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0):
                  _p = _rs_cell.add_paragraph()
                  _p.alignment = alignment
                  _p.paragraph_format.space_before = Pt(before)
                  _p.paragraph_format.space_after = Pt(after)
                  _p.paragraph_format.line_spacing = 1.0
                  return _p
  
              # İlk boş paragrafı temizle.
              _rs_cell.paragraphs[0].text = ""
              _rs_cell.paragraphs[0].paragraph_format.space_before = Pt(0)
              _rs_cell.paragraphs[0].paragraph_format.space_after = Pt(0)
  
              # Q BOYLER — sayfanın en soluna yaslı.
              _qpar = _rs_cell_paragraph(WD_ALIGN_PARAGRAPH.LEFT, 0, 5)
              _qpar.paragraph_format.left_indent = Inches(0)
              _qpar.paragraph_format.first_line_indent = Inches(0)
              _qr = _qpar.add_run(f"Q BOYLER = {_rs_q_txt} kcal/h ≈ {_rs_kw_txt} kW")
              _qr.font.name = "Arial"
              _qr.font.size = Pt(11.5)
              _qr.bold = True
  
              # Q BOYLER ile formül arasında yaklaşık bir Enter mesafesi.
              _formula_spacer = _rs_cell_paragraph(WD_ALIGN_PARAGRAPH.LEFT, 0, 0)
              _formula_spacer.paragraph_format.line_spacing = 1.0
              _formula_spacer.add_run(" ").font.size = Pt(10.5)
  
              # Formül: Word'de dağılmaması için üç sabit kolon kullanılır.
              # V= sola yaslı, pay ve payda mevcut örneğe göre bir karakter sola alınır.
              _ft = _rs_cell.add_table(rows=1, cols=3)
              _ft.autofit = False
              _ft.alignment = WD_TABLE_ALIGNMENT.LEFT
              _ft.columns[0].width = Inches(0.55)
              _ft.columns[1].width = Inches(3.00)
              _ft.columns[2].width = Inches(2.70)
              _fc = _ft.rows[0].cells
              for _c in _fc:
                  _c.width = Inches(0.55) if _c is _fc[0] else (Inches(3.00) if _c is _fc[1] else Inches(2.70))
                  _c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                  _tcPr = _c._tc.get_or_add_tcPr()
                  _b = _tcPr.first_child_found_in("w:tcBorders")
                  if _b is None:
                      _b = OxmlElement("w:tcBorders"); _tcPr.append(_b)
                  for _edge in ("top","left","bottom","right","insideH","insideV"):
                      _el = _b.find(qn(f"w:{_edge}"))
                      if _el is None:
                          _el = OxmlElement(f"w:{_edge}"); _b.append(_el)
                      _el.set(qn("w:val"), "nil")
              _p0 = _fc[0].paragraphs[0]; _p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
              _p0.paragraph_format.space_before = Pt(0); _p0.paragraph_format.space_after = Pt(0)
              _rv = _p0.add_run("V =")
              _rv.font.name="Courier New"; _rv.font.size=Pt(10.5); _rv.bold=False
  
              # Orta hücrede pay / çizgi / payda. Pay ve payda bir karakter sola çekildi.
              _pf = _fc[1].paragraphs[0]
              _pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
              _pf.paragraph_format.space_before = Pt(0); _pf.paragraph_format.space_after = Pt(0)
              _rf = _pf.add_run(
                  f"{_rs_q_txt} × 0,05 × {_rs_factor_txt}\n"
                  f"-------------------------------\n"
                  f"          5.000"
              )
              _rf.font.name="Courier New"; _rf.font.size=Pt(10.5)
  
              _pr = _fc[2].paragraphs[0]
              _pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
              _pr.paragraph_format.space_before = Pt(0); _pr.paragraph_format.space_after = Pt(0)
              _rq = _pr.add_run(f"= {_rs_qh_txt} m³/h")
              _rq.font.name="Courier New"; _rq.font.size=Pt(10.5)
  
              _sp = _rs_cell_paragraph(WD_ALIGN_PARAGRAPH.LEFT, 0, 4)
              _sp.paragraph_format.line_spacing = 1.0
  
              _baslik = _rs_cell_paragraph(WD_ALIGN_PARAGRAPH.LEFT, 0, 3)
              _br = _baslik.add_run("Seçilen Pompa :")
              _br.font.name = "Arial"
              _br.font.size = Pt(11.5)
              _br.bold = True
  
              # Etiket, ayraç ve değer tek bir sabit tablo üzerinde hizalanır.
              _pump_tbl = _rs_cell.add_table(rows=0, cols=3)
              _pump_tbl.autofit = False
              _pump_tbl.allow_autofit = False
              _pump_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
              _pump_tbl.columns[0].width = Inches(1.20)
              _pump_tbl.columns[1].width = Inches(0.20)
              _pump_tbl.columns[2].width = Inches(5.50)
  
              def _pump_row(label, value, bold_value=True, equals=False):
                  _cells = _pump_tbl.add_row().cells
                  for _c, _w in zip(_cells, (1.20, 0.20, 5.50)):
                      _c.width = Inches(_w)
                      _c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                      _tcPr = _c._tc.get_or_add_tcPr()
                      _b = _tcPr.first_child_found_in("w:tcBorders")
                      if _b is None:
                          _b = OxmlElement("w:tcBorders"); _tcPr.append(_b)
                      for _edge in ("top","left","bottom","right","insideH","insideV"):
                          _el = _b.find(qn(f"w:{_edge}"))
                          if _el is None:
                              _el = OxmlElement(f"w:{_edge}"); _b.append(_el)
                          _el.set(qn("w:val"), "nil")
                  p1, p2, p3 = (_cells[0].paragraphs[0], _cells[1].paragraphs[0], _cells[2].paragraphs[0])
                  for _p in (p1,p2,p3):
                      _p.paragraph_format.space_before = Pt(0)
                      _p.paragraph_format.space_after = Pt(0)
                      _p.paragraph_format.line_spacing = 1.0
                  p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
                  r1 = p1.add_run(label); r1.font.name="Arial"; r1.font.size=Pt(11); r1.bold=False; r1.font.color.rgb = RGBColor(0,0,0)
                  p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
                  r2 = p2.add_run("=" if equals else ":"); r2.font.name="Arial"; r2.font.size=Pt(11); r2.bold=False; r2.font.color.rgb = RGBColor(0,0,0)
                  p3.alignment = WD_ALIGN_PARAGRAPH.LEFT
                  r3 = p3.add_run(str(value)); r3.font.name="Arial"; r3.font.size=Pt(11); r3.bold=False; r3.font.color.rgb = RGBColor(0,0,0)
  
              _pump_row("V", f"{_rs_rapor.get('q_m3h', 0.0):.2f} m³/h")
              _pump_row("H", f"{_rs_rapor.get('h_mss', 0.0):g} mSS")
              _pump_row("Güç", f"{_rs_rapor.get('guc_kw', 0.20):.2f} kW")
              _pump_row("Adet", _rs_rapor.get("adet_str", ""))
              _pump_row("Tip", _rs_rapor.get("tip", ""), bold_value=False)
              if _rs_rapor.get("poz_rapora_aktar", True):
                  _pump_row("Cihaz Poz No", _rs_rapor.get("poz", ""), bold_value=True, equals=True)
  
              # Pompa performans eğrisi rapora eklenir; marka/model adı raporda gösterilmez.
              _rs_curve = _rs_rapor.get("pompa_curve", [])
              if _rs_curve:
                  _egri_sp = _rs_cell_paragraph(WD_ALIGN_PARAGRAPH.LEFT, 6, 2)
                  _er = _egri_sp.add_run("Pompa Performans Eğrisi")
                  _er.font.name = "Arial"; _er.font.size = Pt(11.5); _er.bold = True
                  _egri_png = pompa_grafigi_png(
                      [x[0] for x in _rs_curve], [x[1] for x in _rs_curve],
                      float(_rs_rapor.get("q_m3h", 0.0)), float(_rs_rapor.get("h_mss", 0.0)),
                      "Pompa Performans Eğrisi", anonim=True,
                  )
                  _pic = _rs_cell_paragraph(WD_ALIGN_PARAGRAPH.CENTER, 0, 0)
                  _pic.add_run().add_picture(_egri_png, width=Inches(5.8))
  
              _after = _rs_cell_paragraph(WD_ALIGN_PARAGRAPH.LEFT, 0, 0)
              _after.paragraph_format.line_spacing = 1.0
  
  
      # --- 6.3.5 SU YUMUŞATMA CİHAZI SEÇİMİ ---
      if bolum_635_aktif:
          doc.add_heading(_63_dinamik_baslik("rapor_bolum_635"), level=2)
          _yum_rapor_maddeleri = [m for i, m in enumerate(yumusatma_maddeleri) if i < len(yumusatma_secimler) and yumusatma_secimler[i]]
          if ek_yumusatma_notu.strip():
              _yum_rapor_maddeleri.extend(x.strip() for x in ek_yumusatma_notu.split("\n") if x.strip())
          if _yum_rapor_maddeleri:
              _p_yum = doc.add_paragraph()
              _r_yum = _p_yum.add_run("Yumuşatma Cihazı Seçimi Genel Esasları")
              _r_yum.bold = True
              _r_yum.italic = True
              _r_yum.font.size = Pt(12)
              _r_yum.font.color.rgb = RGBColor(68, 114, 196)
              for _m in _yum_rapor_maddeleri:
                  doc.add_paragraph(_m, style="List Bullet")
  
          _yum_sonuc = st.session_state.get("yumusatma_sonucu", {})
          if _yum_sonuc:
              _vh = float(_yum_sonuc.get("sistem_hacmi_m3", 0.0))
              _vh_gen = float(_yum_sonuc.get("genlesme_hacmi_m3", 0.0))
              _ts = float(_yum_sonuc.get("doldurma_suresi_h", 6.0))
              _qd = float(_yum_sonuc.get("gerekli_debi_m3h", 0.0))
              _kap = float(_yum_sonuc.get("kapasite", 0.0))
              _poz = str(_yum_sonuc.get("poz_no", ""))
              _adet = int(_yum_sonuc.get("adet", 1) or 1)
              _recine = float(_yum_sonuc.get("recine_l", 0.0))
              _baglanti = str(_yum_sonuc.get("baglanti", ""))
              _reg_kap = float(_yum_sonuc.get("rej_kapasitesi_m3_reg", 0.0))
              _sertlik = float(_yum_sonuc.get("toplam_sertlik_fr_m3_reg", 0.0))
  
              _p_yum_kapasite = doc.add_paragraph()
              _r_yum_kapasite = _p_yum_kapasite.add_run("Yumuşatma cihazı kapasite hesabı:")
              _r_yum_kapasite.bold = True
              _r_yum_kapasite.italic = True
              _r_yum_kapasite.font.name = "Times New Roman"
              _r_yum_kapasite.font.size = Pt(12)
              _r_yum_kapasite.font.color.rgb = RGBColor(68, 114, 196)
  
              _vh_litre = _vh * 1000.0
              _vh_gen_litre = _vh_gen * 1000.0
              doc.add_paragraph(
                  f"Sistemdeki su hacmi: V = {_vh_litre:.0f} lt - {_vh:.2f} m³"
                  + (f" (Kapalı genleşme deposu hesabından alınan değer: {_vh_gen_litre:.0f} lt - {_vh_gen:.2f} m³)" if _vh_gen > 0 else " (kullanıcı tarafından girilen değer)")
              )
              doc.add_paragraph(f"Sistemin doldurma süresi: t = {_ts:.2f} saat")
              doc.add_paragraph(f"Gerekli yumuşatma debisi: Q = V / t = {_vh:.2f} / {_ts:.2f} = {_qd:.2f} m³/h")
              _tip_rapor_doc = "ikili tam otomatik tandem" if _yum_sonuc.get("sistem_tipi") == "İkili Tandem" else "tam otomatik"
              doc.add_paragraph(
                  f"Sonuç: {_kap:.2f} m³/h'lik {_tip_rapor_doc} tip su yumuşatma cihazı projelendirilmiştir."
              )
  
              _yum_tbl = doc.add_table(rows=0, cols=2)
              _yum_tbl.style = "Table Grid"
              _yum_satirlar = [
                  ("Sistem Tipi", str(_yum_sonuc.get("sistem_tipi", ""))),
                  ("Cihaz Adedi", f"{_adet} adet"),
                  ("Seçilen Cihaz Kapasitesi", f"{_kap:.2f} m³/h"),
                  ("Reçine Miktarı", f"{_recine:.0f} L"),
                  ("Giriş / Çıkış Bağlantısı", _baglanti),
                  ("Rejenerasyon Kapasitesi", f"{_reg_kap:.2f} m³/reg"),
                  ("Toplam Sertlik Kapasitesi", f"{_sertlik:.0f} °Fr·m³/reg"),
              ]
              if _yum_sonuc.get("poz_rapora") and _poz:
                  _yum_satirlar.append(("Cihaz Poz No", _poz))
              for _etiket, _deger in _yum_satirlar:
                  _cells = _yum_tbl.add_row().cells
                  _cells[0].text = _etiket
                  _cells[1].text = str(_deger)
  
      # -----------------------------------------------------------------------
      # 7. YANGIN TESİSATI - 7.1 RAPORU
      # -----------------------------------------------------------------------
      if st.session_state.get("rapor_bolum_7", True) and st.session_state.get("rapor_bolum_71", True):
          ana_baslik_ekle("7. YANGIN TESİSATI")
          doc.add_heading("7.1 YANGIN TESİSATI GENEL ESASLARI", level=2)
          for _rb, _rm, _rk, _rrk in _yangin_71_gruplari:
              if not st.session_state.get(_rrk, True):
                  continue
              vals = st.session_state.get(_rk, [True] * len(_rm))
              if not any(vals):
                  continue
              doc.add_heading(_rb, level=3)
              for i, madde in enumerate(_rm):
                  if i < len(vals) and vals[i]:
                      p = doc.add_paragraph()
                      r = p.add_run("• " + madde)
                      r.bold = True
  
          if st.session_state.get("rapor_bolum_713", True):
              _ts_vals = [bool(st.session_state.get(f"yangin_713_ts_{_i}", True)) for _i in range(len(_yangin_713_ts_standartlari))]
              _nfpa_vals = [bool(st.session_state.get(f"yangin_713_nfpa_{_i}", True)) for _i in range(len(_yangin_713_nfpa_standartlari))]
              _std_vals = _ts_vals + _nfpa_vals
              if any(_std_vals):
                  doc.add_heading("7.1.3 YANGIN TESİSATI STANDARTLARI", level=3)
                  for _i, _std in enumerate(_yangin_713_standartlari):
                      if _std_vals[_i]:
                          p = doc.add_paragraph()
                          r = p.add_run("• " + _std)
                          r.bold = True
  
      # -----------------------------------------------------------------------
      # 7.2 RAPORU - Ek-1/B tablosu + 7.2.2 otomatik/manuel sonuç
      # 7.2, 7.1 raporundan sonra yazılır; böylece Word raporunda bölüm sırası
      # program ekranındaki 7.1 -> 7.2 akışıyla birebir aynı olur.
      # -----------------------------------------------------------------------
      _r72_parent = bool(st.session_state.get("rapor_bolum_72", True))
      _r721 = bool(st.session_state.get("rapor_bolum_721", True))
      _r722 = bool(st.session_state.get("rapor_bolum_722", True))
  
      if st.session_state.get("rapor_bolum_7", True) and _r72_parent and (_r721 or _r722):
          if not st.session_state.get("rapor_bolum_71", True):
              ana_baslik_ekle("7. YANGIN TESİSATI")
  
          doc.add_heading("7.2 YANGIN TEHLİKE SINIFI VE TASARIM KRİTERLERİ", level=2)

          # GENEL BİNA BİLGİLERİ - Yangın modülünde girilen ortak verileri
          # rapora tablo olarak aktar. Sıhhi Tesisat tarafına dokunulmaz.
          _gbi_rapor_verileri = [
              ("Toplam yapı / kapalı kullanım alanı", f"{float(st.session_state.get('yangin_genel_toplam_alan_m2', 0.0) or 0.0):,.2f} m²"),
              ("Kat sayısı", str(int(st.session_state.get('yangin_genel_kat_sayisi', 0) or 0))),
              ("Bodrum kat sayısı", str(int(st.session_state.get('yangin_genel_bodrum_kat_sayisi', 0) or 0))),
              ("Bina yüksekliği", f"{float(st.session_state.get('yangin_genel_bina_yuksekligi_m', 0.0) or 0.0):,.2f} m"),
              ("Yapı yüksekliği", f"{float(st.session_state.get('yangin_genel_yapi_yuksekligi_m', 0.0) or 0.0):,.2f} m"),
              ("Merdiven kovası yüksekliği", f"{float(st.session_state.get('yangin_genel_merdiven_kovasi_yuksekligi_m', 0.0) or 0.0):,.2f} m"),
              ("Toplam kişi sayısı", str(int(st.session_state.get('yangin_genel_kisi_sayisi', 0) or 0))),
              ("Otopark araç kapasitesi", str(int(st.session_state.get('yangin_genel_otopark_arac_sayisi', 0) or 0))),
              ("Kapalı otopark alanı", f"{float(st.session_state.get('yangin_genel_kapali_otopark_alan_m2', 0.0) or 0.0):,.2f} m²"),
              ("Yatak sayısı", str(int(st.session_state.get('yangin_genel_yatak_sayisi', 0) or 0))),
              ("Sığınak Alanı (m²)", f"{float(st.session_state.get('yangin_genel_siginak_alani_m2', 0.0) or 0.0):,.2f} m²"),
              ("Bina Oturum Alanı (m²)", f"{float(st.session_state.get('yangin_genel_imar_alani_m2', 0.0) or 0.0):,.2f} m²"),
              ("Acil durum asansörü", "VAR" if bool(st.session_state.get('yangin_genel_acil_durum_asansoru', False)) else "YOK"),
          ]
          # Blok bilgilerini de aynı bina bilgileri tablosuna ekle.
          # Alanlar yangin.py tarafından kullanılan session_state anahtarlarından okunur.
          _blok_secim_rapor = str(st.session_state.get("yangin_genel_blok_sayisi", "Tek blok") or "Tek blok")
          try:
              _blok_adet_rapor = 1 if _blok_secim_rapor.lower().startswith("tek") else int(_blok_secim_rapor.split()[0])
          except (ValueError, IndexError):
              _blok_adet_rapor = 1
          _blok_adet_rapor = max(1, min(_blok_adet_rapor, 10))
          _gbi_rapor_verileri.insert(0, ("Blok sayısı", str(_blok_adet_rapor)))
          for _i_blok_rapor in range(1, _blok_adet_rapor + 1):
              _ad_blok_rapor = str(st.session_state.get(f"yangin_genel_blok_{_i_blok_rapor}_adi", f"Blok {_i_blok_rapor}") or f"Blok {_i_blok_rapor}")
              _alan_blok_rapor = float(st.session_state.get(f"yangin_genel_blok_{_i_blok_rapor}_alan_m2", 0.0) or 0.0)
              _gbi_rapor_verileri.insert(_i_blok_rapor, (f"Blok {_i_blok_rapor} adı", _ad_blok_rapor))
              _gbi_rapor_verileri.insert(_i_blok_rapor + 1, (f"{_ad_blok_rapor} alanı", f"{_alan_blok_rapor:,.2f} m²"))

          _gbi_baslik = doc.add_paragraph()
          _gbi_run = _gbi_baslik.add_run("GENEL BİNA BİLGİLERİ")
          _gbi_run.bold = True
          _gbi_run.italic = True
          _gbi_run.font.size = Pt(13)
          _gbi_tbl = doc.add_table(rows=1, cols=2)
          _gbi_tbl.style = "Table Grid"
          _gbi_tbl.rows[0].cells[0].text = "BİNA BİLGİSİ"
          _gbi_tbl.rows[0].cells[1].text = "DEĞER"
          for _cell in _gbi_tbl.rows[0].cells:
              for _run in _cell.paragraphs[0].runs:
                  _run.bold = True
          for _etiket, _deger in _gbi_rapor_verileri:
              _gc = _gbi_tbl.add_row().cells
              _gc[0].text = _etiket
              _gc[1].text = _deger
  
  
          _secili_kayitlar = _yangin_721_secili_kayitlar()
          _otomatik = _ek1b_otomatik_sinif(_secili_kayitlar)
          _manuel = bool(st.session_state.get("yangin_721_manuel", False))
          _etkin = (
              st.session_state.get("yangin_721_manuel_sinif", _otomatik)
              if _manuel else _otomatik
          )
  
          if _r721:
              doc.add_heading("7.2.1 BİNA KULLANIM AMACI", level=3)
              if _secili_kayitlar:
                  doc.add_paragraph(
                      "Seçilen bina / kullanım alanları: " +
                      ", ".join(x["etiket"] for x in _secili_kayitlar)
                  )
                  doc.add_paragraph(
                      f"Ek-1/B + Ek-1/C'ye göre otomatik yangın tehlike sınıfı (en yüksek seçilen sınıf): {_otomatik}"
                  )
              else:
                  doc.add_paragraph("Ek-1/B kullanım alanı seçilmemiştir.")
  
              # RAPORDA EK-1/B: yalnızca seçilen satırlar gösterilir;
              # ancak seçilen satırın TÜM tehlike sınıfı sütunları korunur.
              # Seçilen hücre(ler) sarı renkle vurgulanır.
              _tbl = doc.add_table(rows=1, cols=len(_ek1b_basliklari) + 1)
              _tbl.style = "Table Grid"
              _hdr = _tbl.rows[0].cells
              _hdr[0].text = "KULLANIM TÜRÜ"
              for _i, _h in enumerate(_ek1b_basliklari, start=1):
                  _hdr[_i].text = str(_h)
              for _cell in _hdr:
                  for _r in _cell.paragraphs[0].runs:
                      _r.bold = True

              # Aynı satırda birden fazla sarı hücre seçilmişse tek satırda birleştir.
              _secili_b_satirlar = {}
              for _kayit in _secili_kayitlar:
                  _tur = _kayit.get("satır", _kayit.get("satir", ""))
                  _kolon = int(_kayit.get("kolon", 0) or 0)
                  _secili_b_satirlar.setdefault(_tur, set()).add(_kolon)

              for _tur, _secili_kolonlar in _secili_b_satirlar.items():
                  _satir_verisi = next((x for x in _ek1b_satirlari if x.get("tur") == _tur), None)
                  if _satir_verisi is None:
                      continue
                  _hucreler = _satir_verisi.get("hücreler", [])
                  _cells = _tbl.add_row().cells
                  _cells[0].text = str(_tur)
                  for _kolon in range(len(_ek1b_basliklari)):
                      _metin = _hucreler[_kolon] if _kolon < len(_hucreler) else ""
                      _cells[_kolon + 1].text = str(_metin)
                      if _kolon in _secili_kolonlar:
                          _tcPr = _cells[_kolon + 1]._tc.get_or_add_tcPr()
                          _shd = OxmlElement("w:shd")
                          _shd.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill", "FFF2CC")
                          _tcPr.append(_shd)
                          for _pr in _cells[_kolon + 1].paragraphs:
                              for _run in _pr.runs:
                                  _run.bold = True

              _pnot = doc.add_paragraph()
              _rn = _pnot.add_run(
                  "Raporda yalnızca seçilen Ek-1/B kullanım alanları gösterilmiştir."
              )
              _rn.italic = True

              _pkaynak = doc.add_paragraph()
              _rs = _pkaynak.add_run(
                  "Kaynak / Tablo: Binaların Yangından Korunması Hakkında Yönetmelik Kılavuzu — "
                  "Ek-1/B: Orta Tehlike Kullanım Alanları, s. 243."
              )
              _rs.bold = True

              # Ek-1/C: yalnızca seçilen satırlar gösterilir; satırın TÜM
              # tehlike sınıfı sütunları korunur, seçilen hücre(ler) sarı vurgulanır.
              _secili_c = _ek1c_secili_kayitlar()
              if _secili_c:
                  doc.add_paragraph("Ek-1/C — Yüksek Tehlike Kullanım Alanları")
                  _tc = doc.add_table(rows=1, cols=len(_ek1c_basliklari) + 1)
                  _tc.style = "Table Grid"
                  _tc.rows[0].cells[0].text = "KULLANIM TÜRÜ"
                  for _i, _h in enumerate(_ek1c_basliklari, start=1):
                      _tc.rows[0].cells[_i].text = str(_h)
                  for _cell in _tc.rows[0].cells:
                      for _r in _cell.paragraphs[0].runs:
                          _r.bold = True

                  _secili_c_satirlar = {}
                  for _kayit in _secili_c:
                      _satir_no = int(_kayit.get("satır", _kayit.get("satir", 0)) or 0)
                      _kolon = int(_kayit.get("kolon", 0) or 0)
                      _secili_c_satirlar.setdefault(_satir_no, set()).add(_kolon)

                  for _satir_no, _secili_kolonlar in _secili_c_satirlar.items():
                      _satir_verisi = _ek1c_satirlari[_satir_no] if 0 <= _satir_no < len(_ek1c_satirlari) else None
                      if _satir_verisi is None:
                          continue
                      _hucreler = _satir_verisi.get("hücreler", [])
                      _cells = _tc.add_row().cells
                      _cells[0].text = str(_satir_verisi.get("tur", ""))
                      for _kolon in range(len(_ek1c_basliklari)):
                          _metin = _hucreler[_kolon] if _kolon < len(_hucreler) else ""
                          _cells[_kolon + 1].text = str(_metin)
                          if _kolon in _secili_kolonlar:
                              _tcPr = _cells[_kolon + 1]._tc.get_or_add_tcPr()
                              _shd = OxmlElement("w:shd")
                              _shd.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill", "FFF2CC")
                              _tcPr.append(_shd)
                              for _pr in _cells[_kolon + 1].paragraphs:
                                  for _run in _pr.runs:
                                      _run.bold = True
                  _pc = doc.add_paragraph()
                  _rc = _pc.add_run("Raporda yalnızca seçilen Ek-1/C kullanım alanları gösterilmiştir.")
                  _rc.italic = True
                  _src_c = doc.add_paragraph()
                  _src_c.add_run(
                      "Kaynak / Tablo: Binaların Yangından Korunması Hakkında Yönetmelik Kılavuzu — "
                      "Ek-1/C: Yüksek Tehlike Kullanım Alanları, s. 245."
                  ).bold = True

          if _r722:
              doc.add_heading("7.2.2 YANGIN TEHLİKE SINIFI", level=3)
  
              doc.add_paragraph("Çoklu seçilen kullanım alanları ve yangın tehlike sınıfları:")
              _t722_secimler = doc.add_table(rows=1, cols=2)
              _t722_secimler.style = "Table Grid"
              _t722_secimler.rows[0].cells[0].text = "SEÇİLEN KULLANIM ALANI"
              _t722_secimler.rows[0].cells[1].text = "YANGIN TEHLİKE SINIFI"
              for _c in _t722_secimler.rows[0].cells:
                  for _pr in _c.paragraphs:
                      for _run in _pr.runs:
                          _run.bold = True
              for _kayit in _secili_kayitlar:
                  _cc = _t722_secimler.add_row().cells
                  _cc[0].text = str(_kayit.get("etiket", ""))
                  _cc[1].text = str(_kayit.get("sinif", ""))
  
              _t722 = doc.add_table(rows=0, cols=2)
              _t722.style = "Table Grid"
              _rws = [
                  ("Seçilen kullanım alanı sayısı", len(_secili_kayitlar)),
                  ("Ek-1/B + Ek-1/C otomatik sonucu (en yüksek)", _otomatik),
                  ("Seçilen yangın tehlike sınıfı", _etkin),
              ]
              for _etiket, _deger in _rws:
                  _cc = _t722.add_row().cells
                  _cc[0].text = _etiket
                  _cc[1].text = str(_deger)
                  if _etiket == "Seçilen yangın tehlike sınıfı":
                      for _cell in _cc:
                          _tcPr = _cell._tc.get_or_add_tcPr()
                          _shd = OxmlElement("w:shd")
                          _shd.set(qn("w:fill"), "FFF2CC")
                          _tcPr.append(_shd)
                          for _pr in _cell.paragraphs:
                              for _run in _pr.runs:
                                  _run.bold = True
              _src722 = doc.add_paragraph()
              _src722.add_run(
                  "Kaynak: Binaların Yangından Korunması Hakkında Yönetmelik Kılavuzu, "
                  "Ek-1/B ve Ek-1/C; tehlike sınıfının farklı bölümlerdeki kullanım alanlarına göre "
                  "en yüksek sınıfa göre belirlenmesi için Madde 19."
              ).italic = True
  
      # -----------------------------------------------------------------------
      # 7.3 - 7.15 YANGIN TESİSATI ALT BÖLÜMLERİ
      # Her başlık ayrı bir bölüm olarak tutulur; hesap içerikleri sonraki
      # aşamalarda bölüm bölüm geliştirilecektir.
      # -----------------------------------------------------------------------
      _yangin_73_715 = [
          ("bolum_73", "rapor_bolum_73", "7.3 BİNA İÇİ HORTUM SİSTEMİ TASARIMI VE HESAPLAMALARI"),
          ("bolum_74", "rapor_bolum_74", "7.4 HİDRANT SİSTEMİ TASARIMI VE HESAPLAMALARI"),
          ("bolum_75", "rapor_bolum_75", "7.5 SPRİNKLER (YAĞMURLAMA) SİSTEMİ TASARIM VE HESAPLAMALARI"),
          ("bolum_76", "rapor_bolum_76", "7.6 GAZLI SÖNDÜRME SİSTEMİ TASARIM VE HESAPLAMALARI"),
          ("bolum_77", "rapor_bolum_77", "7.7 KÖPÜKLÜ SÖNDÜRME SİSTEMİ TASARIM VE HESAPLAMALARI"),
          ("bolum_78", "rapor_bolum_78", "7.8 DAVLUMBAZ SÖNDÜRME SİSTEMİ TASARIM VE HESAPLAMALARI"),
          ("bolum_79", "rapor_bolum_79", "7.9 MERDİVEN BASINÇLANDIRMA SİSTEMİ TASARIM VE HESAPLAMALARI"),
          ("bolum_710", "rapor_bolum_710", "7.10 ASANSÖR BASINÇLANDIRMA SİSTEMİ TASARIM VE HESAPLAMALARI"),
          ("bolum_7110", "rapor_bolum_7110", "7.11 DUMAN TAHLİYE SİSTEMİ TASARIM VE HESAPLAMALARI"),
          ("bolum_7120", "rapor_bolum_7120", "7.12 YANGIN SUYU DEPOLAMA SİSTEMİ TASARIM VE HESAPLAMALARI"),
          ("bolum_7130", "rapor_bolum_7130", "7.13 YANGIN POMPA GRUBU TASARIM VE HESAPLAMALARI"),
          ("bolum_7140", "rapor_bolum_7140", "7.14 YANGIN TESİSATI HİDROLİK HESAPLARI"),
          ("bolum_7150", "rapor_bolum_7150", "7.15 YANGIN TESİSATI SONUÇ TABLOSU"),
      ]
      if st.session_state.get("rapor_bolum_7", True):
          _r73_715 = [x for x in _yangin_73_715 if st.session_state.get(x[1], True)]
          if _r73_715:
              # Başlıkların asıl numarası burada korunur. Bütün ana/alt başlıklar
              # rapor oluşturmanın sonunda tek seferde aynı eşleme ile güncellenecek.
              _has_71_report = bool(st.session_state.get("rapor_bolum_71", True)) and (
                  any(st.session_state.get(_rrk, True) for _rb, _rm, _rk, _rrk in _yangin_71_gruplari)
                  or bool(st.session_state.get("rapor_bolum_713", True))
              )
              _has_72_report = bool(st.session_state.get("rapor_bolum_72", True)) and (
                  bool(st.session_state.get("rapor_bolum_721", True))
                  or bool(st.session_state.get("rapor_bolum_722", True))
              )
              if not (_has_71_report or _has_72_report):
                  ana_baslik_ekle("7. YANGIN TESİSATI")
              for _bk, _rk, _bt in _r73_715:
                  _p7 = doc.add_paragraph()
                  _p7.paragraph_format.space_before = Pt(12)
                  _p7.paragraph_format.space_after = Pt(6)
                  _run7 = _p7.add_run(_bt.upper())
                  _run7.bold = True
                  _run7.italic = True
                  _run7.font.size = Pt(15)
                  _run7.font.color.rgb = RGBColor(31, 78, 121)
                  # 7.9 Merdiven basınçlandırma — seçilen mevzuat maddeleri ve her merdivenin hesabı
                  if _bk == "bolum_7110":
                      if bool(st.session_state.get("yangin_711_rapor_ui", True)):
                          doc.add_heading("7.11.1 DUMAN TAHLİYE SİSTEMİ YÖNETMELİK ESASLARI VE TASARIM KRİTERLERİ", level=4)
                          _maddeler711_rapor = [
                              ("1", "Tasarım ilkeleri", "Duman kontrol sistemi olarak yapılan basınçlandırma, havalandırma ve duman tahliye tesisatı; binada bulunanlara zarar vermeyecek, paniği önleyecek ve binanın güvenli boşaltılmasını sağlayacak şekilde tasarlanmalı, tesis edilmeli ve çalışır durumda tutulmalıdır. (BYKHY Madde 85)"),
                              ("2", "Duman kontrolünün esasları", "Doğal duman tahliyesinde duman çekiş bacaları, duman kesicileri ve duman bölmeleri kullanılabilir. Mekanik duman kontrolünde iklimlendirme sistemi özel düzenlemelerle kullanılabilir veya ayrı mekanik havalandırma/duman kontrol sistemi kurulabilir. Duman tahliye ağızları sürekli açık veya yangında otomatik/elle açılabilir olmalı ve bakımları yapılmalıdır. (BYKHY Madde 86)"),
                              ("3", "İklimlendirme ve havalandırma tesisatının kullanımı", "Mevcut iklimlendirme ve havalandırma tesisatı duman kontrolü için kullanılacaksa mekanik duman kontrol sistemine ilişkin şartlar uygulanır. Kanallar uygun metal malzemeden yapılmalı, yeterli askılarla bağlanmalı, kaplama malzemesi zor alevlenici olmalı ve yangın güvenliği koşullarına uygun düzenlenmelidir. (BYKHY Madde 87)"),
                              ("4", "Özel mahallerde duman kontrolü", "Kazan dairesi, jeneratör odası, mutfak, otopark ve benzeri özel mahallerin havalandırma ve duman tahliye düzenleri, ilgili mahal için yönetmelikte belirtilen bağımsızlık, hava emişi, egzoz atışı ve yangın güvenliği koşullarına uygun tasarlanmalıdır. (BYKHY Madde 88)"),
                          ]
                          for _no711, _bas711, _met711 in _maddeler711_rapor:
                              if not bool(st.session_state.get(f"yangin_7111_madde_{_no711}", True)): continue
                              if not bool(st.session_state.get("yangin_711_yonetmelik_atiflari", True)): _met711 = _yangin_mevzuat_atiflarini_kaldir(_met711)
                              _p711 = doc.add_paragraph(); _rr711 = _p711.add_run(f"({_no711}) {_bas711}: "); _rr711.bold = True; _p711.add_run(_met711)
                      if bool(st.session_state.get("yangin_7112_rapora_ekle", True)):
                          _zorunluluk711_rapor = [
                              ("1", "Yüksek binaların ortak alanları", "Yapı yüksekliği 51,50 m'nin üzerinde olan binaların hol ve koridor gibi ortak alanlarında duman kontrol sistemi yapılması zorunludur. (BYKHY Madde 87/12)"),
                              ("2", "Kapalı otoparklar", "Toplam alanı 2.000 m²'yi aşan kapalı otoparklarda mekanik duman tahliye sistemi kurulmalı ve sistem saatte en az 10 hava değişimini sağlayacak şekilde tasarlanmalıdır. Proje koşulları ve yürürlükteki yönetmelik metni ayrıca doğrulanmalıdır. (BYKHY Madde 60/2)"),
                              ("3", "Sığınaklar", "100 m²'den büyük sığınaklarda duman tahliye sistemi düzenlenmesi gerekir. Mahal alanı, kullanım amacı ve ilgili diğer hükümler proje özelinde kontrol edilmelidir. (BYKHY Madde 59/1)"),
                              ("4", "Dizel yangın pompası ve acil durum jeneratörü mahalleri", "Mekanik havalandırmanın gerekli olduğu bu mahallerin sistemleri diğer bölümlere hizmet veren sistemlerden bağımsız tasarlanır. Dış hava emişi ve egzoz atış noktaları arasında en az 5 m mesafe sağlanır. (BYKHY Madde 88/1)"),
                              ("5", "Mutfak pişirme alanları", "Otel, restoran, kafeterya ve benzeri yerlerin mutfak pişirme alanlarındaki mekanik egzoz sistemi diğer sistemlerden bağımsız olmalı; egzoz doğrudan dışarı atılmalı ve hava girişlerinden en az 5 m uzakta olmalıdır. (BYKHY Madde 88/2)"),
                              ("6", "Kazan dairesi, bodrum depoları ve otoparklar", "Bu mahaller için özel havalandırma/duman tahliye koşulları, mahallin niteliği ve ilgili fıkra kapsamı doğrulanarak uygulanır; bütün mahallere koşulsuz aynı debi katsayısı uygulanmamalıdır. (BYKHY Madde 88/3)"),
                              ("7", "Parlayıcı organik toz bulunan mahaller", "Bu mahallerde duman kontrolü ve havalandırma ihtiyacı ilgili özel hükümlere göre değerlendirilir. (BYKHY Madde 88/4)"),
                          ]
                          for _no, _bas, _met in _zorunluluk711_rapor:
                              if not bool(st.session_state.get(f"yangin_7112_madde_{_no}", True)): continue
                              if not bool(st.session_state.get("yangin_7112_atiflari", True)): _met = _yangin_mevzuat_atiflarini_kaldir(_met)
                              _p = doc.add_paragraph(); _r = _p.add_run(f"({int(_no) + 4}) {_bas}: "); _r.bold = True; _p.add_run(_met)
                      # Kullanıcının eklediği maddeler, dört ana ve yedi zorunluluk maddesinden sonra devam eder.
                      for _ekno711, _ek711 in enumerate(st.session_state.get("yangin_7111_ek_maddeler", []), start=12):
                          _p711 = doc.add_paragraph(); _rr711 = _p711.add_run(f"({_ekno711}) {_ek711.get('baslik', '')}: "); _rr711.bold = True; _p711.add_run(str(_ek711.get('metin', '')))
                      if bool(st.session_state.get("yangin_7113_rapora_ekle", True)):
                          _h7113 = st.session_state.get("yangin_7113_hesap", {})
                          if _h7113:
                              doc.add_heading("7.11.2 DUMAN TAHLİYE DEBİSİ HESABI", level=4)
                              _rows7113 = [
                                  ("Hesaplanan mahal", str(_h7113.get("mahal", "-"))),
                                  ("Mahal alanı", f"{float(_h7113.get('alan_m2', 0)):,.2f} m²"),
                                  ("Mahal yüksekliği", f"{float(_h7113.get('yukseklik_m', 0)):,.2f} m"),
                                  ("Mahal hacmi (V)", f"{float(_h7113.get('hacim_m3', 0)):,.2f} m³"),
                                  ("Hava değişim sayısı (N)", f"{float(_h7113.get('hava_degisimi_1h', 0)):,.2f} 1/h"),
                                  ("Hesap debisi (Q = V × N)", f"{float(_h7113.get('debi_m3h', 0)):,.0f} m³/h"),
                                  ("Hesap debisi", f"{float(_h7113.get('debi_m3s', 0)):,.3f} m³/s"),
                              ]
                              _tab7113 = doc.add_table(rows=0, cols=2); _tab7113.style = "Table Grid"
                              for _lab, _val in _rows7113:
                                  _cells = _tab7113.add_row().cells; _cells[0].text = _lab; _cells[1].text = _val
                              _pn = doc.add_paragraph("Hesap yöntemi: Q = V × N. N değeri, yalnızca ilgili mahal ve mevzuat koşulu için geçerli olan düzenlemeden alınmalıdır. Sığınak ve diğer mahaller için kullanılacak katsayı, ilgili mevzuat/standart ve onaylı tasarım kriteriyle doğrulanmalıdır. (BYKHY Madde 60/2 ve Madde 85)")

                  if _bk == "bolum_79":
                      _79_rapor_maddeleri = [('1', 'Basınçlandırma zorunluluğu — yüksek merdiven kovaları', "Konutlar hariç, merdiven kovası yüksekliği 30,50 m'den fazla olan binalarda kaçış merdivenleri basınçlandırılır. Bodrum ve üst katlara hizmet eden merdiven aynı yuvada olsa dahi, gerekli yangına dayanımlı ve duman sızdırmaz ayırma ile ayrı çıkış sağlanmışsa üst katların yüksekliği esas alınır. (BYKHY Madde 89, 1)"), ('2', 'Dört kattan fazla bodrum katı', 'Bodrum kat sayısı dörtten fazla olan binalarda bodrum katlara hizmet veren kaçış merdivenleri basınçlandırılır. (BYKHY Madde 89, 2)'), ('3', 'Yüksek konutlarda basınçlandırma', "Yapı yüksekliği 51,50 m'den yüksek olan konutların kaçış merdivenlerinin basınçlandırılması zorunludur. (BYKHY Madde 89, 3)"), ('4', 'Acil durum asansörü kuyusu', 'Acil durum asansörü kuyularının yangın etkisi altında kalmaması için basınçlandırılması gerekir. (BYKHY Madde 89, 4)'), ('5', 'Kapalı ve açık kapı durumunda basınç farkı', 'Bütün kapılar kapalıyken merdiven yuvası ile bina kullanım alanları arasındaki basınç farkı en az 50 Pa; açık kapı durumu için en az 15 Pa olmalıdır. (BYKHY Madde 89, 5)'), ('6', 'Yangın güvenlik holü ile basınç dağılımı', 'Yangın güvenlik holü de basınçlandırılıyorsa merdiven tarafındaki basınç, hol tarafındaki basınçtan daha yüksek olacak şekilde dağılım oluşturulur. (BYKHY Madde 89, 6)'), ('7', 'Kapı açma kuvveti', 'Basınçlı hava ve otomatik kapı kapatıcısının etkisi birlikte dikkate alındığında, kapıyı açmak için kapı koluna uygulanması gereken kuvvet 110 N değerini aşmamalıdır. (BYKHY Madde 89, 7)'), ('8', 'Açık kapılarda hava hızı', 'Birbirini takip eden iki kat kapısı ile dışarı tahliye kapısı tam açıkken, her bir tam açık kapı için ortalama hava hızı en az 1 m/s olmalıdır. (BYKHY Madde 89, 8)'), ('9', 'Açık kapı ve sızıntı alanlarının tasarıma dahil edilmesi', 'Tasarımda en az iki iç kapının ve bir dış tahliye kapısının açık olacağı kabul edilir; diğer kapalı kapıların sızıntı alanları da hesaba katılır ve bina kat sayısına göre açık iç kapı sayısı artırılır. (BYKHY Madde 89, 9)'), ('10', 'Sızıntı debisinin karşılanması', 'Basınçlandırma havası debisi, sızıntı alanlarından çevreye oluşan hava akışlarını karşılayacak yeterlilikte olmalıdır. (BYKHY Madde 89, 10)'), ('11', 'Aşırı basıncın sınırlandırılması', 'Merdiven içinde aşırı basınç oluşmasını önlemek için aşırı basınç damperi ve frekans kontrollü fan gibi önlemler sağlanır. (BYKHY Madde 89, 11)'), ('12', 'Dış hava emişi ve üfleme noktaları', "Basınçlandırma havası doğrudan dışarıdan alınmalı ve egzoz çıkışlarından en az 5 m uzakta olmalıdır. Yüksekliği 25 m'den fazla kapalı merdivenlerde birden fazla üfleme noktası gerekir; iki noktalı düzende aralarındaki düşey mesafe en az merdiven yüksekliğinin yarısıdır. Yapı yüksekliği 51,50 m'den fazla ise her katta veya en çok üç katta bir üfleme yapılır. (BYKHY Madde 89, 12)"), ('13', 'Dış hava emişinde duman algılama', 'Basınçlandırma fanının dış hava emişine algılayıcı yerleştirilir; duman algılanması hâlinde fan otomatik durdurulur. (BYKHY Madde 89, 13)'), ('14', 'Yangın alarm sistemiyle otomatik çalıştırma', 'Basınçlandırma sistemi yangın algılama ve uyarı sistemi tarafından otomatik olarak çalıştırılmalıdır. (BYKHY Madde 89, 14)'), ('15', 'Elle çalıştırma ve durdurma', 'Basınçlandırma fanının elle çalıştırılıp durdurulabilmesi için açma-kapatma anahtarı bulunmalıdır. (BYKHY Madde 89, 15)'), ('16', 'Basınçlandırma olmayan merdivenlerde havalandırma', 'Kaçış merdiveni basınçlandırılmamışsa merdiven bölümünde açılabilir pencere veya sürekli havalandırma sağlayan tepe penceresi bulunmalıdır. (BYKHY Madde 89, 16)'), ('17', 'Mevcut binalarda basınçlandırma', "Mevcut binalarda dörtten fazla bodrum kata hizmet veren kaçış merdivenleri ile merdiven kovası yüksekliği 51,50 m'den fazla olan kaçış merdivenleri, Madde 89 esaslarına göre basınçlandırılır. (BYKHY Madde 163, 1)")]
                      doc.add_heading("7.9.1 MERDİVEN BASINÇLANDIRMA SİSTEMİ YÖNETMELİK ESASLARI", level=4)
                      for _no79, _baslik79, _metin79 in _79_rapor_maddeleri:
                          if not bool(st.session_state.get(f"yangin_791_madde_{_no79}", True)):
                              continue
                          if not bool(st.session_state.get("yangin_791_yonetmelik_atiflari", True)):
                              _metin79 = _yangin_mevzuat_atiflarini_kaldir(_metin79)
                          _p79 = doc.add_paragraph()
                          _r79 = _p79.add_run(f"({_no79}) {_baslik79}: ")
                          _r79.bold = True
                          _p79.add_run(_metin79)
                      for _ekno79, _ek79 in enumerate(st.session_state.get("yangin_791_ek_maddeler", []), start=len(_79_rapor_maddeleri)+1):
                          _p79 = doc.add_paragraph()
                          _r79 = _p79.add_run(f"({_ekno79}) {_ek79.get('baslik', '')}: ")
                          _r79.bold = True
                          _p79.add_run(str(_ek79.get("metin", "")))
                      doc.add_heading("7.9.2 MERDİVEN BASINÇLANDIRMA HESAPLARI", level=4)
                      _79_rapor_hesaplari = st.session_state.get("yangin_79_rapor_hesaplari", [])
                      if not _79_rapor_hesaplari:
                          doc.add_paragraph("Merdiven hesaplaması yapılmamış veya rapora aktarılacak merdiven seçilmemiştir.")
                      # Her seçili merdiven, yangin.py tarafından ayrı bir kayıt olarak aktarılır.
                      # Kayıtlar birleştirilmeden kendi başlıkları ve hesap tablolarıyla yazdırılır.
                      for _h79 in _79_rapor_hesaplari:
                          _ham_merdiven_adi79 = str(_h79.get("ad", "YAN. MER. 01"))
                          _merdiven_sira79 = "01"
                          import re as _re_merdiven79
                          _m79 = _re_merdiven79.search(r"(\d+)\s*$", _ham_merdiven_adi79)
                          if _m79:
                              _merdiven_sira79 = _m79.group(1).zfill(2)
                          doc.add_heading(f"YANGIN MERDİVENİ BASINÇLANDIRMA FANI {_merdiven_sira79}", level=5)
                          # Excel'deki hesap sıralamasına benzer ayrıntılı rapor tablosu:
                          # Girdi, formül/işlem ve sonuç ayrı sütunlarda gösterilir.
                          _t79 = doc.add_table(rows=1, cols=3)
                          _t79.style = "Table Grid"
                          _t79.autofit = True
                          _baslik_hucreleri79 = _t79.rows[0].cells
                          _baslik_hucreleri79[0].text = "HESAP KALEMİ / GİRDİ"
                          _baslik_hucreleri79[1].text = "FORMÜL / İŞLEM"
                          _baslik_hucreleri79[2].text = "DEĞER / SONUÇ"
                          _gen_cm79 = float(_h79.get("menfez_genislik_cm", _h79.get("menfez_kenar_cm", 0)) or 0)
                          _yuk_cm79 = float(_h79.get("menfez_yukseklik_cm", _h79.get("menfez_kenar_cm", 0)) or 0)
                          _menfez_m279 = float(_h79.get("secilen_menfez_alan", 0) or 0)
                          _menfez_top_m279 = float(_h79.get("secilen_menfez_toplam_alan", 0) or 0)
                          _q1_79 = float(_h79.get("q1", 0) or 0)
                          _q2_79 = float(_h79.get("q2", 0) or 0)
                          _qtop79 = float(_h79.get("toplam_debi", _q1_79 + _q2_79) or 0)
                          _kapali79 = int(_h79.get("kapali_adet", 0) or 0)
                          _acik79 = int(_h79.get("acik_adet", 0) or 0)
                          _men_ad79 = int(_h79.get("menfez_adet", 0) or 0)
                          _fan_ad79 = int(_h79.get("fan_adet", 1) or 1)
                          _kayip79 = float(_h79.get("kayip", 0) or 0)
                          _em_or79 = float(_h79.get("emniyet_orani", 10) or 0)
                          _em_de79 = float(_h79.get("emniyet_degeri", 0) or 0)
                          _em_top79 = float(_h79.get("emniyetli_basinc", 0) or 0)
                          _bas79 = float(_h79.get("basinc", 0) or 0)
                          _hid_kw79 = float(_h79.get("fan_hidrolik_kw", 0) or 0)
                          _motor_kw79 = float(_h79.get("fan_motor_kw", 0) or 0)
                          _satirlar79 = [
                              ("Kapalı kapı adedi", "", str(_kapali79)),
                              ("Kapı başına sızıntı alanı", "Ae", f"{float(_h79.get('sizinti_alani', 0) or 0):.4f} m²"),
                              ("Kapalı kapı basınç farkı", "ΔP = 50 Pa", f"{float(_h79.get('kapali_delta_p', 50) or 50):.1f} Pa"),
                              ("Q1 — Sızıntı debisi (emniyet dâhil)", "Q1 = 0,83 × (N × Ae) × √ΔP × 1,5 × 3600", f"{_q1_79:,.2f} m³/h"),
                              ("Açık kapı adedi", "", str(_acik79)),
                              ("Kapı genişliği", "", f"{float(_h79.get('kapi_genislik_m', 1) or 0):.2f} m"),
                              ("Kapı yüksekliği", "", f"{float(_h79.get('kapi_yukseklik_m', 2.4) or 0):.2f} m"),
                              ("Açık kapı hava hızı", "", f"{float(_h79.get('kapi_hava_hizi', 1) or 0):.2f} m/s"),
                              ("Q2 — Açık kapı debisi", "Q2 = N × genişlik × yükseklik × hız × 3600 × 1,10", f"{_q2_79:,.2f} m³/h"),
                              ("Toplam hava debisi", "Q = Q1 + Q2", f"{_qtop79:,.2f} m³/h"),
                              ("Menfez adedi", "", str(_men_ad79)),
                              ("Menfez başına debi", "Q / menfez adedi", f"{(_qtop79 / _men_ad79 if _men_ad79 else 0):,.2f} m³/h"),
                              ("Menfez tasarım hava hızı", "", f"{float(_h79.get('menfez_hiz', 5) or 0):.2f} m/s"),
                              ("Gerekli efektif alan / menfez", "A = (Q / adet) / (v × 3600)", f"{float(_h79.get('menfez_alan', 0) or 0):.4f} m²"),
                              ("Seçilen menfez ölçüsü", "Genişlik × yükseklik", f"{_gen_cm79:.0f} × {_yuk_cm79:.0f} cm"),
                              ("Seçilen menfez alanı / adet", "(genişlik × yükseklik) / 10.000", f"{_menfez_m279:.4f} m²"),
                              ("Seçilen menfez toplam alanı", "Alan / adet × menfez adedi", f"{_menfez_top_m279:.4f} m²"),
                              ("Şaft kanal kayıpları", "", f"{float(_h79.get('saft_kaybi', 0) or 0):.1f} Pa"),
                              ("Menfez basınç kaybı", "", f"{float(_h79.get('menfez_kaybi', 0) or 0):.1f} Pa"),
                              ("Panjur ve taze hava alış kaybı", "", f"{float(_h79.get('panjur_kaybi', 0) or 0):.1f} Pa"),
                              ("Pozitif basınç", "", f"{float(_h79.get('pozitif_basinc', 0) or 0):.1f} Pa"),
                              ("Basınç kayıpları toplamı", "Şaft + menfez + panjur + pozitif basınç", f"{_kayip79:,.1f} Pa"),
                              ("Emniyet oranı", "", f"%{_em_or79:g}"),
                              ("Emniyet payı", "Kayıp toplamı × emniyet oranı / 100", f"{_em_de79:,.1f} Pa"),
                              ("Emniyet dâhil basınç", "Kayıp toplamı + emniyet payı", f"{_em_top79:,.1f} Pa"),
                              ("Seçilen Fan Basıncı", "", f"{_bas79:,.0f} Pa"),
                              ("Seçilen fan debisi", "", f"{float(_h79.get('fan_basina_secilen_debi', _h79.get('fan_debisi', _qtop79)) or 0):,.2f} m³/h / fan"),
                              ("Toplam seçilen fan kapasitesi", "Seçilen fan debisi × fan adedi", f"{float(_h79.get('fan_debisi', _qtop79) or 0):,.2f} m³/h"),
                              ("Seçilen Fan Basıncı", "Emniyet dâhil", f"{float(_h79.get('fan_secilen_basinc', _bas79) or 0):,.0f} Pa"),
                              ("Fan Gücü", "Seçilen fan elektrik gücü", f"{float(_h79.get('fan_elektrik_gucu', _motor_kw79) or _motor_kw79):.2f} kW"),
                              ("Fan Adeti", "", str(_fan_ad79)),
                          ]
                          if _h79.get("fan_poz_rapora_ekle", True):
                              _poz_index79 = next((i for i, row in enumerate(_satirlar79) if row[0] == "Fan Adeti"), len(_satirlar79))
                              _satirlar79.insert(_poz_index79, ("Cihaz Poz No", "Basınç ve fan debisi kademesine göre seçim", str(_h79.get('fan_poz', '—') or '—')))
                          # Görseldeki önceki rapor düzeni: sabit sütun oranları,
                          # açık mavi bölüm bantları, sıkı hücre boşlukları ve küçük yazı.
                          from docx.shared import Cm, Pt
                          from docx.enum.text import WD_ALIGN_PARAGRAPH
                          from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
                          from docx.oxml import OxmlElement
                          from docx.oxml.ns import qn
                          _t79.alignment = WD_TABLE_ALIGNMENT.CENTER
                          _t79.autofit = False
                          _genislikler79 = [Cm(4.8), Cm(5.4), Cm(5.6)]
                          for _satir79 in _t79.rows:
                              for _i79, _hucre79 in enumerate(_satir79.cells):
                                  _hucre79.width = _genislikler79[_i79]
                                  _hucre79.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                          for _i79, _baslik_hucre79 in enumerate(_baslik_hucreleri79):
                              _baslik_hucre79.width = _genislikler79[_i79]
                              _baslik_hucre79.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                              _shd79 = OxmlElement('w:shd'); _shd79.set(qn('w:fill'), 'D9E2F3'); _baslik_hucre79._tc.get_or_add_tcPr().append(_shd79)
                          _bolumler79 = {
                              'Kapalı kapı adedi': '1. HAVA DEBİSİ HESABI',
                              'Menfez adedi': '2. MENFEZ BOYUTLANDIRMASI',
                              'Şaft kanal kayıpları': '3. BASINÇ KAYIPLARI VE EMNİYET',
                              'Seçilen fan debisi': '4. FAN SEÇİMİ — SONUÇ ÖZETİ',
                          }
                          for _etiket79, _formul79, _deger79 in _satirlar79:
                              if _etiket79 in _bolumler79:
                                  _bolum_satir79 = _t79.add_row()
                                  _bolum_hucre79 = _bolum_satir79.cells
                                  _bolum_hucre79[0].merge(_bolum_hucre79[1]).merge(_bolum_hucre79[2])
                                  _bolum_hucre79[0].text = _bolumler79[_etiket79]
                                  _bolum_hucre79[0].width = Cm(15.8)
                                  _bolum_hucre79[0].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                                  _shd79 = OxmlElement('w:shd'); _shd79.set(qn('w:fill'), 'D9E2F3'); _bolum_hucre79[0]._tc.get_or_add_tcPr().append(_shd79)
                                  for _p79 in _bolum_hucre79[0].paragraphs:
                                      _p79.paragraph_format.space_before = Pt(0); _p79.paragraph_format.space_after = Pt(0)
                                      for _r79 in _p79.runs:
                                          _r79.bold = True; _r79.font.name = 'Times New Roman'; _r79.font.size = Pt(9.5)
                              _c79 = _t79.add_row().cells
                              for _i79, _icerik79 in enumerate((_etiket79, _formul79, _deger79)):
                                  _c79[_i79].text = str(_icerik79)
                                  _c79[_i79].width = _genislikler79[_i79]
                                  _c79[_i79].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                          # Tablo başlığı ve gövdesinde aynı font/boşluk; sonuç sütunu hizalı.
                          for _satir79 in _t79.rows:
                              for _i79, _hucre79 in enumerate(_satir79.cells):
                                  for _p79 in _hucre79.paragraphs:
                                      _p79.paragraph_format.space_before = Pt(0)
                                      _p79.paragraph_format.space_after = Pt(0)
                                      _p79.paragraph_format.line_spacing = 1.0
                                      if _i79 == 2 and len(_satir79.cells) == 3:
                                          _p79.alignment = WD_ALIGN_PARAGRAPH.LEFT
                                      for _r79 in _p79.runs:
                                          _r79.font.name = 'Times New Roman'
                                          _r79._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), 'Times New Roman')
                                          _r79.font.size = Pt(9.5)
                          for _c79 in _baslik_hucreleri79:
                              for _p79 in _c79.paragraphs:
                                  for _r79 in _p79.runs:
                                      _r79.bold = True
                                      _r79.font.name = 'Times New Roman'; _r79.font.size = Pt(9.5)


                  # 7.10 Asansör basınçlandırma — seçilen mevzuat maddeleri ve kullanıcı ekleri
                  if _bk == "bolum_710":
                      doc.add_heading("7.10.1 ASANSÖR BASINÇLANDIRMA SİSTEMİ YÖNETMELİK ESASLARI", level=4)
                      _maddeler710_rapor = [("1", "Acil durum asansörü kuyusunun basınçlandırılması", "Acil durum asansörü kuyusunun yangın etkisi altında kalmasını önlemek amacıyla basınçlandırılması gerekir. (BYKHY Madde 89, 4)")]
                      for _no710, _bas710, _met710 in _maddeler710_rapor:
                          if not bool(st.session_state.get(f"yangin_710_madde_{_no710}", True)):
                              continue
                          if not bool(st.session_state.get("yangin_710_yonetmelik_atiflari", True)):
                              _met710 = _yangin_mevzuat_atiflarini_kaldir(_met710)
                          _p710 = doc.add_paragraph()
                          _r710 = _p710.add_run(f"({_no710}) {_bas710}: ")
                          _r710.bold = True
                          _p710.add_run(_met710)
                      for _ekno710, _ek710 in enumerate(st.session_state.get("yangin_710_ek_maddeler", []), start=len(_maddeler710_rapor)+1):
                          _p710 = doc.add_paragraph()
                          _r710 = _p710.add_run(f"({_ekno710}) {_ek710.get('baslik', '')}: ")
                          _r710.bold = True
                          _p710.add_run(str(_ek710.get("metin", "")))
                      _h710 = st.session_state.get("yangin_710_rapor_hesap", {})
                      doc.add_heading("7.10.2 ASANSÖR BASINÇLANDIRMA HESAPLARI", level=4)
                      if not _h710 or not _h710.get("fanlar"):
                          doc.add_paragraph("Asansör basınçlandırma fanı seçilmemiş veya hesap yapılmamıştır.")
                      else:
                          from docx.shared import Cm, Pt
                          from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
                          from docx.oxml import OxmlElement
                          from docx.oxml.ns import qn
                          for _fan710 in _h710.get("fanlar", []):
                              _fanhead = doc.add_heading(_fan710.get("rapor_adi", "ASANSÖR BASINÇLANDIRMA FANI"), level=5)
                              _fanhead.paragraph_format.space_before = Pt(6)
                              _t710 = doc.add_table(rows=1, cols=3); _t710.style = "Table Grid"; _t710.autofit = False
                              _head710 = _t710.rows[0].cells
                              for _i, _txt in enumerate(("HESAP KALEMİ", "FORMÜL / İŞLEM", "DEĞER / SONUÇ")):
                                  _head710[_i].text = _txt
                              _rows710 = [
                                  ("1. HAVA DEBİSİ HESABI", "", ""),
                                  ("Kapalı kapı adedi", "N", str(_fan710.get("n_kapali", 0))),
                                  ("Basınç farkı", "ΔP", f"{_fan710.get('dp1', 50):.1f} Pa"),
                                  ("Kapı başına sızıntı alanı", "Ae", f"{_fan710.get('ae', .06):.3f} m²"),
                                  ("Q1 — Sızıntı debisi (%50 emniyet dâhil)", "0,83 × (N × Ae) × √ΔP × 1,5 × 3600", f"{_fan710.get('q1', 0):,.2f} m³/h"),
                                  ("2. AÇIK KAPI DEBİSİ", "", ""),
                                  ("Açık kapı adedi", "N", str(_fan710.get("n_acik", 0))),
                                  ("Kapı ölçüsü", "Genişlik × yükseklik", f"{_fan710.get('kapi_gen', 0):.2f} × {_fan710.get('kapi_yuk', 0):.2f} m"),
                                  ("Kapı alanı", "Ae = genişlik × yükseklik", f"{_fan710.get('ae2', 0):.3f} m²"),
                                  ("Açık kapı debisi Q2", "V × Ae × N × 3600", f"{_fan710.get('q2', 0):,.2f} m³/h"),
                                  ("Q2 (%10 emniyet dâhil)", "Q2 × 1,10", f"{_fan710.get('q2_em', 0):,.2f} m³/h"),
                                  ("3. TOPLAM HAVA DEBİSİ", "Q1 + Q2", f"{_fan710.get('qtop', 0):,.2f} m³/h; seçim: {_fan710.get('qsec', 0):,.0f} m³/h"),
                                  ("4. BASINÇ KAYIPLARI VE EMNİYET", "", ""),
                                  ("Şaft kanal kaybı", "", f"{_fan710.get('saft', 0):.1f} Pa"),
                                  ("Menfez kaybı", "", f"{_fan710.get('menfez', 0):.1f} Pa"),
                                  ("Panjur ve taze hava alış kaybı", "", f"{_fan710.get('panjur', 0):.1f} Pa"),
                                  ("Pozitif basınç", "", f"{_fan710.get('pozitif', 0):.1f} Pa"),
                                  ("Basınç kayıpları toplamı", "", f"{_fan710.get('saft', 0) + _fan710.get('menfez', 0) + _fan710.get('panjur', 0) + _fan710.get('pozitif', 0):.1f} Pa"),
                                  ("Toplam kayıp / emniyet payı", f"Emniyet %{_fan710.get('emniyet_orani', 10):g}", f"{_fan710.get('emniyet', 0):.1f} Pa"),
                                  ("Emniyet dahil basınç", "Kayıp toplamı + emniyet payı", f"{_fan710.get('kayip', 0) + _fan710.get('emniyet', 0):.1f} Pa"),
                                  ("Seçilen Fan Basıncı", "", f"{_fan710.get('basinc', 0):.0f} Pa"),
                                  ("5. FAN SEÇİMİ — SONUÇ ÖZETİ", "", ""),
                                  ("Seçilen fan debisi", "", f"{_fan710.get('qsec', 0):,.0f} m³/h"),
                                  ("Toplam seçilen fan kapasitesi", "Seçilen fan debisi × fan adedi", f"{float(_fan710.get('qsec', 0) or 0) * max(1, int(_fan710.get('fan_adedi', 1) or 1)):,.0f} m³/h"),
                                  ("Seçilen Fan Basıncı", "Emniyet dahil basınç", f"{_fan710.get('basinc', 0):.0f} Pa"),
                                  ("Fan Gücü", "Seçilen fan elektrik gücü", f"{_fan710.get('motor', 0):.2f} kW"),
                                  ("Fan Adeti", "", str(max(1, int(_fan710.get('fan_adedi', 1) or 1)))),
                                  ("Cihaz Poz No", "Basınç ve fan debisi kademesine göre seçim", str(_fan710.get("poz_no", "Uygun poz bulunamadı"))),
                                  ("Fan tipi", "", str(_fan710.get("fan_tip", "Asansör basınçlandırma fanı"))),
                              ]
                              _width710=[Cm(4.8),Cm(5.4),Cm(5.6)]
                              for _rowdata in _rows710:
                                  _cells=_t710.add_row().cells
                                  if _rowdata[1]=="" and _rowdata[2]=="":
                                      _cells[0].merge(_cells[1]).merge(_cells[2]); _cells[0].text=_rowdata[0]
                                      _sh=OxmlElement('w:shd'); _sh.set(qn('w:fill'),'D9E2F3'); _cells[0]._tc.get_or_add_tcPr().append(_sh)
                                      for _p in _cells[0].paragraphs:
                                          for _rr in _p.runs: _rr.bold=True
                                  else:
                                      for _i,_v in enumerate(_rowdata): _cells[_i].text=str(_v)
                              for _row in _t710.rows:
                                  for _i,_cell in enumerate(_row.cells):
                                      _cell.width=_width710[_i]; _cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
                                      for _p in _cell.paragraphs:
                                          _p.paragraph_format.space_before=Pt(0); _p.paragraph_format.space_after=Pt(0); _p.paragraph_format.line_spacing=1.0
                                          for _rr in _p.runs:
                                              _rr.font.name='Times New Roman'; _rr._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'Times New Roman'); _rr.font.size=Pt(9.5)
                              for _cell in _head710:
                                  _sh=OxmlElement('w:shd'); _sh.set(qn('w:fill'),'D9E2F3'); _cell._tc.get_or_add_tcPr().append(_sh)
                                  for _rr in _cell.paragraphs[0].runs: _rr.bold=True


                  # 7.3 Yangın Dolabı Sistemi — rapor içeriği
                  if _bk == "bolum_73":
                      doc.add_heading("7.3.1 BİNA İÇİ HORTUM SİSTEMİ YÖNETMELİK ESASLARI VE TASARIM KRİTERLERİ", level=4)
                      _yd_esaslari_rapor = [
                          ("1", "Yangın dolabı yapılması", "Yüksek binalarda; toplam kapalı kullanım alanı 1000 m²’den büyük imalathane, atölye, depo, otel, motel, sağlık, toplanma amaçlı ve eğitim binalarında ve kapalı kullanım alanı 2000 m²’den büyük binalarda yangın dolabı yapılması zorunludur. (BYKHY Madde 94, 1/b/1)"),
                          ("2", "Yangın dolaplarının yerleşimi", "Yangın dolapları her katta ve yangın duvarları ile ayrılmış her bölümde, aralarındaki uzaklık 30 m’yi geçmeyecek şekilde düzenlenir. Yağmurlama sistemi ve katlarda itfaiye su alma ağzı bulunması hâlinde bu mesafe 45 m’ye kadar çıkarılabilir. (BYKHY Madde 94, 1/b/2)"),
                          ("3", "Yerleşim yeri ve erişilebilirlik", "Dolapların mümkün olduğunca koridor çıkışları ve merdiven sahanlıkları yakınına, kolay görülebilecek ve acil durumda kolay erişilebilecek yerlere yerleştirilmesi esastır. (BYKHY Madde 94, 1/b/2)"),
                          ("4", "Dolap ve kabin özellikleri", "Dolap veya kabin, gerekli yangın söndürme cihazlarının yerleştirilmesine izin verecek büyüklükte olmalı; hortum ve cihazların yangın sırasında kullanımını zorlaştırmamalı ve yalnızca yangın söndürme amacıyla kullanılmalıdır. (BYKHY Madde 94, 1/b/3)"),
                          ("5", "Yuvarlak yarı-sert hortumlu dolaplar", "Hortum serme ve bağlama konusunda eğitimli personel veya itfaiye görevlisi bulunmayan yapılarda TS EN 671-1’e uygun yuvarlak yarı-sert hortumlu yangın dolapları kullanılır. Hortum TS EN 694’e uygun, çapı 25 mm ve uzunluğu en fazla 30 m olmalıdır. (BYKHY Madde 94, 1/b/4)"),
                          ("6", "Yuvarlak yarı-sert hortumlu dolaplarda debi ve basınç", "İçinde itfaiye su alma ağzı bulunmayan yuvarlak yarı-sert hortumlu yangın dolaplarında tasarım debisi 100 L/dak ve lüle girişindeki tasarım basıncı 400 kPa olmalıdır. Lüle giriş basıncı 700 kPa’ı aşarsa basınç düşürücü kullanılır. (BYKHY Madde 94, 1/b/6) (BYKHY Madde 94, 1/b/5)"),
                          ("7", "Yassı hortumlu yangın dolapları", "Yetişmiş yangın söndürme görevlisi bulundurulması gereken yapılarda TS EN 671-2’ye uygun yassı hortumlu dolaplar kullanılabilir. Hortum anma çapı 50 mm’yi, uzunluğu 20 m’yi geçmemelidir. Tasarım debisi 400 L/dak ve lüle girişindeki basınç 600 kPa olmalıdır. (BYKHY Madde 94, 1/b/6)"),
                          ("8", "Yassı hortumlu dolaplarda basınç kontrolü", "Yassı hortumlu sistemlerde lüle girişindeki basıncın 900 kPa’ı aşması hâlinde basınç düşürücü kullanılır. (BYKHY Madde 94, 1/b/6)"),
                          ("9", "Periyodik bakım", "Yangın dolapları ve hortum makara sistemlerinin TS EN 671-3’te belirtilen periyodik bakımları bina sahibi, yönetici veya sorumlu bina yetkilisi tarafından yaptırılmalıdır. (BYKHY Madde 94, 1/b/7)"),
                          ("10", "Kat bağlantı vanaları ve itfaiye su alma ağızları", "İtfaiye su alma hattı kapsamında, yüksek binalar ile kat alanı 1.000 m²’den fazla olan alışveriş merkezleri, otoparklar ve benzeri yerlerde ıslak veya kuru sabit boru sistemi üzerinde itfaiye personeli ve eğitilmiş personelin kullanımına imkân sağlayan bağlantı ağızları bırakılır. Bu bağlantı ağızları kaçış merdiveni veya yangın güvenlik holü gibi korunmuş mekânlarda düzenlenir. Bir boyutu 60 m’yi geçen katlarda yangın dolabı ve itfaiye su alma ağzı yapılması gerekir. (BYKHY Madde 94, 1/a/1)"),
                          ("11", "İtfaiye su alma ağzına erişim mesafesi", "Herhangi bir noktadan itfaiye su alma ağzına olan mesafe 60 m’den fazla olamaz. Sabit boru tesisatı üzerindeki bütün hortum bağlantıları itfaiyenin kullandığı normlarda Storz tip 50 mm veya 65 mm çapında olur. (BYKHY Madde 94, 1/a/2-3)"),
                          ("12", "İtfaiye su verme ağzı", "Yüksek binalarda veya bina oturma alanı 1.000 m²’den büyük binalarda veya cephe genişliği 75 m’yi aşan binalarda, itfaiyenin sisteme dışarıdan su basabilmesi için sulu yangın söndürme sistemlerine en az 100 mm nominal çapında itfaiye su verme bağlantısı yapılır. İtfaiye su verme bağlantısında iki adet 65 mm Storz tip rakor ve çek valf bulunur. İtfaiye araçlarının bağlantı ağzına ulaşma mesafesi 18 m’den fazla olamaz. (BYKHY Madde 97, 1)"),
                          ("13", "Yangın dolapları ve hortum bağlantı muslukları", "Yangın dolapları ve hortum bağlantı muslukları TS 2217’e uygun olacaktır."),
                          ("14", "Yangın dolaplarında kullanılacak hortum ve yerleşim yüksekliği", "Yangın dolapları içerisinde hortum olarak; kirlenme, çürüme ve küflenme göz önüne alınarak kurutmaya da gerek olmayan, basınca dayanıklı 1” çapında kauçuk hortumlar kullanılacaktır. Yangın dolapları yerden 80 cm ila 120 cm yükseklikte olacak şekilde yerleştirilecektir."),
                          ("15", "Yangın dolabı gövde ve su giriş tipi", "Yangın dolapları 1.5 mm DKP saçtan mamul, makaradan gövde içerisine su girişi yapabilecek tipte olacaktır."),
                          ("16", "Yangın dolabı boru sistemi", "Yangın dolapları sprinkler sistemi kolonlarından hat alınarak değil bağımsız boru sistemi olarak tasarlanmıştır."),
                          ("17", "İtfaiye su alma ağızlarının tesis edilmesi ve özellikleri", "Binada yangının büyümesi durumunda itfaiyenin ve eğitilmiş personelin yangına müdahale edebilmesi için kaçış merdiven yuvaları içerisinde, ayrıca itfaiye su alma ağızları da tesis edilecektir. İtfaiye su alma ağızları DIN normlarına uygun vanalı, 2½” çapında olacak ve her bağlantı ağzında 2½” x 2” ara rakor ve zincirli kapakları takılı halde bulunacaktır. İtfaiye su alma ağızlarına, gerektiğinde B tipi (110’luk) veya C tipi (85’lik) yassı hortum takılarak yangına müdahale edilebilecektir."),
                          ("18", "İtfaiye su alma ağızlarının bağlantısı ve basıncı", "İtfaiye su alma ağızlarının bağlantısı doğrudan yangın kollektöründen yapılacaktır. Yangın merdiven yuvaları içinde yer alacak olan riser kolonlarına yerden yaklaşık 1.0-1.2 m yükseklikte olacak şekilde itfaiye su alma ağızları bağlantısı yapılacaktır. İtfaiye su alma ağızlarında yassı hortum ucundaki lans girişinde, akış halinde basınç 6 bar olacaktır. Ve 9 barı geçmemelidir."),
                      ]
                      for _no, _baslik_yd, _metin_yd in _yd_esaslari_rapor:
                          if not bool(st.session_state.get(f"yangin_731_madde_{_no}", True)):
                              continue
                          if not bool(st.session_state.get("yangin_731_yonetmelik_atiflari", True)):
                              _metin_yd = _yangin_mevzuat_atiflarini_kaldir(_metin_yd)
                          _pyd = doc.add_paragraph()
                          _r = _pyd.add_run(f"{_no}. {_baslik_yd}: ")
                          _r.bold = True
                          _pyd.add_run(_metin_yd)

                      # Programda çap tablosundan önce eklenen kullanıcı maddeleri
                      # rapora aynı sırayla ve otomatik numaralandırmayla aktarılır.
                      _cap_oncesi = st.session_state.get("yangin_731_maddeler_cap_oncesi", [])
                      _cap_sonrasi = st.session_state.get("yangin_731_maddeler_cap_sonrasi", [])
                      _ek_no = 19
                      for _madde in _cap_oncesi:
                          _pyd = doc.add_paragraph()
                          _r = _pyd.add_run(f"{_ek_no}. {str(_madde.get('baslik','')).strip()}: ")
                          _r.bold = True
                          _pyd.add_run(str(_madde.get('metin','')).strip())
                          _ek_no += 1

                      _cap_baslik = doc.add_paragraph()
                      _cap_run = _cap_baslik.add_run("YANGIN DOLAP SİSTEMİ İÇİN KULLANILAN ÇAP TABLOSU")
                      _cap_run.bold = True
                      _cap_tbl = doc.add_table(rows=1, cols=2)
                      _cap_tbl.style = "Table Grid"
                      _cap_tbl.rows[0].cells[0].text = "Dolap Sayısı"
                      _cap_tbl.rows[0].cells[1].text = "Boru Çapı"
                      for _ds, _bc in [("(1) Dolap", '2”'), ("2 ve daha fazla dolap", '2½”')]:
                          _cells = _cap_tbl.add_row().cells
                          _cells[0].text = _ds
                          _cells[1].text = _bc
                      for _madde in _cap_sonrasi:
                          _pyd = doc.add_paragraph()
                          _r = _pyd.add_run(f"{_ek_no}. {str(_madde.get('baslik','')).strip()}: ")
                          _r.bold = True
                          _pyd.add_run(str(_madde.get('metin','')).strip())
                          _ek_no += 1

                      doc.add_heading("7.3.2 BİNA İÇİ HORTUM SİSTEMİ TASARIM DEBİLERİ TESPİTİ", level=4)
                      doc.add_paragraph(
                          "Binaların Yangından Korunması Hakkında Yönetmelik Ek-8/C, bina tehlike sınıfına göre "
                          "yangın dolabı ve hidrant sistemi için ilâve edilecek su ihtiyaçlarını belirler. "
                          "Bu raporda yalnızca seçilen etkin yangın tehlike sınıfına karşılık gelen değer vurgulanmıştır."
                      )

                      _ek8c_verileri_rapor = [
                          ("Düşük tehlike", 100, 30),
                          ("Orta Tehlike-1-2", 100, 60),
                          ("Orta Tehlike-3-4", 100, 60),
                          ("Yüksek Tehlike", 200, 90),
                      ]
                      _etkin_73_rapor = str(st.session_state.get("yangin_722_etkin_sinif", "")).strip()
                      if not _etkin_73_rapor:
                          _etkin_73_rapor = str(st.session_state.get("yangin_722_otomatik_sinif", "")).strip()
                      _s73 = _etkin_73_rapor.lower().replace("–", "-").replace(" ", "")
                      if _s73.startswith("düşük"):
                          _ek8c_secili_rapor = "Düşük tehlike"
                      elif _s73.startswith("ortatehlike-1") or _s73.startswith("ortatehlike-2"):
                          _ek8c_secili_rapor = "Orta Tehlike-1-2"
                      elif _s73.startswith("ortatehlike-3") or _s73.startswith("ortatehlike-4"):
                          _ek8c_secili_rapor = "Orta Tehlike-3-4"
                      elif _s73.startswith("yüksek"):
                          _ek8c_secili_rapor = "Yüksek Tehlike"
                      else:
                          _ek8c_secili_rapor = ""

                      _t73 = doc.add_table(rows=1, cols=3)
                      _t73.style = "Table Grid"
                      for _cell, _txt in zip(_t73.rows[0].cells, [
                          "BİNA TEHLİKE SINIFI", "İLAVE YANGIN DOLABI DEBİSİ (L/dak)", "SÜRE (dak)"
                      ]):
                          _cell.text = _txt
                          for _pr in _cell.paragraphs:
                              for _run in _pr.runs:
                                  _run.bold = True
                      for _grup, _q_dolap, _sure in _ek8c_verileri_rapor:
                          _cc = _t73.add_row().cells
                          _cc[0].text = _grup
                          _cc[1].text = f"{_q_dolap:,}".replace(",", ".")
                          _cc[2].text = str(_sure)
                          if _grup == _ek8c_secili_rapor:
                              for _cell in _cc:
                                  _tcPr = _cell._tc.get_or_add_tcPr()
                                  _shd = OxmlElement("w:shd")
                                  _shd.set(qn("w:fill"), "FFF2CC")
                                  _tcPr.append(_shd)
                                  for _pr in _cell.paragraphs:
                                      for _run in _pr.runs:
                                          _run.bold = True

                      _ek8c_secili_kayit_rapor = next((x for x in _ek8c_verileri_rapor if x[0] == _ek8c_secili_rapor), None)
                      if _ek8c_secili_kayit_rapor:
                          _q73, _sure73 = _ek8c_secili_kayit_rapor[1], _ek8c_secili_kayit_rapor[2]
                          _p73sonuc = doc.add_paragraph()
                          _r = _p73sonuc.add_run("7.3 Tasarım Esası: ")
                          _r.bold = True
                          _p73sonuc.add_run(
                              f"Seçilen yangın tehlike sınıfı: {_etkin_73_rapor} → "
                              f"Yangın dolabı debisi: {_q73} L/dak → Süre: {_sure73} dk."
                          )
                          for _run in _p73sonuc.runs:
                              if _run.text.startswith("7.3 Tasarım Esası"):
                                  _run.bold = True

                      _src73 = doc.add_paragraph()
                      _src73.add_run(
                          "Kaynak: Binaların Yangından Korunması Hakkında Yönetmelik — Ek-8/C: "
                          "Yangın Dolapları ve Hidrant Sistemi İçin İlâve Edilecek Su İhtiyaçları."
                      ).italic = True

                      _pk = doc.add_paragraph()
                      _rk = _pk.add_run(
                          "Kısaltmalar: BYKHY – Binaların Yangından Korunması Hakkında Yönetmelik; "
                          "L/dak – litre/dakika; kPa – kilopaskal"
                      )
                      _rk.italic = True

                  # 7.4 Hidrant Sistemi
                  elif _bk == "bolum_74":
                      doc.add_heading("7.4.1 HİDRANT SİSTEMİ YÖNETMELİK ESASLARI VE TASARIM KRİTERLERİ", level=4)
                      _hidrant_esaslari_rapor = [
                          ("1", "Hidrant sisteminin amacı ve yerleşimi", "Yapıların yangından korunmasında, ilk müdahalede söndürülemeyen yangınlara dışarıdan müdahale edebilmek için mümkün olduğunca yapının veya binanın bütün çevresini kapsayacak şekilde hidrant sistemi tesis edilir. Hidrantların itfaiye araçlarının kolay yanaşabileceği ve bağlantı yapabileceği şekilde düzenlenmesi gerekir. (BYKHY Madde 95, 1)"),
                          ("2", "Hidrant sistemi tasarım debisi ve basıncı", "Hidrant sistemi dizayn debisi en az 1.900 L/dak olacak şekilde tasarlanır. Debi, binanın tehlike sınıfına göre artırılır. Hidrant çıkışında 700 kPa basınç olması gerekir. (BYKHY Madde 95, 2)"),
                          ("3", "Hidrantlar arası uzaklık", "Hidrantlar arası uzaklık çok riskli bölgelerde 50 m, riskli bölgelerde 100 m, orta riskli bölgelerde 125 m ve az riskli bölgelerde 150 m alınır. (BYKHY Madde 95, 3)"),
                          ("4", "Hidrantların bina çevresindeki konumu", "Normal şartlarda hidrantlar, korunan binalardan ortalama 5 ilâ 15 m kadar uzağa yerleştirilir. (BYKHY Madde 95, 4)"),
                          ("5", "Hidrant besleme borusu çapı", "Hidrant sistemine suyu sağlayan boru donanımında ring sistemi mevcut değil ise kullanılabilecek en düşük boru çapı 100 mm olacak şekilde ve hidrolik hesaba göre belirlenir. (BYKHY Madde 95, 5)"),
                          ("6", "Hidrant tipi ve hat kesme vanaları", "Sistemde kullanılacak hidrantların ilgili Türk Standartlarına uygun yerüstü yangın hidrantı olması gerekir. Hidrant yenilenmesi ve bakım işlemlerini kolaylaştırmak amacıyla uygun noktalarda yeraltı veya yerüstü yahut her iki tip hat kesme vanaları temin ve tesis edilir. (BYKHY Madde 95, 6)"),
                          ("7", "Yerleşim alanlarında dış hidrant sistemi", "İçerisinde her türlü kullanım alanı bulunan ve genel yerleşim alanlarından ayrı olarak planlanan yerleşim alanlarında yapılacak binaların taban alanları toplamının 5.000 m²’den büyük olması halinde dış hidrant sistemi yapılması mecburidir. Yönetmeliğin 7’nci maddesinin on ikinci fıkrası kapsamındaki alanlarda da dış hidrant sistemi yapılır. (BYKHY Madde 95, 7)"),
                          ("8", "İtfaiye araçlarının ulaşamadığı yerleşim alanları", "İtfaiye araçlarının giremediği veya manevra yapamadığı, ulaşım imkânı olmayan yerleşim mahallerinde uygun yerlere yerüstü yangın hidrantları veya pompa ile teçhiz edilmiş yeterli kapasitede yangın havuzları ve sarnıçları yapılır. (BYKHY Madde 95, 8)"),
                          ("9", "Bina çevresinde hidrant yerleşimi", "Bina çevresinde meydana gelebilecek yangınlara müdahale edilebilmesi, dışarıdan içeriye hortum serilerek su verilebilmesi ve itfaiye geldiği zaman su alabilmesi için hidrant sistemi kurulacaktır. Bina girişlerine, köşe başlarına ve açık otopark çevresine yakın yerlere hidrant yerleşimi yapılacaktır."),
                          ("10", "Hidrant sistemi ring hattı", "Hidrant sistemi için sulu söndürme sistemleri kollektöründen ayrı bir hat alınacak ve bina çevresinde ring sistemi oluşturulacaktır."),
                          ("11", "Hidrantların bina girişleri ve köşe başlarındaki yerleşimi", "Hidrantlar bina girişlerine ve köşe başlarına yakın olmak üzere yerleştirilecektir."),
                          ("12", "Hidrant sistemi boru malzemesi", "Sistemde yüksek yoğunluklu polietilen borular veya ductile borular kullanılacaktır."),
                          ("13", "Boru hatlarının toprak altı döşeme derinliği", "Sistemde kullanılan borular hem mekanik hasarları önlemek hem de donmaya karşı tedbir almak amacı ile en az 100 cm derinlikte toprak altına yerleştirilecektir."),
                          ("14", "Yerüstü hidrantları ve kesme vanaları", "Sistemde kullanılacak hidrantlar yer üstü yangın hidrantları olacaktır. Hidrant sisteminde, hidrant yenilenmesini ve bakım işlemlerinin yapılmasını kolaylaştıracak şekilde her hidrantın girişinde kesme vanaları yerleştirilecektir."),
                          ("15", "Kuru tip hidrant özellikleri", "İtfaiye elemanları ve eğitilmiş personelin kullanımına olanak verebilmesi için, çıkış ağızları 2 x 2½” iki çıkış ağızlı, anma boyutu 4” olan kuru tip hidrantlar monte edilecektir. (TS 2821/1)."),
                          ("16", "Hidrant otomatik boşaltma düzeni", "Hidrantların otomatik çalışan bir boşaltma düzeni olacak, hidrant vanası açıkken bu sistem kapalı olup, hidrant vanası kapatıldığında gövde de kalan su otomatik olarak boşalacaktır."),
                          ("17", "Hidrant ayağı ve drenaj düzeni", "Hidrant ayakları taş veya beton düz bir zemin üzerine oturtulacak olup, hidrant gövdesindeki suyun drenajı için kullanılacak otomatik tahliye donanımının çevresi küçük çakıl taşları ile doldurulacaktır."),
                          ("18", "Hortum bağlantı ağızlarının yüksekliği", "Hidrant üzerindeki hortum bağlantı ağızlarının yerden yüksekliği en az 45 cm olacak şekilde yerleştirilecektir."),
                          ("19", "Boru hatlarının flushing işlemi", "Yapım esnasında, boru içerisinde kalan yabancı malzemeleri temizlemek için su ile flushing yapılacaktır. Flushing esnasında, borular içerisindeki hız en az 3 m/s olacaktır."),
                      ]
                      for _no, _baslik_h, _metin_h in _hidrant_esaslari_rapor:
                          if not bool(st.session_state.get(f"yangin_741_madde_{_no}", True)):
                              continue
                          if not bool(st.session_state.get("yangin_741_yonetmelik_atiflari", True)):
                              _metin_h = _yangin_mevzuat_atiflarini_kaldir(_metin_h)
                          _p = doc.add_paragraph()
                          _r = _p.add_run(f"{_no}. {_baslik_h}: ")
                          _r.bold = True
                          _p.add_run(_metin_h)

                      _hidrant_ek_maddeler = st.session_state.get("yangin_741_maddeler_cap_oncesi", [])
                      _ek_hno = 20
                      for _madde in _hidrant_ek_maddeler:
                          _p = doc.add_paragraph()
                          _r = _p.add_run(f"{_ek_hno}. {str(_madde.get('baslik','')).strip()}: ")
                          _r.bold = True
                          _p.add_run(str(_madde.get('metin','')).strip())
                          _ek_hno += 1

                      _src74 = doc.add_paragraph()
                      _src74.add_run(
                          "Kaynak: Binaların Yangından Korunması Hakkında Yönetmelik — Madde 95: Hidrant sistemi."
                      ).italic = True

                      # 7.4.2 HİDRANT SİSTEMİ TASARIM DEBİSİ TESPİTİ
                      doc.add_heading("7.4.2 HİDRANT SİSTEMİ TASARIM DEBİSİ TESPİTİ", level=4)
                      doc.add_paragraph(
                          "BYKHY Ek-8/C'ye göre bina tehlike sınıfına bağlı olarak hidrant sistemi için ilave edilecek "
                          "su ihtiyacı aşağıdaki tablodan otomatik olarak seçilir. BYKHY Madde 95/2 gereği hidrant "
                          "sistemi dizayn debisi en az 1.900 L/dak olmalı ve hidrant çıkışında 700 kPa basınç sağlanmalıdır."
                      )

                      _ek8c_hidrant_verileri_rapor = [
                          ("Düşük tehlike", 400, 30),
                          ("Orta Tehlike-1-2", 400, 60),
                          ("Orta Tehlike-3-4", 1000, 60),
                          ("Yüksek Tehlike", 1500, 90),
                      ]
                      _etkin_74_rapor = str(st.session_state.get("yangin_722_etkin_sinif", "")).strip()
                      if not _etkin_74_rapor:
                          _etkin_74_rapor = str(st.session_state.get("yangin_722_otomatik_sinif", "")).strip()
                      _s74 = _etkin_74_rapor.lower().replace("–", "-").replace(" ", "")
                      if _s74.startswith("düşük"):
                          _ek8c_hidrant_secili_rapor = "Düşük tehlike"
                      elif _s74.startswith("ortatehlike-1") or _s74.startswith("ortatehlike-2"):
                          _ek8c_hidrant_secili_rapor = "Orta Tehlike-1-2"
                      elif _s74.startswith("ortatehlike-3") or _s74.startswith("ortatehlike-4"):
                          _ek8c_hidrant_secili_rapor = "Orta Tehlike-3-4"
                      elif _s74.startswith("yüksek"):
                          _ek8c_hidrant_secili_rapor = "Yüksek Tehlike"
                      else:
                          _ek8c_hidrant_secili_rapor = ""

                      _t74 = doc.add_table(rows=1, cols=3)
                      _t74.style = "Table Grid"
                      for _cell, _txt in zip(_t74.rows[0].cells, [
                          "BİNA TEHLİKE SINIFI", "İLAVE HİDRANT DEBİSİ (L/dak)", "SÜRE (dak)"
                      ]):
                          _cell.text = _txt
                          for _pr in _cell.paragraphs:
                              for _run in _pr.runs:
                                  _run.bold = True
                      for _grup, _q_hidrant, _sure in _ek8c_hidrant_verileri_rapor:
                          _cc = _t74.add_row().cells
                          _cc[0].text = _grup
                          _cc[1].text = f"{_q_hidrant:,}".replace(",", ".")
                          _cc[2].text = str(_sure)
                          if _grup == _ek8c_hidrant_secili_rapor:
                              for _cell in _cc:
                                  _tcPr = _cell._tc.get_or_add_tcPr()
                                  _shd = OxmlElement("w:shd")
                                  _shd.set(qn("w:fill"), "FFF2CC")
                                  _tcPr.append(_shd)
                                  for _pr in _cell.paragraphs:
                                      for _run in _pr.runs:
                                          _run.bold = True

                      _ek8c_hidrant_kayit_rapor = next(
                          (x for x in _ek8c_hidrant_verileri_rapor if x[0] == _ek8c_hidrant_secili_rapor),
                          None,
                      )
                      if _ek8c_hidrant_kayit_rapor:
                          _qh74, _sureh74 = _ek8c_hidrant_kayit_rapor[1], _ek8c_hidrant_kayit_rapor[2]
                          _p74sonuc = doc.add_paragraph()
                          _r = _p74sonuc.add_run("7.4.2 Tasarım Esası: ")
                          _r.bold = True
                          _p74sonuc.add_run(
                              f"Seçilen yangın tehlike sınıfı: {_etkin_74_rapor} → "
                              f"Hidrant ilave debisi: {_qh74} L/dak → Süre: {_sureh74} dk."
                          )

                      _src742 = doc.add_paragraph()
                      _src742.add_run(
                          "Kaynak: Binaların Yangından Korunması Hakkında Yönetmelik — Ek-8/C: "
                          "Yangın Dolapları ve Hidrant Sistemi İçin İlâve Edilecek Su İhtiyaçları; "
                          "Madde 95/2: Hidrant sistemi dizayn debisi ve çıkış basıncı."
                      ).italic = True
                      _pk742 = doc.add_paragraph()
                      _rk742 = _pk742.add_run(
                          "Kısaltmalar: BYKHY – Binaların Yangından Korunması Hakkında Yönetmelik; "
                          "L/dak – litre/dakika; kPa – kilopaskal"
                      )
                      _rk742.italic = True

                  # 7.5 Sprinkler (Yağmurlama) Sistemi
                  elif _bk == "bolum_75":
                      doc.add_heading("7.5.1 SPRİNKLER (YAĞMURLAMA) SİSTEMİ YÖNETMELİK ESASLARI VE TASARIM KRİTERLERİ", level=4)
                      _sprinkler_esaslari_rapor = [
                          ("1", "Yağmurlama sisteminin amacı ve kapsamı", "Yağmurlama sisteminin amacı; yangına erken tepki verilmesini sağlamak, yangını kontrol altına almak ve söndürmek için belirli bir süre içerisinde tasarım alanı üzerine belirlenen miktarda su boşaltmaktır. Sistem; alarm verilmesi ve itfaiyenin çağrılması gibi acil durum fonksiyonlarını da aktif hâle getirebilir. Yağmurlama sistemi; yağmurlama başlıkları, borular, bağlantı parçaları ve askılar, tesisat kontrol vanaları, alarm zilleri, akış göstergeleri, su pompaları ve acil durum güç kaynağı gibi elemanlardan meydana gelir. Yağmurlama sistemi elemanlarının TS EN 12259’a uygun olması şarttır. (BYKHY Madde 96, 1)"),
                          ("2", "Otomatik yağmurlama sistemi yapılması gereken yerler", "Yapı yüksekliği 30,50 m’den fazla olan konut haricindeki bütün binalarda; yapı yüksekliği 51,50 m’yi geçen konutlarda; ilgili kapalı otoparklarda; belirli büyüklükteki otel, yurt, pansiyon ve misafirhanelerde; toplam alanı 2000 m²’nin üzerinde olan katlı mağaza, alışveriş, ticaret, eğlence ve toplanma yerlerinde; toplam alanı 1000 m²’den fazla olan kolay alevlenici ve parlayıcı madde üretilen veya bulundurulan yapılarda otomatik yağmurlama sistemi kurulması mecburidir. (BYKHY Madde 96, 2)"),
                          ("3", "Yağmurlama yapılmayabilecek mahaller", "Yanıcı malzeme içermeyen ve yanıcı malzeme depolanmayan ıslak hacimlere, yanıcı malzeme ihtiva etmeyen ve yangına dirençli yapı elemanları ile ayrılan yangın merdiveni yuvalarına, asansör kuyusuna ve gazlı, kuru toz, su spreyi ve benzeri diğer otomatik söndürme sistemleri ile korunan mahallere yağmurlama sistemi yapılmayabilir. (BYKHY Madde 96, 3)"),
                          ("4", "Yağmurlama yapılmayacak mahaller", "Su ile genişleyen veya reaksiyona girerek yangının büyümesine sebep olabilecek maddelerin bulunduğu mahallere yağmurlama sistemi yapılmaz. (BYKHY Madde 96, 4)"),
                          ("5", "Tasarım standardı ve sprinkler başlıklarının yerleşimi", "Yağmurlama sistemi tasarımı TS EN 12845’e göre yapılır. Yağmurlama başlıklarının yerleştirilmesinde kullanım alanının tehlike sınıfı ve yağmurlama başlığının koruma alanı dikkate alınır. Düşük Tehlike ve Orta Tehlike-1 kullanım alanlarında bir adet standart yağmurlama başlığı en çok 21 m² alanı koruyacak şekilde yerleştirilebilir. (BYKHY Madde 96, 5)"),
                          ("6", "Deprem bölgelerinde boru tesisatının korunması", "Birinci ve ikinci derece deprem bölgelerinde, sismik hareketlere karşı ana kolonların herhangi bir yöne sürüklenmemesi için dört yollu destek kullanılır. 65 mm ve daha büyük nominal çaplı boruların katlardan ana dağıtım borularına bağlanmasında esnek bağlantılar, boruların tavanlara tutturulmasında iki yollu enlemesine ve boylamasına sabitleme askı elemanları kullanılır. Dilatasyon geçişlerinde her üç yönde hareketi karşılayacak detaylar uygulanır. (BYKHY Madde 96, 6)"),
                          ("7", "Yangın zonlarında kontrol ve test düzeni", "Yağmurlama sistemi ana besleme borusu birden fazla yangın zonuna hitap ediyor ise her bir zon veya kolon hattına akış anahtarları, test ve drenaj vanası ve izleme anahtarlı hat kesme vanası konulur. (BYKHY Madde 96, 7)"),
                          ("8", "Yedek yağmurlama başlıkları", "Muhtemel küçük çaplı yangınlarda yağmurlama başlığının patlaması veya birkaçının hasara uğraması hâlinde hemen değiştirilir. Yangın güvenlik sisteminin sürekliliği için 6 adetten az olmamak kaydıyla sistemin büyüklüğüne göre yeterli miktarda yedek yağmurlama başlığı ve başlığın değiştirilmesi için özel anahtarlar bulundurulur. (BYKHY Madde 96, 8)"),
                          ("9", "Kesme vanaları ve vanaların açık tutulması", "Yağmurlama sistemini besleyen borular üzerinde kesme vanaları bulunur. Boru hatlarında bulunan vanaların, bölgesel kontrol vanalarının ve su kaynağı ile yağmurlama sistemi arasında bulunan bütün vanaların devamlı açık kalmasını sağlayacak tedbirler alınır. (BYKHY Madde 96, 9)"),
                          ("10", "Basınç düşürücü vana ve manometreler", "Sistemde basınç düşürücü vana kullanılması hâlinde, her bir basınç düşürücü vananın önüne ve arkasına birer adet manometre konulur. (BYKHY Madde 96, 10)"),
                      ]
                      for _no, _baslik_s, _metin_s in _sprinkler_esaslari_rapor:
                          if not bool(st.session_state.get(f"yangin_751_madde_{_no}", True)):
                              continue
                          if not bool(st.session_state.get("yangin_751_yonetmelik_atiflari", True)):
                              _metin_s = _yangin_mevzuat_atiflarini_kaldir(_metin_s)
                          _p = doc.add_paragraph()
                          _r = _p.add_run(f"{_no}. {_baslik_s}: ")
                          _r.bold = True
                          _p.add_run(_metin_s)

                      # Kullanıcının verdiği proje özel sprinkler esasları,
                      # yönetmelikten gelen 1-10 maddelerinin devamı olarak 11-17
                      # şeklinde rapora aktarılır.
                      _sprinkler_proje_notlari_rapor = [
                          "Sprinkler sistem tipi olarak ıslak borulu sprinkler sistemi kurulacaktır. Zonlamada ıslak borulu sistem için yatayda 4831 m² maksimum zon alanı olarak alınmıştır.",
                          "Sprinkler sisteminde, kat girişini izole edebilmek için izlenebilir volanlı kelebek vanalar her kat girişinde kullanılmıştır.",
                          "Yangın tesisatı TSE ve NFPA uyumlu olacaktır.",
                          "Her zon ve katta, ayrı test ve drenaj yapabilmek için vanalar kullanılmıştır.",
                          "En az her kat bazında sistemi izlemek amacıyla akış anahtarları kullanılmıştır.",
                          "Her bir söndürme mahali için hidrolik hesap sonucu çıkan köpük miktarı ve ekipmanı belirlenmiştir.",
                          "Sistemin manuel olarak devreden çıkartılarak düşük risk durumunda yangına bir seyyar söndürücü ile manuel müdahale yapılarak köpüklü söndürme sistemi boşaltılmadan yangının personel tarafından söndürülmesi sağlanabilecektir.",
                      ]
                      for _i_not, _not in enumerate(_sprinkler_proje_notlari_rapor, start=11):
                          _p_not = doc.add_paragraph()
                          _r_not = _p_not.add_run(f"{_i_not}. ")
                          _r_not.bold = True
                          _p_not.add_run(_not)

                      _src75 = doc.add_paragraph()
                      _src75.add_run(
                          "Kaynak: Binaların Yangından Korunması Hakkında Yönetmelik — Madde 96: Yağmurlama sistemi."
                      ).italic = True

                      doc.add_heading("7.5.2 SPRİNKLER (YAĞMURLAMA) SİSTEMİ TASARIM DEĞERLERİ TESPİTİ", level=4)
                      doc.add_paragraph(
                          "BYKHY Ek-8/B'ye göre yağmurlama sistemi tasarım yoğunluğu ve tasarım alanı, bina tehlike sınıfına göre aşağıdaki tablodan belirlenir. "
                          "Depolama alanları ve farklı özellikteki kullanım alanları için TS EN 12845 esas alınır."
                      )

                      _ek8b_sprinkler_verileri_rapor = [
                          ("Düşük Tehlike", "2,25", "84", "—"),
                          ("Orta Tehlike-1", "5,0", "72", "90"),
                          ("Orta Tehlike-2", "5,0", "144", "180"),
                          ("Orta Tehlike-3", "5,0", "216", "270"),
                          ("Orta Tehlike-4", "5,0", "360", "—"),
                          ("Yüksek Tehlike-1", "7,7", "260", "325"),
                          ("Yüksek Tehlike-2", "10,0", "260", "325"),
                          ("Yüksek Tehlike-3", "12,5", "260", "325"),
                          ("Yüksek Tehlike-4", "Yoğun su", "—", "—"),
                      ]
                      _etkin_75_rapor = str(st.session_state.get("yangin_722_etkin_sinif", "")).strip()
                      if not _etkin_75_rapor:
                          _etkin_75_rapor = str(st.session_state.get("yangin_722_otomatik_sinif", "")).strip()
                      _s75_rapor = _etkin_75_rapor.lower().replace("–", "-").replace(" ", "")
                      _ek8b_sprinkler_secili_rapor = ""
                      for _grup75, _yog75, _islak75, _kuru75 in _ek8b_sprinkler_verileri_rapor:
                          if _s75_rapor == _grup75.lower().replace("–", "-").replace(" ", ""):
                              _ek8b_sprinkler_secili_rapor = _grup75
                              break

                      _t75 = doc.add_table(rows=1, cols=4)
                      _t75.style = "Table Grid"
                      for _cell, _txt in zip(_t75.rows[0].cells, [
                          "TEHLİKE SINIFI", "TASARIM YOĞUNLUĞU (mm/dak)",
                          "KORUMA ALANI — ISLAK VEYA ÖN ETKİLİ (m²)",
                          "KORUMA ALANI — KURU VEYA DEĞİŞKEN (m²)"
                      ]):
                          _cell.text = _txt
                          for _pr in _cell.paragraphs:
                              for _run in _pr.runs:
                                  _run.bold = True
                      for _grup75, _yog75, _islak75, _kuru75 in _ek8b_sprinkler_verileri_rapor:
                          _cc = _t75.add_row().cells
                          _cc[0].text = _grup75
                          _cc[1].text = _yog75
                          _cc[2].text = _islak75
                          _cc[3].text = _kuru75
                          if _grup75 == _ek8b_sprinkler_secili_rapor:
                              for _cell in _cc:
                                  _tcPr = _cell._tc.get_or_add_tcPr()
                                  _shd = OxmlElement("w:shd")
                                  _shd.set(qn("w:fill"), "FFF2CC")
                                  _tcPr.append(_shd)
                                  for _pr in _cell.paragraphs:
                                      for _run in _pr.runs:
                                          _run.bold = True

                      _ek8b_sec75_kayit = next(
                          (x for x in _ek8b_sprinkler_verileri_rapor if x[0] == _ek8b_sprinkler_secili_rapor),
                          None,
                      )
                      if _ek8b_sec75_kayit:
                          _p75sonuc = doc.add_paragraph()
                          _r = _p75sonuc.add_run("7.5.2 Tasarım Değeri: ")
                          _r.bold = True
                          _p75sonuc.add_run(
                              f"Seçilen yangın tehlike sınıfı: {_ek8b_sec75_kayit[0]} → "
                              f"Tasarım yoğunluğu: {_ek8b_sec75_kayit[1]} mm/dak → "
                              f"Islak/ön etkili koruma alanı: {_ek8b_sec75_kayit[2]} m² → "
                              f"Kuru/değişken koruma alanı: {_ek8b_sec75_kayit[3]} m²."
                          )

                          # Programda seçilen ıslak/kuru sistem tipine göre debi hesabını raporda da açıkça göster.
                          _spr_sistem_tipi_rapor = str(st.session_state.get("yangin_75_sistem_tipi", "Islak / Ön etkili") or "Islak / Ön etkili")
                          _spr_sistem_norm_rapor = _spr_sistem_tipi_rapor.lower()
                          _spr_kuru_rapor = ("kuru" in _spr_sistem_norm_rapor or "alternatif" in _spr_sistem_norm_rapor)
                          _spr_alan_metin_rapor = _ek8b_sec75_kayit[3] if _spr_kuru_rapor else _ek8b_sec75_kayit[2]
                          _spr_alan_num_rapor = None
                          try:
                              _spr_alan_num_rapor = float(str(_spr_alan_metin_rapor).replace(",", "."))
                              _spr_yog_num_rapor = float(str(_ek8b_sec75_kayit[1]).replace(",", "."))
                          except (TypeError, ValueError):
                              _spr_alan_num_rapor = None
                          _p75hesap = doc.add_paragraph()
                          _r = _p75hesap.add_run("Sprinkler tasarım sistemi seçimi: ")
                          _r.bold = True
                          _p75hesap.add_run(_spr_sistem_tipi_rapor + ".")
                          _p75hesap = doc.add_paragraph()
                          _r = _p75hesap.add_run("7.5.2 Sprinkler Tasarım Debisi Hesabı: ")
                          _r.bold = True
                          if _spr_alan_num_rapor is not None and _spr_alan_num_rapor > 0:
                              _spr_q_rapor = _spr_yog_num_rapor * _spr_alan_num_rapor
                              _p75hesap.add_run(
                                  f"Tasarım yoğunluğu × seçilen {('kuru/değişken' if _spr_kuru_rapor else 'ıslak/ön etkili')} koruma alanı "
                                  f"= {_spr_yog_num_rapor:g} mm/dak × {_spr_alan_num_rapor:g} m² "
                                  f"= {_spr_q_rapor:,.2f} L/dak."
                              )
                          else:
                              _p75hesap.add_run(
                                  f"Seçilen {('kuru/değişken' if _spr_kuru_rapor else 'ıslak/ön etkili')} koruma alanı "
                                  f"({_spr_alan_metin_rapor}) için sayısal değer bulunmadığından debi bu tabloda hesaplanmamıştır."
                              )

                      # Ek-8/A su deposu hacim tablosu: uygulamada seçilen
                      # tehlike sınıfı + sistem tipi + yapı yüksekliği sütunu raporda da sarı vurgulanır.
                      _ek8a_rapor_sinif = str(st.session_state.get("yangin_722_etkin_sinif", st.session_state.get("yangin_722_otomatik_sinif", "")) or "")
                      _ek8a_rapor_norm = _ek8a_rapor_sinif.strip().lower().replace("–", "-").replace("—", "-")
                      _ek8a_rapor_norm = "".join(_ek8a_rapor_norm.split())
                      _ek8a_rapor_tip = str(st.session_state.get("yangin_75_sistem_tipi", "Islak / Ön etkili") or "Islak / Ön etkili").lower()
                      _ek8a_rapor_yukseklik = float(st.session_state.get("yangin_75_ek8a_yapi_yuksekligi_m", st.session_state.get("yangin_genel_yapi_yuksekligi_m", 0)) or 0)
                      _ek8a_rapor_kolon = 0 if _ek8a_rapor_yukseklik <= 15 else (1 if _ek8a_rapor_yukseklik <= 30 else 2)
                      _ek8a_rapor_hacimler = [
                          ("Düşük Tehlike", "Islak veya ön uyarılı", ["9", "10", "11"]),
                          ("Orta Tehlike-1", "Islak veya ön uyarılı", ["55", "70", "80"]),
                          ("Orta Tehlike-1", "Kuru veya alternatif", ["105", "125", "140"]),
                          ("Orta Tehlike-2", "Islak veya ön uyarılı", ["105", "125", "140"]),
                          ("Orta Tehlike-2", "Kuru veya alternatif", ["135", "160", "185"]),
                          ("Orta Tehlike-3", "Islak veya ön uyarılı", ["135", "160", "185"]),
                          ("Orta Tehlike-3", "Kuru veya alternatif", ["160", "185", "200"]),
                          ("Orta Tehlike-4", "Islak veya ön uyarılı", ["160", "185", "200"]),
                          ("Orta Tehlike-4", "Kuru veya alternatif", ["Hidrolik Hesap", "Hidrolik Hesap", "Hidrolik Hesap"]),
                          ("Yüksek Tehlike", "Islak veya ön uyarılı", ["Hidrolik Hesap", "Hidrolik Hesap", "Hidrolik Hesap"]),
                          ("Yüksek Tehlike", "Kuru veya alternatif", ["Hidrolik Hesap", "Hidrolik Hesap", "Hidrolik Hesap"]),
                      ]
                      _ek8a_rapor_satir = None
                      for _i8a, (_sinif8a, _tip8a, _hacimler8a) in enumerate(_ek8a_rapor_hacimler):
                          _sinif8a_norm = "".join(_sinif8a.lower().replace("–", "-").replace("—", "-").split())
                          _tip8a_islak = ("ıslak" in _ek8a_rapor_tip or "ön" in _ek8a_rapor_tip)
                          _tip8a_kuru = ("kuru" in _ek8a_rapor_tip or "alternatif" in _ek8a_rapor_tip)
                          _satir8a_islak = ("ıslak" in _tip8a.lower() or "ön" in _tip8a.lower())
                          _satir8a_kuru = ("kuru" in _tip8a.lower() or "alternatif" in _tip8a.lower())
                          if _ek8a_rapor_norm.startswith(_sinif8a_norm) and ((_tip8a_islak and _satir8a_islak) or (_tip8a_kuru and _satir8a_kuru)):
                              _ek8a_rapor_satir = _i8a
                              break

                      doc.add_paragraph(
                          "Ek-8/A — Yağmurlama sistemi, yangın dolabı ve hidrant tasarımı ön hesabı için su deposu en az hacmi"
                      )
                      _t8a_rapor = doc.add_table(rows=1, cols=5)
                      _t8a_rapor.style = "Table Grid"
                      _baslik8a = ["Yangın Tehlike Sınıfı", "Sistem Tipi", "h ≤ 15 m", "15 < h ≤ 30 m", "30 < h ≤ 45 m"]
                      for _hucre8a, _baslik8a_txt in zip(_t8a_rapor.rows[0].cells, _baslik8a):
                          _hucre8a.text = _baslik8a_txt
                          for _pr8a in _hucre8a.paragraphs:
                              for _run8a in _pr8a.runs:
                                  _run8a.bold = True
                      for _i8a, (_sinif8a, _tip8a, _hacimler8a) in enumerate(_ek8a_rapor_hacimler):
                          _cc8a = _t8a_rapor.add_row().cells
                          for _j8a, _deger8a in enumerate([_sinif8a, _tip8a] + _hacimler8a):
                              _cc8a[_j8a].text = _deger8a
                          if _i8a == _ek8a_rapor_satir and _hacimler8a[_ek8a_rapor_kolon] != "Hidrolik Hesap":
                              # Diğer rapor tablolarındaki gibi seçili satırın TAMAMINI sarıya boya.
                              for _hedef8a in _cc8a:
                                  _tcPr8a = _hedef8a._tc.get_or_add_tcPr()
                                  _shd8a = _tcPr8a.find(qn("w:shd"))
                                  if _shd8a is None:
                                      _shd8a = OxmlElement("w:shd")
                                      _tcPr8a.append(_shd8a)
                                  _shd8a.set(qn("w:fill"), "FFF2CC")
                                  for _pr8a in _hedef8a.paragraphs:
                                      for _run8a in _pr8a.runs:
                                          _run8a.bold = True
                      _ek8a_rapor_secilen_m3 = st.session_state.get("yangin_75_ek8a_depo_min_hacim_m3", None)
                      _ek8a_rapor_not = doc.add_paragraph()
                      if _ek8a_rapor_satir is not None and _ek8a_rapor_hacimler[_ek8a_rapor_satir][2][_ek8a_rapor_kolon] != "Hidrolik Hesap":
                          _ek8a_rapor_not.add_run(
                              f"Seçilen Ek-8/A minimum depo hacmi: {_ek8a_rapor_secilen_m3:g} m³. "
                              f"Yapı yüksekliği: {_ek8a_rapor_yukseklik:g} m; 45 m üzerindeki yapılarda 30 < h ≤ 45 m sütunu kullanılır."
                          )
                      else:
                          _ek8a_rapor_not.add_run(
                              "Seçilen tehlike sınıfı / sprinkler sistemi kombinasyonu için Ek-8/A'da otomatik hacim bulunmadığından hidrolik hesap gerekir."
                          )

                      _src752 = doc.add_paragraph()
                      _src752.add_run(
                          "Kaynak: Binaların Yangından Korunması Hakkında Yönetmelik Kılavuzu — "
                          "Ek-8/B: Yağmurlama Sisteminde Tasarım Yoğunlukları. "
                          "Not: Depolama alanları ve farklı özellikteki kullanım alanları için TS EN 12845 esas alınır."
                      ).italic = True

                      _pk75 = doc.add_paragraph()
                      _rk75 = _pk75.add_run(
                          "Kısaltmalar: BYKHY – Binaların Yangından Korunması Hakkında Yönetmelik; "
                          "L/dak – litre/dakika; kPa – kilopaskal"
                      )
                      _rk75.italic = True

                      # 7.5 çap tabloları: arayüzde seçilen tabloları rapora da aktar.
                      # Veri yoksa rapor akışını bozma; mevcut hesap raporu devam etsin.
                      _cap_gruplar_rapor = st.session_state.get("yangin_75_cap_tablosu_secili_gruplar", []) or []
                      _cap_veri_rapor = st.session_state.get("yangin_75_cap_tablolari_veri", {}) or {}
                      # Rapor üretimi sırasında seçili grup listesi boş kalmışsa,
                      # checkbox durumlarını ve 7.2 tehlike sınıfını kullanarak grubu yeniden belirle.
                      if not _cap_gruplar_rapor:
                          _cap_grup_anahtar_fallback = [
                              ("HAFİF TEHLİKE", "yangin_75_cap_hafif_aktif"),
                              ("ORTA TEHLİKE", "yangin_75_cap_orta_aktif"),
                              ("YÜKSEK TEHLİKE", "yangin_75_cap_yuksek_aktif"),
                          ]
                          _cap_gruplar_rapor = [
                              _g for _g, _k in _cap_grup_anahtar_fallback
                              if bool(st.session_state.get(_k, False))
                          ]
                          if not _cap_gruplar_rapor:
                              _sinif_cap_fallback = str(
                                  st.session_state.get("yangin_722_etkin_sinif", "")
                                  or st.session_state.get("yangin_722_otomatik_sinif", "")
                              ).strip().lower().replace("–", "-")
                              if _sinif_cap_fallback.startswith("düşük") or _sinif_cap_fallback.startswith("hafif"):
                                  _cap_gruplar_rapor = ["HAFİF TEHLİKE"]
                              elif _sinif_cap_fallback.startswith("orta"):
                                  _cap_gruplar_rapor = ["ORTA TEHLİKE"]
                              elif _sinif_cap_fallback.startswith("yüksek"):
                                  _cap_gruplar_rapor = ["YÜKSEK TEHLİKE"]
                      # UI'daki tablo verisi rapor oluşturulurken yoksa aynı kaynak tabloyu
                      # burada yedek olarak tanımla; böylece yalnız test-drenaj tablosu kalmaz.
                      if not _cap_veri_rapor:
                          _cap_veri_rapor = {
                              "HAFİF TEHLİKE": [
                                  ('1" DN25', "1-2"), ('1¼" DN32', "3"), ('1½" DN40', "4-5"),
                                  ('2" DN50', "6-10"), ('2½" DN65', "11-30"), ('3" DN80', "31-60"),
                                  ('4" DN100', "61-100"), ('5" DN125', "101-160"), ('6" DN150', "161-275"),
                                  ('8" DN200', "GEREKSİZ"), ('10" DN250', "GEREKSİZ"),
                              ],
                              "ORTA TEHLİKE": [
                                  ('1" DN25', "1-2"), ('1¼" DN32', "3"), ('1½" DN40', "4-5"),
                                  ('2" DN50', "6-10"), ('2½" DN65', "11-20"), ('3" DN80', "21-40"),
                                  ('4" DN100', "41-100"), ('5" DN125', "101-160"), ('6" DN150', "161-275"),
                                  ('8" DN200', "GEREKSİZ"), ('10" DN250', "GEREKSİZ"),
                              ],
                              "YÜKSEK TEHLİKE": [
                                  ('1" DN25', "1"), ('1¼" DN32', "2-4"), ('1½" DN40', "5-4"),
                                  ('2" DN50', "8-14"), ('2½" DN65', "15-26"), ('3" DN80', "27-54"),
                                  ('4" DN100', "55-89"), ('5" DN125', "90-149"), ('6" DN150', "150-275"),
                                  ('8" DN200', "GEREKSİZ"), ('10" DN250', "GEREKSİZ"),
                              ],
                          }
                      _cap_test_rapor = st.session_state.get("yangin_75_test_drenaj_veri", []) or []
                      _cap_oto_grup_rapor = str(st.session_state.get("yangin_75_cap_tablosu_otomatik_grup", "") or "")
                      _cap_oto_cap_rapor = str(st.session_state.get("yangin_75_cap_tablosu_otomatik_cap", "") or "")
                      _cap_manuel_grup_rapor = str(st.session_state.get("yangin_75_cap_tablosu_manuel_grup", "") or "")
                      _cap_manuel_cap_rapor = str(st.session_state.get("yangin_75_cap_tablosu_manuel_cap", "") or "")
                      if _cap_gruplar_rapor or _cap_test_rapor:
                          doc.add_heading("SPRİNKLER BORU ÇAPI TABLOLARI", level=4)
                          doc.add_paragraph(
                              "Aşağıda programda seçilen sprinkler boru çapı tabloları gösterilmiştir. "
                              "Sarı renkle işaretlenen satır, otomatik veya manuel seçilen çapı belirtir."
                          )
                          for _cap_grup_rapor in _cap_gruplar_rapor:
                              _cap_satirlar_rapor = _cap_veri_rapor.get(_cap_grup_rapor, [])
                              if not _cap_satirlar_rapor:
                                  continue
                              doc.add_heading(f"{_cap_grup_rapor} ÇAP TABLOSU", level=5)
                              _cap_tab_rapor = doc.add_table(rows=1, cols=2)
                              _cap_tab_rapor.style = "Table Grid"
                              for _hc, _ht in zip(_cap_tab_rapor.rows[0].cells, ["Boru Çapı", "Sprinkler Adedi / Aralığı"]):
                                  _hc.text = _ht
                                  for _hp in _hc.paragraphs:
                                      for _hr in _hp.runs:
                                          _hr.bold = True
                              _secili_cap_grup_rapor = _cap_manuel_grup_rapor or _cap_oto_grup_rapor
                              _secili_cap_rapor = _cap_manuel_cap_rapor or _cap_oto_cap_rapor
                              for _cap_adi_rapor, _cap_aralik_rapor in _cap_satirlar_rapor:
                                  _cap_hucreler_rapor = _cap_tab_rapor.add_row().cells
                                  _cap_hucreler_rapor[0].text = str(_cap_adi_rapor)
                                  _cap_hucreler_rapor[1].text = str(_cap_aralik_rapor)
                                  if _cap_grup_rapor == _secili_cap_grup_rapor and str(_cap_adi_rapor) == _secili_cap_rapor:
                                      for _cap_hucre_rapor in _cap_hucreler_rapor:
                                          _cap_tcpr_rapor = _cap_hucre_rapor._tc.get_or_add_tcPr()
                                          _cap_shd_rapor = _cap_tcpr_rapor.find(qn("w:shd"))
                                          if _cap_shd_rapor is None:
                                              _cap_shd_rapor = OxmlElement("w:shd")
                                              _cap_tcpr_rapor.append(_cap_shd_rapor)
                                          _cap_shd_rapor.set("w:fill", "FFF2CC")
                                          for _cap_p_rapor in _cap_hucre_rapor.paragraphs:
                                              for _cap_run_rapor in _cap_p_rapor.runs:
                                                  _cap_run_rapor.bold = True
                          if _cap_test_rapor:
                              doc.add_heading("TEST-DRENAJ HATTI ÇAP TABLOSU — DAİMA AKTİF", level=5)
                              _test_cap_tab_rapor = doc.add_table(rows=1, cols=2)
                              _test_cap_tab_rapor.style = "Table Grid"
                              for _hc, _ht in zip(_test_cap_tab_rapor.rows[0].cells, ["Ana Hat", "Test-Drenaj Çapı"]):
                                  _hc.text = _ht
                                  for _hp in _hc.paragraphs:
                                      for _hr in _hp.runs:
                                          _hr.bold = True
                              for _hat_rapor, _cap_rapor in _cap_test_rapor:
                                  _tc = _test_cap_tab_rapor.add_row().cells
                                  _tc[0].text = str(_hat_rapor)
                                  _tc[1].text = str(_cap_rapor)

                  # 7.12 Yangın Suyu Depolama Sistemi — adetli debi toplamı ve Ek-8/A depo hacmi
                  elif _bk == "bolum_7120":
                      # 7.12 tablosu: dolap/hidrant için debi × süre × adet; sprinkler için yalnız Ek-8/A hacmi.
                      _q73_712 = float(st.session_state.get("yangin_712_yangin_dolabi_birim_debisi_ldak", st.session_state.get("yangin_73_secili_yangin_suyu_debisi_ldak", 0)) or 0)
                      _q74_712 = float(st.session_state.get("yangin_712_hidrant_birim_debisi_ldak", st.session_state.get("yangin_74_ek8c_hidrant_debisi_ldak", 0)) or 0)
                      _t73_712 = float(st.session_state.get("yangin_712_t73_dak", st.session_state.get("yangin_73_ek8c_yangin_dolabi_suresi_dak", 0)) or 0)
                      _t74_712 = float(st.session_state.get("yangin_712_t74_dak", st.session_state.get("yangin_74_ek8c_hidrant_suresi_dak", 0)) or 0)
                      _adet73_712 = int(st.session_state.get("yangin_712_yangin_dolabi_adedi", 2) or 0)
                      _adet74_712 = int(st.session_state.get("yangin_712_hidrant_adedi", 1) or 0)
                      _q73_toplam_712 = _q73_712 * _adet73_712
                      _q74_toplam_712 = _q74_712 * _adet74_712
                      _toplam_tasarim_debisi_712 = _q73_toplam_712 + _q74_toplam_712
                      _toplam_tasarim_debisi_712_m3h = _toplam_tasarim_debisi_712 * 0.06
                      _v73_712_l = _q73_712 * _t73_712 * _adet73_712
                      _v74_712_l = _q74_712 * _t74_712 * _adet74_712
                      _v75_712_m3 = float(st.session_state.get("yangin_712_sprinkler_hacmi_m3", st.session_state.get("yangin_75_ek8a_depo_min_hacim_m3", 0)) or 0)
                      _v75_712_l = _v75_712_m3 * 1000.0
                      _vtop_712_l = _v73_712_l + _v74_712_l + _v75_712_l
                      _vtop_712_m3 = _vtop_712_l / 1000.0

                      def _yangin_rapor_sayi(_deger, _ondalik=2):
                          return f"{_deger:,.{_ondalik}f}".replace(",", "X").replace(".", ",").replace("X", ".")

                      doc.add_paragraph(
                          "Yangın dolabı ve hidrant su hacimleri, seçilen tasarım debisinin çalışma süresi ve adetle çarpılmasıyla hesaplanmıştır. "
                          "Sprinkler için yalnızca 7.5.2 bölümünden Ek-8/A'ya göre alınan depo hacmi kullanılmıştır."
                      )
                      _t712 = doc.add_table(rows=1, cols=6)
                      _t712.style = "Table Grid"
                      for _cell, _txt in zip(_t712.rows[0].cells, [
                          "Kaynak", "Debi (L/dak)", "Süre (dk)", "Adet", "Hesaplanan Su Hacmi (L)", "Hesaplanan Su Hacmi (m³)"
                      ]):
                          _cell.text = _txt
                          for _pr in _cell.paragraphs:
                              for _run in _pr.runs:
                                  _run.bold = True

                      _satirlar_712 = [
                          ("7.3.2 Yangın Dolabı", _yangin_rapor_sayi(_q73_712), _yangin_rapor_sayi(_t73_712, 0), str(_adet73_712), _yangin_rapor_sayi(_v73_712_l, 0), _yangin_rapor_sayi(_v73_712_l / 1000.0, 3)),
                          ("7.4.2 Hidrant", _yangin_rapor_sayi(_q74_712), _yangin_rapor_sayi(_t74_712, 0), str(_adet74_712), _yangin_rapor_sayi(_v74_712_l, 0), _yangin_rapor_sayi(_v74_712_l / 1000.0, 3)),
                          ("7.5.2 Sprinkler (Ek-8/A)", "—", "—", "—", _yangin_rapor_sayi(_v75_712_l, 0), _yangin_rapor_sayi(_v75_712_m3, 3)),
                      ]
                      for _satir712 in _satirlar_712:
                          _cc = _t712.add_row().cells
                          for _cell, _txt in zip(_cc, _satir712):
                              _cell.text = _txt

                      _p712top = doc.add_paragraph()
                      _r712top = _p712top.add_run("TOPLAM HESAPLANAN YANGIN SUYU HACMİ: ")
                      _r712top.bold = True
                      _p712top.add_run(f"{_yangin_rapor_sayi(_vtop_712_l, 0)} L = {_yangin_rapor_sayi(_vtop_712_m3, 3)} m³")

                      _p712not = doc.add_paragraph()
                      _p712not.add_run(
                          "Hesap yöntemi: yangın dolabı/hidrant su hacmi = debi × süre × adet; "
                          "sprinkler hacmi = 7.5.2 / Ek-8/A'dan seçilen m³ değeri. Hacimler toplamda m³ cinsinden birleştirilmiştir."
                      ).italic = True

                      _depo712_tipi = st.session_state.get("yangin_712_depo_tipi", "Galvaniz Modüler Su Deposu")
                      _depo712_kapasite = float(st.session_state.get("yangin_712_depo_kapasitesi_secili_m3", _vtop_712_m3) or _vtop_712_m3)
                      _depo712_poz = str(st.session_state.get("yangin_712_depo_poz", "") or "").strip()
                      _depo712_adet = int(st.session_state.get("yangin_712_depo_bolme_sayisi_secili", st.session_state.get("yangin_712_depo_bolme_sayisi", 2 if _vtop_712_m3 > 121.5 else 1)) or 1)
                      _depo712_bolme_hacmi = _depo712_kapasite / max(1, _depo712_adet)
                      _depo712_pozlari = st.session_state.get("yangin_712_depo_pozlari", []) or []
                      _p712d = doc.add_paragraph()
                      _r712d = _p712d.add_run("Seçilen yangın suyu deposu: ")
                      _r712d.bold = True
                      _depo_adet_ifadesi_712 = "1 adet" if _depo712_adet == 1 else f"{_depo712_adet} adet"
                      _p712d.add_run(
                          f"{_depo712_tipi} — Su deposu sayısı: {_depo_adet_ifadesi_712} — "
                          f"Toplam seçilen kapasite: {_depo712_kapasite:g} m³ — "
                          f"Depo başına yaklaşık: {_depo712_bolme_hacmi:g} m³"
                      )
                      # Poz ve kapasiteyi her depo için ayrı ayrı listelemek yerine,
                      # seçilen poz numarasını tek satırda göster.
                      _rapor_depo_pozu_712 = _depo712_poz
                      if not _rapor_depo_pozu_712 and _depo712_pozlari:
                          _rapor_depo_pozu_712 = str(_depo712_pozlari[0].get("poz", "") or "").strip()
                      _ppoz712 = doc.add_paragraph()
                      _ppoz712.add_run("Cihaz Poz No: ").bold = True
                      _ppoz712.add_run(_rapor_depo_pozu_712).bold = True

                  # 7.13 Yangın Pompa Grubu — seçim kriterleri
                  elif _bk == "bolum_7130":
                      doc.add_heading(
                          "7.13.1 YANGIN HİDROFORU SEÇİM KRİTERLERİ",
                          level=4,
                      )
                      _yangin_hidroforu_secim_kriterleri = [
                          "Yangın hidroforu ve pompa grubu, sabit yangın söndürme sistemlerinin gerekli su debisini ve basıncını sağlayacak şekilde seçilecektir. (BYKHY Madde 91, 1; Madde 93, 1)",
                          "Pompa grubunun tasarım debisi ve basma yüksekliği, ilgili sistemlerin hidrolik hesapları sonucunda belirlenecektir. (BYKHY Madde 91, 1)",
                          "Pompa performans eğrisinde kapalı vana basma yüksekliği, anma basma yüksekliğinin %140'ını aşmayacak; %150 debideki basma yüksekliği ise anma basma yüksekliğinin %65'inden düşük olmayacaktır. (BYKHY Madde 93, 1)",
                          "Pompa, gerekli basınç değerini karşılamak şartıyla anma debisinin %130'u kapasitedeki sistem taleplerinde kullanılabilecektir. (BYKHY Madde 93, 1)",
                          "Tek yangın pompası kullanılması durumunda aynı kapasitede yedek pompa bulundurulacaktır. Birden fazla pompa kullanılması durumunda toplam kapasitenin en az %50'si yedek kapasite olarak sağlanacaktır. (BYKHY Madde 93, 2)",
                          "Yangın pompaları elektrik motoru, içten yanmalı motor veya türbin ile tahrik edilebilecektir. (BYKHY Madde 93, 3)",
                          "Yedek dizel motor tahrikli pompa kullanılmaması durumunda, yangın pompalarının enerji beslemesi güvenilir kaynaktan ve binanın genel elektrik sisteminden bağımsız olarak sağlanacaktır. (BYKHY Madde 93, 4)",
                          "Pompalarda gerekli otomatik hava boşaltma ve sirkülasyon rahatlama valfleri gibi yardımcı elemanlar bulunacaktır. (BYKHY Madde 93, 5)",
                          "Her pompa için ayrı ve kilitlenebilir kumanda panosu bulunacak; panolarda faz hatası, faz sırası hatası ve kumanda fazı hatası göstergeleri yer alacaktır. (BYKHY Madde 93, 6)",
                          "Her pompa için ayrı kumanda basınç anahtarı kullanılacak; alt ve üst basınç değerleri bağımsız ayarlanabilir ve ayarlandıktan sonra kilitlenebilir olacaktır. (BYKHY Madde 93, 7)",
                          "Pompa kontrolü basınç kumandalı, tam otomatik veya yarı otomatik olarak düzenlenebilecektir. (BYKHY Madde 93, 8)",
                          "Pompa odasında elektrik motorlu pompalar için sürekli +4 °C'nin, dizel motorlu pompalar için sürekli +10 °C'nin üzerinde sıcaklık sağlanacaktır. (BYKHY Madde 93, 9)",
                          "Pompa istasyonunda servis, muayene ve ayar gerektiren cihazların çalışma alanlarında acil aydınlatma sağlanacaktır. (BYKHY Madde 93, 10)",
                          "Pompa istasyonu zemini, suyun pompa, tahrik elemanı ve kumanda panosu gibi kritik cihazlardan uzaklaştırılmasını sağlayacak şekilde drenaj eğimiyle düzenlenecektir. (BYKHY Madde 93, 11)",
                          "Pompa grubunun tesisatı, uygulanabilir standartlara ve proje kriterlerine uygun olacak; gerekli kontrol, test ve bakım işlemleri gerçekleştirilecektir. (İlgili yönetmelik ve standart hükümleri)",
                      ]
                      _secili_7131_kriterler = [
                          (i, metin)
                          for i, metin in enumerate(_yangin_hidroforu_secim_kriterleri)
                          if bool(st.session_state.get(f"yangin_7131_kriter_{i}", True))
                      ]
                      for _kriter_sira, _kriter_metin in enumerate(_secili_7131_kriterler, start=1):
                          _pkriter = doc.add_paragraph(style="List Number")
                          _pkriter.paragraph_format.space_after = Pt(4)
                          _pkriter.paragraph_format.keep_together = True
                          _metin_7131 = _kriter_metin[1]
                          if not bool(st.session_state.get("yangin_7131_yonetmelik_atiflari", True)):
                              _metin_7131 = _yangin_mevzuat_atiflarini_kaldir(_metin_7131)
                          _pkriter.add_run(_metin_7131)
                      if not _secili_7131_kriterler:
                          _pnone = doc.add_paragraph("Bu bölüm için rapora eklenecek seçim kriteri seçilmemiştir.")
                          _pnone.paragraph_format.space_after = Pt(6)
                      _pkaynak = doc.add_paragraph()
                      _pkaynak.add_run(
                          "Mevzuat kaynağı: Binaların Yangından Korunması Hakkında Yönetmelik. "
                          "Nihai proje kontrolünde yürürlükteki resmî metin ve uygulanabilir standartlar esas alınmalıdır."
                      ).italic = True

                      # 7.13.2 — yangın hidroforu debi hesabı
                      doc.add_heading("7.13.2 YANGIN HİDROFORU DEBİ HESAPLARI", level=4)
                      _dolap_adedi_7132_r = int(st.session_state.get("yangin_7132_dolap_adedi_secili", st.session_state.get("yangin_712_yangin_dolabi_adedi", 2)) or 0)
                      _hidrant_adedi_7132_r = int(st.session_state.get("yangin_7132_hidrant_adedi_secili", st.session_state.get("yangin_712_hidrant_adedi", 1)) or 0)
                      _q73_birim_7132_r = float(st.session_state.get("yangin_7132_q73_birim_ldak", st.session_state.get("yangin_73_secili_yangin_suyu_debisi_ldak", 0)) or 0)
                      _q74_birim_7132_r = float(st.session_state.get("yangin_7132_q74_birim_ldak", st.session_state.get("yangin_74_ek8c_hidrant_debisi_ldak", 0)) or 0)
                      _q73_7132_r = float(st.session_state.get("yangin_7132_q73_ldak", _q73_birim_7132_r * _dolap_adedi_7132_r) or 0)
                      _q74_7132_r = float(st.session_state.get("yangin_7132_q74_ldak", _q74_birim_7132_r * _hidrant_adedi_7132_r) or 0)
                      _q75_7132_r = float(st.session_state.get("yangin_7132_q75_ldak", st.session_state.get("yangin_75_sprinkler_debisi_ldak", 0)) or 0)
                      _spr_yog_7132_r = float(st.session_state.get("yangin_7132_spr_yogunluk", st.session_state.get("yangin_75_ek8b_tasarim_yogunlugu", 0)) or 0)
                      _spr_alan_7132_r = float(st.session_state.get("yangin_7132_spr_alan", 0) or 0)
                      _emniyet_7132_r = float(st.session_state.get("yangin_7132_emniyet_orani", 15.0) or 0)
                      _toplam_7132_r = _q73_7132_r + _q74_7132_r + _q75_7132_r
                      _toplam_7132_m3h_r = _toplam_7132_r * 0.06
                      _nihai_7132_r = _toplam_7132_r * (1 + _emniyet_7132_r / 100.0)
                      _nihai_7132_m3h_r = _nihai_7132_r * 0.06
                      _fmt_7132 = lambda x, n=2: f"{x:,.{n}f}".replace(",", "X").replace(".", ",").replace("X", ".")
                      _tab_7132 = doc.add_table(rows=1, cols=4)
                      _tab_7132.style = "Table Grid"
                      for _cell, _txt in zip(_tab_7132.rows[0].cells, ["Tasarım debisi kaynağı", "Adet", "Birim tasarım debisi", "Toplam debi (L/dak)"]):
                          _cell.text = _txt
                          for _para in _cell.paragraphs:
                              for _run in _para.runs:
                                  _run.bold = True
                      _spr_tipi_7132_r = str(st.session_state.get("yangin_75_sistem_tipi", "Islak / Ön etkili") or "Islak / Ön etkili")
                      _spr_alan_tipi_7132_r = "kuru/değişken" if ("kuru" in _spr_tipi_7132_r.lower() or "alternatif" in _spr_tipi_7132_r.lower()) else "ıslak/ön etkili"
                      _tablo_satirlari_7132 = [
                          ("7.3.2 Yangın Dolabı", str(_dolap_adedi_7132_r), f"{_fmt_7132(_q73_birim_7132_r)} L/dak × adet", _q73_7132_r),
                          ("7.4.2 Hidrant", str(_hidrant_adedi_7132_r), f"{_fmt_7132(_q74_birim_7132_r)} L/dak × adet", _q74_7132_r),
                          ("7.5.2 Sprinkler", "—", f"{_fmt_7132(_spr_yog_7132_r)} mm/dak × {_fmt_7132(_spr_alan_7132_r)} m² ({_spr_alan_tipi_7132_r})", _q75_7132_r),
                          ("TOPLAM TASARIM DEBİSİ", "—", "—", _toplam_7132_r),
                      ]
                      for _kaynak_7132, _adet_7132, _birim_7132, _debi_7132 in _tablo_satirlari_7132:
                          _cells_7132 = _tab_7132.add_row().cells
                          for _cell, _txt in zip(_cells_7132, [_kaynak_7132, _adet_7132, _birim_7132, _fmt_7132(_debi_7132)]):
                              _cell.text = _txt
                      _p7132 = doc.add_paragraph()
                      _p7132.add_run("Toplam tasarım debisi: ").bold = True
                      _p7132.add_run(f"{_fmt_7132(_toplam_7132_r)} L/dak = {_fmt_7132(_toplam_7132_m3h_r)} m³/h")
                      _p7132 = doc.add_paragraph()
                      _p7132.add_run(f"Emniyet payı (%{_fmt_7132(_emniyet_7132_r, 0)}): ").bold = True
                      _p7132.add_run(f"{_fmt_7132(_nihai_7132_r - _toplam_7132_r)} L/dak = {_fmt_7132((_nihai_7132_r - _toplam_7132_r) * 0.06)} m³/h")
                      _p7132 = doc.add_paragraph()
                      _p7132.add_run("YANGIN HİDROFORU TASARIM DEBİSİ: ").bold = True
                      _p7132.add_run(f"{_fmt_7132(_nihai_7132_r)} L/dak = {_fmt_7132(_nihai_7132_m3h_r)} m³/h").bold = True

                      # 7.13.3 — Yangın hidroforu basma yüksekliği hesabı
                      doc.add_heading("7.13.3 YANGIN HİDROFORU BASMA YÜKSEKLİĞİ HESABI", level=4)
                      _kot_farki_7133_r = float(st.session_state.get("yangin_7133_kot_farki_m", st.session_state.get("yangin_genel_yapi_yuksekligi_m", 0.0)) or 0.0)
                      _kritik_basinci_7133_r = float(st.session_state.get("yangin_7133_kritik_basinci_mss", 40.0) or 0.0)
                      _boru_kaybi_7133_r = float(st.session_state.get("yangin_7133_boru_kaybi_mss", 0.0) or 0.0)
                      _h_hesaplanan_7133_r = _kot_farki_7133_r + _boru_kaybi_7133_r + _kritik_basinci_7133_r
                      _h_elle_7133_r = bool(st.session_state.get("yangin_7133_basma_yuksekligi_elle", False))
                      _h_nihai_7133_r = float(st.session_state.get("yangin_7133_basma_yuksekligi_manuel_mss", _h_hesaplanan_7133_r) or 0.0) if _h_elle_7133_r else _h_hesaplanan_7133_r
                      _h_tab_7133 = doc.add_table(rows=1, cols=2)
                      _h_tab_7133.style = "Table Grid"
                      for _c, _t in zip(_h_tab_7133.rows[0].cells, ["Hesap kalemi", "Değer"]):
                          _c.text = _t
                          for _p in _c.paragraphs:
                              for _run in _p.runs:
                                  _run.bold = True
                      for _kalem, _deger in [
                          ("Kot farkı / yapı yüksekliği (hp)", f"{_fmt_7132(_kot_farki_7133_r)} mSS"),
                          ("Lans girişindeki basınç (ha)", f"{_fmt_7132(_kritik_basinci_7133_r)} mSS ({_fmt_7132(_kritik_basinci_7133_r * 9.80665)} kPa)"),
                          ("Boru kayıpları (hb)", f"{_fmt_7132(_boru_kaybi_7133_r)} mSS"),
                          ("P = hp + hb + ha", f"({_fmt_7132(_kot_farki_7133_r)} + {_fmt_7132(_boru_kaybi_7133_r)} + {_fmt_7132(_kritik_basinci_7133_r)}) = {_fmt_7132(_h_hesaplanan_7133_r)} mSS"),
                          ("Toplam basınç", f"≈ {_fmt_7132(_h_nihai_7133_r)} mSS = {_fmt_7132(_h_nihai_7133_r / 10)} bar"),
                      ]:
                          _cells = _h_tab_7133.add_row().cells
                          _cells[0].text = _kalem
                          _cells[1].text = _deger

                      # 7.13.4 — Yangın hidroforu seçimi (1 asıl + 1 yedek)
                      doc.add_heading("7.13.4 YANGIN HİDROFORU SEÇİMİ", level=4)
                      _qsec_m3h = float(st.session_state.get("yangin_7133_tasarim_debi_m3h", _nihai_7132_m3h_r) or 0.0)
                      _qsec_ldak = float(st.session_state.get("yangin_7133_tasarim_debi_ldak", _qsec_m3h / 0.06 if _qsec_m3h else 0.0) or 0.0)
                      _hsec = float(st.session_state.get("yangin_7133_basma_yuksekligi_mss", 0.0) or 0.0)
                      _set_tipi_rapor = str(st.session_state.get("yangin_7134_pompa_seti_tipi_rapor", "Elektrikli asıl + elektrikli yedek + jokey pompa") or "")
                      # Rapor tablosunda kullanılan motor türlerini seçilen pompa setinden üret.
                      # Önceki sürümde bu iki değişken tanımlanmadan tablo satırlarında kullanılıyordu.
                      _set_tipi_norm = _set_tipi_rapor.casefold()
                      if "dizel asıl" in _set_tipi_norm or "dizel asilli" in _set_tipi_norm:
                          _ana_motor_turu = "Dizel motorlu"
                          _yedek_motor_turu = "Dizel motorlu"
                      elif "elektrikli asıl + dizel yedek" in _set_tipi_norm or "elektrikli asilli + dizel yedek" in _set_tipi_norm:
                          _ana_motor_turu = "Elektrik motorlu"
                          _yedek_motor_turu = "Dizel motorlu"
                      elif "elektrikli asıl + elektrikli yedek" in _set_tipi_norm or "elektrikli asilli + elektrikli yedek" in _set_tipi_norm:
                          _ana_motor_turu = "Elektrik motorlu"
                          _yedek_motor_turu = "Elektrik motorlu"
                      else:
                          # Kayıtlı set adı beklenen ifadelerden farklıysa ayrı ana/yedek
                          # seçimlerini kullan; varsayılan olarak elektrikli set kabul edilir.
                          _ana_tahrik_kayit = str(st.session_state.get("yangin_7133_ana_tahrik", "Elektrik motorlu") or "Elektrik motorlu")
                          _yedek_tahrik_kayit = str(st.session_state.get("yangin_7133_yedek_tahrik", _ana_tahrik_kayit) or _ana_tahrik_kayit)
                          _ana_motor_turu = "Dizel motorlu" if "dizel" in _ana_tahrik_kayit.casefold() else "Elektrik motorlu"
                          _yedek_motor_turu = "Dizel motorlu" if "dizel" in _yedek_tahrik_kayit.casefold() else "Elektrik motorlu"
                      _set_par = doc.add_paragraph()
                      _set_par.add_run("Seçilen pompa seti: ").bold = True
                      _set_par.add_run(_set_tipi_rapor)
                      _pompa_tab = doc.add_table(rows=1, cols=10)
                      _pompa_tab.style = "Table Grid"
                      _pompa_basliklar = ["Pompa", "Pompa tipi", "Motor / tahrik türü", "Adet", "GPM", "GPM karşılığı (m³/h)", "Debi (m³/h)", "Basma yüksekliği (mSS)", "Motor gücü (kW)", "Cihaz Poz No"]
                      for _c, _t in zip(_pompa_tab.rows[0].cells, _pompa_basliklar):
                          _c.text = _t
                          for _p in _c.paragraphs:
                              for _run in _p.runs:
                                  _run.bold = True
                      _pompa_satirlari = [
                          (
                              "Ana yangın pompası",
                              str(st.session_state.get("yangin_7133_ana_tipi_rapor", st.session_state.get("yangin_7133_ana_tipi", "Belirtilmedi")) or "Belirtilmedi"),
                              _ana_motor_turu,
                              "1 asıl",
                              st.session_state.get("yangin_7133_ana_rapor_gpm", st.session_state.get("yangin_7133_ana_katalog_gpm", "—")),
                              st.session_state.get("yangin_7133_ana_rapor_gpm_karsilik_m3h", st.session_state.get("yangin_7133_ana_katalog_gpm_karsilik_m3h", "—")),
                              float(st.session_state.get("yangin_7133_ana_debi_m3h", _qsec_m3h) or 0.0),
                              float(st.session_state.get("yangin_7133_ana_h_mss", _hsec) or 0.0),
                              float(st.session_state.get("yangin_7133_ana_guc_kw", 0.0) or 0.0),
                              str(st.session_state.get("yangin_7133_ana_poz", "") or "Belirtilmedi"),
                          ),
                          (
                              "Yedek yangın pompası",
                              str(st.session_state.get("yangin_7133_yedek_tipi_rapor", st.session_state.get("yangin_7133_yedek_tipi", "Belirtilmedi")) or "Belirtilmedi"),
                              _yedek_motor_turu,
                              "1 yedek",
                              st.session_state.get("yangin_7133_yedek_rapor_gpm", st.session_state.get("yangin_7133_yedek_katalog_gpm", "—")),
                              st.session_state.get("yangin_7133_yedek_rapor_gpm_karsilik_m3h", st.session_state.get("yangin_7133_yedek_katalog_gpm_karsilik_m3h", "—")),
                              float(st.session_state.get("yangin_7133_yedek_debi_m3h", _qsec_m3h) or 0.0),
                              float(st.session_state.get("yangin_7133_yedek_h_mss", _hsec) or 0.0),
                              float(st.session_state.get("yangin_7133_yedek_guc_kw", 0.0) or 0.0),
                              str(st.session_state.get("yangin_7133_yedek_poz", "") or "Belirtilmedi"),
                          ),
                      ]
                      if st.session_state.get("yangin_7134_jokey_var", False):
                          _pompa_satirlari.append((
                              "Jokey pompa",
                              str(st.session_state.get("yangin_7134_jokey_tipi", "Dikey milli çok kademeli") or "Dikey milli çok kademeli"),
                              "Elektrik motorlu",
                              "1 adet",
                              st.session_state.get("yangin_7134_jokey_rapor_gpm", "—"),
                              st.session_state.get("yangin_7134_jokey_rapor_gpm_karsilik_m3h", "—"),
                              float(st.session_state.get("yangin_7134_jokey_debi_m3h", 6.0) or 0.0),
                              float(st.session_state.get("yangin_7134_jokey_h_mss", _hsec) or 0.0),
                              float(st.session_state.get("yangin_7134_jokey_guc_kw", 4.5) or 0.0),
                              str(st.session_state.get("yangin_7134_jokey_poz", "") or "Belirtilmedi"),
                          ))
                      for _tip, _pompa_tipi, _motor_turu, _adet, _gpm, _gpm_m3h, _debi, _basma, _guc, _poz_no in _pompa_satirlari:
                          _cells = _pompa_tab.add_row().cells
                          _gpm_text = str(_gpm) if _gpm not in (None, "", "—") else "—"
                          _gpm_m3h_text = _fmt_7132(_gpm_m3h) if isinstance(_gpm_m3h, (int, float)) else str(_gpm_m3h or "—")
                          _satir_degerleri = [_tip, _pompa_tipi, _motor_turu, _adet, _gpm_text, _gpm_m3h_text, _fmt_7132(_debi), _fmt_7132(_basma), _fmt_7132(_guc), _poz_no]
                          for _c, _t in zip(_cells, _satir_degerleri):
                              _c.text = str(_t)
                      # Yangın pompası tablosunu derli toplu biçimlendir: tüm hücrelerde 10 punto,
                      # sıkı paragraf aralıkları, dikey ortalama ve kompakt hücre kenar boşlukları.
                      try:
                          from docx.shared import Pt as _PompaPt, Inches as _PompaInches
                          from docx.enum.text import WD_ALIGN_PARAGRAPH as _PompaAlign
                          from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as _PompaVAlign
                          from docx.oxml import OxmlElement as _PompaOxml
                          from docx.oxml.ns import qn as _pompa_qn
                          for _satir_i, _satir in enumerate(_pompa_tab.rows):
                              for _hucre_i, _hucre in enumerate(_satir.cells):
                                  _hucre.vertical_alignment = _PompaVAlign.CENTER
                                  _tcPr = _hucre._tc.get_or_add_tcPr()
                                  _mar = _tcPr.first_child_found_in('w:tcMar')
                                  if _mar is None:
                                      _mar = _PompaOxml('w:tcMar')
                                      _tcPr.append(_mar)
                                  for _kenar in ('top', 'start', 'bottom', 'end'):
                                      _el = _mar.find(_pompa_qn(f'w:{_kenar}'))
                                      if _el is None:
                                          _el = _PompaOxml(f'w:{_kenar}')
                                          _mar.append(_el)
                                      _el.set(_pompa_qn('w:w'), '55' if _kenar in ('start','end') else '35')
                                      _el.set(_pompa_qn('w:type'), 'dxa')
                                  for _par in _hucre.paragraphs:
                                      _par.paragraph_format.space_before = _PompaPt(0)
                                      _par.paragraph_format.space_after = _PompaPt(0)
                                      _par.paragraph_format.line_spacing = 1.0
                                      _par.alignment = _PompaAlign.CENTER if _hucre_i >= 3 else _PompaAlign.LEFT
                                      for _run in _par.runs:
                                          _run.font.name = 'Arial'
                                          _run.font.size = _PompaPt(10)
                                          if _satir_i == 0:
                                              _run.bold = True
                          # Sütun başlıkları sonraki sayfaya taşarsa başlık satırını tekrar et.
                          _trPr = _pompa_tab.rows[0]._tr.get_or_add_trPr()
                          _tekrar = _PompaOxml('w:tblHeader')
                          _tekrar.set(_pompa_qn('w:val'), 'true')
                          _trPr.append(_tekrar)
                          _pompa_tab.autofit = True
                      except Exception:
                          pass
                      # Poz numaraları yalnızca ilgili pompa satırındaki son sütunda gösterilir;
                      # tablonun altında tekrar eden ayrı poz satırları oluşturulmaz.


                  else:
                      _body7 = doc.add_paragraph(
                          ""
                      )
                      _body7.paragraph_format.space_after = Pt(6)
  
      # -----------------------------------------------------------------------
      # 8. ISITMA TESİSATI - 8.1 GENEL BİLGİLER
      # Madde biçimi 6.1 Sıhhi Tesisat ile aynıdır: Word "List Bullet" stili.
      # -----------------------------------------------------------------------
      if st.session_state.get("rapor_bolum_8", True) and st.session_state.get("rapor_bolum_81", True):
          ana_baslik_ekle("8. ISITMA TESİSATI")
          doc.add_heading("8.1 GENEL BİLGİLER", level=2)
          _ir = st.session_state.get("isitma_rejim_v1", "80/60")
          _igr = st.session_state.get("isitma_gunes_rejim_v1", "60/50")
          _iyer = str(st.session_state.get("isitma_hazirlandigi_yer_v1", "") or "").strip()
          _ihacim = st.session_state.get("isitma_kaynak_hacim_v1", ["Kazan dairesi"])
          _ikazan = st.session_state.get("isitma_kazan_tipleri_v1", [])
          _iisitici = st.session_state.get("isitma_isitici_elemanlar_v1", [])
          _igenlesme = st.session_state.get("isitma_genlesme_tipi_v1", ["Kapalı genleşme sistemi"])
          _iyakit = st.session_state.get("isitma_yakit_turleri_v1", [])
          _imaddeler = [
              "Binanın ısı yalıtım ve enerji etütleri TS 825'te belirtilen kurallara uygun şekilde hazırlanacaktır.",
              "Binada mevcut, ısı kaybeden tüm yapı elemanlarında yalıtım şartları kontrol edilecek; Binalarda Enerji Performansı Yönetmeliği şartları sağlanacaktır.",
              f"Isıtma sistemi {_ir} °C sıcak sulu, pompalı, alttan dağıtıp alttan toplamalı olarak tasarlanacaktır.",
              f"Güneş enerjisi sistemi {_igr} °C sıcak sulu olarak tasarlanacaktır.",
              "Isıtıcı verimleri DIN 4703'e uygun olarak seçilecektir.",
              "Yapının ihtiyacı olan " + f"{_ir} °C ısıtma sıcak suyu" + (f", {_iyer} mahallinde" if _iyer else "") + (f", {', '.join(_ihacim)} içerisinde" if _ihacim else "") + (f", {', '.join(_ikazan)} kazanlar vasıtasıyla hazırlanacaktır." if _ikazan else " hazırlanacaktır."),
              "Isıtma sistemi kazanları ile genel basma kollektörü arasına, mekanik tesisatı korumak ve yüksek basınca karşı önlem almak amacıyla "
              + (", ".join(st.session_state.get("isitma_kazan_kollektor_ekipmanlari_v2", [st.session_state.get("isitma_kazan_kollektor_ekipmani_v1", "Plakalı eşanjör")])) if isinstance(st.session_state.get("isitma_kazan_kollektor_ekipmanlari_v2", [st.session_state.get("isitma_kazan_kollektor_ekipmani_v1", "Plakalı eşanjör")]), list) else str(st.session_state.get("isitma_kazan_kollektor_ekipmanlari_v2", st.session_state.get("isitma_kazan_kollektor_ekipmani_v1", "Plakalı eşanjör"))))
              + " planlanacaktır.",
              "Isıtıcı eleman olarak " + (", ".join(_iisitici) if _iisitici else "proje kapsamında seçilecek ısıtıcı elemanlar") + " kullanılacaktır.",
              "Tesisat dağılım ve toplamaları ısı santralinden başlayarak mekanik odalara ulaştırılacak; "
              + (
                  "seçilen " + ", ".join(st.session_state.get("isitma_zonlari_v1", []))
                  + " zonlarına pompa ile sirkülasyon sağlanacaktır."
                  if st.session_state.get("isitma_zonlari_v1", [])
                  else "ilgili ısıtıcı zonlarına pompa ile sirkülasyon sağlanacaktır."
              ),
              "Radyatör sistemi döşemeden kılıflı boru ve kat kollektörleriyle dağıtılacaktır.",
              "Radyatör kılıflı boru kollektörleri girişinde debi, sıcaklık ve basıncı dengelemek için akış limitlemeli fark basınç kontrol vanası kullanılacaktır.",
              "Her daire girişinde ultrasonik kalorimetre planlanacaktır.",
              "Tüm radyatör girişlerine termostatik vana konulacaktır.",
              "Fan-coil ve klima santrali ısıtma dönüş hatlarında kombine diyaframlı denge vanaları kullanılacaktır.",
              "Kazan dairesindeki sirkülasyon pompalarının girişlerinde üç yollu motorlu vanalar kullanılacak; otomatik kontrol ekipmanları ve dış / iç hava kompanzasyonu ile enerji ekonomisi sağlayacak şekilde düzenlenecektir.",
              "Kolon uç noktalarına hava tüpleri konularak otomatik hava atma cihazları ile sistemin havası alınacaktır.",
              "Isıtma-soğutma vanaları üzerinde izolasyon ceketleri oluşturulacaktır.",
              "Tüm sirkülasyon pompaları frekans kontrollü seçilecektir.",
              (", ".join(_igenlesme) if _igenlesme else "Genleşme sistemi proje şartlarına uygun seçilecektir.") + " uygulanacaktır.",
              "Yakıt olarak " + (", ".join(_iyakit) if _iyakit else "proje kapsamında belirlenecek yakıt") + " kullanılacaktır.",
              "Kat istasyonu kapasiteleri daire banyo sayıları ve ısıtma sıcak suyu rejimine göre belirlenecektir. Kat istasyonu eşanjör kapasiteleri 3 banyolu daireler için " + f"{st.session_state.get('isitma_kat_ist_3_banyo_v1', 55)} kW, 2 banyolu daireler için " + f"{st.session_state.get('isitma_kat_ist_2_banyo_v1', 45)} kW, 1 banyolu daireler için " + f"{st.session_state.get('isitma_kat_ist_1_banyo_v1', 35)} kW olarak alınacaktır.",
              "Kazan dairesinde kullanılan tüm cihaz ve ekipmanlar için maksimum %10 emniyet uygulanacaktır.",
              "Tüm ısıtma tesisatı imalatı bittikten sonra flushing (boru içi partikül temizleme işlemi) yapılacaktır.",
              "Bina tüm yönlerde açık ve serbest kabul edilmiştir.",
          ]
          _ivals = st.session_state.get("isitma_genel_notlar_v1", [True] * len(_imaddeler))
          for _ii, _imadde in enumerate(_imaddeler):
              # Yeni eklenen madde, eski kayıtlı seçim listelerinde de varsayılan seçili kabul edilir.
              if (_ii < len(_ivals) and bool(_ivals[_ii])) or (_ii == len(_imaddeler) - 1 and _ii >= len(_ivals)):
                  doc.add_paragraph(_imadde, style="List Bullet")

          # Seçilen panel radyatör için mahal sıcaklığına bağlı doğrusal metre
          # kapasitesi. Referans değerleri tip ve yüksekliğe özel üstel katsayıyla hesaplanır.
          _rad_type = str(st.session_state.get("isitma_radyator_tipi_v1", "22 PKKP"))
          _rad_height = int(st.session_state.get("isitma_radyator_yukseklik_v1", 600) or 600)
          _rad_regime = str(st.session_state.get("isitma_rejim_v1", "80/60"))
          _rad_match = re.search(r"(\d+)\s*/\s*(\d+)", _rad_regime)
          _rad_reference = {
              "10 P": {300:(311.0,1.2733),400:(396.0,1.2821),500:(480.0,1.2909),600:(566.0,1.2996),750:(697.0,1.3128),900:(836.0,1.3260)},
              "11 PK": {300:(498.0,1.3185),400:(643.0,1.3151),500:(782.0,1.3118),600:(916.0,1.3084),750:(1106.0,1.3034),900:(1286.0,1.2984)},
              "21 PKP": {300:(716.0,1.3397),400:(914.0,1.3332),500:(1098.0,1.3267),600:(1270.0,1.3201),750:(1505.0,1.3103),900:(1719.0,1.3005)},
              "22 PKKP": {300:(955.0,1.3338),400:(1224.0,1.3290),500:(1477.0,1.3243),600:(1716.0,1.3195),750:(2051.0,1.3123),900:(2360.0,1.3052)},
              "33 PKKPKP": {300:(1403.0,1.3350),400:(1778.0,1.3317),500:(2130.0,1.3285),600:(2465.0,1.3253),750:(2935.0,1.3205),900:(3374.0,1.3157)},
          }
          _rad_ref = _rad_reference.get(_rad_type, {}).get(_rad_height)
          if _rad_match and _rad_ref:
              _rad_flow, _rad_return = map(float, _rad_match.groups())
              _rad_base, _rad_exp = _rad_ref
              _rad_rows = []
              for _room_t in (15, 18, 20, 22, 24):
                  _dt = (_rad_flow + _rad_return) / 2.0 - float(_room_t)
                  _cap = _rad_base * (_dt / 50.0) ** _rad_exp if _dt > 0 else 0.0
                  _rad_rows.append((_room_t, round(_cap)))

              # Referans görselindeki düzen: önce açıklama maddesi, ardından
              # iki sütunlu ve üst başlığı birleştirilmiş tablo.
              _rad_note = doc.add_paragraph(style="List Bullet")
              _rad_note.add_run("Proje kapsamında kullanılan radyatör verimleri aşağıdaki gibidir.")
              for _run in _rad_note.runs:
                  _run.font.name = "Times New Roman"
                  _run.font.size = Pt(12)

              _rad_table = doc.add_table(rows=2, cols=2)
              _rad_table.alignment = WD_TABLE_ALIGNMENT.CENTER
              _rad_table.autofit = False
              _rad_table.columns[0].width = Inches(2.65)
              _rad_table.columns[1].width = Inches(2.65)
              _rad_title_cell = _rad_table.rows[0].cells[0].merge(_rad_table.rows[0].cells[1])
              _rad_title_cell.text = f"{_rad_type} {_rad_height} RADYATÖR VERİMLERİ"
              _rad_headers = ["Mahal sıcaklığı", "1 m (W)"]

              def _rad_shading(_cell, _fill="D8D8D8"):
                  _tcPr = _cell._tc.get_or_add_tcPr()
                  _shd = _tcPr.find(qn("w:shd"))
                  if _shd is None:
                      _shd = OxmlElement("w:shd")
                      _tcPr.append(_shd)
                  _shd.set(qn("w:fill"), _fill)
                  _shd.set(qn("w:val"), "clear")

              def _rad_borders(_cell):
                  _tcPr = _cell._tc.get_or_add_tcPr()
                  _borders = _tcPr.first_child_found_in("w:tcBorders")
                  if _borders is None:
                      _borders = OxmlElement("w:tcBorders")
                      _tcPr.append(_borders)
                  for _edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                      _tag = "w:" + _edge
                      _el = _borders.find(qn(_tag))
                      if _el is None:
                          _el = OxmlElement(_tag)
                          _borders.append(_el)
                      _el.set(qn("w:val"), "single")
                      _el.set(qn("w:sz"), "12")
                      _el.set(qn("w:space"), "0")
                      _el.set(qn("w:color"), "000000")

              _rad_title_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
              _rad_borders(_rad_title_cell)
              for _para in _rad_title_cell.paragraphs:
                  _para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                  _para.paragraph_format.space_before = Pt(8)
                  _para.paragraph_format.space_after = Pt(8)
                  for _run in _para.runs:
                      _run.font.name = "Times New Roman"
                      _run.font.size = Pt(14)
              for _ci, _heading in enumerate(_rad_headers):
                  _cell = _rad_table.rows[1].cells[_ci]
                  _cell.text = _heading
                  _cell.width = Inches(2.65)
                  _cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                  _rad_borders(_cell)
                  for _para in _cell.paragraphs:
                      _para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                      _para.paragraph_format.space_before = Pt(3)
                      _para.paragraph_format.space_after = Pt(3)
                      for _run in _para.runs:
                          _run.bold = True
                          _run.font.name = "Times New Roman"
                          _run.font.size = Pt(12)

              _rad_trpr = _rad_table.rows[1]._tr.get_or_add_trPr()
              _rad_repeat = OxmlElement("w:tblHeader")
              _rad_repeat.set(qn("w:val"), "true")
              _rad_trpr.append(_rad_repeat)
              for _room_t, _cap in _rad_rows:
                  _cells = _rad_table.add_row().cells
                  _cells[0].text = f"{_room_t}"
                  _cells[1].text = f"{_cap:,}".replace(",", ".")
                  for _ci, _cell in enumerate(_cells):
                      _cell.width = Inches(2.65)
                      _cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                      _rad_borders(_cell)
                      for _para in _cell.paragraphs:
                          _para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                          _para.paragraph_format.space_before = Pt(2)
                          _para.paragraph_format.space_after = Pt(2)
                          for _run in _para.runs:
                              _run.font.name = "Times New Roman"
                              _run.font.size = Pt(14)

              _rad_table.rows[0].height = Inches(0.62)

          # K değeri tablosu: Genel Bina Bilgileri bölümünden yüklenen Excel'den
          # okunur ve 8.1 genel notlarının hemen altına eklenir.
          # Excel okuma hataları artık sessizce yutulmaz; dosya adı ve hata
          # Streamlit ekranında gösterilir.
          _k_excel_bytes = st.session_state.get("_k_degeri_excel_bytes_v1")
          _k_dosya_adi = str(st.session_state.get("_k_degeri_excel_adi_v1", "") or "")
          if _k_excel_bytes:
              try:
                  _k_raw = bytes(_k_excel_bytes)
                  # Dosya uzantısına güvenmek yerine gerçek Excel dosya imzasını
                  # kullan. .xls = OLE Compound File, .xlsx = ZIP/PK.
                  if _k_raw.startswith(bytes.fromhex("D0CF11E0")):
                      _k_engine = "xlrd"
                  elif _k_raw.startswith(b"PK\x03\x04"):
                      _k_engine = "openpyxl"
                  else:
                      _k_engine = (
                          "xlrd" if _k_dosya_adi.lower().endswith(".xls")
                          and not _k_dosya_adi.lower().endswith(".xlsx") else "openpyxl"
                      )
                  try:
                      _k_df = pd.read_excel(
                          io.BytesIO(_k_raw), header=None, dtype=object, engine=_k_engine
                      )
                  except Exception as _k_first_error:
                      # Bazı kullanıcılar .xls uzantılı dosyayı aslında xlsx
                      # biçiminde kaydedebiliyor. Dosya imzasına göre ikinci
                      # okuyucuyu dene; gerçek .xls için xlrd gereklidir.
                      _k_other_engine = "openpyxl" if _k_engine == "xlrd" else "xlrd"
                      try:
                          _k_df = pd.read_excel(
                              io.BytesIO(_k_raw), header=None, dtype=object,
                              engine=_k_other_engine
                          )
                      except Exception:
                          raise _k_first_error

                  def _k_norm(_value):
                      if _value is None:
                          return ""
                      try:
                          if pd.isna(_value):
                              return ""
                      except Exception:
                          pass
                      _value = str(_value).strip().lower()
                      _tr_map = str.maketrans({
                          "ı": "i", "ş": "s", "ğ": "g", "ü": "u",
                          "ö": "o", "ç": "c", "²": "2"
                      })
                      return _value.replace("i̇", "i").translate(_tr_map).replace(" ", "")

                  _k_header_idx = None
                  _k_cols = (0, 1, 5, 6)  # Kullanıcının tarif ettiği A, B, F, G sütunları

                  # Önce başlık satırını doğrula. Başlık metni farklı biçimde
                  # yazılmış olsa bile K değeri listesinde A/B/F/G konumları sabittir.
                  for _k_ri in range(len(_k_df)):
                      _k_row = [_k_norm(v) for v in _k_df.iloc[_k_ri].tolist()]
                      _k_has_symbol = any("isareti" in v for v in _k_row)
                      _k_has_desc = any("aciklama" in v for v in _k_row)
                      _k_has_w = any("w/m2" in v or "w/m²" in v for v in _k_row)
                      _k_has_kcal = any("kcal" in v for v in _k_row)
                      if _k_has_symbol and _k_has_desc and _k_has_w and _k_has_kcal:
                          _k_header_idx = _k_ri
                          break

                  def _k_num(_value):
                      if _value is None:
                          return None
                      try:
                          if pd.isna(_value):
                              return None
                      except Exception:
                          pass
                      if isinstance(_value, (int, float)):
                          return float(_value)
                      _sval = str(_value).strip().replace(" ", "")
                      if not _sval:
                          return None
                      if "," in _sval and "." in _sval:
                          _sval = _sval.replace(".", "").replace(",", ".")
                      else:
                          _sval = _sval.replace(",", ".")
                      try:
                          return float(_sval)
                      except (TypeError, ValueError):
                          return None

                  # Başlık bulunamazsa da bilinen A/B/F/G sütunlarını kullan;
                  # ilk iki satırdaki rapor başlıklarını veri sanmamak için
                  # yalnızca A ve F/G'si sayısal olan satırları al.
                  _k_start_idx = (_k_header_idx + 1) if _k_header_idx is not None else 0
                  _k_records = []
                  for _k_ri in range(_k_start_idx, len(_k_df)):
                      _k_row = _k_df.iloc[_k_ri]
                      _k_symbol = _k_row.iloc[0] if len(_k_row) > 0 else None
                      _k_desc = _k_row.iloc[1] if len(_k_row) > 1 else None
                      _k_w = _k_row.iloc[5] if len(_k_row) > 5 else None
                      _k_kcal = _k_row.iloc[6] if len(_k_row) > 6 else None
                      try:
                          _k_symbol_empty = (
                              _k_symbol is None or bool(pd.isna(_k_symbol))
                              or str(_k_symbol).strip() == ""
                          )
                      except Exception:
                          _k_symbol_empty = _k_symbol is None or str(_k_symbol).strip() == ""
                      if _k_symbol_empty:
                          continue
                      _k_w_num = _k_num(_k_w)
                      _k_kcal_num = _k_num(_k_kcal)
                      if _k_w_num is None and _k_kcal_num is None:
                          continue
                      # K açıklamalarında eski Excel/Windows karakter kodlamasından
                      # kaynaklanan bozuk Türkçe harfleri rapora taşımamak için,
                      # yalnızca açıklama alanını güvenli biçimde düzelt.
                      _k_desc_text = "" if _k_desc is None or pd.isna(_k_desc) else str(_k_desc).strip()
                      _k_desc_map = {
                          "Dd1": "Dış duvar", "Dd2": "Dış duvar",
                          "Tdu1": "Tt. duvar",
                          "Tdö1": "Tt. döşeme", "Tdö2": "Tt. döşeme",
                          "Ça1": "Çatı", "Ça2": "Çatı",
                          "P1": "Dış pencere", "P2": "Dış pencere",
                          "GL01": "Dış pencere", "GL04": "Dış pencere",
                          "YK1": "Dış kapı", "MK1": "Dış kapı",
                          "FT1": "Dış kapı", "SK1": "Dış kapı",
                          "İd1": "İç duvar",
                      }
                      _k_symbol_text = str(_k_symbol).strip()
                      if any(ch in _k_desc_text for ch in ("ý", "Ý", "þ", "Þ", "ð", "Ð", "Ã", "Â")):
                          _k_desc_text = _k_desc_map.get(_k_symbol_text, _k_desc_text)
                      _k_records.append((
                          _k_symbol_text,
                          _k_desc_text,
                          _k_w_num,
                          _k_kcal_num,
                      ))

                  if _k_records:
                      _k_intro = doc.add_paragraph(
                          "Bina ısı kaybı ve kazancı hesaplarında kullanılan K değeri tablosu aşağıdaki gibidir. "
                          "Detaylı inceleme için ısı yalıtım raporuna bakınız.",
                          style="List Bullet",
                      )
                      _k_intro.paragraph_format.space_before = Pt(4)
                      _k_intro.paragraph_format.space_after = Pt(4)
                      _k_table = doc.add_table(rows=1, cols=4)
                      _k_table.alignment = WD_TABLE_ALIGNMENT.CENTER
                      _k_table.autofit = True
                      _k_headers = ["İşareti", "Açıklaması", "K (W/m²K)", "K (Kcal/hm²°C)"]

                      # K tablosu, kullanıcının onayladığı mahal tablosuyla aynı
                      # görsel dile getirilir: Times New Roman, gri başlık,
                      # siyah belirgin kenarlıklar ve ortalanmış hücreler.

                      def _k_set_cell_shading(_cell, _fill="D8D8D8"):
                          _tcPr = _cell._tc.get_or_add_tcPr()
                          _shd = _tcPr.find(qn("w:shd"))
                          if _shd is None:
                              _shd = OxmlElement("w:shd")
                              _tcPr.append(_shd)
                          _shd.set(qn("w:fill"), _fill)
                          _shd.set(qn("w:val"), "clear")

                      def _k_set_cell_borders(_cell):
                          _tcPr = _cell._tc.get_or_add_tcPr()
                          _borders = _tcPr.first_child_found_in("w:tcBorders")
                          if _borders is None:
                              _borders = OxmlElement("w:tcBorders")
                              _tcPr.append(_borders)
                          for _edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                              _tag = "w:" + _edge
                              _element = _borders.find(qn(_tag))
                              if _element is None:
                                  _element = OxmlElement(_tag)
                                  _borders.append(_element)
                              _element.set(qn("w:val"), "single")
                              _element.set(qn("w:sz"), "12")
                              _element.set(qn("w:space"), "0")
                              _element.set(qn("w:color"), "000000")

                      for _k_ci, _k_text in enumerate(_k_headers):
                          _k_cell = _k_table.rows[0].cells[_k_ci]
                          _k_cell.text = _k_text
                          _k_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                          _k_set_cell_shading(_k_cell)
                          _k_set_cell_borders(_k_cell)
                          for _k_p in _k_cell.paragraphs:
                              _k_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                              _k_p.paragraph_format.space_before = Pt(0)
                              _k_p.paragraph_format.space_after = Pt(0)
                              for _k_run in _k_p.runs:
                                  _k_run.bold = True
                                  _k_run.font.name = "Times New Roman"
                                  _k_run.font.size = Pt(12)
                      # Başlık satırını sayfa devamında da tekrar et.
                      _k_trpr = _k_table.rows[0]._tr.get_or_add_trPr()
                      _k_repeat = OxmlElement("w:tblHeader")
                      _k_repeat.set(qn("w:val"), "true")
                      _k_trpr.append(_k_repeat)
                      for _k_record in _k_records:
                          _k_cells = _k_table.add_row().cells
                          _k_cells[0].text = _k_record[0]
                          _k_cells[1].text = _k_record[1]
                          # Rapor tablosunda K değerleri iki ondalık basamakla
                          # ve standart ticari yuvarlama (ROUND_HALF_UP) ile gösterilir.
                          # Hesaplamalarda kullanılan kaynak değerler değiştirilmez.
                          def _k_fmt(_value):
                              if _value is None:
                                  return ""
                              from decimal import Decimal, ROUND_HALF_UP
                              _rounded = Decimal(str(_value)).quantize(
                                  Decimal("0.01"), rounding=ROUND_HALF_UP
                              )
                              return format(_rounded, ".2f").replace(".", ",")
                          _k_cells[2].text = _k_fmt(_k_record[2])
                          _k_cells[3].text = _k_fmt(_k_record[3])
                          for _k_ci, _k_cell in enumerate(_k_cells):
                              _k_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                              _k_set_cell_borders(_k_cell)
                              for _k_p in _k_cell.paragraphs:
                                  _k_p.paragraph_format.space_before = Pt(0)
                                  _k_p.paragraph_format.space_after = Pt(0)
                                  _k_p.alignment = WD_ALIGN_PARAGRAPH.LEFT if _k_ci == 1 else WD_ALIGN_PARAGRAPH.CENTER
                                  for _k_run in _k_p.runs:
                                      _k_run.font.name = "Times New Roman"
                                      _k_run.font.size = Pt(14)
                  else:
                      _k_uyari = doc.add_paragraph(
                          f"K değeri tablosu eklenemedi: '{_k_dosya_adi}' dosyasında beklenen başlıklar veya sayısal K değerleri bulunamadı."
                      )
                      _k_uyari.paragraph_format.space_before = Pt(4)
                      for _r in _k_uyari.runs:
                          _r.bold = True
                      st.warning(
                          f"K değeri Excel dosyasında beklenen sütun başlıkları veya veri satırları bulunamadı: {_k_dosya_adi}"
                      )
              except Exception as _k_err:
                  _k_uyari = doc.add_paragraph(
                      f"K değeri tablosu eklenemedi ({_k_dosya_adi}): {_k_err}"
                  )
                  _k_uyari.paragraph_format.space_before = Pt(4)
                  for _r in _k_uyari.runs:
                      _r.bold = True
                  st.error(
                      f"K değeri tablosu rapora eklenemedi ({_k_dosya_adi}): {_k_err}. "
                      "Gerçek .xls dosyaları için xlrd>=2.0.1 kurulu olmalıdır."
                  )
          else:
              st.info("K değeri Excel dosyası yüklenmediği için rapora K değeri tablosu eklenmedi.")

      # MAHAL İÇ İKLİM DEĞERLERİ — Isı kaybı Excel'inden kış sıcaklığı,
      # yaz sıcaklığı kullanıcı kararı gereği varsayılan 26 °C alınır.
      # Isı kazancı Excel'indeki hesap saati/değeri sıcaklık gibi yorumlanmaz.
      _iklim_excel_bytes = st.session_state.get("_mahal_excel_bytes_v1")
      if _iklim_excel_bytes:
          try:
              import unicodedata as _iklim_ud
              _iklim_adi = str(st.session_state.get("_mahal_excel_adi_v1", "") or "").lower()
              _iklim_engine = "xlrd" if _iklim_adi.endswith(".xls") and not _iklim_adi.endswith(".xlsx") else "openpyxl"
              _iklim_df = pd.read_excel(io.BytesIO(bytes(_iklim_excel_bytes)), header=None, dtype=object, engine=_iklim_engine)

              def _iklim_text(_v):
                  try:
                      if _v is None or bool(pd.isna(_v)):
                          return ""
                  except Exception:
                      if _v is None:
                          return ""
                  _t = str(_v).strip()
                  _fix = {"Ý":"İ", "ý":"ı", "Þ":"Ş", "þ":"ş", "Ð":"Ğ", "ð":"ğ"}
                  for _a, _b in _fix.items():
                      _t = _t.replace(_a, _b)
                  return _t

              def _iklim_norm(_v):
                  _t = _iklim_text(_v).casefold()
                  _t = "".join(_c for _c in _iklim_ud.normalize("NFKD", _t) if not _iklim_ud.combining(_c))
                  return "".join(_t.split()).replace("°", "")

              def _iklim_num(_v):
                  if _v is None:
                      return None
                  try:
                      if pd.isna(_v):
                          return None
                  except Exception:
                      pass
                  if isinstance(_v, (int, float)):
                      return float(_v)
                  _t = str(_v).strip().replace(" ", "")
                  if not _t:
                      return None
                  if "," in _t and "." in _t:
                      _t = _t.replace(".", "").replace(",", ".")
                  else:
                      _t = _t.replace(",", ".")
                  try:
                      return float(_t)
                  except ValueError:
                      return None

              _iklim_header = None
              _iklim_no_col, _iklim_name_col, _iklim_winter_col = 0, 1, None
              for _ri, _rr in _iklim_df.iterrows():
                  _hh = [_iklim_norm(_x) for _x in _rr.tolist()]
                  _no = next((i for i, x in enumerate(_hh) if "mahal" in x and "no" in x), None)
                  _name = next((i for i, x in enumerate(_hh) if "mahal" in x and ("adi" in x or "ad" in x)), None)
                  # Isı kaybı listelerinde kış sıcaklığı başlığı farklı adlarla
                  # gelebilir: Kış Sıcaklığı, Mahal Sıcaklığı, Oda Sıcaklığı,
                  # İç Ortam Sıcaklığı, Kuru Termometre vb.
                  _temp_candidates = [
                      i for i, x in enumerate(_hh)
                      if any(k in x for k in ("sicak", "termometre", "icortam", "tasarimic"))
                  ]
                  if _no is not None and _name is not None:
                      _iklim_header = _ri
                      _iklim_no_col, _iklim_name_col = _no, _name
                      _iklim_winter_col = next(
                          (i for i in _temp_candidates if i not in (_no, _name)), None
                      )
                      break

              # Bazı hesap listelerinde mahal numarası/adı başlıkları birleştirilmiş
              # veya başlık satırı farklıdır. Bu durumda A/B sütunları sabittir;
              # sıcaklık sütunu ise başlık bulunmadan tahmin edilmez.
              if _iklim_winter_col is None:
                  # Bazı eski keşif/ısı kaybı Excel'lerinde sıcaklık başlığı,
                  # mahal no/adı satırından ayrı bir üst satırda bulunur.
                  # Başlıklarda bulunamazsa yalnızca sayısal ve makul oda sıcaklığı
                  # değerleri yoğun olan sütunları aday kabul et.
                  _adaylar = []
                  _veri_baslangic = (_iklim_header + 1) if _iklim_header is not None else 0
                  for _ci in range(len(_iklim_df.columns)):
                      if _ci in (_iklim_no_col, _iklim_name_col):
                          continue
                      _nums = [_iklim_num(v) for v in _iklim_df.iloc[_veri_baslangic:_veri_baslangic+80, _ci].tolist()]
                      _valid = [v for v in _nums if v is not None and 5 <= v <= 35]
                      if len(_valid) >= 3:
                          _adaylar.append((len(_valid), _ci))
                  if _adaylar:
                      _iklim_winter_col = max(_adaylar)[1]
                  else:
                      raise ValueError("Isı kaybı Excel'inde kış mahal sıcaklığı sütunu bulunamadı. Mahal adları okunabildi ancak sıcaklık sütunu güvenle belirlenemedi.")

              # Isı kazancı listesindeki mahal numaralarını çıkar. Bu dosyada her
              # mahal numarası F sütununda, ilgili mahal adı ise devamındaki satırda
              # A sütununda yer alır. Eşleştirmede öncelik mahal numarasıdır.
              _sogutma_no_set = set()
              _sogutma_ad_set = set()
              _sogutma_bytes = st.session_state.get("_isi_kazanci_excel_bytes_v1")
              if _sogutma_bytes:
                  _sogutma_adi = str(st.session_state.get("_isi_kazanci_excel_adi_v1", "") or "").lower()
                  _sogutma_engine = "xlrd" if _sogutma_adi.endswith(".xls") and not _sogutma_adi.endswith(".xlsx") else "openpyxl"
                  _sogutma_df = pd.read_excel(io.BytesIO(bytes(_sogutma_bytes)), header=None, dtype=object, engine=_sogutma_engine)
                  _pending_no = ""
                  for _, _sr in _sogutma_df.iterrows():
                      _candidate_no = _iklim_text(_sr.iloc[5]) if len(_sr) > 5 else ""
                      _candidate_name = _iklim_text(_sr.iloc[0]) if len(_sr) > 0 else ""
                      # Mahalin kodu, A sütunu boş olan ayrı başlık satırındadır.
                      # A sütununda mahal adı bulunan hesap satırlarındaki TDI
                      # değerlerini mahal numarası sanmamak için bu koşul zorunlu.
                      if _candidate_no and not _candidate_name and (
                          _iklim_num(_candidate_no) is not None or any(ch.isalpha() for ch in _candidate_no)
                      ):
                          _pending_no = _candidate_no
                          _sogutma_no_set.add(_iklim_norm(_candidate_no))
                      if _pending_no and _candidate_name:
                          _candidate_norm = _iklim_norm(_candidate_name)
                          if _candidate_norm not in {"mahaladi", "aciklama", "geneltoplam"} and not _candidate_name.upper().startswith("FUGA"):
                              _sogutma_ad_set.add(_candidate_norm)
                              _pending_no = ""

              _iklim_rows = []
              _iklim_start = (_iklim_header + 1) if _iklim_header is not None else 0
              for _, _rr in _iklim_df.iloc[_iklim_start:].iterrows():
                  if len(_rr) <= max(_iklim_no_col, _iklim_name_col, _iklim_winter_col):
                      continue
                  _no_txt = _iklim_text(_rr.iloc[_iklim_no_col])
                  _name_txt = _iklim_text(_rr.iloc[_iklim_name_col])
                  _winter = _iklim_num(_rr.iloc[_iklim_winter_col])
                  if not _name_txt or _winter is None:
                      continue
                  _nn = _iklim_norm(_name_txt)
                  if _nn in {"mahaladi", "geneltoplam", "toplam"}:
                      continue
                  _has_cooling = (_iklim_norm(_no_txt) in _sogutma_no_set or _nn in _sogutma_ad_set)
                  _iklim_rows.append((_nn, _no_txt, _name_txt, _winter, _has_cooling))

              # Aynı mahal kaydı birden fazla kez bulunuyorsa numara/ad/sıcaklık
              # kombinasyonunu koru; yalnızca birebir aynı satırları ayıkla.
              _iklim_rows = list(dict.fromkeys(_iklim_rows))
              _iklim_rows.sort(key=lambda x: (x[0], x[1]))
              if _iklim_rows:
                  _ip = doc.add_paragraph("Mahal iç iklim değerleri aşağıdaki gibi kabul edilmiştir.", style="List Bullet")
                  _ip.paragraph_format.space_before = Pt(6)
                  _ip.paragraph_format.space_after = Pt(4)

                  # Örnek Excel tablosunun yapısı: 5 sütun, iki seviyeli başlık.
                  # Soğutma yapılan mahallerde yaz değerleri 26 °C / 40-60;
                  # soğutma yapılmayan mahallerde her iki yaz değeri '-' olur.
                  _it = doc.add_table(rows=2, cols=5)
                  _it.style = "Table Grid"
                  _it.alignment = WD_TABLE_ALIGNMENT.CENTER
                  _it.autofit = False
                  _it.cell(0, 0).merge(_it.cell(1, 0)).text = "MAHAL"
                  _it.cell(0, 1).merge(_it.cell(0, 2)).text = "KIŞ"
                  _it.cell(0, 3).merge(_it.cell(0, 4)).text = "YAZ"
                  _it.cell(1, 1).text = "KURU TERMOMETRE SICAKLIĞI                     (oC)"
                  _it.cell(1, 2).text = "BAĞIL NEM (%)"
                  _it.cell(1, 3).text = "KURU TERMOMETRE SICAKLIĞI                     (oC)"
                  _it.cell(1, 4).text = "BAĞIL NEM (%)"

                  _iklim_widths = [Cm(5.0), Cm(3.0), Cm(2.8), Cm(3.2), Cm(2.8)]
                  for _row in _it.rows:
                      for _ci, _cc in enumerate(_row.cells):
                          _cc.width = _iklim_widths[_ci]
                          _cc.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                          for _pp in _cc.paragraphs:
                              _pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                              _pp.paragraph_format.space_before = Pt(0)
                              _pp.paragraph_format.space_after = Pt(0)
                              _pp.paragraph_format.line_spacing = 1.0
                              for _run in _pp.runs:
                                  _run.font.name = "Times New Roman"
                                  _run.font.size = Pt(12)
                                  _run.bold = True
                          _tcPr = _cc._tc.get_or_add_tcPr()
                          _shd = OxmlElement("w:shd")
                          _shd.set(qn("w:fill"), "D8D8D8")
                          _tcPr.append(_shd)

                  for _nn, _no_txt, _name_txt, _winter, _has_cooling in _iklim_rows:
                      _cells = _it.add_row().cells
                      _values = [
                          _name_txt,
                          f"{_winter:g}",
                          "-",
                          "26" if _has_cooling else "-",
                          "40-60" if _has_cooling else "-"
                      ]
                      for _ci, (_cc, _value) in enumerate(zip(_cells, _values)):
                          _cc.text = _value
                          _cc.width = _iklim_widths[_ci]
                          _cc.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                          for _pp in _cc.paragraphs:
                              _pp.paragraph_format.space_before = Pt(0)
                              _pp.paragraph_format.space_after = Pt(0)
                              _pp.paragraph_format.line_spacing = 1.0
                              _pp.alignment = WD_ALIGN_PARAGRAPH.LEFT if _ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
                              for _run in _pp.runs:
                                  _run.font.name = "Times New Roman"
                                  _run.font.size = Pt(14)
                                  _run.bold = False

                  _itr = _it.rows[0]._tr.get_or_add_trPr()
                  _ith = OxmlElement("w:tblHeader")
                  _ith.set(qn("w:val"), "true")
                  _itr.append(_ith)
              else:
                  st.warning("Isı kaybı Excel'inden mahal kış sıcaklığı içeren satır bulunamadı.")
          except Exception as _iklim_err:
              st.warning(f"Mahal iç iklim tablosu rapora eklenemedi: {_iklim_err}")

      # ENFİLTRASYON HESABI — K ve mahal iç iklim tablolarının altında gösterilir.
      _enf_p = doc.add_paragraph(style="List Bullet")
      _enf_p.paragraph_format.space_before = Pt(8)
      _enf_p.paragraph_format.space_after = Pt(4)
      _enf_p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
      _enf_run = _enf_p.add_run(
          "Enfiltrasyon hesabı MMO 84 ve MMO 352/5 numaralı “Kalorifer Tesisatı Proje "
          "Hazırlama Esasları” yayınları gereğince aşağıdaki gibi kabul edilmiştir."
      )
      _enf_run.font.name = "Times New Roman"
      _enf_run.font.size = Pt(12)

      # Cm daha önce yalnızca bazı koşullu rapor bloklarında içe aktarılıyordu.
      # Enfiltrasyon bölümü her çalıştığında tanımlı olması için burada açıkça al.
      from docx.shared import Cm
      _enf_formula = doc.add_paragraph()
      _enf_formula.paragraph_format.left_indent = Cm(0.75)
      _enf_formula.paragraph_format.space_before = Pt(0)
      _enf_formula.paragraph_format.space_after = Pt(4)
      _enf_formula_run = _enf_formula.add_run("Qs = Σ a . L . R . H . Δt . Ze")
      _enf_formula_run.bold = True
      _enf_formula_run.font.name = "Times New Roman"
      _enf_formula_run.font.size = Pt(12)

      _enf_definitions = [
          "a : Hava sızıntısı katsayısı (m³ / mh) Çizelge 7 den alınmıştır",
          "L : Pencere veya kapının açılan kısımlarının metre olarak çevre uzunluğu (m)",
          "R : Oda durum katsayısı (birimsiz) Çizelge 8 den alınmıştır.",
          "H : Yapı durum katsayısı (kWh / m³°C) Çizelge 10 dan bölge durumu rüzgarlı, yapı durumu serbest ve ayrık düzen olarak kabul edilmiştir.",
      ]
      for _enf_text in _enf_definitions:
          _enf_line = doc.add_paragraph()
          _enf_line.paragraph_format.left_indent = Cm(0.75)
          _enf_line.paragraph_format.space_before = Pt(0)
          _enf_line.paragraph_format.space_after = Pt(8)
          _enf_line.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
          _enf_line_run = _enf_line.add_run(_enf_text)
          _enf_line_run.font.name = "Times New Roman"
          _enf_line_run.font.size = Pt(12)

      # MMO 84 / MMO 352/5 — ENFİLTRASYON HESABI ÇİZELGELERİ
      # Kaynak görsellerdeki değerler Word tablolarına aktarılır; her çizelge
      # ayrı bir madde başlığı altında alt alta gösterilir.
      def _mmo_cizelge_ekle(_baslik, _basliklar, _satirlar):
          _madde = doc.add_paragraph(style="List Bullet")
          _madde.paragraph_format.space_before = Pt(5)
          _madde.paragraph_format.space_after = Pt(2)
          _madde.paragraph_format.keep_with_next = True
          _mr = _madde.add_run(_baslik)
          _mr.bold = True
          _mr.font.name = "Times New Roman"
          _mr.font.size = Pt(12)
          _tbl = doc.add_table(rows=1, cols=len(_basliklar))
          _tbl.style = "Table Grid"
          _tbl.autofit = False
          _ncol = len(_basliklar)
          _cizelge8_ozel = "Çizelge 8" in str(_baslik)
          _font_pt = 11 if _cizelge8_ozel else (8 if _ncol >= 20 else (8.5 if _ncol >= 15 else (9 if _ncol >= 8 else 10)))
          _first_cm = 2.35 if _ncol >= 15 else 2.5
          _rest_cm = (16.0 - _first_cm) / max(1, _ncol - 1)
          # Çizelge 8: metin alanının tamamını kullan, dört sütunu dengeli dağıt.
          _cizelge8_genislikler = [4.5, 4.5, 4.5, 2.5] if _cizelge8_ozel else None
          for _j, _v in enumerate(_basliklar):
              _tbl.rows[0].cells[_j].text = str(_v)
          for _vals in _satirlar:
              _cells = _tbl.add_row().cells
              for _j, _v in enumerate(_vals):
                  _cells[_j].text = str(_v)
          for _ri, _row in enumerate(_tbl.rows):
              for _ci, _cell in enumerate(_row.cells):
                  _cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                  if _cizelge8_ozel:
                      _cell.width = Cm(_cizelge8_genislikler[_ci])
                  elif _ncol >= 8:
                      _cell.width = Cm(_first_cm if _ci == 0 else _rest_cm)
                  for _p in _cell.paragraphs:
                      _p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (_ri == 0 or _ci > 0) else WD_ALIGN_PARAGRAPH.LEFT
                      _p.paragraph_format.space_before = Pt(1)
                      _p.paragraph_format.space_after = Pt(1)
                      _p.paragraph_format.line_spacing = 1.0
                      _p.paragraph_format.keep_together = True
                      for _r in _p.runs:
                          _r.font.name = "Times New Roman"
                          _r.font.size = Pt(_font_pt)
                          if _ri == 0:
                              _r.bold = True
                  if _ri == 0:
                      _tcPr = _cell._tc.get_or_add_tcPr()
                      _shd = OxmlElement("w:shd")
                      _shd.set(qn("w:fill"), "D9D9D9")
                      _tcPr.append(_shd)
                  if _ci > 0:
                      _tcPr = _cell._tc.get_or_add_tcPr()
                      _tcPr.append(OxmlElement("w:noWrap"))
          _bos = doc.add_paragraph()
          _bos.paragraph_format.space_after = Pt(1)
          _bos.paragraph_format.space_before = Pt(0)

      _mmo_cizelge_ekle(
          "Ze : Katsayı (birimsiz)",
          ["Katsayı Tanımı", "Ze"],
          [
              ["Her iki dış duvarında pencere olan odalar için", "1,2"],
              ["Diğer odalar için", "1"],
          ],
      )
      # MMO Çizelge 3 — resim yerine düzenlenebilir Word tablosu.
      _mmo_c3_baslik = doc.add_paragraph(style="List Bullet")
      _mmo_c3_baslik.paragraph_format.space_before = Pt(5)
      _mmo_c3_baslik.paragraph_format.space_after = Pt(2)
      _mmo_c3_baslik.paragraph_format.keep_with_next = True
      _mmo_c3_run = _mmo_c3_baslik.add_run("Komşu Hacimlerle Çevrili Isıtılmayan Hacimlerin Sıcaklıkları – Çizelge 3")
      _mmo_c3_run.bold = True
      _mmo_c3_run.font.name = "Times New Roman"
      _mmo_c3_run.font.size = Pt(12)
      _mmo_c3_headers = ["Dış hava sıcaklığı (°C)", "+3", "0", "-3", "-5", "-9", "-10", "-12", "-15", "-18", "-20", "-21", "-24", "-25", "-27"]
      _mmo_c3_data = [
          ["Çatı arası – K < 2", "+12", "+9", "+6", "+3", "0", "-1", "-3", "-6", "-9", "-10", "-12", "-12", "-14", "-15"],
          ["Çatı arası – K = 2–5", "+9", "+6", "+3", "0", "-3", "-4", "-6", "-9", "-12", "-13", "-15", "-15", "-17", "-18"],
          ["Çatı arası – K > 5", "+6", "+3", "0", "-3", "-6", "-7", "-9", "-12", "-15", "-16", "-18", "-18", "-20", "-22"],
          ["Bodrum dış duvarları dahil, dış havaya sınırlı kapalı yan hacim", "+15", "+12", "+12", "+10", "+9", "+9", "+6", "+6", "+3", "+3", "+3", "0", "0", "0"],
          ["Dış havaya sınırlı, kapılarla bağlantılı hacim (garaj, hol vb.)", "+9", "+6", "+6", "+3", "+3", "+3", "0", "0", "-3", "-3", "-3", "-6", "-6", "-6"],
          ["Döşeme altındaki toprak", "+9", "+9", "+9", "+6", "+6", "+6", "+6", "+3", "+3", "+3", "+3", "0", "0", "0"],
          ["2 m derinliğe kadar dış duvara bitişik toprak", "+3", "+3", "+3", "0", "0", "0", "0", "-3", "-3", "-3", "-3", "-6", "-6", "-6"],
          ["Kaloriferle ısıtılan hacimlerle çevrili ısıtılmayan hacim", "+15", "+15", "+15", "+15", "+15", "+15", "+15", "+15", "+15", "+15", "+15", "+15", "+15", "+15"],
          ["Soba ile ısıtılan hacimlerle çevrili ısıtılmayan hacim", "+10", "+10", "+10", "+10", "+10", "+10", "+10", "+10", "+10", "+10", "+10", "+10", "+10", "+10"],
          ["Kazan dairesi", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20", "+15 ~ +20"],
      ]
      _mmo_c3_tbl = doc.add_table(rows=1, cols=15)
      _mmo_c3_tbl.style = "Table Grid"
      _mmo_c3_tbl.autofit = False
      for _j, _v in enumerate(_mmo_c3_headers):
          _mmo_c3_tbl.rows[0].cells[_j].text = _v
      for _vals in _mmo_c3_data:
          _cells = _mmo_c3_tbl.add_row().cells
          for _j, _v in enumerate(_vals):
              _cells[_j].text = _v
      for _ri, _row in enumerate(_mmo_c3_tbl.rows):
          for _ci, _cell in enumerate(_row.cells):
              _cell.width = Cm(4.0 if _ci == 0 else 0.86)
              _cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
              for _p in _cell.paragraphs:
                  _p.alignment = WD_ALIGN_PARAGRAPH.LEFT if _ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
                  _p.paragraph_format.space_before = Pt(1)
                  _p.paragraph_format.space_after = Pt(1)
                  _p.paragraph_format.keep_together = True
                  for _r in _p.runs:
                      _r.font.name = "Times New Roman"
                      _r.font.size = Pt(8 if _ci else 8.5)
                      if _ri == 0:
                          _r.bold = True
              if _ri == 0:
                  _tcPr = _cell._tc.get_or_add_tcPr()
                  _shd = OxmlElement("w:shd")
                  _shd.set(qn("w:fill"), "D9D9D9")
                  _tcPr.append(_shd)
              if _ci > 0:
                  _cell._tc.get_or_add_tcPr().append(OxmlElement("w:noWrap"))
      _mmo_c3_dip = doc.add_paragraph()
      _mmo_c3_dip.paragraph_format.space_before = Pt(1)
      _mmo_c3_dip.paragraph_format.space_after = Pt(4)
      _mmo_c3_dip_run = _mmo_c3_dip.add_run("1) Tatil vb. nedenle uzunca bir zaman kesinti olmayacaksa.")
      _mmo_c3_dip_run.font.name = "Times New Roman"
      _mmo_c3_dip_run.font.size = Pt(9)

      # Seçilen ilin kış tasarım dış hava sıcaklığına göre Çizelge 3'ten
      # ısıtılmayan komşu hacim sıcaklıklarını otomatik al.
      _mmo_c3_dis_sicaklik = None
      try:
          _mmo_c3_dis_sicaklik = float(str(iklim_veri.get("kis_kt", "")).replace(",", ".").replace("°C", "").strip())
      except Exception:
          _mmo_c3_dis_sicaklik = None

      _mmo_c3_dis_degerler = [3, 0, -3, -5, -9, -10, -12, -15, -18, -20, -21, -24, -25, -27]
      _mmo_c3_satirlar = {
          "cati_k_lt_2": [6, 9, 6, 3, 0, -1, -3, -6, -9, -10, -12, -12, -14, -15],
          "doseme_alti_toprak": [9, 9, 9, 6, 6, 6, 6, 3, 3, 3, 3, 0, 0, 0],
          "topraga_bit isik_duvar": [3, 3, 3, 0, 0, 0, 0, -3, -3, -3, -3, -6, -6, -6],
          "isi_santrali": [15] * 14,
      }
      _mmo_c3_satirlar["topraga_bitisik_duvar"] = _mmo_c3_satirlar.pop("topraga_bit isik_duvar")
      if _mmo_c3_dis_sicaklik is not None:
          # Çizelgede tam karşılığı olmayan tasarım sıcaklıklarında en yakın
          # yayımlanmış dış hava sıcaklığı sütunu esas alınır.
          _mmo_c3_idx = min(
              range(len(_mmo_c3_dis_degerler)),
              key=lambda _i: abs(_mmo_c3_dis_degerler[_i] - _mmo_c3_dis_sicaklik)
          )
          _mmo_c3_kaynak_dis = _mmo_c3_dis_degerler[_mmo_c3_idx]
          _mmo_c3_sonuc = [
              ("Isı Santralı", "+15 ~ +20 °C"),
              ("Döşeme altı toprak", f"{_mmo_c3_satirlar['doseme_alti_toprak'][_mmo_c3_idx]:+g} °C"),
              ("Toprağa bitişik duvar", f"{_mmo_c3_satirlar['topraga_bitisik_duvar'][_mmo_c3_idx]:+g} °C"),
              # Çatı arası satırında K<2 kabulü; Çizelge 3'ün ilk çatı arası satırı.
              ("Çatı arası (K < 2)", f"{_mmo_c3_satirlar['cati_k_lt_2'][_mmo_c3_idx]:+g} °C"),
          ]
          _mmo_c3_not = doc.add_paragraph(style="List Bullet")
          _mmo_c3_not.paragraph_format.space_before = Pt(3)
          _mmo_c3_not.paragraph_format.space_after = Pt(2)
          _mmo_c3_not.paragraph_format.keep_with_next = True
          _mmo_c3_not_run = _mmo_c3_not.add_run(
              f"Isıtılmayan mahal sıcaklıkları – {iklim_veri['kis_kt']} °C dış sıcaklık için aşağıdaki gibi alınmıştır."
          )
          _mmo_c3_not_run.font.name = "Times New Roman"
          _mmo_c3_not_run.font.size = Pt(12)
          for _mmo_c3_ad, _mmo_c3_deger in _mmo_c3_sonuc:
              _mmo_c3_p = doc.add_paragraph(style="List Bullet 2")
              _mmo_c3_p.paragraph_format.left_indent = Cm(1.25)
              _mmo_c3_p.paragraph_format.first_line_indent = Cm(0)
              _mmo_c3_p.paragraph_format.space_before = Pt(0)
              _mmo_c3_p.paragraph_format.space_after = Pt(0)
              _mmo_c3_p.paragraph_format.keep_together = True
              _mmo_c3_r1 = _mmo_c3_p.add_run(f"{_mmo_c3_ad}: ")
              _mmo_c3_r1.font.name = "Times New Roman"
              _mmo_c3_r1.font.size = Pt(12)
              _mmo_c3_r2 = _mmo_c3_p.add_run(_mmo_c3_deger)
              _mmo_c3_r2.font.name = "Times New Roman"
              _mmo_c3_r2.font.size = Pt(12)
      else:
          st.warning("Seçilen ilin kış dış hava sıcaklığı okunamadığı için Çizelge 3 altındaki mahal sıcaklıkları rapora eklenemedi.")

      # MMO ek çizelgeleri — kaynak görsellerden düzenlenebilir Word tablolarına aktarıldı.
      _mmo_cizelge_ekle(
          "Birleştirilmiş Arttırım – Çizelge 4",
          ["İşletme biçimi", "İşletme süresi", "0,1–0,29", "0,30–0,69", "0,70–1,49", "≥1,50"],
          [
              ["I", "Sürekli işletme", "7", "7", "7", "7"],
              ["II", "10 saate kadar kesintili işletme", "20", "15", "15", "15"],
              ["III", "14 saate kadar kesintili işletme", "30", "25", "20", "15"],
          ],
      )

      # İşletme rejimi, kullanıcının belirttiği şekilde Isı Kaybı Excel'inin
      # I sütunu / 15. satırından (0-tabanlı index [14, 8]) okunur; 1/I, 2/II, 3/III eşlemesi uygulanır.
      import io as _mmo_io
      import re as _mmo_re
      _mmo_secili_isletme = None
      _mmo_raw = st.session_state.get("_mahal_excel_bytes_v1")
      _mmo_fname = str(st.session_state.get("_mahal_excel_adi_v1", "") or "").lower()
      if _mmo_raw:
          try:
              _mmo_engine = "xlrd" if _mmo_fname.endswith(".xls") and not _mmo_fname.endswith(".xlsx") else "openpyxl"
              _mmo_df = pd.read_excel(_mmo_io.BytesIO(bytes(_mmo_raw)), sheet_name=0, header=None, dtype=str, engine=_mmo_engine)
              # Excel I15: 15. satır (index 14), I sütunu (index 8).
              _mmo_hucre = str(_mmo_df.iloc[14, 8] if _mmo_df.shape[0] > 14 and _mmo_df.shape[1] > 8 else "").upper()
              _mmo_hucre = _mmo_hucre.replace("İ", "I").replace("Ş", "S").replace("Ü", "U").replace(". ", " ")
              _mmo_match = _mmo_re.search(r"(?<![A-Z])(?:III|II|I)(?![A-Z])", _mmo_hucre)
              if _mmo_match:
                  _mmo_secili_isletme = _mmo_match.group(0)
          except Exception as _mmo_err:
              st.warning(f"Isı Kaybı Excel dosyasının I15 hücresi okunamadı: {_mmo_err}")

      # Çizelge 8.3'teki II. işletme için raporda kullanılan ZD değeri 15'tir.
      _mmo_zd = {"I": "7", "II": "15", "III": "25"}.get(_mmo_secili_isletme)
      if _mmo_secili_isletme and _mmo_zd:
          _mmo_not = doc.add_paragraph()
          _mmo_not.paragraph_format.left_indent = Cm(0.75)
          _mmo_not.paragraph_format.space_before = Pt(2)
          _mmo_not.paragraph_format.space_after = Pt(6)
          _mmo_not.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
          _mmo_run = _mmo_not.add_run("Yapı için ")
          _mmo_run.font.name = "Times New Roman"
          _mmo_run.font.size = Pt(12)
          _mmo_em = _mmo_not.add_run(f"{_mmo_secili_isletme}. İşletme")
          _mmo_em.bold = True
          _mmo_em.underline = True
          _mmo_em.font.name = "Times New Roman"
          _mmo_em.font.size = Pt(12)
          _mmo_run = _mmo_not.add_run(" rejimi seçilecektir ve Çizelge 8.3 den ")
          _mmo_run.font.name = "Times New Roman"
          _mmo_run.font.size = Pt(12)
          _mmo_em = _mmo_not.add_run(f"ZD={_mmo_zd}")
          _mmo_em.bold = True
          _mmo_em.underline = True
          _mmo_em.font.name = "Times New Roman"
          _mmo_em.font.size = Pt(12)
          _mmo_run = _mmo_not.add_run(" kabul edilmiştir.")
          _mmo_run.font.name = "Times New Roman"
          _mmo_run.font.size = Pt(12)
      else:
          st.warning("Isı Kaybı Excel dosyasının I15 hücresinde I / II / III işletme rejimi bulunamadı; rejim notu rapora eklenmedi.")

      _mmo_cizelge_ekle(
          "Yön Arttırımı – Çizelge 5",
          ["Yön", "G", "GB", "B", "KB", "K", "KD", "D", "GD"],
          [["Arttırım miktarı ZH (%)", "-5", "-5", "0", "+5", "+5", "+5", "0", "-5"]],
      )
      _mmo_cizelge_ekle(
          "Kaliteli ve Normal Boyutlu Kapı ve Pencereler İçin Aralıkların a-Sızdırganlığı – Çizelge 7",
          ["Malzeme", "Pencere / kapı şekli", "a (m³/h·m)"],
          [
              ["Ağaç çerçeveli pencere", "Tek pencere", "3,0"],
              ["Ağaç çerçeveli pencere", "Muntabık pencere", "2,5"],
              ["Ağaç çerçeveli pencere", "Sızdırmazlığı garantilenmiş tek ve çift camlı pencere", "2,0"],
              ["Metal çerçeveli pencere", "Tek pencere", "1,5"],
              ["Metal çerçeveli pencere", "Muntabık pencere", "1,5"],
              ["Metal çerçeveli pencere", "Sızdırmazlığı garantilenmiş tek ve çift camlı pencere", "1,2"],
              ["İç kapılar", "Sızdırmazlığı olmayan eşiksiz kapı", "40"],
              ["İç kapılar", "Sızdırmaz eşikli kapı", "15"],
          ],
      )
      _mmo_cizelge_ekle(
          "R Oda Özelliği – Çizelge 8",
          ["Pencere cinsi", "İç kapı durumu", "FA / FT oranı", "R"],
          [
              ["Ağaç çerçeveli pencere", "Sızdırır", "<3", "0,9"],
              ["Ağaç çerçeveli pencere", "Sızdırmaz", "<1,5", "0,9"],
              ["Metal çerçeveli pencere", "Sızdırır", "<6", "0,9"],
              ["Metal çerçeveli pencere", "Sızdırmaz", "<2,5", "0,9"],
              ["Ağaç çerçeveli pencere", "Sızdırır", "3–9", "0,7"],
              ["Ağaç çerçeveli pencere", "Sızdırmaz", "1,5–3", "0,7"],
              ["Metal çerçeveli pencere", "Sızdırır", "6–20", "0,7"],
              ["Metal çerçeveli pencere", "Sızdırmaz", "2,5–6", "0,7"],
          ],
      )
      _mmo_cizelge_ekle(
          "Aralık Boylarının Yaklaşık Belirlenmesi – Çizelge 9",
          ["Pencere / kapı türü", "h (m)", "Ω = L/F"],
          [
              ["Herhangi sayıda kanadı olan pencere", "0,50", "7,2"],
              ["Herhangi sayıda kanadı olan pencere", "0,63", "6,2"],
              ["Herhangi sayıda kanadı olan pencere", "0,75", "5,3"],
              ["Herhangi sayıda kanadı olan pencere", "0,88", "4,9"],
              ["Herhangi sayıda kanadı olan pencere", "1,00", "4,5"],
              ["Herhangi sayıda kanadı olan pencere", "1,25", "4,1"],
              ["Herhangi sayıda kanadı olan pencere", "1,50", "3,7"],
              ["Herhangi sayıda kanadı olan pencere", "2,00", "3,3"],
              ["Herhangi sayıda kanadı olan pencere", "2,50", "3,0"],
              ["Kapılar ve pencereler – çift kanatlı", "2,50", "3,3"],
              ["Kapılar ve pencereler – tek kanatlı", "2,10", "2,6"],
          ],
      )
      _mmo_cizelge_ekle(
          "H – Yapı Isı Özelliği – Çizelge 10",
          ["Bölge", "Yapının durumu", "Sıra ev H", "Tek ev H", "Rüzgâr hızı (m/s)"],
          [
              ["Normal bölge", "Korunmuş durum", "0,24", "0,34", "4"],
              ["Normal bölge", "Serbest durum", "0,41", "0,58", "6"],
              ["Normal bölge", "Olağanüstü serbest durum", "0,60", "0,84", "8"],
              ["Rüzgârlı bölge", "Korunmuş durum", "0,41", "0,58", "6"],
              ["Rüzgârlı bölge", "Serbest durum", "0,60", "0,84", "8"],
              ["Rüzgârlı bölge", "Olağanüstü serbest durum", "0,82", "1,13", "10"],
          ],
      )
      _mmo_cizelge_ekle(
          "Katsayı Arttırımı Tablosu",
          ["Katsayı / yükseklik", "4", "5", "6", "7", "8", "9", "10", "11", "12", "13", "14", "15"],
          [
              ["%0", "3,2.1.", "3,2.1.", "3,2.1.", "3,2.1.", "3,2.1.", "3,2.1.", "3,2.1.", "3,2.1.", "3,2.1.", "3,2.1.", "4,3.2.1.", "5,4.3.2.1."],
              ["%5", "4", "4", "5.4", "5.4", "5.4", "6.5.4", "6.5.4", "6.5.4", "6.5.4", "6.5.4", "7.6.5", "8.7.6"],
              ["%10", "", "5", "6", "6", "7.8", "8.7", "9.8.7", "9.8.7", "9.8.7", "9.8.7", "10.9.8", "11.10.9"],
              ["%15", "", "", "", "7", "8", "9", "10", "10.11", "11.10", "12.11", "13.12.10", "14.13.12"],
              ["%20", "", "", "", "", "", "", "", "11", "12", "13", "14", "15"],
          ],
      )

      # -----------------------------------------------------------------------
      # 8.2 ISIL YÜKLER — tablo kullanılmadan, örnek rapor görünümünde.
      # -----------------------------------------------------------------------
      _r82_aktif = bool(st.session_state.get("rapor_bolum_8", True)) and bool(
          st.session_state.get("rapor_bolum_82", True)
      )
      _r821_aktif = bool(st.session_state.get("rapor_bolum_821", True))
      _r822_aktif = bool(st.session_state.get("rapor_bolum_822", True))

      # Cm, raporun bazı önceki bölümlerinde yerel import edildiği için
      # burada ayrıca tanımlanır; 8.2 biçimlendirmesi Inches kullanır.
      from docx.shared import Cm, Inches, Pt
      from docx.enum.text import WD_TAB_ALIGNMENT

      def _isil_satir(_ad, _w, _seviye=0, _kalin=False, _gri=False):
          _p = doc.add_paragraph()
          _p.paragraph_format.space_before = Pt(0)
          _p.paragraph_format.space_after = Pt(1)
          _p.paragraph_format.left_indent = Inches(0.25 + 0.38 * _seviye)
          # Değer ve W satırın sağ kenarına hizalanır; uzun başlıkta alta düşmez.
          _sec = doc.sections[0]
          _usable_width = _sec.page_width - _sec.left_margin - _sec.right_margin
          _usable_width -= _p.paragraph_format.left_indent
          _p.paragraph_format.tab_stops.add_tab_stop(_usable_width, WD_TAB_ALIGNMENT.RIGHT)
          _r = _p.add_run(str(_ad))
          _r.bold = bool(_kalin)
          _r.italic = (_seviye > 0 and not _kalin)
          _value_run = _p.add_run("\t: " + f"{float(_w):,.0f}".replace(",", ".") + " W")
          _value_run.bold = bool(_kalin)
          if _gri:
              _ppr = _p._p.get_or_add_pPr()
              _shd = OxmlElement("w:shd")
              _shd.set(qn("w:fill"), "BFBFBF")
              _ppr.append(_shd)
          return _p

      if _r82_aktif and (_r821_aktif or _r822_aktif):
          if not st.session_state.get("rapor_bolum_81", True):
              ana_baslik_ekle("8. ISITMA TESİSATI")
          _r82_baslik = doc.add_heading("8.2 ISIL YÜKLER", level=2)
          _r82_baslik.paragraph_format.keep_with_next = True

          if _r821_aktif:
              _r821_baslik = doc.add_heading("8.2.1 ISITMA YÜKLERİ", level=3)
              _r821_baslik.paragraph_format.keep_with_next = True
              _devreler = []

              # Sıhhi tesisat hesaplarından yalnızca seçilmiş sistemin yükünü aktar.
              _boyler_tip = str(st.session_state.get("boyler_secili_tip_v57", "TEK SERPANTİNLİ BOYLER") or "").strip().upper()
              # 6.3.3'teki nihai kullanıcı değerini esas al. Eski kayıtlar için
              # hesaplanan kcal/h alanından da güvenli geri dönüş sağla.
              _boyler_kw = float(st.session_state.get("boyler_q_kw_final_v63", 0) or 0)
              if _boyler_kw <= 0:
                  _boyler_kw = float(st.session_state.get("boyler_q_kcal_h_v97", 0) or 0) * 0.001163
              if st.session_state.get("isil_yuk_boyler_manuel_aktif_v1", False):
                  _boyler_kw = max(
                      0.0,
                      float(st.session_state.get("isil_yuk_boyler_manuel_w_v1", 0) or 0) / 1000.0
                  )
              _plaka_sonuc = st.session_state.get("plakali_esanjör_secim_sonucu_v75", {}) or {}
              _plaka_kcal_h = float(_plaka_sonuc.get("q_toplam_kcal_h", 0) or 0)
              if _plaka_kcal_h <= 0:
                  _plaka_kcal_h = float(st.session_state.get("boyler_q_kcal_h_v97", 0) or 0)
              _plaka_kw = _plaka_kcal_h * 0.001163
              # Varsayılan değer sıhhi tesisattan otomatik gelir; manuel seçim
              # açıksa raporda kullanıcının girdiği W değeri esas alınır.
              if st.session_state.get("isil_yuk_plakali_manuel_aktif_v1", False):
                  _plaka_kw = max(
                      0.0,
                      float(st.session_state.get("isil_yuk_plakali_manuel_w_v1", 0) or 0) / 1000.0
                  )

              # 6.3.3'te seçilen sisteme göre yalnızca ilgili devreyi aktar.
              # Boyler tipleri boyler devresi; plakalı eşanjör seçimi ise eşanjör
              # devresi olarak raporlanır. Sıfır/hesaplanmamış yük yazdırılmaz.
              if "PLAKALI" in _boyler_tip or "EŞANJÖR" in _boyler_tip or "ESANJÖR" in _boyler_tip:
                  if _plaka_kw > 0:
                      _devreler.append(("KULLANMA SICAK SUYU PLAKALI EŞANJÖR ISITMA DEVRESİ", [("KULLANMA SICAK SUYU PLAKALI EŞANJÖR ISITMA DEVRESİ", _plaka_kw * 1000)], True))
              elif _boyler_kw > 0:
                  _devreler.append(("KULLANMA SICAK SUYU BOYLER ISITMA DEVRESİ", [("KULLANMA SICAK SUYU BOYLER ISITMA DEVRESİ", _boyler_kw * 1000)], True))

              for _key, _baslik in [
                  ("radyator", "RADYATÖR DEVRESİ"),
                  ("fan_coil", "FAN COIL ISITMA DEVRESİ"),
                  ("sicak_hava", "SICAK HAVA APAREYİ DEVRESİ"),
                  ("klima_santrali", "KLİMA SANTRALİ DEVRESİ"),
                  ("havuz_plakali", "HAVUZ PLAKALI ISITMA DEVRESİ"),
              ]:
                  _zonlar = st.session_state.get(f"isil_yuk_zonlari_{_key}_v1", []) or []
                  _aktif_zonlar = [(str(_z.get("ad", "")).strip(), float(_z.get("w", 0) or 0)) for _z in _zonlar
                                   if str(_z.get("ad", "")).strip() and float(_z.get("w", 0) or 0) > 0]
                  if _aktif_zonlar:
                      _devreler.append((_baslik, _aktif_zonlar, False))

              # Kullanıcının oluşturduğu isteğe bağlı özel devre başlıkları.
              _ozel_basliklar = st.session_state.get("isil_yuk_ozel_basliklar_v1", []) or []
              for _oi, _ozel in enumerate(_ozel_basliklar):
                  _ozel_adi = str(_ozel.get("ad", "")).strip()
                  if not _ozel_adi:
                      continue
                  _ozel_key = f"ozel_{_ozel.get('id', _oi)}"
                  _ozel_zonlar = st.session_state.get(f"isil_yuk_zonlari_{_ozel_key}_v1", []) or []
                  _ozel_aktif_zonlar = [
                      (str(_z.get("ad", "")).strip(), float(_z.get("w", 0) or 0))
                      for _z in _ozel_zonlar
                      if str(_z.get("ad", "")).strip() and float(_z.get("w", 0) or 0) > 0
                  ]
                  if _ozel_aktif_zonlar:
                      _devreler.append((_ozel_adi.upper(), _ozel_aktif_zonlar, False))

              _genel_toplam = 0.0
              for _devre_adi, _zonlar, _otomatik in _devreler:
                  _devre_toplam = sum(_w for _, _w in _zonlar)
                  if _devre_toplam <= 0:
                      continue
                  # Ana devre başlığı kalın siyah yazılır; toplamı aynı satırdadır.
                  _isil_satir(_devre_adi, _devre_toplam, _kalin=True)
                  for _zon_adi, _zon_w in _zonlar:
                      _isil_satir(_zon_adi, _zon_w, _seviye=1)
                  _genel_toplam += _devre_toplam
              if _genel_toplam > 0:
                  _isil_satir("Isıl Yük Genel Toplam", _genel_toplam, _kalin=True, _gri=True)

          if _r822_aktif:
              _r822_baslik = doc.add_heading("8.2.2 SOĞUTMA TESİSATI", level=3)
              _r822_baslik.paragraph_format.keep_with_next = True

              _sogutma_devreler = []
              for _key, _baslik in [
                  ("sogutma_fan_coil", "FAN COIL SOĞUTMA DEVRESİ"),
                  ("sogutma_klima_santrali", "KLİMA SANTRALİ SOĞUTMA DEVRESİ"),
                  ("sogutma_vrf", "VRF SOĞUTMA DEVRESİ"),
              ]:
                  _zonlar = st.session_state.get(f"isil_yuk_zonlari_{_key}_v1", []) or []
                  _aktif_zonlar = [
                      (str(_z.get("ad", "")).strip(), float(_z.get("w", 0) or 0))
                      for _z in _zonlar
                      if str(_z.get("ad", "")).strip() and float(_z.get("w", 0) or 0) > 0
                  ]
                  if _aktif_zonlar:
                      _sogutma_devreler.append((_baslik, _aktif_zonlar))

              # Kullanıcının oluşturduğu isteğe bağlı özel soğutma başlıkları.
              _sog_ozel_basliklar = st.session_state.get("sogutma_ozel_basliklar_v1", []) or []
              for _soi, _sog_ozel in enumerate(_sog_ozel_basliklar):
                  _sog_ozel_adi = str(_sog_ozel.get("ad", "")).strip()
                  if not _sog_ozel_adi:
                      continue
                  _sog_ozel_zon_key = f"sog_ozel_{_sog_ozel.get('id', _soi)}"
                  _sog_ozel_zonlar = st.session_state.get(f"isil_yuk_zonlari_{_sog_ozel_zon_key}_v1", []) or []
                  _sog_ozel_aktif_zonlar = [
                      (str(_z.get("ad", "")).strip(), float(_z.get("w", 0) or 0))
                      for _z in _sog_ozel_zonlar
                      if str(_z.get("ad", "")).strip() and float(_z.get("w", 0) or 0) > 0
                  ]
                  if _sog_ozel_aktif_zonlar:
                      _sogutma_devreler.append((_sog_ozel_adi.upper(), _sog_ozel_aktif_zonlar))

              _sogutma_genel_toplam = 0.0
              for _devre_adi, _zonlar in _sogutma_devreler:
                  _devre_toplam = sum(_w for _, _w in _zonlar)
                  if _devre_toplam <= 0:
                      continue
                  _isil_satir(_devre_adi, _devre_toplam, _kalin=True)
                  for _zon_adi, _zon_w in _zonlar:
                      _isil_satir(_zon_adi, _zon_w, _seviye=1)
                  _sogutma_genel_toplam += _devre_toplam

              if _sogutma_genel_toplam > 0:
                  _isil_satir("Soğutma Yük Genel Toplam", _sogutma_genel_toplam, _kalin=True, _gri=True)

      # ANA BÖLÜM NUMARALARI — SIHHİ TESİSAT RAPORDAN ÇIKARILDIYSA
      # Bu modülde sıhhi tesisatın gerçek seçim değişkeni bolum_6_aktif'tir.
      # rapor_bolum_6 gibi farklı bir session_state anahtarına bakmak, kapatılan
      # bölümü açık sanıp Yangın Tesisatı başlığını 7 bırakabiliyordu.
      if not bolum_6_aktif:
          import re as _re_bolum_no

          def _yangin_baslik_no_guncelle(_p):
              _stil = str(getattr(getattr(_p, "style", None), "name", "") or "").lower()
              _metin = _p.text or ""
              # Yalnızca başlıkları değiştir: Heading stilleri ve biçimlendirilmiş
              # büyük harfli alt bölüm başlıkları. Normal açıklama/metin korunur.
              _baslik_gibi = _stil.startswith("heading") or _metin.strip().isupper()
              if not _baslik_gibi:
                  return
              _m = _re_bolum_no.match(r"^(\s*)7(?:\.\d+)*(?=\s|$)", _metin)
              if not _m:
                  return
              _on_ek_uzunluk = len(_m.group(1))
              _yeni = _metin[:_on_ek_uzunluk] + "6" + _metin[_on_ek_uzunluk+1:]
              # Başlıklar genellikle tek run'dan oluşur. İlk run'da değiştirerek
              # Word biçimlendirmesini koru; bölünmüş run durumunda güvenli yedek kullan.
              _eski_runs = list(_p.runs)
              if _eski_runs and _eski_runs[0].text and _eski_runs[0].text.startswith(_m.group(1) + "7"):
                  _eski_runs[0].text = _eski_runs[0].text[:len(_m.group(1))] + "6" + _eski_runs[0].text[len(_m.group(1))+1:]
              elif _eski_runs:
                  _eski_runs[0].text = _yeni
                  for _run in _eski_runs[1:]:
                      _run.text = ""
              else:
                  _p.add_run(_yeni)

          # Gövde paragrafları
          for _p_no in doc.paragraphs:
              _yangin_baslik_no_guncelle(_p_no)
          # Tablo hücrelerindeki olası başlıklar da kapsansın.
          for _tbl_no in doc.tables:
              for _row_no in _tbl_no.rows:
                  for _cell_no in _row_no.cells:
                      for _p_no in _cell_no.paragraphs:
                          _yangin_baslik_no_guncelle(_p_no)

      # YANGIN BÖLÜMLERİNİ VE TÜM ALT BAŞLIKLARINI TEK EŞLEMEYLE NUMARALANDIR.
      # Önceki sürüm yalnızca 7.3–7.15 ana başlıklarını değiştiriyor, örneğin
      # 7.11.1 / 7.13.2 alt başlıklarını eski numaralarında bırakıyordu.
      # Burada sadece rapora gerçekten dahil edilen ana bölümlerin başlıkları
      # ve onlara bağlı numaralı alt başlıklar yeniden numaralandırılır.
      _yangin_ana_bolumler_sira = [
          ("rapor_bolum_73", 3), ("rapor_bolum_74", 4),
          ("rapor_bolum_75", 5), ("rapor_bolum_76", 6),
          ("rapor_bolum_77", 7), ("rapor_bolum_78", 8),
          ("rapor_bolum_79", 9), ("rapor_bolum_710", 10),
          ("rapor_bolum_7110", 11), ("rapor_bolum_7120", 12),
          ("rapor_bolum_7130", 13), ("rapor_bolum_7140", 14),
          ("rapor_bolum_7150", 15),
      ]
      _yangin_eski_yeni_no = {}
      _yangin_yeni_no = 3
      for _yangin_key, _yangin_eski_no in _yangin_ana_bolumler_sira:
          if bool(st.session_state.get(_yangin_key, True)):
              _yangin_eski_yeni_no[_yangin_eski_no] = _yangin_yeni_no
              _yangin_yeni_no += 1

      def _yangin_paragraf_numarasini_guncelle(_p):
          # Başlığın ilk numarasını yakala; ör. 7.11.2 -> 7.8.2.
          # Tek bir regex dönüşümü kullandığımız için 7.5 -> 7.4 değişimi
          # sonradan tekrar eşleşip başka numaraya dönüşmez.
          _metin = _p.text or ""
          _m = re.match(r"^(\s*)7\.(3|4|5|6|7|8|9|10|11|12|13|14|15)(?=\.|\s|$)", _metin)
          if not _m:
              return
          _eski_no = int(_m.group(2))
          _yeni_no = _yangin_eski_yeni_no.get(_eski_no)
          if _yeni_no is None or _yeni_no == _eski_no:
              return
          _yeni_metin = _m.group(1) + "7." + str(_yeni_no) + _metin[_m.end():]
          # Numaralı başlıklar çoğunlukla tek run'dır. Run içinden değiştirmek
          # Word biçimlendirmesini korur; bölünmüş run için güvenli yedek vardır.
          _runs = list(_p.runs)
          if _runs:
              _run_no = None
              for _ri, _run in enumerate(_runs):
                  if re.match(r"^\s*7\.(3|4|5|6|7|8|9|10|11|12|13|14|15)(?=\.|\s|$)", _run.text or ""):
                      _run_no = _ri
                      break
              if _run_no is not None:
                  _runs[_run_no].text = re.sub(
                      r"^(\s*)7\.(3|4|5|6|7|8|9|10|11|12|13|14|15)(?=\.|\s|$)",
                      lambda _x: _x.group(1) + "7." + str(_yangin_eski_yeni_no.get(int(_x.group(2)), int(_x.group(2)))),
                      _runs[_run_no].text,
                      count=1,
                  )
              else:
                  _runs[0].text = _yeni_metin
                  for _run in _runs[1:]:
                      _run.text = ""
          else:
              _p.add_run(_yeni_metin)

      for _p in doc.paragraphs:
          _yangin_paragraf_numarasini_guncelle(_p)
      for _tbl in doc.tables:
          for _row in _tbl.rows:
              for _cell in _row.cells:
                  for _p in _cell.paragraphs:
                      _yangin_paragraf_numarasini_guncelle(_p)

      # Raporun Word dosyasına dönüştürülmesi ve indirme düğmesinin oluşturulması.
      def rapor_word_stillerini_uygula(_doc):
          """Word raporunun paragraf ve tablo stillerini güvenli biçimde uygular."""
          for _style_name in ("Normal", "Body Text", "List Paragraph", "List Bullet", "List Number"):
              try:
                  _style = _doc.styles[_style_name]
                  _style.font.name = "Times New Roman"
                  _style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                  _style.font.size = Pt(12)
                  _style.paragraph_format.widow_control = True
              except (KeyError, AttributeError):
                  pass
          for _paragraph in _doc.paragraphs:
              _style = getattr(_paragraph, "style", None)
              if str(getattr(_style, "name", "") or "").lower().startswith("heading"):
                  _paragraph.paragraph_format.keep_with_next = True

      rapor_word_stillerini_uygula(doc)
  
      buffer = io.BytesIO()
      doc.save(buffer)
      buffer.seek(0)
  
      dosya_adi = (
          f"{aktif_is.replace(' ', '_')}_Rapor"
          if is_adi
          else "Mekanik_Uygulama_Raporu"
      )
  
      st.session_state["_rapor_hazir_docx_v134"] = buffer.getvalue()
      st.session_state["_rapor_hazir_adi_v134"] = dosya_adi
  
      # Rapor aynı çalıştırmada oluşturuldu. Aşağıdaki blok, oluşturulan
      # dosyayı bu çalıştırmanın sonunda doğrudan indirme düğmesine bağlar.
  except Exception as _rapor_hata:
    st.error("❌ Rapor oluşturulurken hata oluştu. Aşağıdaki gerçek hata rapor oluşturma işlemini durdurdu:")
    st.exception(_rapor_hata)

# ---------------------------------------------------------------------------
# RAPOR ÇIKTISI — AYNI ÇALIŞTIRMADA İNDİRME
# ---------------------------------------------------------------------------
if st.session_state.get("_rapor_hazir_docx_v134"):
    _rapor_docx_veri_son = st.session_state["_rapor_hazir_docx_v134"]
    _rapor_ad_son = st.session_state.get("_rapor_hazir_adi_v134", "Mekanik_Uygulama_Raporu")
    _rapor_format_son = st.session_state.get("rapor_cikti_format_v134", "Word (.docx)")
    st.sidebar.markdown("### 📥 RAPOR HAZIR")
    if _rapor_format_son == "Word (.docx)":
        st.sidebar.download_button(
            "📥 Word'u İndir",
            data=_rapor_docx_veri_son,
            file_name=f"{_rapor_ad_son}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key="rapor_word_indir_son_v2",
            use_container_width=True,
        )
    elif _rapor_format_son == "PDF (.pdf)":
        _pdf_son = _rapor_docx_pdf_donustur(_rapor_docx_veri_son)
        if _pdf_son:
            st.sidebar.download_button(
                "📥 PDF'yi İndir", data=_pdf_son,
                file_name=f"{_rapor_ad_son}.pdf", mime="application/pdf",
                key="rapor_pdf_indir_son_v2", use_container_width=True,
            )
        else:
            st.sidebar.warning("PDF dönüştürme motoru bu ortamda çalışmadı. Word çıktısını seçebilirsiniz.")
    elif _rapor_format_son == "HTML (.html)":
        _html_son = _rapor_docx_html(_rapor_docx_veri_son)
        st.sidebar.download_button(
            "📥 HTML'yi İndir", data=_html_son,
            file_name=f"{_rapor_ad_son}.html", mime="text/html",
            key="rapor_html_indir_son_v2", use_container_width=True,
        )
    elif _rapor_format_son == "Metin (.txt)":
        _txt_son = _rapor_docx_txt(_rapor_docx_veri_son)
        st.sidebar.download_button(
            "📥 Metni İndir", data=_txt_son,
            file_name=f"{_rapor_ad_son}.txt", mime="text/plain",
            key="rapor_txt_indir_son_v2", use_container_width=True,
        )



# SAYFA SONU ANKORU
st.markdown('<div id="sayfa_sonu"></div>', unsafe_allow_html=True)
