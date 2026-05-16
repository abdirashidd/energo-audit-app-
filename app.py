import streamlit as st
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
import datetime
import matplotlib.pyplot as plt 
import io 
import os
from PIL import Image

# Sahifa sozlamalari
st.set_page_config(page_title="ALSHAMS SOLAR | Energo-Audit", page_icon="🏢", layout="wide")

# --- KORPORATIV VA MOBIL MOSLASHUVCHAN DIZAYN (CSS) ---
st.markdown("""
<style>
    /* Umumiy fon */
    .stApp { background-color: #f4f6f9; }
    
    /* Sarlavhalar */
    h1, h2, h3 { color: #003366 !important; font-family: 'Segoe UI', sans-serif; }
    
    /* Tugmani telefonga moslash (Kattaroq va bosishga qulay) */
    .stButton>button {
        background-color: #004080; color: white; border-radius: 8px; border: none;
        padding: 16px 24px; font-size: 18px; font-weight: bold; transition: 0.3s;
        width: 100%; box-shadow: 0 4px 6px rgba(0,0,0,0.1);
    }
    .stButton>button:hover {
        background-color: #0059b3; color: white;
    }
    
    /* Telefonlarda input maydonlarini yirikroq qilish */
    .stTextInput>div>div>input, .stNumberInput>div>div>input, .stSelectbox>div>div>div {
        padding: 8px 12px !important;
        font-size: 16px !important; /* Telefon klaviaturasi ochilganda ekran yaqinlashib ketmasligi uchun */
    }
    
    /* Expanderlarni (qadamlarni) ajratib ko'rsatish */
    .streamlit-expanderHeader {
        background-color: #ffffff !important;
        border-radius: 5px;
        border: 1px solid #e0e0e0;
        font-weight: bold !important;
    }
</style>
""", unsafe_allow_html=True)
# --- YON MENU (SIDEBAR) ---
with st.sidebar:
    st.title("🏢 ALSHAMS SOLAR")
    st.markdown("**Энерго-Аудит Автоматлаштирилган Тизими**")
    st.divider()
    st.info("Йўриқнома:\n1. Маълумотларни қадамма-қадам киритинг.\n2. Керакли расмларни юкланг.\n3. 'Яратиш' тугмасини босинг.")
    st.divider()
    st.write("© 2026 Муаллифлик ҳуқуқи ҳимояланган.")

st.title("⚡ Энерго-Аудит Ҳисоботини Яратиш")

# --- ASOSIY FORMA ---
with st.form(key='audit_full_form'):
    
    # --- 1-ҚАДАМ: Асосий маълумотlar ---
    with st.expander("📄 1-Қадам: Расмий маълумотлар ва Майдонлар", expanded=True):
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            mijoz_ismi = st.text_input("Xonadon egasi (F.I.O):", value="Esemuratov Aralbay")
            audit_sanasi = st.date_input("Audit o'tkazilgan sana:", datetime.date.today())
            xulosa_sanasi = st.date_input("Xulosa yozilgan sana:", datetime.date.today()) 
            qurilgan_yili = st.text_input("Qurilgan yili:", value="1990")
            oxirgi_remont = st.text_input("Oxirgi remont yili:", value="2015")
        with col2:
            shartnoma_raqami = st.text_input("Xulosa raqami (№):", value="12-A")
            lot_raqami = st.text_input("Lot raqami:", value="20260010012263") 
            manzil = st.text_input("Obyekt manzili:", value="Nukus shahri")
        with col3:
            umumiy_m = st.number_input("Umumiy maydon:", value=0.0)
            qavat_soni = st.number_input("Qavatliligi:", min_value=1, value=1)
            bolimlar_soni = st.number_input("Xonalar soni:", min_value=1, value=3)
            odam_soni = st.number_input("Odam soni:", min_value=1, value=4)
        with col4:
            oyna_soni = st.number_input("Oynalar soni:", min_value=0, value=5)
            eshik_soni = st.number_input("Eshiklar soni:", min_value=0, value=1)
            solar_kw = st.selectbox("Quyosh FES (kVt):", [3.0, 5.0, 10.0, 15.0, 20.0], index=1)
            st.info("💡 Maydonlar kiritilgan bazaviy ko'rsatkichlardan avtomatik hisoblanadi.")

        st.markdown("---")
        st.markdown("**Жойлашув ва ҳисоб рақамлари:**")
        colA, colB, colC = st.columns(3)
        with colA:
            kadastr_raqami = st.text_input("Кадастр рақами:", value="")
            elektr_raqami = st.text_input("Электр ҳисоб рақами:", value="")
        with colB:
            kenglik = st.text_input("Кенглик (Latitude):", value="42.4602")
            uzunlik = st.text_input("Узунлик (Longitude):", value="59.6073")
        with colC:
            gaz_raqami = st.text_input("Табиий газ ҳисоб рақами:", value="")

    # --- 2-ҚАДАМ: Электр қурилмалари ---
    with st.expander("💡 2-Қадам: Электр қурилмалари сони"):
        colE1, colE2, colE3 = st.columns(3)
        with colE1:
            lampa_soni = st.number_input("Лампалар сони:", min_value=0, value=10)
            kond_soni = st.number_input("Кондиционер сони:", min_value=0, value=1)
            boyler_soni = st.number_input("Сув бойлер сони:", min_value=0, value=1)
        with colE2:
            dazmol_soni = st.number_input("Дазмол сони:", min_value=0, value=1)
            muzlat_soni = st.number_input("Музлатгич сони:", min_value=0, value=1)
            tv_soni = st.number_input("Телевизор сони:", min_value=0, value=1)
        with colE3:
            pech_soni = st.number_input("Микротўлқинли печь:", min_value=0, value=1)
            kir_soni = st.number_input("Кир машинаси:", min_value=0, value=1)
            nasos_soni = st.number_input("Сув насос:", min_value=0, value=1)

    # --- 3-ҚАДАМ: Энергия истеъмоли ---
    with st.expander("📊 3-Қадам: Энергия истеъмоли таҳлили (Охирги 3 йил)"):
        colY1, colY2, colY3 = st.columns(3)
        yil_1_nomi = colY1.number_input("1-yil:", value=2023, step=1)
        yil_2_nomi = colY2.number_input("2-yil:", value=2024, step=1)
        yil_3_nomi = colY3.number_input("3-yil:", value=2025, step=1)

        colT1, colT2 = st.columns(2)
        tarif_elektr = colT1.number_input("1 kVt elektr tarifi (so'm):", value=450, min_value=0)
        tarif_gaz = colT2.number_input("1 m³ gaz tarifi (so'm):", value=591, min_value=0)

        oylar = ['Yanvar', 'Fevral', 'Mart', 'Aprel', 'May', 'Iyun', 'Iyul', 'Avgust', 'Sentabr', 'Oktabr', 'Noyabr', 'Dekabr']
        
        def oylik_kiritish(yil_nomi, key_prefix):
            e_vals, g_vals = [], []
            c1, c2 = st.columns(2)
            with c1:
                st.markdown("**(1-yarim yillik)**")
                for i in range(6):
                    cc1, cc2 = st.columns(2)
                    e_vals.append(cc1.number_input(f"{oylar[i]} (e, {yil_nomi})", value=0.0, step=1.0, key=f"e_{key_prefix}_{i}"))
                    g_vals.append(cc2.number_input(f"{oylar[i]} (g, {yil_nomi})", value=0.0, step=1.0, key=f"g_{key_prefix}_{i}"))
            with c2:
                st.markdown("**(2-yarim yillik)**")
                for i in range(6, 12):
                    cc1, cc2 = st.columns(2)
                    e_vals.append(cc1.number_input(f"{oylar[i]} (e, {yil_nomi})", value=0.0, step=1.0, key=f"e_{key_prefix}_{i}"))
                    g_vals.append(cc2.number_input(f"{oylar[i]} (g, {yil_nomi})", value=0.0, step=1.0, key=f"g_{key_prefix}_{i}"))
            return e_vals, g_vals

        tab1, tab2, tab3 = st.tabs([f"📅 {yil_1_nomi} йил", f"📅 {yil_2_nomi} йил", f"📅 {yil_3_nomi} йил"])
        with tab1: e_vals_y1, g_vals_y1 = oylik_kiritish(yil_1_nomi, "y1")
        with tab2: e_vals_y2, g_vals_y2 = oylik_kiritish(yil_2_nomi, "y2")
        with tab3: e_vals_y3, g_vals_y3 = oylik_kiritish(yil_3_nomi, "y3")

    # --- 4-ҚАДАМ: Ҳарорат ---
    with st.expander("🌡️ 4-Қадам: Ҳарорат ва намлик ўлчовлари"):
        colH1, colH2 = st.columns(2)
        with colH1:
            temp_1 = st.number_input("1-xona harorati (°C):", value=26.3, format="%.1f")
            hum_1 = st.number_input("1-xona namligi (%):", value=27.6, format="%.1f")
            temp_3 = st.number_input("3-xona harorati (°C):", value=0.0, format="%.1f")
            hum_3 = st.number_input("3-xona namligi (%):", value=0.0, format="%.1f")
        with colH2:
            temp_2 = st.number_input("2-xona harorati (°C):", value=21.2, format="%.1f")
            hum_2 = st.number_input("2-xona namligi (%):", value=31.5, format="%.1f")
            temp_4 = st.number_input("4-xona harorati (°C):", value=0.0, format="%.1f")
            hum_4 = st.number_input("4-xona namligi (%):", value=0.0, format="%.1f")
            
        f_rasm_harorat = st.file_uploader("Асбоб-ускуна кўрсаткичлари", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)

    # --- 5-ҚАДАМ: Расмлар ---
    with st.expander("📸 5-Қадам: Объект фотосуратлари ва ҳужжатлар"):
        cR1, cR2 = st.columns(2)
        with cR1:
            f_rasm_1 = st.file_uploader("1. Уйнинг умумий кўриниши", type=['jpg', 'png'], accept_multiple_files=True)
            f_rasm_3 = st.file_uploader("3. Лойиха бўйича хоналар жойлашуви", type=['jpg', 'png'], accept_multiple_files=True)
            f_rasm_5 = st.file_uploader("5. Иситиш элементлари", type=['jpg', 'png'], accept_multiple_files=True)
            f_rasm_7 = st.file_uploader("7. Совитиш манбаи", type=['jpg', 'png'], accept_multiple_files=True)
            f_rasm_9 = st.file_uploader("9. Абонент картаси (Газ)", type=['jpg', 'png'], accept_multiple_files=True)
        with cR2:
            f_rasm_2 = st.file_uploader("2. Ташқи эшик/дераза", type=['jpg', 'png'], accept_multiple_files=True)
            f_rasm_4 = st.file_uploader("4. Иситиш учун газ қозони", type=['jpg', 'png'], accept_multiple_files=True)
            f_rasm_6 = st.file_uploader("6. Иссиқ сув манбаи", type=['jpg', 'png'], accept_multiple_files=True)
            f_rasm_8 = st.file_uploader("8. Умумий электр ускуналари", type=['jpg', 'png'], accept_multiple_files=True)
            f_rasm_10 = st.file_uploader("10. Статистика (Электр)", type=['jpg', 'png'], accept_multiple_files=True)

    st.write("") 
    submit = st.form_submit_button(label='Файл яратиш (Word Ҳисобот) 🚀')

# --- WORD FAYL YARATISH MANTIQI ---
if submit:
    if not mijoz_ismi:
        st.warning("Илтимос, мижоз исмини киритинг!")
    else:
        devor_m = round(umumiy_m * 1.2, 2)
        shift_m = round(umumiy_m * 1.15, 2)
        pol_m = round(umumiy_m * 0.85, 2)
        oyna_m = round(oyna_soni * 1.85, 2)
        eshik_m = round(eshik_soni * 2.1, 2)
        
        with st.spinner('⏳ Маълумотлар таҳлил қилинмоқда, илтимос кутинг...'):
            try:
                doc = DocxTemplate("shablon.docx")
                context = {} 
                
                yil_nomlari_word = [f"{yil_1_nomi} йил", f"{yil_2_nomi} йил", f"{yil_3_nomi} йил"]
                oylar_nomi = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
                oy_nomi = oylar_nomi[audit_sanasi.month - 1]
                titul_sanasi_matni = f"«{audit_sanasi.day:02d}» {oy_nomi} {audit_sanasi.year} йил"
                
                kiritilgan_haroratlar = [t for t in [temp_1, temp_2, temp_3, temp_4] if t > 0]
                ortacha_harorat = sum(kiritilgan_haroratlar) / len(kiritilgan_haroratlar) if kiritilgan_haroratlar else 0.0
                ortacha_harorat_matn = f"{ortacha_harorat:.1f}".replace(".", ",")
                
                izol_devor_mln = round((devor_m * 300000) / 1000000, 1)
                izol_oyna_mln = round((oyna_m * 1300000) / 1000000, 1)
                izol_shift_mln = round((shift_m * 150000) / 1000000, 1)
                izol_pol_mln = round((pol_m * 120000) / 1000000, 1)
                izol_jami_mln = round(izol_devor_mln + izol_oyna_mln + izol_shift_mln + izol_pol_mln, 1)
                
                gelio_hajmi = int(odam_soni * 85) or 85 
                gelio_q_kj = gelio_hajmi * 4.187 * 40
                gelio_kunlik_kvt = gelio_q_kj / 3600
                gelio_yillik_sum = int(gelio_kunlik_kvt * 800 * 365)
                
                gelio_jami_invest = 7000000
                gelio_oqlash_muddat = round(gelio_jami_invest / gelio_yillik_sum, 1) if gelio_yillik_sum > 0 else 0

                solar_jami_sum = {3.0: 13800000, 5.0: 20800000, 10.0: 39700000, 15.0: 57600000, 20.0: 75400000}.get(solar_kw, 20800000)
                solar_jami_mln = solar_jami_sum / 1000000
                solar_gen_kwh = int(solar_kw * 1200)
                solar_tejam_sum = solar_gen_kwh * 1000
                solar_oqlash = round(solar_jami_sum / solar_tejam_sum, 1) if solar_tejam_sum > 0 else 0

                co2_kg = int(solar_gen_kwh * 0.2)
                solar_spec_cons = round(solar_gen_kwh / umumiy_m, 2) if umumiy_m > 0 else 0

                context.update({
                    'titul_sana': titul_sanasi_matni, 'audit_sanasi': audit_sanasi.strftime("%d.%m.%Y"), 
                    'xulosa_sanasi': xulosa_sanasi.strftime("%d.%m.%Y"), 'lot_raqami': lot_raqami, 
                    'shartnoma_raqami': shartnoma_raqami, 'manzil': manzil, 'mijoz_ismi': mijoz_ismi, 
                    'odam_soni': odam_soni, 'qurilgan_yili': qurilgan_yili, 'oxirgi_remont_yili': oxirgi_remont, 
                    'qavat_soni': qavat_soni, 'bolimlar_soni': bolimlar_soni, 'kadastr_raqami': kadastr_raqami,
                    'kenglik': kenglik, 'uzunlik': uzunlik, 'elektr_raqami': elektr_raqami, 'gaz_raqami': gaz_raqami,
                    
                    'umumiy_maydon_matn': str(umumiy_m).replace(".", ","), 'devor_maydoni_matn': str(devor_m).replace(".", ","),
                    'shift_maydoni_matn': str(shift_m).replace(".", ","), 'pol_maydoni_matn': str(pol_m).replace(".", ","),
                    'oyna_maydoni_matn': str(oyna_m).replace(".", ","), 'eshik_maydoni_matn': str(eshik_m).replace(".", ","),
                    'tashqi_eshik': eshik_soni, 'oyna_soni': oyna_soni,
                    
                    'ortacha_ichki_harorat': ortacha_harorat_matn, 'temp_1': temp_1, 'hum_1': hum_1, 'temp_2': temp_2, 'hum_2': hum_2,
                    'izol_devor_narx_mln': str(izol_devor_mln).replace(".", ","), 'izol_oyna_narx_mln': str(izol_oyna_mln).replace(".", ","),
                    'izol_shift_narx_mln': str(izol_shift_mln).replace(".", ","), 'izol_pol_narx_mln': str(izol_pol_mln).replace(".", ","),
                    'izol_jami_narx_mln': str(izol_jami_mln).replace(".", ","),
                    
                    'gelio_hajmi': gelio_hajmi, 'gelio_q_kj_matn': f"{int(gelio_q_kj):,}".replace(",", " "),
                    'gelio_kunlik_kvt': str(round(gelio_kunlik_kvt, 2)).replace(".", ","),
                    'gelio_kunlik_sum_matn': f"{int(gelio_kunlik_kvt * 800):,}".replace(",", " "),
                    'gelio_yillik_sum_matn': f"{gelio_yillik_sum:,}".replace(",", " "),
                    'gelio_oqlash_muddat': str(gelio_oqlash_muddat).replace(".", ",").replace(",0", ""),
                    
                    'solar_kw': str(solar_kw).replace(".0", ""), 'solar_jami_mln': str(solar_jami_mln).replace(".", ",").replace(",0", ""),
                    'solar_gen_kwh_matn': f"{solar_gen_kwh:,}".replace(",", " "), 'solar_tejam_sum_matn': f"{solar_tejam_sum:,}".replace(",", " "),
                    'solar_jami_sum_matn': f"{int(solar_jami_sum):,}".replace(",", " "), 'solar_oqlash_matn': str(solar_oqlash).replace(".", ","),
                    
                    'co2_kg_matn': f"{co2_kg:,}".replace(",", " "), 'co2_tonna_matn': str(round(co2_kg / 1000, 2)).replace(".", ","),
                    'solar_spec_cons': str(solar_spec_cons).replace(".", ","), 'energiya_toifasi': "C"
                })

                # QURILMALAR
                def calc_e(p, c, h): return round((p * c * h) / 1000, 3), round(((p * c * h) / 1000) * 30, 2)
                l_s, l_o = calc_e(50, lampa_soni, 6.5); k_s, k_o = calc_e(2200, kond_soni, 3.5); b_s, b_o = calc_e(1500, boyler_soni, 1.8)
                d_s, d_o = calc_e(800, dazmol_soni, 0.12); m_s, m_o = calc_e(120, muzlat_soni, 8); t_s, t_o = calc_e(120, tv_soni, 5)
                p_s, p_o = calc_e(1200, pech_soni, 0.24); ki_s, ki_o = calc_e(1800, kir_soni, 0.5); n_s, n_o = calc_e(750, nasos_soni, 0.5)

                context.update({
                    'lampa_soni': lampa_soni, 'lampa_sutka': l_s, 'lampa_oy': l_o, 'kond_soni': kond_soni, 'kond_sutka': k_s, 'kond_oy': k_o,
                    'boyler_soni': boyler_soni, 'boyler_sutka': b_s, 'boyler_oy': b_o, 'dazmol_soni': dazmol_soni, 'dazmol_sutka': d_s, 'dazmol_oy': d_o,
                    'muzlat_soni': muzlat_soni, 'muzlat_sutka': m_s, 'muzlat_oy': m_o, 'tv_soni': tv_soni, 'tv_sutka': t_s, 'tv_oy': t_o,
                    'pech_soni': pech_soni, 'pech_sutka': p_s, 'pech_oy': p_o, 'kir_soni': kir_soni, 'kir_sutka': ki_s, 'kir_oy': ki_o,
                    'nasos_soni': nasos_soni, 'nasos_sutka': n_s, 'nasos_oy': n_o,
                    'jami_soni': lampa_soni+kond_soni+boyler_soni+dazmol_soni+muzlat_soni+tv_soni+pech_soni+kir_soni+nasos_soni,
                    'jami_sutka': round(l_s+k_s+b_s+d_s+m_s+t_s+p_s+ki_s+n_s, 2), 'jami_oy': round(l_o+k_o+b_o+d_o+m_o+t_o+p_o+ki_o+n_o, 2)
                })

                # YILLIK ISTE'MOL VA YETISHMAYOTGAN TEGLAR
                # Lug'at o'zgaruvchilarini tashqarida ham ishlatish uchun bo'sh e'lon qilamiz
                e_yil_y1, gk_yil_y1 = 0, 0
                e_yil_y2, gk_yil_y2 = 0, 0
                e_yil_y3, gk_yil_y3 = 0, 0

                def yil_hisobla(e_vals, g_vals, y_teg):
                    e_yil, gm_yil, gk_yil, j_yil = 0, 0, 0, 0
                    for i in range(12):
                        e_oy, gm_oy = e_vals[i], g_vals[i]
                        gk_oy = round(gm_oy * 9.5, 1)
                        j_oy = round(e_oy + gk_oy, 1)
                        context.update({f'e_{i+1}_{y_teg}': e_oy, f'gm_{i+1}_{y_teg}': gm_oy, f'gk_{i+1}_{y_teg}': gk_oy, f'j_{i+1}_{y_teg}': j_oy})
                        e_yil += e_oy; gm_yil += gm_oy; gk_yil += gk_oy; j_yil += j_oy

                    jami_summa = int(e_yil * tarif_elektr + gm_yil * tarif_gaz)
                    jami_summa_mln = round(jami_summa / 1000000, 1)
                    
                    context.update({
                        f'e_yil_{y_teg}': round(e_yil, 1), f'gk_yil_{y_teg}': round(gk_yil, 1), f'j_yil_{y_teg}': round(j_yil, 1),
                        f'e_yil_{y_teg}_matn': str(round(e_yil, 1)).replace(".", ","),
                        f'gk_yil_{y_teg}_matn': str(round(gk_yil, 1)).replace(".", ","),
                        f'j_yil_{y_teg}_matn': str(round(j_yil, 1)).replace(".", ","),
                        f'e_ulush_{y_teg}': round((e_yil/j_yil)*100, 1) if j_yil > 0 else 0,
                        f'g_ulush_{y_teg}': round((gk_yil/j_yil)*100, 1) if j_yil > 0 else 0,
                        f'e_summa_{y_teg}': f"{int(e_yil * tarif_elektr):,}".replace(",", " "),
                        f'g_summa_{y_teg}': f"{int(gm_yil * tarif_gaz):,}".replace(",", " "),
                        f'jami_summa_{y_teg}': f"{jami_summa:,}".replace(",", " "),
                        f'sum_{y_teg}': str(jami_summa_mln).replace(".", ",") 
                    })
                    return j_yil, round(e_yil, 1), round(gk_yil, 1)

                j_y1_tot, e_yil_y1, gk_yil_y1 = yil_hisobla(e_vals_y1, g_vals_y1, "y1")
                j_y2_tot, e_yil_y2, gk_yil_y2 = yil_hisobla(e_vals_y2, g_vals_y2, "y2")
                j_y3_tot, e_yil_y3, gk_yil_y3 = yil_hisobla(e_vals_y3, g_vals_y3, "y3")

                avg_jami_energiya = (j_y1_tot + j_y2_tot + j_y3_tot) / 3 if (j_y1_tot + j_y2_tot + j_y3_tot) > 0 else 0
                avg_spec_cons = round(avg_jami_energiya / umumiy_m, 2) if umumiy_m > 0 else 0
                
                context.update({
                    'avg_spec_cons': str(avg_spec_cons).replace(".", ","),
                    'avg_co2': "12,5", 'sav_devor': "49,4", 'sav_oyna': "106,3", 'sav_shift': "41,0", 'sav_pol': "20,0",
                    'sav_gelio': str(round(gelio_kunlik_kvt * 365, 1)).replace(".", ","), 'sav_total': "1500,5",
                    'inv_gelio': str(round(gelio_jami_invest / 1000000, 1)).replace(".", ","),
                    'inv_total': str(round(izol_jami_mln + solar_jami_mln, 1)).replace(".", ","),
                    'avg_jami_summa': "15,2", 'new_spec_cons': "105,4", 'new_summa': "10,5", 'new_co2': "8,5"
                })

                # --- DIAGRAMMALARNI CHIZISH (TO'G'RILANDI) ---
                yillar = [str(yil_1_nomi), str(yil_2_nomi), str(yil_3_nomi)]
                sarflar_jami = [j_y1_tot, j_y2_tot, j_y3_tot]
                
                fig_bar, ax_bar = plt.subplots(figsize=(6, 4)) 
                ax_bar.bar(yillar, sarflar_jami, color='#004080') 
                ax_bar.set_title("Йиллик умумий энергия сарфи", fontsize=12)
                ax_bar.set_ylabel("кВт*соат", fontsize=10)
                ax_bar.tick_params(axis='both', which='major', labelsize=10)
                
                buf_bar = io.BytesIO()
                plt.savefig(buf_bar, format='png', bbox_inches='tight', dpi=300)
                buf_bar.seek(0)
                plt.close(fig_bar) 
                
                context['diag_jami_bar'] = InlineImage(doc, buf_bar, width=Mm(160))

                def chiz_pie(electricity, gas, yil_nomi, teg_nomi):
                    if electricity + gas == 0:
                        context[teg_nomi] = ''
                        return

                    labels = ['Электр энергия', 'Табиий газ']
                    sizes = [electricity, gas]
                    colors = ['#f4a582', '#92c5de'] 

                    fig_pie, ax_pie = plt.subplots(figsize=(4, 4)) 
                    ax_pie.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90, colors=colors, textprops={'fontsize': 10})
                    ax_pie.axis('equal') 
                    ax_pie.set_title(f"{yil_nomi}", fontsize=12)
                    
                    buf_pie = io.BytesIO()
                    plt.savefig(buf_pie, format='png', bbox_inches='tight', dpi=300)
                    buf_pie.seek(0)
                    plt.close(fig_pie)
                    
                    context[teg_nomi] = InlineImage(doc, buf_pie, width=Mm(50))

                chiz_pie(e_yil_y1, gk_yil_y1, f"{yil_1_nomi} йил", 'diag_yil1_pie')
                chiz_pie(e_yil_y2, gk_yil_y2, f"{yil_2_nomi} йил", 'diag_yil2_pie')
                chiz_pie(e_yil_y3, gk_yil_y3, f"{yil_3_nomi} йил", 'diag_yil3_pie')

                # --- RASMLARNI JOYLASHTIRISH ---
                for i in range(1, 11):
                    for j in range(10): context[f'rasm_{i}_{j}'] = ''
                for j in range(10): context[f'rasm_harorat_{j}'] = ''

                def rasmlarni_joyla(rasmlar_fayllari, asosiy_teg_nomi):
                    yuklangan_soni = 0
                    if rasmlar_fayllari:
                        for index, rasm_fayl in enumerate(rasmlar_fayllari):
                            if index < 10:
                                yangi_teg = f"{asosiy_teg_nomi}_{index}"
                                img = Image.open(rasm_fayl)
                                img.thumbnail((800, 800)) 
                                img_byte_arr = io.BytesIO()
                                img.save(img_byte_arr, format='JPEG', quality=85)
                                img_byte_arr.seek(0)
                                
                                context[yangi_teg] = InlineImage(doc, img_byte_arr, width=Mm(150))
                                yuklangan_soni += 1
                    return yuklangan_soni

                jami_rasmlar = sum([
                    rasmlarni_joyla(f_rasm_1, 'rasm_1'), rasmlarni_joyla(f_rasm_2, 'rasm_2'),
                    rasmlarni_joyla(f_rasm_3, 'rasm_3'), rasmlarni_joyla(f_rasm_4, 'rasm_4'),
                    rasmlarni_joyla(f_rasm_5, 'rasm_5'), rasmlarni_joyla(f_rasm_6, 'rasm_6'),
                    rasmlarni_joyla(f_rasm_7, 'rasm_7'), rasmlarni_joyla(f_rasm_8, 'rasm_8'),
                    rasmlarni_joyla(f_rasm_9, 'rasm_9'), rasmlarni_joyla(f_rasm_10, 'rasm_10'),
                    rasmlarni_joyla(f_rasm_harorat, 'rasm_harorat')
                ])

                doc.render(context, autoescape=True)
                file_name = f"Xulosa_{mijoz_ismi.replace(' ', '_')}.docx"
                doc.save(file_name)
                
                st.balloons()
                st.success(f"✅ Ҳужжат муваффақиятли тайёрланди! {jami_rasmlar} та расм юкланди.")
                    
            except Exception as e:
                st.error(f"Хатолик: {e}. Шаблон тегларини тўғрилаганингизга ишонч ҳосил қилинг.")
                
    # --- YUKLAB OLISH ---
    try:
        with open(file_name, "rb") as f:
            st.download_button("📥 Тайёр Word файлни юклаб олиш", f, file_name=file_name, mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    except: pass