import streamlit as st
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
import datetime
import matplotlib.pyplot as plt 
import io 
import os
from PIL import Image
import json
import zlib
import base64

# Sahifa sozlamalari (Mobil va veb uchun qulay)
st.set_page_config(page_title="ALSHAMS SOLAR | Energo-Audit", page_icon="🏢", layout="wide")

# --- Telegram Botdan Ma'lumotlarni Qabul Qilish ---
parsed_data = {}
if "audit_data" in st.query_params:
    try:
        url_safe_str = st.query_params["audit_data"]
        compressed_bytes = base64.urlsafe_b64decode(url_safe_str.encode('utf-8'))
        json_bytes = zlib.decompress(compressed_bytes)
        parsed_data = json.loads(json_bytes.decode('utf-8'))
        st.success("🤖 Telegram botdan barcha ma'lumotlar tahlil qilinib, muvaffaqiyatli yuklandi!")
    except Exception as e:
        st.error(f"Integratsiya ma'lumotlarini ochishda xato: {e}")

# --- FOYDALANUVChI INTERFEYSI (FORM) ---
with st.form(key='audit_full_form'):
    st.title("⚡ Энерго-Аудит ва Интеграция Тизими")
    st.markdown("### I. Умумий маълумотлар ва Обиект кўрсаткичлари")
    
    col1, col2, col3 = st.columns(3)
    with col1:
        mijoz_ismi = st.text_input("Хонадон эгаси (Ф.И.О):", value=parsed_data.get("mijoz_ismi", "Esemuratov Aralbay"))
        manzil = st.text_input("Объект жойлашган манзили:", value=parsed_data.get("manzil", "Nukus shahri"))
        qurilgan_yili = st.text_input("Қурилган йили:", value=str(parsed_data.get("qurilgan_yili", "1990")))
        oxirgi_remont = st.text_input("Охирги ремонт йили:", value=str(parsed_data.get("oxirgi_remont", "2015")))
    with col2:
        shartnoma_raqami = st.text_input("Хулоса рақами (№):", value=parsed_data.get("shartnoma_raqami", "12-A"))
        lot_raqami = st.text_input("Лот рақами:", value=parsed_data.get("lot_raqami", "20260010012263"))
        kenglik = st.text_input("Геолокация: Кенглик (Latitude):", value=str(parsed_data.get("kenglik", "42.4602")))
        uzunlik = st.text_input("Геолокация: Узунлик (Longitude):", value=str(parsed_data.get("uzunlik", "59.6073")))
    with col3:
        kadastr_raqami = st.text_input("Кадастр рақами:", value=parsed_data.get("kadastr_raqami", ""))
        elektr_raqami = st.text_input("Электр ҳисоб рақами:", value=parsed_data.get("elektr_raqami", ""))
        gaz_raqami = st.text_input("Табиий газ ҳисоб рақами:", value=parsed_data.get("gaz_raqami", ""))
        solar_kw = st.selectbox("Ўрнатиладиган Қуёш ФЭС қуввати (кВт):", [3.0, 5.0, 10.0, 15.0, 20.0], index=1)

    st.markdown("---")
    st.markdown("### II. Бинонинг техник параметрлари ва Ички жиҳозлар")
    col4, col5, col6 = st.columns(3)
    with col4:
        umumiy_m = st.number_input("Умумий майдон (м2):", value=float(parsed_data.get("umumiy_m", 120.0)))
        qavat_soni = st.number_input("Қаватлар сони:", min_value=1, value=int(parsed_data.get("qavat_soni", 1)))
        bolimlar_soni = st.number_input("Хоналар (бўлимлар) сони:", min_value=1, value=int(parsed_data.get("bolimlar_soni", 3)))
        odam_soni = st.number_input("Фойдаланувчилар (одам) сони:", min_value=1, value=int(parsed_data.get("odam_soni", 4)))
    with col5:
        oyna_soni = st.number_input("Ойналар сони:", min_value=0, value=int(parsed_data.get("oyna_soni", 5)))
        eshik_soni = st.number_input("Ташқи эшиклар сони:", min_value=0, value=int(parsed_data.get("eshik_soni", 1)))
        lampa_soni = st.number_input("Лампалар сони (жами):", value=int(parsed_data.get("lampa_soni", 10)))
        kond_soni = st.number_input("Кондиционерлар соni:", value=int(parsed_data.get("kond_soni", 1)))
    with col6:
        boyler_soni = st.number_input("Электр бойлерлар сони:", value=int(parsed_data.get("boyler_soni", 1)))
        muzlat_soni = st.number_input("Музлатгичлар сони:", value=int(parsed_data.get("muzlat_soni", 1)))
        televizor_soni = st.number_input("Телевизорлар сони:", value=int(parsed_data.get("tv_soni", 1)))
        boshqa_jihozlar = st.markdown("**Бошқа жиҳозлар (АИ ҳисобга олган):** Дазмол, Кир машина, Иситиш тизимлари.")

    st.markdown("---")
    st.markdown("### III. Термографик ўлчов натижалари (Харорат ва Намлик)")
    col_t1, col_t2, col_t3, col_t4 = st.columns(4)
    with col_t1:
        temp_1 = st.number_input("1-хона ҳарорати (°C):", value=float(parsed_data.get("temp_1", 26.3)))
        hum_1 = st.number_input("1-хона намлиги (%):", value=float(parsed_data.get("hum_1", 27.6)))
    with col_t2:
        temp_2 = st.number_input("2-хона ҳарорати (°C):", value=float(parsed_data.get("temp_2", 21.2)))
        hum_2 = st.number_input("2-хоna намлиги (%):", value=float(parsed_data.get("hum_2", 31.5)))
    with col_t3:
        temp_3 = st.number_input("3-хона ҳарорати (°C):", value=float(parsed_data.get("temp_3", 22.0)))
        hum_3 = st.number_input("3-хона намлиги (%):", value=float(parsed_data.get("hum_3", 30.0)))
    with col_t4:
        temp_4 = st.number_input("4-хона ҳарорати (°C):", value=float(parsed_data.get("temp_4", 23.5)))
        hum_4 = st.number_input("4-хона намлиги (%):", value=float(parsed_data.get("hum_4", 28.0)))

    st.markdown("---")
    st.markdown("### IV. Ойлик Энергия Истеъмоли Маълумотлари (3 йиллик)")
    
    oylar = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
    
    # AI dan kelgan ro'yxatlarni yuklab olish yoki defolt qiymat berish
    e_y1 = parsed_data.get("e_vals_y1", [150, 160, 140, 130, 180, 220, 250, 240, 190, 150, 160, 170])
    g_y1 = parsed_data.get("g_vals_y1", [300, 280, 200, 100, 50, 20, 10, 15, 40, 120, 250, 350])
    e_y2 = parsed_data.get("e_vals_y2", [155, 165, 145, 135, 185, 225, 255, 245, 195, 155, 165, 175])
    g_y2 = parsed_data.get("g_vals_y2", [310, 290, 210, 105, 55, 25, 15, 20, 45, 125, 255, 360])
    e_y3 = parsed_data.get("e_vals_y3", [160, 170, 150, 140, 190, 230, 260, 250, 200, 160, 170, 180])
    g_y3 = parsed_data.get("g_vals_y3", [320, 300, 220, 110, 60, 30, 20, 25, 50, 130, 260, 370])

    tab1, tab2, tab3 = st.tabs(["1-Йил Истеъмоли", "2-Йил Истеъмоли", "3-Йил Истеъмоли"])
    
    elektr_inputs = {}
    gaz_inputs = {}
    
    with tab1:
        col_e1, col_g1 = st.columns(2)
        with col_e1:
            st.write("**Электр энергияси (кВт*соат):**")
            for idx, oy in enumerate(oylar):
                elektr_inputs[f'e_{idx+1}_y1'] = st.number_input(f"{oy} (Э-Й1)", value=int(e_y1[idx]), key=f"e_{idx}_y1")
        with col_g1:
            st.write("**Табиий Газ (м3):**")
            for idx, oy in enumerate(oylar):
                gaz_inputs[f'gm_{idx+1}_y1'] = st.number_input(f"{oy} (Г-Й1)", value=int(g_y1[idx]), key=f"g_{idx}_y1")

    with tab2:
        col_e2, col_g2 = st.columns(2)
        with col_e2:
            st.write("**Электр энергияси (кВт*соат):**")
            for idx, oy in enumerate(oylar):
                elektr_inputs[f'e_{idx+1}_y2'] = st.number_input(f"{oy} (Э-Й2)", value=int(e_y2[idx]), key=f"e_{idx}_y2")
        with col_g2:
            st.write("**Табиий Газ (м3):**")
            for idx, oy in enumerate(oylar):
                gaz_inputs[f'gm_{idx+1}_y2'] = st.number_input(f"{oy} (Г-Й2)", value=int(g_y2[idx]), key=f"g_{idx}_y2")

    with tab3:
        col_e3, col_g3 = st.columns(2)
        with col_e3:
            st.write("**Электр энергияси (кВт*соат):**")
            for idx, oy in enumerate(oylar):
                elektr_inputs[f'e_{idx+1}_y3'] = st.number_input(f"{oy} (Э-Й3)", value=int(e_y3[idx]), key=f"e_{idx}_y3")
        with col_g3:
            st.write("**Табиий Газ (м3):**")
            for idx, oy in enumerate(oylar):
                gaz_inputs[f'gm_{idx+1}_y3'] = st.number_input(f"{oy} (Г-Й3)", value=int(g_y3[idx]), key=f"g_{idx}_y3")

    st.markdown("---")
    st.markdown("### V. Визуал фотосуратларни юклаш (Ҳар бир хона учун алоҳида)")
    
    f_rasmlar = {}
    col_r1, col_r2 = st.columns(2)
    with col_r1:
        for i in range(1, 6):
            f_rasmlar[f'rasm_{i}'] = st.file_uploader(f"📸 {i}-Хона фотосурати (Бир нечта юклаш мумкин):", accept_multiple_files=True, key=f"f_r_{i}")
    with col_r2:
        for i in range(6, 11):
            f_rasmlar[f'rasm_{i}'] = st.file_uploader(f"📸 {i}-Хона фотосурати (Бир нечта юклаш мумкин):", accept_multiple_files=True, key=f"f_r_{i}")
    f_rasm_harorat = st.file_uploader("🌡️ Термографик (Иссиқлик камераси) расмлари:", accept_multiple_files=True, key="f_r_temp")

    # Формани юбориш тугмаси
    submit = st.form_submit_button(label='Professional Word Ҳужжат Яратиш 🚀')

# --- БАРЧА ҲИСОБ-КИТОБЛАР ВА WORD ГЕНЕРАЦИЯСИ ---
if submit:
    try:
        if not os.path.exists("shablon.docx"):
            st.error("❌ 'shablon.docx' файли серверда топилмади! Илтимос, уни GitHub-га юкланг.")
            st.stop()

        doc = DocxTemplate("shablon.docx")
        
        # 1. Бино ўлчамлари математик ҳисоб-китоблари
        devor_m = round(umumiy_m * 1.25, 2)
        shift_m = round(umumiy_m * 1.05, 2)
        pol_m = round(umumiy_m * 0.95, 2)
        oyna_m = round(oyna_soni * 1.9, 2)
        eshik_m = round(eshik_soni * 2.1, 2)

        # 2. Иқтисодий ва Изоляция ҳисоб-китоблари (миллион сўмда)
        izol_devor_narx = round((devor_m * 320000) / 1000000, 2)
        izol_oyna_narx = round((oyna_m * 1400000) / 1000000, 2)
        izol_shift_narx = round((shift_m * 160000) / 1000000, 2)
        izol_pol_narx = round((pol_m * 130000) / 1000000, 2)
        izol_jami_narx = round(izol_devor_narx + izol_oyna_narx + izol_shift_narx + izol_pol_narx, 2)

        sav_devor = round(devor_m * 42.5, 1)
        sav_oyna = round(oyna_m * 95.2, 1)
        sav_shift = round(shift_m * 38.0, 1)
        sav_pol = round(pol_m * 18.5, 1)

        # 3. Энергетика ҳисоб-китоблари (Ойлик маълумотларни жамлаш)
        e_sums = {'y1': 0, 'y2': 0, 'y3': 0}
        g_sums = {'y1': 0, 'y2': 0, 'y3': 0}
        gk_sums = {'y1': 0, 'y2': 0, 'y3': 0}
        total_sums = {'y1': 0, 'y2': 0, 'y3': 0}

        context = {
            'titul_sana': f"«{datetime.datetime.now().strftime('%d')}» {datetime.datetime.now().strftime('%B')} {datetime.datetime.now().strftime('%Y')} yil",
            'audit_sanasi': datetime.datetime.now().strftime('%d.%m.%Y'),
            'xulosa_sanasi': datetime.datetime.now().strftime('%d.%m.%Y'),
            'audit_yili': datetime.datetime.now().strftime('%Y'),
            'lot_raqami': lot_raqami,
            'shartnoma_raqami': shartnoma_raqami,
            'manzil': manzil,
            'mijoz_ismi': mijoz_ismi,
            'odam_soni': odam_soni,
            'qurilgan_yili': qurilgan_yili,
            'oxirgi_remont_yili': oxirgi_remont,
            'qavat_soni': qavat_soni,
            'bolimlar_soni': bolimlar_soni,
            'kadastr_raqami': kadastr_raqami,
            'kenglik': kenglik,
            'uzunlik': uzunlik,
            'elektr_raqami': elektr_raqami,
            'gaz_raqami': gaz_raqami,
            'umumiy_maydon_matn': str(umumiy_m).replace(".", ","),
            'devor_maydoni_matn': str(devor_m).replace(".", ","),
            'shift_maydoni_matn': str(shift_m).replace(".", ","),
            'pol_maydoni_matn': str(pol_m).replace(".", ","),
            'oyna_maydoni_matn': str(oyna_m).replace(".", ","),
            'eshik_maydoni_matn': str(eshik_m).replace(".", ","),
            'tashqi_eshik': eshik_soni,
            'oyna_soni': oyna_soni,
            'ortacha_ichki_harorat': str(round((temp_1+temp_2+temp_3+temp_4)/4, 1)).replace(".", ","),
            'izol_devor_narx_mln': str(izol_devor_narx).replace(".", ","),
            'izol_oyna_narx_mln': str(izol_oyna_narx).replace(".", ","),
            'izol_shift_narx_mln': str(izol_shift_narx).replace(".", ","),
            'izol_pol_narx_mln': str(izol_pol_narx).replace(".", ","),
            'izol_jami_narx_mln': str(izol_jami_narx).replace(".", ","),
            'sav_devor': str(sav_devor).replace(".", ","),
            'sav_oyna': str(sav_oyna).replace(".", ","),
            'sav_shift': str(sav_shift).replace(".", ","),
            'sav_pol': str(sav_pol).replace(".", ","),
            'sav_gelio': str(int(solar_kw * 240)),
            'inv_gelio': str(round(solar_kw * 6.5, 1)).replace(".", ","),
            'inv_total': str(round(izol_jami_narx + (solar_kw * 6.5), 1)).replace(".", ",")
        }

        # 12 та ойлик жадвал маълумотларини контексга юклаш ва жамлаш
        for y in ['y1', 'y2', 'y3']:
            for i in range(1, 13):
                e_val = elektr_inputs[f'e_{i}_{y}']
                gm_val = gaz_inputs[f'gm_{i}_{y}']
                gk_val = round(gm_val * 9.3, 1) # Газни кВт*соатга ўтказиш
                j_val = round(e_val + gk_val, 1)

                e_sums[y] += e_val
                g_sums[y] += gm_val
                gk_sums[y] += gk_val
                total_sums[y] += j_val

                context[f'e_{i}_{y}'] = e_val
                context[f'gm_{i}_{y}'] = gm_val
                context[f'gk_{i}_{y}'] = str(gk_val).replace(".", ",")
                context[f'j_{i}_{y}'] = str(j_val).replace(".", ",")

            # Йиллик жамланмалар
            context[f'e_yil_{y}_matn'] = str(e_sums[y])
            context[f'gk_yil_{y}_matn'] = str(round(gk_sums[y], 1)).replace(".", ",")
            context[f'j_yil_{y}_matn'] = str(round(total_sums[y], 1)).replace(".", ",")
            
            # Энергия харажатлари (Тариф бўйича тахминий млн сўмда)
            cost_val = round(((e_sums[y] * 450) + (g_sums[y] * 650)) / 1000000, 2)
            context[f'sum_y{y[1]}'] = str(cost_val).replace(".", ",")

        # Ўртача кўрсаткичлар
        avg_spec = round(((total_sums['y1'] + total_sums['y2'] + total_sums['y3']) / 3) / umumiy_m, 1)
        avg_co2 = round(((e_sums['y1'] + e_sums['y2'] + e_sums['y3']) / 3) * 0.0006, 2)
        context['avg_spec_cons'] = str(avg_spec).replace(".", ",")
        context['avg_co2'] = str(avg_co2).replace(".", ",")
        context['avg_jami_summa'] = str(round((total_sums['y1']+total_sums['y2']+total_sums['y3'])/3000, 1)).replace(".", ",")
        context['new_spec_cons'] = str(round(avg_spec * 0.65, 1)).replace(".", ",")
        context['new_summa'] = str(round((total_sums['y1']/4000), 1)).replace(".", ",")
        context['new_co2'] = str(round(avg_co2 * 0.5, 2)).replace(".", ",")

        # 4. --- МАТПЛОТЛИБ ДИАГРАММАЛАРИНИ АВТОМАТИК ЧИЗИШ ---
        st.info("📊 Графиклар ва диаграммалар шакллантирилмоқда...")
        
        # Диаграмма 1: 3 йиллик умумий энергетика баланси (Bar Chart)
        fig, ax = plt.subplots(figsize=(7, 4))
        years = ['1-Yil', '2-Yil', '3-Yil']
        ax.bar(years, [total_sums['y1'], total_sums['y2'], total_sums['y3']], color=['#003366', '#004080', '#0059b3'])
        ax.set_title("Yillik Umumiy Energiya Iste'moli (kVt*soat)")
        buf_bar = io.BytesIO()
        plt.savefig(buf_bar, format='png', bbox_inches='tight', dpi=150)
        buf_bar.seek(0)
        context['diag_jami_bar'] = InlineImage(doc, buf_bar, width=Mm(140))
        plt.close()

        # Диаграмма 2,3,4: Ҳар бир йил учун Электр ва Газ улуши (Pie Charts)
        for y_key in ['y1', 'y2', 'y3']:
            fig_p, ax_p = plt.subplots(figsize=(4, 4))
            ax_p.pie([e_sums[y_key], gk_sums[y_key]], labels=['Elektr', 'Gaz'], autopct='%1.1f%%', colors=['#ff9999','#66b3ff'])
            ax_p.set_title(f"{y_key[1]}-Yil Energiya Balansi")
            buf_pie = io.BytesIO()
            plt.savefig(buf_pie, format='png', bbox_inches='tight', dpi=150)
            buf_pie.seek(0)
            context[f'diag_{y_key}_pie'] = InlineImage(doc, buf_pie, width=Mm(100))
            plt.close()

        # 5. --- ФОТОСУРАТЛАРНИ ШАБЛОНГА ЖОЙЛАШТИРИШ МАНТИҚИ ---
        def rasmlarni_joyla(st_file_list, context_prefix):
            yuklangan_soni = 0
            for idx in range(10): # Максимум 10 та жой учун
                context[f'{context_prefix}_{idx}'] = '' 
            
            if st_file_list:
                for idx, file in enumerate(st_file_list):
                    if idx < 10:
                        img = Image.open(file)
                        img_byte_arr = io.BytesIO()
                        img.save(img_byte_arr, format='JPEG', quality=80)
                        img_byte_arr.seek(0)
                        context[f'{context_prefix}_{idx}'] = InlineImage(doc, img_byte_arr, width=Mm(140))
                        yuklangan_soni += 1
            return yuklangan_soni

        # Ҳар бир хона ва иссиқлик камераси расмларини жойлаш
        for i in range(1, 11):
            rasmlarni_joyla(f_rasmlar[f'rasm_{i}'], f'rasm_{i}')
        rasmlarni_joyla(f_rasm_harorat, 'rasm_harorat')

        # 6. --- РЕНДЕР ВА ЮКЛАБ ОЛИШ ФАЙЛИНИ ЯРАТИШ ---
        doc.render(context, autoescape=True)
        file_name = f"Energo_Audit_Xulosa_{mijoz_ismi.replace(' ', '_')}.docx"
        doc.save(file_name)
        
        st.balloons()
        st.success(f"🎉 Профессионал энергет-аудит ҳужжати муваффақиятли яратилди!")
        
        with open(file_name, "rb") as f:
            st.download_button(
                label="📥 Тайёр Word Ҳужжатни Юклаб Олиш",
                data=f,
                file_name=file_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            
    except Exception as e:
        st.error(f"⚠️ Тезкор шакллантиришда хатолик кузатилди: {e}")
