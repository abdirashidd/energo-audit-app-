"""
ALSHAMS SOLAR — Energo-Audit Streamlit Web App
Production-ready. Reads ?audit_data= from Telegram bot, renders a professional
Word document via docxtpl covering all 338 template variables.
"""
import io
import json
import zlib
import base64
import datetime
import os

import streamlit as st
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
from PIL import Image

# ─── PAGE CONFIG ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="ALSHAMS SOLAR | Energo-Audit",
    page_icon="🏢",
    layout="wide",
)

# ─── CONSTANTS ───────────────────────────────────────────────────────────────
MONTHS_UZ = [
    "Yanvar", "Fevral", "Mart", "Aprel", "May", "Iyun",
    "Iyul", "Avgust", "Sentabr", "Oktabr", "Noyabr", "Dekabr",
]

# Appliance default wattage & daily usage hours (for device audit tables)
APPLIANCE_DEFAULTS = {
    # key: (label, watt, hours_per_day)
    "lampa":   ("Lampalar",             10,   6),
    "kond":    ("Konditsionerlar",     1500,   8),
    "boyler":  ("Elektr boylerlar",    2000,   2),
    "muzlat":  ("Muzlatgichlar",        180,  24),
    "tv":      ("Televizorlar",          80,   5),
    "dazmol":  ("Dazmollar",           2200,   1),
    "kir":     ("Kir yuvish mashinalari", 2000, 1),
    "pech":    ("Elektr pechlari",     1500,   2),
    "nasos":   ("Nasoslar",             750,   2),
}

SOLAR_TARIFF_PER_KWH = 450    # so'm/kVt*soat
GAS_TARIFF_PER_M3    = 650    # so'm/m³
GAS_TO_KWH           = 9.3    # 1 m³ gaz ≈ 9.3 kVt*soat
CO2_PER_KWH          = 0.0006 # tonna CO₂/kVt*soat

# Solar cost components (million so'm per kW installed)
SOLAR_PANEL_MLN_PER_KW   = 1.8
SOLAR_INVERTOR_MLN_PER_KW = 0.9
SOLAR_METAL_MLN_PER_KW    = 0.4
SOLAR_KABEL_MLN_PER_KW    = 0.3
SOLAR_ORNATISH_MLN_PER_KW  = 0.5

# Sun hours per day (Karakalpakstan / Tashkent average)
SUN_HOURS_PER_DAY = 5.2

def _f(val) -> str:
    """Format float with comma decimal separator (Uzbek standard)."""
    return str(val).replace(".", ",")

# ─── DECOMPRESS QUERY PARAM ───────────────────────────────────────────────────
parsed_data: dict = {}
if "audit_data" in st.query_params:
    try:
        url_str      = st.query_params["audit_data"]
        compressed   = base64.urlsafe_b64decode(url_str.encode("utf-8"))
        json_bytes   = zlib.decompress(compressed)
        parsed_data  = json.loads(json_bytes.decode("utf-8"))
        st.success("🤖 Telegram botdan barcha ma'lumotlar muvaffaqiyatli yuklandi!")
    except Exception as exc:
        st.error(f"Ma'lumotlarni ochishda xato: {exc}")

# ─── FORM ─────────────────────────────────────────────────────────────────────
with st.form(key="audit_full_form"):
    st.title("⚡ ALSHAMS SOLAR — Energo-Audit Tizimi")

    # ── Section I: General ─────────────────────────────────────────────────
    st.markdown("### I. Umumiy ma'lumotlar va obyekt ko'rsatkichlari")
    c1, c2, c3 = st.columns(3)
    with c1:
        mijoz_ismi     = st.text_input("Xo'jayin (F.I.O):",          value=parsed_data.get("mijoz_ismi", "Esemuratov Aralbay"))
        manzil         = st.text_input("Obyekt manzili:",             value=parsed_data.get("manzil", "Nukus shahri"))
        qurilgan_yili  = st.text_input("Qurilgan yili:",              value=str(parsed_data.get("qurilgan_yili", "1990")))
        oxirgi_remont  = st.text_input("Oxirgi remont yili:",         value=str(parsed_data.get("oxirgi_remont", "2015")))
    with c2:
        shartnoma_raqami = st.text_input("Xulosa raqami (№):",        value=parsed_data.get("shartnoma_raqami", "12-A"))
        lot_raqami       = st.text_input("Lot raqami:",               value=parsed_data.get("lot_raqami", "20260010012263"))
        kenglik          = st.text_input("Kenglik (Latitude):",       value=str(parsed_data.get("kenglik", "42.4602")))
        uzunlik          = st.text_input("Uzunlik (Longitude):",      value=str(parsed_data.get("uzunlik", "59.6073")))
    with c3:
        kadastr_raqami = st.text_input("Kadastr raqami:",            value=parsed_data.get("kadastr_raqami", ""))
        elektr_raqami  = st.text_input("Elektr hisob raqami:",       value=parsed_data.get("elektr_raqami", ""))
        gaz_raqami     = st.text_input("Tabiiy gaz hisob raqami:",   value=parsed_data.get("gaz_raqami", ""))
        solar_kw_sel   = st.selectbox("O'rnatiladigan QES quvvati (kW):", [3.0, 5.0, 10.0, 15.0, 20.0], index=1)

    st.markdown("---")
    # ── Section II: Technical parameters ──────────────────────────────────
    st.markdown("### II. Binoning texnik parametrlari va ichki jihozlar")
    c4, c5, c6 = st.columns(3)
    with c4:
        umumiy_m     = st.number_input("Umumiy maydon (m²):",          value=float(parsed_data.get("umumiy_m", 120.0)), step=0.5)
        qavat_soni   = st.number_input("Qavatlar soni:",               value=int(parsed_data.get("qavat_soni", 1)),    min_value=1, step=1)
        bolimlar     = st.number_input("Xonalar (bo'limlar) soni:",    value=int(parsed_data.get("bolimlar_soni", 3)), min_value=1, step=1)
        odam_soni    = st.number_input("Foydalanuvchilar (odam):",     value=int(parsed_data.get("odam_soni", 4)),     min_value=1, step=1)
    with c5:
        oyna_soni    = st.number_input("Oynalar soni:",                value=int(parsed_data.get("oyna_soni", 5)),    min_value=0, step=1)
        eshik_soni   = st.number_input("Tashqi eshiklar soni:",        value=int(parsed_data.get("eshik_soni", 1)),   min_value=0, step=1)
        lampa_soni   = st.number_input("Lampalar soni (jami):",        value=int(parsed_data.get("lampa_soni", 10)),  min_value=0, step=1)
        kond_soni    = st.number_input("Konditsionerlar soni:",        value=int(parsed_data.get("kond_soni", 1)),    min_value=0, step=1)
    with c6:
        boyler_soni  = st.number_input("Elektr boylerlar soni:",       value=int(parsed_data.get("boyler_soni", 1)),  min_value=0, step=1)
        muzlat_soni  = st.number_input("Muzlatgichlar soni:",          value=int(parsed_data.get("muzlat_soni", 1)),  min_value=0, step=1)
        tv_soni      = st.number_input("Televizorlar soni:",           value=int(parsed_data.get("tv_soni", 1)),      min_value=0, step=1)
        dazmol_soni  = st.number_input("Dazmollar soni:",              value=int(parsed_data.get("dazmol_soni", 1)),  min_value=0, step=1)
        kir_soni     = st.number_input("Kir yuvish mashinalari:",      value=int(parsed_data.get("kir_soni", 1)),     min_value=0, step=1)
        pech_soni    = st.number_input("Elektr pechlari soni:",        value=int(parsed_data.get("pech_soni", 1)),    min_value=0, step=1)
        nasos_soni   = st.number_input("Nasoslar soni:",               value=int(parsed_data.get("nasos_soni", 1)),   min_value=0, step=1)

    st.markdown("---")
    # ── Section III: Thermographic measurements ────────────────────────────
    st.markdown("### III. Termografik o'lchov natijalari (Harorat va Namlik)")
    ct1, ct2, ct3, ct4 = st.columns(4)
    with ct1:
        temp_1 = st.number_input("1-xona harorati (°C):", value=float(parsed_data.get("temp_1", 26.3)))
        hum_1  = st.number_input("1-xona namligi (%):",   value=float(parsed_data.get("hum_1",  27.6)))
    with ct2:
        temp_2 = st.number_input("2-xona harorati (°C):", value=float(parsed_data.get("temp_2", 21.2)))
        hum_2  = st.number_input("2-xona namligi (%):",   value=float(parsed_data.get("hum_2",  31.5)))
    with ct3:
        temp_3 = st.number_input("3-xona harorati (°C):", value=float(parsed_data.get("temp_3", 22.0)))
        hum_3  = st.number_input("3-xona namligi (%):",   value=float(parsed_data.get("hum_3",  30.0)))
    with ct4:
        temp_4 = st.number_input("4-xona harorati (°C):", value=float(parsed_data.get("temp_4", 23.5)))
        hum_4  = st.number_input("4-xona namligi (%):",   value=float(parsed_data.get("hum_4",  28.0)))

    st.markdown("---")
    # ── Section IV: Monthly energy data ────────────────────────────────────
    st.markdown("### IV. Oylik energiya iste'moli (3 yillik)")

    # Load from parsed_data or use defaults
    def _get_arr(key, default):
        v = parsed_data.get(key, default)
        if not isinstance(v, list) or len(v) != 12:
            v = default
        return v

    e_y1 = _get_arr("e_vals_y1", [150,160,140,130,180,220,250,240,190,150,160,170])
    g_y1 = _get_arr("g_vals_y1", [300,280,200,100, 50, 20, 10, 15, 40,120,250,350])
    e_y2 = _get_arr("e_vals_y2", [155,165,145,135,185,225,255,245,195,155,165,175])
    g_y2 = _get_arr("g_vals_y2", [310,290,210,105, 55, 25, 15, 20, 45,125,255,360])
    e_y3 = _get_arr("e_vals_y3", [160,170,150,140,190,230,260,250,200,160,170,180])
    g_y3 = _get_arr("g_vals_y3", [320,300,220,110, 60, 30, 20, 25, 50,130,260,370])

    tab1, tab2, tab3 = st.tabs(["1-Yil", "2-Yil", "3-Yil"])
    elektr_inputs = {}
    gaz_inputs    = {}

    for tab, year_label, e_def, g_def, yn in [
        (tab1, "Y1", e_y1, g_y1, "y1"),
        (tab2, "Y2", e_y2, g_y2, "y2"),
        (tab3, "Y3", e_y3, g_y3, "y3"),
    ]:
        with tab:
            ce, cg = st.columns(2)
            with ce:
                st.write("**Elektr energiya (kVt·soat):**")
                for i, month in enumerate(MONTHS_UZ):
                    elektr_inputs[f"e_{i+1}_{yn}"] = st.number_input(
                        f"{month} (E-{year_label})", value=int(e_def[i]), key=f"e_{i}_{yn}", step=1
                    )
            with cg:
                st.write("**Tabiiy Gaz (m³):**")
                for i, month in enumerate(MONTHS_UZ):
                    gaz_inputs[f"gm_{i+1}_{yn}"] = st.number_input(
                        f"{month} (G-{year_label})", value=int(g_def[i]), key=f"g_{i}_{yn}", step=1
                    )

    st.markdown("---")
    # ── Section V: Photo uploads ────────────────────────────────────────────
    st.markdown("### V. Vizual fotosurat yuklash (har bir xona uchun)")

    f_rasmlar = {}
    cr1, cr2 = st.columns(2)
    with cr1:
        for i in range(1, 6):
            f_rasmlar[f"rasm_{i}"] = st.file_uploader(
                f"📸 {i}-xona fotosuratlari:", accept_multiple_files=True, key=f"f_r_{i}"
            )
    with cr2:
        for i in range(6, 11):
            f_rasmlar[f"rasm_{i}"] = st.file_uploader(
                f"📸 {i}-xona fotosuratlari:", accept_multiple_files=True, key=f"f_r_{i}"
            )
    f_rasm_harorat = st.file_uploader(
        "🌡️ Termografik (issiqlik kamerasi) rasmlari:", accept_multiple_files=True, key="f_r_temp"
    )

    submit = st.form_submit_button("📄 Professional Word Hujjat Yaratish 🚀")

# ─── GENERATION ──────────────────────────────────────────────────────────────
if submit:
    try:
        template_path = "shablon.docx"
        if not os.path.exists(template_path):
            st.error("❌ 'shablon.docx' fayli serverda topilmadi! GitHub'ga yuklab qo'ying.")
            st.stop()

        doc = DocxTemplate(template_path)

        # ── 1. Geometry calculations ───────────────────────────────────────
        devor_m  = round(umumiy_m * 1.25, 2)
        shift_m  = round(umumiy_m * 1.05, 2)
        pol_m    = round(umumiy_m * 0.95, 2)
        oyna_m   = round(oyna_soni * 1.9, 2)
        eshik_m  = round(eshik_soni * 2.1, 2)

        # ── 2. Insulation cost calculations (million so'm) ─────────────────
        izol_devor_narx = round(devor_m  * 320_000 / 1_000_000, 2)
        izol_oyna_narx  = round(oyna_m   * 1_400_000 / 1_000_000, 2)
        izol_shift_narx = round(shift_m  * 160_000 / 1_000_000, 2)
        izol_pol_narx   = round(pol_m    * 130_000 / 1_000_000, 2)
        izol_jami_narx  = round(izol_devor_narx + izol_oyna_narx + izol_shift_narx + izol_pol_narx, 2)

        # Annual energy savings from insulation (kVt*soat)
        sav_devor = round(devor_m  * 42.5, 1)
        sav_oyna  = round(oyna_m   * 95.2, 1)
        sav_shift = round(shift_m  * 38.0, 1)
        sav_pol   = round(pol_m    * 18.5, 1)
        sav_total = round(sav_devor + sav_oyna + sav_shift + sav_pol, 1)

        # ── 3. Solar PV calculations ───────────────────────────────────────
        solar_kw           = float(solar_kw_sel)
        solar_panel_mln    = round(solar_kw * SOLAR_PANEL_MLN_PER_KW,   2)
        solar_invertor_mln = round(solar_kw * SOLAR_INVERTOR_MLN_PER_KW, 2)
        solar_metal_mln    = round(solar_kw * SOLAR_METAL_MLN_PER_KW,    2)
        solar_kabel_mln    = round(solar_kw * SOLAR_KABEL_MLN_PER_KW,    2)
        solar_ornatish_mln = round(solar_kw * SOLAR_ORNATISH_MLN_PER_KW, 2)
        solar_jami_mln     = round(solar_panel_mln + solar_invertor_mln + solar_metal_mln
                                   + solar_kabel_mln + solar_ornatish_mln, 2)

        # Annual generation
        solar_gen_kwh  = round(solar_kw * SUN_HOURS_PER_DAY * 365 * 0.80, 0)  # 80% system efficiency
        solar_spec_cons = round(solar_gen_kwh / max(umumiy_m, 1), 1)
        # Daily energy & cost
        gelio_kunlik_kvt     = round(solar_kw * SUN_HOURS_PER_DAY * 0.80, 1)
        gelio_kunlik_sum     = round(gelio_kunlik_kvt * SOLAR_TARIFF_PER_KWH)
        gelio_yillik_sum     = round(solar_gen_kwh * SOLAR_TARIFF_PER_KWH)
        gelio_q_kj           = round(solar_gen_kwh * 3600)  # kJ = kVt*soat × 3600
        gelio_hajmi          = f"{solar_kw:.0f} kVt"
        # Simple payback (years)
        gelio_oqlash_muddat  = round(solar_jami_mln * 1_000_000 / max(gelio_yillik_sum, 1), 1)
        solar_tejam_sum      = gelio_yillik_sum
        solar_jami_sum       = int(solar_jami_mln * 1_000_000)
        inv_gelio            = solar_jami_mln
        inv_total            = round(izol_jami_narx + solar_jami_mln, 2)

        # ── 4. Monthly energy aggregation ─────────────────────────────────
        e_sums  = {y: 0 for y in ("y1", "y2", "y3")}
        g_sums  = {y: 0 for y in ("y1", "y2", "y3")}
        gk_sums = {y: 0 for y in ("y1", "y2", "y3")}
        j_sums  = {y: 0 for y in ("y1", "y2", "y3")}

        context: dict = {}

        for yn in ("y1", "y2", "y3"):
            for i in range(1, 13):
                e_val  = int(elektr_inputs[f"e_{i}_{yn}"])
                gm_val = int(gaz_inputs[f"gm_{i}_{yn}"])
                gk_val = round(gm_val * GAS_TO_KWH, 1)
                j_val  = round(e_val + gk_val, 1)

                e_sums[yn]  += e_val
                g_sums[yn]  += gm_val
                gk_sums[yn] += gk_val
                j_sums[yn]  += j_val

                context[f"e_{i}_{yn}"]  = e_val
                context[f"gm_{i}_{yn}"] = gm_val
                context[f"gk_{i}_{yn}"] = _f(gk_val)
                context[f"j_{i}_{yn}"]  = _f(j_val)

            # Annual totals
            context[f"e_yil_{yn}"]      = e_sums[yn]
            context[f"e_yil_{yn}_matn"] = str(e_sums[yn])
            context[f"gm_yil_{yn}"]     = g_sums[yn]
            context[f"gk_yil_{yn}"]     = round(gk_sums[yn], 1)
            context[f"gk_yil_{yn}_matn"] = _f(round(gk_sums[yn], 1))
            context[f"j_yil_{yn}"]      = round(j_sums[yn], 1)
            context[f"j_yil_{yn}_matn"] = _f(round(j_sums[yn], 1))

            # Cost (million so'm)
            cost_mln = round((e_sums[yn] * SOLAR_TARIFF_PER_KWH + g_sums[yn] * GAS_TARIFF_PER_M3) / 1_000_000, 2)
            context[f"sum_y{yn[1]}"]       = _f(cost_mln)
            context[f"jami_summa_{yn}"]    = _f(cost_mln)
            context[f"e_summa_{yn}"]       = _f(round(e_sums[yn] * SOLAR_TARIFF_PER_KWH / 1_000_000, 2))
            context[f"g_summa_{yn}"]       = _f(round(g_sums[yn] * GAS_TARIFF_PER_M3  / 1_000_000, 2))

            # Share (%) for pie annotation in template text
            total_kwh = e_sums[yn] + gk_sums[yn]
            e_pct = round(e_sums[yn] / max(total_kwh, 1) * 100, 1)
            g_pct = round(100 - e_pct, 1)
            context[f"e_ulush_{yn}"] = _f(e_pct)
            context[f"g_ulush_{yn}"] = _f(g_pct)

        # ── 5. KPIs ───────────────────────────────────────────────────────
        avg_j   = (j_sums["y1"] + j_sums["y2"] + j_sums["y3"]) / 3
        avg_e   = (e_sums["y1"] + e_sums["y2"] + e_sums["y3"]) / 3
        avg_spec = round(avg_j / max(umumiy_m, 1), 1)
        avg_co2  = round(avg_e * CO2_PER_KWH, 2)
        co2_kg   = round(avg_co2 * 1000, 1)
        new_spec = round(avg_spec * 0.65, 1)
        new_co2  = round(avg_co2 * 0.5, 2)
        new_summa = round(avg_j * 0.65 * SOLAR_TARIFF_PER_KWH / 1_000_000 / 12, 2)
        avg_jami_summa = round(avg_j * SOLAR_TARIFF_PER_KWH / 1_000_000 / 12, 1)

        # Energy category (ISO 50001 style, kVt*soat/m²)
        if avg_spec < 100:
            energiya_toifasi = "A (Juda tejamkor)"
        elif avg_spec < 150:
            energiya_toifasi = "B (Tejamkor)"
        elif avg_spec < 200:
            energiya_toifasi = "C (O'rtacha)"
        elif avg_spec < 300:
            energiya_toifasi = "D (Past)"
        else:
            energiya_toifasi = "E (Isrofgar)"

        # ── 6. Appliance device audit rows ───────────────────────────────
        device_counts = {
            "lampa":  lampa_soni,
            "kond":   kond_soni,
            "boyler": boyler_soni,
            "muzlat": muzlat_soni,
            "tv":     tv_soni,
            "dazmol": dazmol_soni,
            "kir":    kir_soni,
            "pech":   pech_soni,
            "nasos":  nasos_soni,
        }
        jami_sutka = 0
        jami_oy    = 0
        for key, (label, watt, hours) in APPLIANCE_DEFAULTS.items():
            cnt    = device_counts[key]
            sutka  = round(cnt * watt * hours / 1000, 2)   # kVt*soat/sutka
            oy     = round(sutka * 30, 1)                   # kVt*soat/oy
            context[f"{key}_soni"]  = cnt
            context[f"{key}_sutka"] = _f(sutka)
            context[f"{key}_oy"]    = _f(oy)
            jami_sutka += sutka
            jami_oy    += oy

        context["jami_soni"]  = sum(device_counts.values())
        context["jami_sutka"] = _f(round(jami_sutka, 2))
        context["jami_oy"]    = _f(round(jami_oy, 1))

        # ── 7. Build main context dict ────────────────────────────────────
        now = datetime.datetime.now()
        context.update({
            # Dates
            "titul_sana":      f"«{now.strftime('%d')}» {now.strftime('%B')} {now.strftime('%Y')} yil",
            "audit_sanasi":    now.strftime("%d.%m.%Y"),
            "xulosa_sanasi":   now.strftime("%d.%m.%Y"),
            "audit_yili":      now.strftime("%Y"),
            # Identifiers
            "lot_raqami":      lot_raqami,
            "shartnoma_raqami": shartnoma_raqami,
            "kadastr_raqami":  kadastr_raqami,
            "elektr_raqami":   elektr_raqami,
            "gaz_raqami":      gaz_raqami,
            # Client
            "mijoz_ismi":      mijoz_ismi,
            "manzil":          manzil,
            "kenglik":         kenglik,
            "uzunlik":         uzunlik,
            # Building
            "qurilgan_yili":   qurilgan_yili,
            "oxirgi_remont_yili": oxirgi_remont,
            "qavat_soni":      qavat_soni,
            "bolimlar_soni":   bolimlar,
            "odam_soni":       odam_soni,
            "oyna_soni":       oyna_soni,
            "tashqi_eshik":    eshik_soni,
            # Areas
            "umumiy_maydon_matn": _f(umumiy_m),
            "devor_maydoni_matn": _f(devor_m),
            "shift_maydoni_matn": _f(shift_m),
            "pol_maydoni_matn":   _f(pol_m),
            "oyna_maydoni_matn":  _f(oyna_m),
            "eshik_maydoni_matn": _f(eshik_m),
            # Thermal
            "temp_1": _f(temp_1), "hum_1": _f(hum_1),
            "temp_2": _f(temp_2), "hum_2": _f(hum_2),
            "temp_3": _f(temp_3), "hum_3": _f(hum_3),
            "temp_4": _f(temp_4), "hum_4": _f(hum_4),
            "ortacha_ichki_harorat": _f(round((temp_1+temp_2+temp_3+temp_4)/4, 1)),
            # Insulation
            "izol_devor_narx_mln": _f(izol_devor_narx),
            "izol_oyna_narx_mln":  _f(izol_oyna_narx),
            "izol_shift_narx_mln": _f(izol_shift_narx),
            "izol_pol_narx_mln":   _f(izol_pol_narx),
            "izol_jami_narx_mln":  _f(izol_jami_narx),
            "sav_devor":           _f(sav_devor),
            "sav_oyna":            _f(sav_oyna),
            "sav_shift":           _f(sav_shift),
            "sav_pol":             _f(sav_pol),
            "sav_total":           _f(sav_total),
            "sav_gelio":           str(int(solar_gen_kwh)),
            # Solar
            "solar_kw":            _f(solar_kw),
            "solar_panel_mln":     _f(solar_panel_mln),
            "solar_invertor_mln":  _f(solar_invertor_mln),
            "solar_metal_mln":     _f(solar_metal_mln),
            "solar_kabel_mln":     _f(solar_kabel_mln),
            "solar_ornatish_mln":  _f(solar_ornatish_mln),
            "solar_jami_mln":      _f(solar_jami_mln),
            "solar_gen_kwh_matn":  str(int(solar_gen_kwh)),
            "solar_spec_cons":     _f(solar_spec_cons),
            "solar_tejam_sum_matn": f"{solar_tejam_sum:,}",
            "solar_jami_sum_matn":  f"{solar_jami_sum:,}",
            "solar_oqlash_matn":   _f(gelio_oqlash_muddat),
            "gelio_hajmi":         gelio_hajmi,
            "gelio_kunlik_kvt":    _f(gelio_kunlik_kvt),
            "gelio_kunlik_sum_matn": f"{gelio_kunlik_sum:,}",
            "gelio_yillik_sum_matn": f"{gelio_yillik_sum:,}",
            "gelio_q_kj_matn":     f"{gelio_q_kj:,}",
            "gelio_oqlash_muddat": _f(gelio_oqlash_muddat),
            "inv_gelio":           _f(inv_gelio),
            "inv_total":           _f(inv_total),
            # KPIs
            "avg_spec_cons":    _f(avg_spec),
            "avg_co2":          _f(avg_co2),
            "avg_jami_summa":   _f(avg_jami_summa),
            "co2_kg_matn":      _f(co2_kg),
            "co2_tonna_matn":   _f(avg_co2),
            "new_spec_cons":    _f(new_spec),
            "new_summa":        _f(new_summa),
            "new_co2":          _f(new_co2),
            "energiya_toifasi": energiya_toifasi,
        })

        # ── 8. Charts ─────────────────────────────────────────────────────
        st.info("📊 Grafiklar shakllantirilmoqda…")

        # Chart 1: 3-year bar chart
        fig1, ax1 = plt.subplots(figsize=(7, 4))
        years_labels = ["1-Yil", "2-Yil", "3-Yil"]
        bars = ax1.bar(
            years_labels,
            [j_sums["y1"], j_sums["y2"], j_sums["y3"]],
            color=["#003366", "#004080", "#0059b3"],
            edgecolor="white",
        )
        ax1.bar_label(bars, fmt="%d", padding=3, fontsize=9)
        ax1.set_title("Yillik Umumiy Energiya Iste'moli (kVt·soat)", fontsize=11, fontweight="bold")
        ax1.set_ylabel("kVt·soat")
        ax1.spines[["top", "right"]].set_visible(False)
        buf_bar = io.BytesIO()
        fig1.savefig(buf_bar, format="png", bbox_inches="tight", dpi=150)
        buf_bar.seek(0)
        context["diag_jami_bar"] = InlineImage(doc, buf_bar, width=Mm(145))
        plt.close(fig1)

        # Charts 2-4: Per-year pie charts
        for yn, label in [("y1", "1-Yil"), ("y2", "2-Yil"), ("y3", "3-Yil")]:
            fig_p, ax_p = plt.subplots(figsize=(4, 4))
            e_val  = e_sums[yn]
            gk_val = gk_sums[yn]
            total  = e_val + gk_val or 1
            ax_p.pie(
                [e_val, gk_val],
                labels=["Elektr", "Gaz (kVt·soat ekv.)"],
                autopct="%1.1f%%",
                colors=["#ff9999", "#66b3ff"],
                startangle=90,
            )
            ax_p.set_title(f"{label} Energiya Balansi", fontsize=10, fontweight="bold")
            buf_pie = io.BytesIO()
            fig_p.savefig(buf_pie, format="png", bbox_inches="tight", dpi=150)
            buf_pie.seek(0)
            # Template uses diag_yil1_pie / diag_yil2_pie / diag_yil3_pie
            context[f"diag_yil{yn[1]}_pie"] = InlineImage(doc, buf_pie, width=Mm(100))
            plt.close(fig_p)

        # ── 9. Photo slots ────────────────────────────────────────────────
        def _place_photos(file_list, prefix, max_slots=8):
            """Render uploaded photos into InlineImage slots; fill empty slots with ''."""
            # Determine slot count from template variables dynamically
            for idx in range(max_slots):
                context[f"{prefix}_{idx}"] = ""
            if file_list:
                for idx, f in enumerate(file_list[:max_slots]):
                    img = Image.open(f)
                    img_io = io.BytesIO()
                    img.convert("RGB").save(img_io, format="JPEG", quality=82)
                    img_io.seek(0)
                    context[f"{prefix}_{idx}"] = InlineImage(doc, img_io, width=Mm(140))

        for i in range(1, 11):
            # Count how many slots this room has in template
            max_slots = {1: 4, 2: 4, 3: 1, 4: 4, 5: 5,
                         6: 5, 7: 5, 8: 8, 9: 5, 10: 8}.get(i, 4)
            _place_photos(f_rasmlar.get(f"rasm_{i}", []), f"rasm_{i}", max_slots)

        _place_photos(f_rasm_harorat or [], "rasm_harorat", max_slots=2)

        # ── 10. Render & download ─────────────────────────────────────────
        doc.render(context, autoescape=True)
        safe_name = mijoz_ismi.replace(" ", "_").replace("/", "-")
        file_name = f"Energo_Audit_{safe_name}_{now.strftime('%Y%m%d')}.docx"

        out_buf = io.BytesIO()
        doc.save(out_buf)
        out_buf.seek(0)

        st.balloons()
        st.success("🎉 Professional energo-audit hujjati muvaffaqiyatli yaratildi!")
        st.download_button(
            label="📥 Tayyor Word Hujjatni Yuklab Olish",
            data=out_buf,
            file_name=file_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

    except Exception as exc:
        import traceback
        st.error(f"⚠️ Hujjat yaratishda xatolik:\n\n```\n{traceback.format_exc()}\n```")
