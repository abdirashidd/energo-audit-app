import streamlit as st
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
import datetime
import matplotlib.pyplot as plt 
import io 

# Саҳифани кенг форматда ва корпоратив номда очиш
st.set_page_config(page_title="ALSHAMS SOLAR | Energo-Audit", page_icon="🏢", layout="wide")

# --- 1. КОРПОРАТИВ ДИЗАЙН (CSS) ---
st.markdown("""
<style>
    /* Умумий орқа фон ва шрифтлар */
    .stApp {
        background-color: #f4f6f9;
    }
    h1, h2, h3 {
        color: #003366 !important;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    }
    /* Асосий Яратиш тугмаси дизайни */
    .stButton>button {
        background-color: #004080;
        color: white;
        border-radius: 8px;
        border: none;
        padding: 12px 24px;
        font-size: 18px;
        font-weight: bold;
        transition: 0.3s;
        width: 100%;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    .stButton>button:hover {
        background-color: #0059b3;
        box-shadow: 0 6px 12px rgba(0,0,0,0.2);
        color: white;
        transform: translateY(-2px);
    }
</style>
""", unsafe_allow_html=True)

# --- 2. ЁН МЕНЮ (SIDEBAR) ---
with st.sidebar:
    st.title("🏢 ALSHAMS SOLAR")
    st.markdown("**Энерго-Аудит Автоматлаштирилган Тизими**")
    st.divider()
    st.info("Йўриқнома:\n1. Маълумотларни қадамма-қадам киритинг.\n2. Керакли расмларни юкланг.\n3. 'Яратиш' тугмасини босинг ва Word файлни олинг.")
    st.divider()
    st.write("© 2026 Муаллифлик ҳуқуқи ҳимояланган.")

st.title("⚡ Энерго-Аудит Ҳисоботини Яратиш")

with st.form(key='audit_full_form'):
    
    # --- 1-ҚАДАМ: Асосий маълумотлар (Expander) ---
    with st.expander("📄 1-Қадам: Расмий маълумотлар ва Майдонлар", expanded=True):
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            mijoz_ismi = st.text_input("Xonadon egasi (F.I.O):", value="Esemuratov Aralbay")
            audit_sanasi = st.date_input("Audit o'tkazilgan sana:", datetime.date.today())
            xulosa_sanasi = st.date_input("Xulosa yozilgan sana:", datetime.date.today()) 
            qurilgan_yili = st.text_input("Qurilgan yili:", value="1990")
        with col2:
            shartnoma_raqami = st.text_input("Xulosa raqami (№):", value="12-A")
            lot_raqami = st.text_input("Lot raqami:", value="20260010012263") 
            manzil = st.text_input("Obyekt manzili:", value="Nukus shahri...")
            oxirgi_remont = st.text_input("Oxirgi remont yili:", value="2015")
        with col3:
            umumiy_m = st.number_input("Umumiy maydon:", value=0.0)
            devor_m = st.number_input("Devorlar maydoni:", value=0.0)
            shift_m = st.number_input("Shift maydoni:", value=0.0)
            pol_m = st.number_input("Pol maydoni:", value=0.0)
        with col4:
            oyna_soni = st.number_input("Oynalar soni:", min_value=0, value=5)
            oyna_m = st.number_input("Oynalar maydoni:", value=0.0)
            eshik_soni = st.number_input("Eshiklar soni:", min_value=0, value=1)
            eshik_m = st.number_input("Eshiklar maydoni:", value=0.0)
            bolimlar_soni = st.number_input("Xonalar soni:", min_value=1, value=3)
            odam_soni = st.number_input("Odam soni:", min_value=1, value=4)
            qavat_soni = st.number_input("Qavatliligi:", min_value=1, value=1)
            solar_kw = st.selectbox("Quyosh FES (kVt):", [3.0, 5.0, 10.0, 15.0, 20.0], index=1)

    # --- 2-ҚАДАМ: Электр қурилмалари (Expander) ---
    with st.expander("💡 2-Қадам: Электр қурилмалари сони"):
        st.write("Жадвалдаги сонларни ўзгартиринг (йўқ бўлса 0 қолдиринг):")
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

    # --- 3-ҚАДАМ: Энергия истеъмоли (Expander) ---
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
                    e_vals.append(cc1.number_input(f"{oylar[i]} (e, {yil_nomi})", value=0.0, min_value=0.0, step=1.0, key=f"e_{key_prefix}_{i}"))
                    g_vals.append(cc2.number_input(f"{oylar[i]} (g, {yil_nomi})", value=0.0, min_value=0.0, step=1.0, key=f"g_{key_prefix}_{i}"))
            with c2:
                st.markdown("**(2-yarim yillik)**")
                for i in range(6, 12):
                    cc1, cc2 = st.columns(2)
                    e_vals.append(cc1.number_input(f"{oylar[i]} (e, {yil_nomi})", value=0.0, min_value=0.0, step=1.0, key=f"e_{key_prefix}_{i}"))
                    g_vals.append(cc2.number_input(f"{oylar[i]} (g, {yil_nomi})", value=0.0, min_value=0.0, step=1.0, key=f"g_{key_prefix}_{i}"))
            return e_vals, g_vals

        tab1, tab2, tab3 = st.tabs([f"📅 {yil_1_nomi} йил", f"📅 {yil_2_nomi} йил", f"📅 {yil_3_nomi} йил"])
        with tab1:
            e_vals_y1, g_vals_y1 = oylik_kiritish(yil_1_nomi, "y1")
        with tab2:
            e_vals_y2, g_vals_y2 = oylik_kiritish(yil_2_nomi, "y2")
        with tab3:
            e_vals_y3, g_vals_y3 = oylik_kiritish(yil_3_nomi, "y3")

    # --- 4-ҚАДАМ: Ҳарорат (Expander) ---
    with st.expander("🌡️ 4-Қадам: Ҳарорат ва намлик ўлчовлари"):
        colH1, colH2 = st.columns(2)
        with colH1:
            temp_1 = st.number_input("1-xona harorati (°C):", value=26.3, format="%.1f")
            hum_1 = st.number_input("1-xona namligi (%):", value=27.6, format="%.1f")
            temp_3 = st.number_input("3-xona harorati (°C):", value=0.0, format="%.1f")
            hum_3 = st.number_input("3-xona namligi (%):", value=0.0, format="%.1f")
        with colH2:
            temp_2 = st.number_input("2-xona harorati (°C):", value=51.2, format="%.1f")
            hum_2 = st.number_input("2-xona namligi (%):", value=51.5, format="%.1f")
            temp_4 = st.number_input("4-xona harorati (°C):", value=0.0, format="%.1f")
            hum_4 = st.number_input("4-xona namligi (%):", value=0.0, format="%.1f")
            
        f_rasm_harorat = st.file_uploader("Асбоб-ускуна кўрсаткичлари (Harorat/Namlik rasmlari)", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)

    # --- 5-ҚАДАМ: Расмлар (Expander) ---
    with st.expander("📸 5-Қадам: Объект фотосуратлари ва ҳужжатлар"):
        cR1, cR2 = st.columns(2)
        with cR1:
            f_rasm_1 = st.file_uploader("1. Уйнинг умумий кўриниши", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
            f_rasm_3 = st.file_uploader("3. Лойиха бўйича хоналар жойлашуви", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
            f_rasm_5 = st.file_uploader("5. Иситиш элементлари", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
            f_rasm_7 = st.file_uploader("7. Совитиш манбаи", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
            f_rasm_9 = st.file_uploader("9. Абонент картаси (Газ)", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
        with cR2:
            f_rasm_2 = st.file_uploader("2. Ташқи эшик/дераза ва том қисми", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
            f_rasm_4 = st.file_uploader("4. Иситиш учун газ қозони", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
            f_rasm_6 = st.file_uploader("6. Иссиқ сув манбаи", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
            f_rasm_8 = st.file_uploader("8. Умумий электр ускуналари", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)
            f_rasm_10 = st.file_uploader("10. Статистика (Электр)", type=['jpg', 'jpeg', 'png'], accept_multiple_files=True)

    st.write("") # Бўш жой
    submit = st.form_submit_button(label='Файл яратиш (Word Ҳисобот) 🚀')

# Tugma bosilganda
if submit:
    if not mijoz_ismi:
        st.warning("Илтимос, мижоз исмини киритинг!")
    else:
        # --- СПИННЕР ҚЎШИЛДИ (Визуал эффект) ---
        with st.spinner('⏳ Маълумотлар таҳлил қилинмоқда ва Word ҳужжат тайёрланмоқда, илтимос кутинг...'):
            try:
                doc = DocxTemplate("shablon.docx")
                context = {} 
                
                yil_nomlari_word = [f"{yil_1_nomi} йил", f"{yil_2_nomi} йил", f"{yil_3_nomi} йил"]
                
                # --- TITUL SANASINI CHIROYLI QILIB YASASH ---
                oylar_nomi = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
                oy_nomi = oylar_nomi[audit_sanasi.month - 1]
                titul_sanasi_matni = f"«{audit_sanasi.day:02d}» {oy_nomi} {audit_sanasi.year} йил"
                
                # --- O'rtacha ichki haroratni hisoblash ---
                kiritilgan_haroratlar = [t for t in [temp_1, temp_2, temp_3, temp_4] if t > 0]
                if len(kiritilgan_haroratlar) > 0:
                    ortacha_harorat = sum(kiritilgan_haroratlar) / len(kiritilgan_haroratlar)
                else:
                    ortacha_harorat = 0.0
                ortacha_harorat_matn = f"{ortacha_harorat:.1f}".replace(".", ",")
                
                # --- IZOLYATSIYA XARAJATLARINI HISOBLASH ---
                devor_rate = 300000 
                oyna_rate = 1300000 
                shift_rate = 150000 
                pol_rate = 120000   

                izol_devor_mln = round((devor_m * devor_rate) / 1000000, 1)
                izol_oyna_mln = round((oyna_m * oyna_rate) / 1000000, 1)
                izol_shift_mln = round((shift_m * shift_rate) / 1000000, 1)
                izol_pol_mln = round((pol_m * pol_rate) / 1000000, 1)
                izol_jami_mln = round(izol_devor_mln + izol_oyna_mln + izol_shift_mln + izol_pol_mln, 1)
                
                # --- GELIOKOLLEKTOR HISOBLARI ---
                gelio_hajmi = int(odam_soni * 85) 
                if gelio_hajmi == 0: gelio_hajmi = 85 
                
                gelio_q_kj = gelio_hajmi * 4.187 * 40
                gelio_q_kj_matn = f"{int(gelio_q_kj):,}".replace(",", " ")
                
                gelio_kunlik_kvt = gelio_q_kj / 3600
                gelio_kunlik_kvt_yaxlit = round(gelio_kunlik_kvt, 2)
                gelio_kunlik_kvt_matn = str(gelio_kunlik_kvt_yaxlit).replace(".", ",")
                
                gelio_kunlik_sum = int(gelio_kunlik_kvt * 800) 
                gelio_yillik_sum = int(gelio_kunlik_sum * 365)
                
                bazaviy_narx = 4.5
                min_narx = 3.0
                max_narx = 6.0
                
                qoshimcha_hajm = (gelio_hajmi - 85) / 85 
                if qoshimcha_hajm > 0:
                    bazaviy_narx += (qoshimcha_hajm * 1.5) 
                    min_narx += (qoshimcha_hajm * 1.5)
                    max_narx += (qoshimcha_hajm * 1.5)
                    
                bazaviy_narx = round(bazaviy_narx, 1)
                min_narx = round(min_narx, 1)
                max_narx = round(max_narx, 1)
                
                gelio_narx_sum = int(bazaviy_narx * 1000000)
                
                gelio_jami_invest = 7000000
                gelio_jami_invest_matn = f"{gelio_jami_invest:,}".replace(",", " ")
                
                gelio_oqlash_muddat = 0
                if gelio_yillik_sum > 0:
                    gelio_oqlash_muddat = round(gelio_jami_invest / gelio_yillik_sum, 1)
                
                gelio_oqlash_muddat_matn = str(gelio_oqlash_muddat).replace(".", ",")
                if gelio_oqlash_muddat_matn.endswith(",0"): gelio_oqlash_muddat_matn = gelio_oqlash_muddat_matn[:-2]

                # --- 5.3 QUYOSH FES (SOLAR) HISOBLARI ---
                price_dict = {
                    3.0: 13800000,   
                    5.0: 20800000,   
                    10.0: 39700000,  
                    15.0: 57600000,  
                    20.0: 75400000   
                }
                solar_jami_sum = price_dict.get(solar_kw, int((20800000 / 5) * solar_kw))
                solar_jami_mln = solar_jami_sum / 1000000

                solar_invertor_mln = round(solar_jami_mln * (7.0 / 20.8), 1)
                solar_metal_mln = round(solar_jami_mln * (3.5 / 20.8), 1)
                solar_kabel_mln = round(solar_jami_mln * (0.5 / 20.8), 1)
                solar_ornatish_mln = round(solar_jami_mln * (1.5 / 20.8), 1)
                solar_panel_mln = round(solar_jami_mln - (solar_invertor_mln + solar_metal_mln + solar_kabel_mln + solar_ornatish_mln), 1)

                solar_gen_kwh = int(solar_kw * 1200)
                solar_tejam_sum = solar_gen_kwh * 1000
                solar_oqlash = round(solar_jami_sum / solar_tejam_sum, 1) if solar_tejam_sum > 0 else 0

                # --- EKOLOGIK BAHOLASH (CO2) ---
                co2_kg = int(solar_gen_kwh * 0.2)
                co2_tonna = round(co2_kg / 1000, 2)

                # --- ЭНЕРГИЯ САМАРАДОРЛИК ТОИФАСИ (FES ASOSIDA) ---
                solar_spec_cons = round(solar_gen_kwh / umumiy_m, 2) if umumiy_m > 0 else 0

                toifa = "Номаълум"
                if solar_spec_cons > 0:
                    if solar_spec_cons <= 50: toifa = "A"
                    elif solar_spec_cons <= 100: toifa = "B"
                    elif solar_spec_cons <= 150: toifa = "C"
                    elif solar_spec_cons <= 200: toifa = "D"
                    elif solar_spec_cons <= 250: toifa = "E"
                    elif solar_spec_cons <= 300: toifa = "F"
                    else: toifa = "G"

                # 1. ASOSIY TEGLAR
                context.update({
                    'titul_sana': titul_sanasi_matni,
                    'audit_sanasi': audit_sanasi.strftime("%d.%m.%Y"), 
                    'xulosa_sanasi': xulosa_sanasi.strftime("%d.%m.%Y"), 
                    'lot_raqami': lot_raqami, 
                    'shartnoma_raqami': shartnoma_raqami, 
                    'manzil': manzil, 'mijoz_ismi': mijoz_ismi, 'odam_soni': odam_soni, 'qurilgan_yili': qurilgan_yili, 
                    'oxirgi_remont_yili': oxirgi_remont, 'qavat_soni': qavat_soni, 'bolimlar_soni': bolimlar_soni, 
                    
                    'umumiy_maydon': umumiy_m, 'devor_maydoni': devor_m, 'shift_maydoni': shift_m, 'pol_maydoni': pol_m,
                    'oyna_soni': oyna_soni, 'oyna_maydoni': oyna_m, 'tashqi_eshik': eshik_soni, 'eshik_maydoni': eshik_m,
                    
                    'umumiy_maydon_matn': str(umumiy_m).replace(".", ","),
                    'devor_maydoni_matn': str(devor_m).replace(".", ","),
                    'shift_maydoni_matn': str(shift_m).replace(".", ","),
                    'pol_maydoni_matn': str(pol_m).replace(".", ","),
                    'oyna_maydoni_matn': str(oyna_m).replace(".", ","),
                    'eshik_maydoni_matn': str(eshik_m).replace(".", ","),

                    'yil_1_nomi': yil_nomlari_word[0], 'yil_2_nomi': yil_nomlari_word[1], 'yil_3_nomi': yil_nomlari_word[2],
                    'audit_yili': str(audit_sanasi.year),
                    
                    'temp_1': temp_1, 'hum_1': hum_1,
                    'temp_2': temp_2, 'hum_2': hum_2,
                    'temp_3': temp_3, 'hum_3': hum_3,
                    'temp_4': temp_4, 'hum_4': hum_4,
                    'ortacha_ichki_harorat': ortacha_harorat_matn,
                    
                    'izol_devor_narx_mln': str(izol_devor_mln).replace(".", ","),
                    'izol_oyna_narx_mln': str(izol_oyna_mln).replace(".", ","),
                    'izol_shift_narx_mln': str(izol_shift_mln).replace(".", ","),
                    'izol_pol_narx_mln': str(izol_pol_mln).replace(".", ","),
                    'izol_jami_narx_mln': str(izol_jami_mln).replace(".", ","),
                    
                    'gelio_hajmi': gelio_hajmi,
                    'gelio_q_kj_matn': gelio_q_kj_matn,
                    'gelio_kunlik_kvt': gelio_kunlik_kvt_matn,
                    'gelio_kunlik_sum_matn': f"{gelio_kunlik_sum:,}".replace(",", " "),
                    'gelio_yillik_sum_matn': f"{gelio_yillik_sum:,}".replace(",", " "),
                    'gelio_min_narx': str(min_narx).replace(".", ","),
                    'gelio_max_narx': str(max_narx).replace(".", ","),
                    'gelio_narx_mln': str(bazaviy_narx).replace(".", ","),
                    'gelio_narx_sum_matn': f"{gelio_narx_sum:,}".replace(",", " "),
                    'gelio_jami_invest_matn': gelio_jami_invest_matn,
                    'gelio_oqlash_muddat': gelio_oqlash_muddat_matn,

                    'solar_kw': str(solar_kw).replace(".0", ""),
                    'solar_panel_mln': str(solar_panel_mln).replace(".", ",").replace(",0", ""),
                    'solar_invertor_mln': str(solar_invertor_mln).replace(".", ",").replace(",0", ""),
                    'solar_metal_mln': str(solar_metal_mln).replace(".", ",").replace(",0", ""),
                    'solar_kabel_mln': str(solar_kabel_mln).replace(".", ",").replace(",0", ""),
                    'solar_ornatish_mln': str(solar_ornatish_mln).replace(".", ",").replace(",0", ""),
                    'solar_jami_mln': str(solar_jami_mln).replace(".", ",").replace(",0", ""),
                    'solar_gen_kwh_matn': f"{solar_gen_kwh:,}".replace(",", " "),
                    'solar_tejam_sum_matn': f"{solar_tejam_sum:,}".replace(",", " "),
                    'solar_jami_sum_matn': f"{int(solar_jami_sum):,}".replace(",", " "),
                    'solar_oqlash_matn': str(solar_oqlash).replace(".", ",").replace(",0", ""),

                    'co2_kg_matn': f"{co2_kg:,}".replace(",", " "),
                    'co2_tonna_matn': str(co2_tonna).replace(".", ",").replace(",0", ""),
                    'solar_spec_cons': str(solar_spec_cons).replace(".", ","),
                    'energiya_toifasi': toifa
                })

                # 2. QURILMALAR HISOBLARI
                def calc_e(power, count, hours):
                    sutka = (power * count * hours) / 1000
                    return round(sutka, 3), round(sutka * 30, 2)

                l_s, l_o = calc_e(50, lampa_soni, 6.5); k_s, k_o = calc_e(2200, kond_soni, 3.5); b_s, b_o = calc_e(1500, boyler_soni, 1.8)
                d_s, d_o = calc_e(800, dazmol_soni, 0.12); m_s, m_o = calc_e(120, muzlat_soni, 8); t_s, t_o = calc_e(120, tv_soni, 5)
                p_s, p_o = calc_e(1200, pech_soni, 0.24); ki_s, ki_o = calc_e(1800, kir_soni, 0.5); n_s, n_o = calc_e(750, nasos_soni, 0.5)

                jami_qurilma_s = l_s + k_s + b_s + d_s + m_s + t_s + p_s + ki_s + n_s
                jami_qurilma_o = l_o + k_o + b_o + d_o + m_o + t_o + p_o + ki_o + n_o
                
                context.update({
                    'lampa_soni': lampa_soni, 'lampa_sutka': l_s, 'lampa_oy': l_o, 'kond_soni': kond_soni, 'kond_sutka': k_s, 'kond_oy': k_o,
                    'boyler_soni': boyler_soni, 'boyler_sutka': b_s, 'boyler_oy': b_o, 'dazmol_soni': dazmol_soni, 'dazmol_sutka': d_s, 'dazmol_oy': d_o,
                    'muzlat_soni': muzlat_soni, 'muzlat_sutka': m_s, 'muzlat_oy': m_o, 'tv_soni': tv_soni, 'tv_sutka': t_s, 'tv_oy': t_o,
                    'pech_soni': pech_soni, 'pech_sutka': p_s, 'pech_oy': p_o, 'kir_soni': kir_soni, 'kir_sutka': ki_s, 'kir_oy': ki_o,
                    'nasos_soni': nasos_soni, 'nasos_sutka': n_s, 'nasos_oy': n_o,
                    'jami_soni': lampa_soni+kond_soni+boyler_soni+dazmol_soni+muzlat_soni+tv_soni+pech_soni+kir_soni+nasos_soni,
                    'jami_sutka': round(jami_qurilma_s, 2), 'jami_oy': round(jami_qurilma_o, 2)
                })

                # 3. 3 YILLIK ISTE'MOLNI HISOBLASH
                def yil_hisobla(e_vals, g_vals, y_teg):
                    e_yil_jami, gm_yil_jami, gk_yil_jami, j_yil_jami = 0, 0, 0, 0
                    for i in range(12):
                        e_oy = e_vals[i]
                        gm_oy = g_vals[i]
                        gk_oy = round(gm_oy * 9.5, 1)
                        j_oy = round(e_oy + gk_oy, 1)

                        context[f'e_{i+1}_{y_teg}'] = e_oy
                        context[f'gm_{i+1}_{y_teg}'] = gm_oy
                        context[f'gk_{i+1}_{y_teg}'] = gk_oy
                        context[f'j_{i+1}_{y_teg}'] = j_oy

                        e_yil_jami += e_oy
                        gm_yil_jami += gm_oy
                        gk_yil_jami += gk_oy
                        j_yil_jami += j_oy

                    e_ulush = round((e_yil_jami / j_yil_jami) * 100, 1) if j_yil_jami > 0 else 0
                    g_ulush = round((gk_yil_jami / j_yil_jami) * 100, 1) if j_yil_jami > 0 else 0
                    e_summa = int(e_yil_jami * tarif_elektr)
                    g_summa = int(gm_yil_jami * tarif_gaz)
                    jami_summa = e_summa + g_summa
                    jami_summa_mln = round(jami_summa / 1000000, 1)

                    context.update({
                        f'e_yil_{y_teg}': round(e_yil_jami, 1), f'gm_yil_{y_teg}': round(gm_yil_jami, 1), 
                        f'gk_yil_{y_teg}': round(gk_yil_jami, 1), f'j_yil_{y_teg}': round(j_yil_jami, 1),
                        f'e_ulush_{y_teg}': e_ulush, f'g_ulush_{y_teg}': g_ulush,
                        f'e_summa_{y_teg}': f"{e_summa:,}".replace(",", " "), 
                        f'g_summa_{y_teg}': f"{g_summa:,}".replace(",", " "),
                        f'jami_summa_{y_teg}': f"{jami_summa:,}".replace(",", " "),
                        f'jami_summa_mln_{y_teg}': str(jami_summa_mln).replace(".", ",")
                    })
                    return e_yil_jami, gk_yil_jami, j_yil_jami

                e_y1_tot, gk_y1_tot, j_y1_tot = yil_hisobla(e_vals_y1, g_vals_y1, "y1")
                e_y2_tot, gk_y2_tot, j_y2_tot = yil_hisobla(e_vals_y2, g_vals_y2, "y2")
                e_y3_tot, gk_y3_tot, j_y3_tot = yil_hisobla(e_vals_y3, g_vals_y3, "y3")

                # --- 4. O'RTACHA KO'RSATKICHLAR VA YANGLI JADVALLAR (II va III) ---
                avg_jami_energiya = (j_y1_tot + j_y2_tot + j_y3_tot) / 3 if (j_y1_tot + j_y2_tot + j_y3_tot) > 0 else 0
                avg_spec_cons = round(avg_jami_energiya / umumiy_m, 2) if umumiy_m > 0 else 0
                
                co2_1 = (e_y1_tot * 0.5 + gk_y1_tot * 0.2) / 1000
                co2_2 = (e_y2_tot * 0.5 + gk_y2_tot * 0.2) / 1000
                co2_3 = (e_y3_tot * 0.5 + gk_y3_tot * 0.2) / 1000
                avg_co2 = round((co2_1 + co2_2 + co2_3) / 3, 1)

                sum_1 = (e_y1_tot * tarif_elektr + sum(g_vals_y1) * tarif_gaz) / 1000000
                sum_2 = (e_y2_tot * tarif_elektr + sum(g_vals_y2) * tarif_gaz) / 1000000
                sum_3 = (e_y3_tot * tarif_elektr + sum(g_vals_y3) * tarif_gaz) / 1000000
                avg_jami_summa = round((sum_1 + sum_2 + sum_3) / 3, 2)

                sav_devor = round(devor_m * 49.4, 1)
                sav_oyna = round(oyna_m * 106.3, 1)
                sav_shift = round(shift_m * 41.0, 1)
                sav_pol = round(pol_m * 20.0, 1)
                sav_gelio = round(gelio_kunlik_kvt * 365, 1)
                sav_total = round(sav_devor + sav_oyna + sav_shift + sav_pol + solar_gen_kwh + sav_gelio, 1)
                
                inv_gelio = round(gelio_jami_invest / 1000000, 1)
                inv_total = round(izol_devor_mln + izol_oyna_mln + izol_shift_mln + izol_pol_mln + solar_jami_mln + inv_gelio, 1)

                new_jami_energiya = max(avg_jami_energiya - sav_total, 0)
                new_spec_cons = round(new_jami_energiya / umumiy_m, 2) if umumiy_m > 0 else 0
                ratio = new_jami_energiya / avg_jami_energiya if avg_jami_energiya > 0 else 0
                
                new_summa = round(avg_jami_summa * ratio, 2)
                new_co2 = round(avg_co2 * ratio, 1)

                context.update({
                    'avg_spec_cons': str(avg_spec_cons).replace(".", ","),
                    'avg_co2': str(avg_co2).replace(".", ",").replace(",0", ""),
                    'sav_devor': str(sav_devor).replace(".", ","),
                    'sav_oyna': str(sav_oyna).replace(".", ","),
                    'sav_shift': str(sav_shift).replace(".", ","),
                    'sav_pol': str(sav_pol).replace(".", ","),
                    'sav_gelio': str(sav_gelio).replace(".", ","),
                    'sav_total': str(sav_total).replace(".", ","),
                    'inv_gelio': str(inv_gelio).replace(".", ",").replace(",0", ""),
                    'inv_total': str(inv_total).replace(".", ","),
                    'avg_jami_summa': str(avg_jami_summa).replace(".", ","),
                    'new_spec_cons': str(new_spec_cons).replace(".", ","),
                    'new_summa': str(new_summa).replace(".", ","),
                    'new_co2': str(new_co2).replace(".", ",").replace(",0", "")
                })

                # --- DIAGRAMMALARNI CHIZISH ---
                yillar = [str(yil_1_nomi), str(yil_2_nomi), str(yil_3_nomi)]
                sarflar_jami = [j_y1_tot, j_y2_tot, j_y3_tot]
                
                fig_bar, ax_bar = plt.subplots(figsize=(6, 4)) 
                ax_bar.bar(yillar, sarflar_jami, color='#004080') # Ранг мослаштирилди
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

                chiz_pie(e_y1_tot, gk_y1_tot, f"{yil_1_nomi} йил", 'diag_yil1_pie')
                chiz_pie(e_y2_tot, gk_y2_tot, f"{yil_2_nomi} йил", 'diag_yil2_pie')
                chiz_pie(e_y3_tot, gk_y3_tot, f"{yil_3_nomi} йил", 'diag_yil3_pie')

                # --- RASMLARNI QO'SHISH ---
                for i in range(1, 11):
                    for j in range(10): 
                        context[f'rasm_{i}_{j}'] = ''
                
                for j in range(10):
                    context[f'rasm_harorat_{j}'] = ''

                def rasmlarni_joyla(rasmlar_fayllari, asosiy_teg_nomi):
                    yuklangan_soni = 0
                    if rasmlar_fayllari:
                        for index, rasm_fayl in enumerate(rasmlar_fayllari):
                            if index < 10: 
                                yangi_teg = f"{asosiy_teg_nomi}_{index}"
                                rasm_bayt = io.BytesIO(rasm_fayl.getvalue())
                                context[yangi_teg] = InlineImage(doc, rasm_bayt, width=Mm(150))
                                yuklangan_soni += 1
                    return yuklangan_soni

                jami_rasmlar = 0
                jami_rasmlar += rasmlarni_joyla(f_rasm_1, 'rasm_1')
                jami_rasmlar += rasmlarni_joyla(f_rasm_2, 'rasm_2')
                jami_rasmlar += rasmlarni_joyla(f_rasm_3, 'rasm_3')
                jami_rasmlar += rasmlarni_joyla(f_rasm_4, 'rasm_4')
                jami_rasmlar += rasmlarni_joyla(f_rasm_5, 'rasm_5')
                jami_rasmlar += rasmlarni_joyla(f_rasm_6, 'rasm_6')
                jami_rasmlar += rasmlarni_joyla(f_rasm_7, 'rasm_7')
                jami_rasmlar += rasmlarni_joyla(f_rasm_8, 'rasm_8')
                jami_rasmlar += rasmlarni_joyla(f_rasm_9, 'rasm_9')
                jami_rasmlar += rasmlarni_joyla(f_rasm_10, 'rasm_10')
                jami_rasmlar += rasmlarni_joyla(f_rasm_harorat, 'rasm_harorat') 
                
                doc.render(context, autoescape=True)
                file_name = f"Xulosa_{mijoz_ismi.replace(' ', '_')}.docx"
                doc.save(file_name)
                
                # --- ШАРЛАР ВА ХАБАР ҚЎШИЛДИ ---
                st.balloons()
                if jami_rasmlar > 0:
                    st.success(f"✅ Ажойиб! Ҳужжат тайёр! Дастур жами {jami_rasmlar} та расмни ўқиди ва Word'га жойлади.")
                else:
                    st.success(f"✅ Ҳужжат муваффақиятли тайёрланди (расмлар юкланмади).")
                    
            except Exception as e:
                st.error(f"Хатолик: {e}. Шаблон тўғрилигини (тегларни) текширинг.")
                
    # --- ЮКЛАБ ОЛИШ ТУГМАСИ ---
    try:
        with open(file_name, "rb") as f:
            st.download_button("📥 Тайёр Word файлни юклаб олиш", f, file_name=file_name, mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    except:
        pass