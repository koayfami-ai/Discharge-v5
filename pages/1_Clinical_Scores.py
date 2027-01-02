import math
import re
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Clinical Scores & Calculators",
    page_icon="🧮",
    layout="wide",
)

st.markdown(
    """
    <style>
    .score-banner {
        background: linear-gradient(135deg, #0f766e 0%, #115e59 100%);
        color: #ffffff;
        padding: 14px 18px;
        border-radius: 12px;
        margin-bottom: 12px;
    }
    .score-banner h2 {
        margin: 0 0 4px 0;
        font-size: 1.32rem;
        color: #ffffff;
    }
    .score-banner p {
        margin: 0;
        font-size: 0.88rem;
        opacity: 0.92;
    }
    #cs-scroll-top-btn {
        position: fixed;
        right: 12px;
        bottom: 112px;
        z-index: 999999;
        background: #0f766e;
        color: #ffffff;
        border: none;
        border-radius: 999px;
        padding: 10px 14px;
        font-size: 14px;
        font-weight: 600;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25);
        cursor: pointer;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# Mobile-friendly Scroll-to-Top button (walks nested Streamlit scroll containers for iPhone Safari)
components.html(
    """
    <script>
    (function() {
        const doc = window.parent.document;
        if (!doc) return;
        const oldBtn = doc.getElementById("cs-scroll-top-btn");
        if (oldBtn) oldBtn.remove();
        const btn = doc.createElement("button");
        btn.id = "cs-scroll-top-btn";
        btn.innerText = "↑ Top";
        function scrollAllToTop(e) {
            if (e) { e.preventDefault(); e.stopPropagation(); }
            try { window.parent.scrollTo({ top: 0, behavior: "smooth" }); } catch (err) {}
            const selectors = [
                'section.main',
                '[data-testid="stAppViewContainer"]',
                '[data-testid="stMain"]',
                '.main .block-container'
            ];
            selectors.forEach(function(sel) {
                const el = doc.querySelector(sel);
                if (el) {
                    try { el.scrollTo({ top: 0, behavior: "smooth" }); } catch (err) {}
                    el.scrollTop = 0;
                }
            });
            const all = doc.querySelectorAll('div, section, main');
            for (let i = 0; i < all.length; i++) {
                if (all[i].scrollTop > 0) {
                    try { all[i].scrollTo({ top: 0, behavior: "smooth" }); } catch (err) {}
                    all[i].scrollTop = 0;
                }
            }
            const topEl = doc.querySelector('[data-testid="stMainBlockContainer"]') || doc.body;
            if (topEl && topEl.scrollIntoView) {
                try { topEl.scrollIntoView({ behavior: "smooth", block: "start" }); } catch (err) {}
            }
        }
        btn.addEventListener("click", scrollAllToTop, { passive: false });
        btn.addEventListener("touchend", scrollAllToTop, { passive: false });
        doc.body.appendChild(btn);
    })();
    </script>
    """,
    height=0,
)

# ==========================================
# AUTO-RETRIEVE HELPERS FROM MAIN APP STATE
# ==========================================
def _ss_float(key, default=0.0):
    val = st.session_state.get(key, default)
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val or "").strip()
    if not s:
        return float(default)
    m = re.search(r"(-?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else float(default)

def _ss_int(key, default=0):
    return int(round(_ss_float(key, default)))

def _ss_bool(key, default=False):
    return bool(st.session_state.get(key, default))

def _latest_lab_any(pkeys):
    if isinstance(pkeys, str):
        pkeys = [pkeys]
    for ci in range(10, 0, -1):
        for pkey in pkeys:
            rv = str(st.session_state.get(f"sel_{pkey}_d{ci}", "") or "").strip()
            if rv:
                m = re.search(r"(\d+(?:\.\d+)?)", rv)
                if m:
                    return float(m.group(1))
    return 0.0

def _latest_abg_hco3():
    for ci in range(10, 0, -1):
        rv = str(st.session_state.get(f"txt_abg_hco3_{ci}", "") or "").strip()
        if rv:
            m = re.search(r"(\d+(?:\.\d+)?)", rv)
            if m:
                return float(m.group(1))
    return _ss_float("txt_abg_hco3", 0.0)

def _get_age():
    a = _ss_int("calc_pt_age", 0)
    if a > 0:
        return a
    m = re.search(r"(\d{1,3})", str(st.session_state.get("age_sex", "") or ""))
    return int(m.group(1)) if m else 0

def _get_sex():
    g = str(st.session_state.get("_ic_auto_gender", "") or "").strip().lower()
    if g.startswith("f"):
        return "Female"
    if g.startswith("m"):
        return "Male"
    raw = str(st.session_state.get("age_sex", "") or "").lower()
    if re.search(r"\bfemale\b|\bwoman\b|/\s*f\b", raw):
        return "Female"
    return "Male"

pt_name = str(st.session_state.get("patient_name", "") or "").strip()
pt_rn = str(st.session_state.get("rn_mrn", "") or "").strip()
auto_age = _get_age()
auto_sex = _get_sex()
auto_sbp = _ss_float("num_sbp_mmHg", 0.0)
auto_dbp = _ss_float("num_dbp_mmHg", 0.0)
auto_hr = _ss_int("num_hr_bpm", 0)
auto_rr = _ss_int("num_rr_min", 0)
auto_spo2 = _ss_float("num_spo2_pct", 0.0)
auto_fio2 = _ss_float("num_fio2_pct", 21.0)
auto_temp = _ss_float("num_news2_temp", 0.0)
auto_gcs_score = _ss_int("num_gcs_score", 15)
auto_gcs_loc = str(st.session_state.get("sel_gcs_loc", "") or "")
auto_abg_ph = _ss_float("num_abg_ph", 0.0)
auto_pao2 = _ss_float("num_pao2_mmHg", 0.0)
auto_paco2 = _ss_float("num_paco2_mmHg", 0.0)
auto_hco3 = _latest_abg_hco3()
auto_map = round((auto_sbp + 2 * auto_dbp) / 3.0, 1) if (auto_sbp > 0 and auto_dbp > 0) else 0.0

auto_htn = _ss_bool("chk_c_htn")
auto_dm = _ss_bool("chk_c_dm") or _ss_bool("chk_p_acute_dm")
auto_hf = _ss_bool("chk_c_hf")
auto_cad = _ss_bool("chk_c_cad")
auto_stroke = _ss_bool("chk_p_stroke_pri") or _ss_bool("chk_s_stroke")
auto_ckd = _ss_bool("chk_c_ckd_early")
auto_copd = _ss_bool("chk_p_copd")

auto_na = _latest_lab_any(["na", "sodium"])
auto_k = _latest_lab_any(["k", "potassium"])
auto_cl = _latest_lab_any(["cl", "chloride"])
auto_cr = _latest_lab_any(["creat", "creatinine"])
auto_urea = _latest_lab_any(["urea"])
auto_alb = _latest_lab_any(["alb", "albumin"])
auto_gluc = _latest_lab_any(["gluc", "glucose", "rbs"])
auto_hb = _latest_lab_any(["hb", "hgb"])
auto_hct = _latest_lab_any(["hct"])
auto_wbc = _latest_lab_any(["wcc", "wbc"])
auto_ca = _latest_lab_any(["ca___alb_ca", "ca_alb_ca", "ca", "calcium"])
auto_ast = _latest_lab_any(["ast"])
auto_ldh = _latest_lab_any(["ldh"])

pt_line = f"{pt_name or 'No patient loaded'} | RN: {pt_rn or '—'} | Age: {auto_age if auto_age > 0 else '—'} | Sex: {auto_sex}"
st.markdown(
    f"""
    <div class="score-banner">
        <h2>🧮 Clinical Scores & Calculators</h2>
        <p>{pt_line} — auto-retrieves available values from the main Discharge Portal.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

summary_lines = []

tab_cardio, tab_cc, tab_resp, tab_neuro, tab_pharm = st.tabs([
    "❤️ Cardio",
    "🚨 Critical Care",
    "🫁 Resp",
    "🧠 Neuro",
    "💊 Pharmaco",
])

# ==========================================
# TAB 1: CARDIO
# ==========================================
with tab_cardio:
    with st.expander("CHA₂DS₂-VASc — Use: Stroke risk & anticoagulation need in atrial fibrillation", expanded=False):
        cv_c1, cv_c2 = st.columns(2)
        with cv_c1:
            cv_c = st.checkbox("C — Congestive Heart Failure / LV dysfunction (+1)", value=auto_hf, key="cs_cv_c")
            cv_h = st.checkbox("H — Hypertension (+1)", value=auto_htn, key="cs_cv_h")
            cv_a75 = st.checkbox("A₂ — Age ≥ 75 years (+2)", value=(auto_age >= 75), key="cs_cv_a75")
            cv_d = st.checkbox("D — Diabetes Mellitus (+1)", value=auto_dm, key="cs_cv_d")
        with cv_c2:
            cv_s = st.checkbox("S₂ — Stroke / TIA / Thromboembolism (+2)", value=auto_stroke, key="cs_cv_s")
            cv_v = st.checkbox("V — Vascular disease (CAD, PAD, aortic plaque) (+1)", value=auto_cad, key="cs_cv_v")
            cv_a65 = st.checkbox("A — Age 65–74 years (+1)", value=(65 <= auto_age <= 74), key="cs_cv_a65")
            cv_sc = st.checkbox("Sc — Female sex (+1)", value=(auto_sex == "Female"), key="cs_cv_sc")

        age_pts_cv = 2 if cv_a75 else (1 if cv_a65 else 0)
        cv_total = (1 if cv_c else 0) + (1 if cv_h else 0) + age_pts_cv + (1 if cv_d else 0) + (2 if cv_s else 0) + (1 if cv_v else 0) + (1 if cv_sc else 0)
        annual_stroke_map = {0: "0.2%", 1: "0.6%", 2: "2.2%", 3: "3.2%", 4: "4.8%", 5: "7.2%", 6: "9.7%", 7: "11.2%", 8: "10.8%", 9: "12.2%"}
        cv_risk_pct = annual_stroke_map.get(cv_total, ">12%")
        if (not cv_sc and cv_total >= 2) or (cv_sc and cv_total >= 3):
            cv_rec = "OAC recommended"
        elif (not cv_sc and cv_total == 1) or (cv_sc and cv_total == 2):
            cv_rec = "Consider OAC (individualise)"
        else:
            cv_rec = "Low risk — OAC generally not indicated"
        st.session_state["chads2vasc_score"] = cv_total
        st.metric("CHA₂DS₂-VASc Score", f"{cv_total} / 9", delta=f"{cv_rec} (est. {cv_risk_pct}/yr)")
        summary_lines.append(f"CHA2DS2-VASc: {cv_total}/9 ({cv_rec}, est. {cv_risk_pct}/yr)")

    with st.expander("HAS-BLED — Use: Major bleeding risk in patients on anticoagulation", expanded=False):
        hb_c1, hb_c2 = st.columns(2)
        with hb_c1:
            hb_h = st.checkbox("H — Uncontrolled HTN (SBP > 160 mmHg) (+1)", value=(auto_sbp > 160), key="cs_hb_h")
            hb_a_ren = st.checkbox("A — Abnormal Renal (dialysis, transplant, Cr > 200 µmol/L) (+1)", value=(auto_ckd or auto_cr > 200), key="cs_hb_aren")
            hb_a_liv = st.checkbox("A — Abnormal Liver (cirrhosis or Bil > 2x & AST/ALT/ALP > 3x) (+1)", value=False, key="cs_hb_aliv")
            hb_s = st.checkbox("S — Stroke history (+1)", value=auto_stroke, key="cs_hb_s")
        with hb_c2:
            hb_b = st.checkbox("B — Prior major bleeding or predisposition (+1)", value=False, key="cs_hb_b")
            hb_l = st.checkbox("L — Labile INR (TTR < 60% on warfarin) (+1)", value=False, key="cs_hb_l")
            hb_e = st.checkbox("E — Elderly (Age > 65 years) (+1)", value=(auto_age > 65), key="cs_hb_e")
            hb_d_med = st.checkbox("D — Antiplatelets / NSAIDs (+1)", value=False, key="cs_hb_dmed")
            hb_d_alc = st.checkbox("D — Excess alcohol (≥ 8 drinks/week) (+1)", value=False, key="cs_hb_dalc")
        hb_total = sum([hb_h, hb_a_ren, hb_a_liv, hb_s, hb_b, hb_l, hb_e, hb_d_med, hb_d_alc])
        hb_band = "Low risk (~1.0%/yr)" if hb_total <= 1 else ("Moderate risk (~1.9%/yr)" if hb_total == 2 else "High risk (≥3.7%/yr) — address modifiable factors; not alone a reason to withhold OAC")
        st.session_state["hasbled_score"] = hb_total
        st.metric("HAS-BLED Score", f"{hb_total} / 9", delta="High Risk" if hb_total >= 3 else ("Moderate" if hb_total == 2 else "Low"))
        st.caption(hb_band)
        summary_lines.append(f"HAS-BLED: {hb_total}/9 ({'High' if hb_total >= 3 else ('Moderate' if hb_total == 2 else 'Low')} risk)")

    with st.expander("ASCVD (10-Year PCE) — Use: Primary prevention 10-year cardiovascular event risk (ages 40–79)", expanded=False):
        as_c1, as_c2 = st.columns(2)
        with as_c1:
            as_age = int(st.number_input("Age (40–79 years)", min_value=20, max_value=100, value=max(40, min(79, auto_age if auto_age >= 40 else 55)), step=1, key="cs_as_age"))
            as_sex = st.selectbox("Sex", ["Male", "Female"], index=(1 if auto_sex == "Female" else 0), key="cs_as_sex")
            as_race = st.selectbox("Race / PCE Equation", ["White / Other (Asian incl.)", "African American"], key="cs_as_race")
            as_unit = st.radio("Cholesterol unit", ["mmol/L (Malaysia)", "mg/dL"], horizontal=True, key="cs_as_unit")
        with as_c2:
            if "mmol" in as_unit:
                as_tc = float(st.number_input("Total Cholesterol (mmol/L)", min_value=1.0, max_value=20.0, value=5.2, step=0.1, key="cs_as_tc_mmol")) * 38.67
                as_hdl = float(st.number_input("HDL Cholesterol (mmol/L)", min_value=0.2, max_value=5.0, value=1.2, step=0.1, key="cs_as_hdl_mmol")) * 38.67
            else:
                as_tc = float(st.number_input("Total Cholesterol (mg/dL)", min_value=50.0, max_value=500.0, value=200.0, step=1.0, key="cs_as_tc_mg"))
                as_hdl = float(st.number_input("HDL Cholesterol (mg/dL)", min_value=10.0, max_value=150.0, value=46.0, step=1.0, key="cs_as_hdl_mg"))
            as_sbp = float(st.number_input("Systolic BP (mmHg)", min_value=70.0, max_value=250.0, value=max(70.0, min(250.0, auto_sbp if auto_sbp > 0 else 130.0)), step=1.0, key="cs_as_sbp"))
            as_tx_htn = st.checkbox("On antihypertensive treatment", value=auto_htn, key="cs_as_tx_htn")
            as_dm = st.checkbox("Diabetes Mellitus", value=auto_dm, key="cs_as_dm")
            as_smk = st.checkbox("Current smoker", value=False, key="cs_as_smk")

        if 40 <= as_age <= 79 and as_tc > 0 and as_hdl > 0 and as_sbp > 0:
            ln_age, ln_tc, ln_hdl, ln_sbp = math.log(as_age), math.log(as_tc), math.log(as_hdl), math.log(as_sbp)
            is_aa = as_race.startswith("African")
            if as_sex == "Female" and not is_aa:
                val = -29.799 * ln_age + 4.884 * (ln_age ** 2) + 13.540 * ln_tc - 3.114 * ln_age * ln_tc - 13.578 * ln_hdl + 3.149 * ln_age * ln_hdl + (2.019 if as_tx_htn else 1.957) * ln_sbp + ((7.574 - 1.665 * ln_age) if as_smk else 0.0) + (0.661 if as_dm else 0.0)
                s0, mean_val = 0.9665, -29.18
            elif as_sex == "Female" and is_aa:
                val = 17.114 * ln_age + 0.940 * ln_tc - 18.920 * ln_hdl + 4.475 * ln_age * ln_hdl + ((29.291 - 6.432 * ln_age) if as_tx_htn else (27.820 - 6.087 * ln_age)) * ln_sbp + (0.691 if as_smk else 0.0) + (0.874 if as_dm else 0.0)
                s0, mean_val = 0.9533, 86.61
            elif as_sex == "Male" and not is_aa:
                val = 12.344 * ln_age + 11.853 * ln_tc - 2.664 * ln_age * ln_tc - 7.990 * ln_hdl + 1.769 * ln_age * ln_hdl + (1.797 if as_tx_htn else 1.764) * ln_sbp + ((7.837 - 1.795 * ln_age) if as_smk else 0.0) + (0.658 if as_dm else 0.0)
                s0, mean_val = 0.9144, 61.18
            else:
                val = 2.469 * ln_age + 0.302 * ln_tc - 0.307 * ln_hdl + (1.916 if as_tx_htn else 1.809) * ln_sbp + (0.549 if as_smk else 0.0) + (0.645 if as_dm else 0.0)
                s0, mean_val = 0.8954, 19.54
            ascvd_pct = max(0.0, min(100.0, (1.0 - (s0 ** math.exp(val - mean_val))) * 100.0))
            as_cat = "Low (<5%)" if ascvd_pct < 5.0 else ("Borderline (5–7.4%)" if ascvd_pct < 7.5 else ("Intermediate (7.5–19.9%)" if ascvd_pct < 20.0 else "High (≥20%)"))
            st.session_state["ascvd_10yr"] = round(ascvd_pct, 1)
            st.metric("10-Year ASCVD Risk", f"{ascvd_pct:.1f}%", delta=as_cat)
            summary_lines.append(f"ASCVD 10-yr: {ascvd_pct:.1f}% ({as_cat})")
        else:
            st.info("ASCVD Pooled Cohort Equations apply to ages 40–79 years.")

    with st.expander("RCRI (Lee Index) — Use: Perioperative major cardiac event risk for non-cardiac surgery", expanded=False):
        rc1, rc2 = st.columns(2)
        with rc1:
            rc_surg = st.checkbox("High-risk surgery (intraperitoneal / intrathoracic / suprainguinal vascular) (+1)", key="cs_rc_surg")
            rc_ihd = st.checkbox("History of ischemic heart disease (+1)", value=auto_cad, key="cs_rc_ihd")
            rc_hf = st.checkbox("History of congestive heart failure (+1)", value=auto_hf, key="cs_rc_hf")
        with rc2:
            rc_cvd = st.checkbox("History of cerebrovascular disease (stroke/TIA) (+1)", value=auto_stroke, key="cs_rc_cvd")
            rc_dm_ins = st.checkbox("Pre-operative insulin therapy for DM (+1)", value=False, key="cs_rc_dmins")
            rc_cr = st.checkbox("Pre-operative Creatinine > 177 µmol/L (2.0 mg/dL) (+1)", value=(auto_cr > 177), key="cs_rc_cr")
        rc_total = sum([rc_surg, rc_ihd, rc_hf, rc_cvd, rc_dm_ins, rc_cr])
        rc_risk_map = {0: "~3.9% MACE (Class I)", 1: "~6.0% MACE (Class II)", 2: "~10.1% MACE (Class III)"}
        rc_risk = rc_risk_map.get(rc_total, "~15% MACE (Class IV)")
        st.session_state["rcri_score"] = rc_total
        st.metric("RCRI (Lee) Score", f"{rc_total} / 6", delta=rc_risk)
        summary_lines.append(f"RCRI (Lee): {rc_total}/6 ({rc_risk})")

    with st.expander("PRECISE-DAPT — Use: Bleeding risk to decide short (3–6m) vs standard/long (12–24m) DAPT post-PCI", expanded=False):
        pd_c1, pd_c2 = st.columns(2)
        with pd_c1:
            pd_hb = float(st.number_input("Baseline Haemoglobin (g/dL)", min_value=5.0, max_value=20.0, value=max(5.0, min(20.0, auto_hb if auto_hb > 0 else 13.5)), step=0.1, key="cs_pd_hb"))
            pd_wbc = float(st.number_input("WBC (×10⁹/L)", min_value=1.0, max_value=40.0, value=max(1.0, min(40.0, auto_wbc if auto_wbc > 0 else 8.0)), step=0.5, key="cs_pd_wbc"))
            pd_age = int(st.number_input("Age (years)", min_value=18, max_value=110, value=max(18, min(110, auto_age if auto_age >= 18 else 60)), step=1, key="cs_pd_age"))
        with pd_c2:
            pd_crcl = float(st.number_input("Creatinine Clearance (mL/min)", min_value=5.0, max_value=160.0, value=80.0, step=1.0, key="cs_pd_crcl"))
            pd_bleed = st.checkbox("Prior spontaneous bleeding (+26)", value=False, key="cs_pd_bleed")

        # Standard PRECISE-DAPT 5-item nomogram approximation
        pd_pts = (
            max(0.0, (12.0 - pd_hb) * 6.0)
            + max(0.0, (min(pd_wbc, 20.0) - 5.0) * 1.2)
            + max(0.0, (pd_age - 50.0) * 0.65)
            + max(0.0, (100.0 - min(pd_crcl, 100.0)) * 0.25)
            + (26.0 if pd_bleed else 0.0)
        )
        pd_score = int(round(min(100.0, pd_pts)))
        if pd_score >= 25:
            pd_rec = "High bleeding risk (≥25) — favour short DAPT (3–6 mo)"
        elif pd_score >= 18:
            pd_rec = "Moderate bleeding risk (18–24)"
        else:
            pd_rec = "Low/Very Low bleeding risk (<18) — standard/long DAPT acceptable"
        st.session_state["precise_dapt_score"] = pd_score
        st.metric("PRECISE-DAPT (approx.)", f"{pd_score}", delta="High Risk (≥25)" if pd_score >= 25 else "Lower Risk (<25)")
        st.caption(f"{pd_rec}. (Nomogram estimate; cross-check official tool for borderline scores 22–27.)")
        summary_lines.append(f"PRECISE-DAPT (approx): {pd_score} ({'High ≥25' if pd_score >= 25 else '<25'})")

# ==========================================
# TAB 2: CRITICAL CARE
# ==========================================
with tab_cc:
    with st.expander("APACHE II — Use: ICU illness severity & estimated hospital mortality", expanded=False):
        ap_c1, ap_c2, ap_c3 = st.columns(3)
        with ap_c1:
            ap_age = int(st.number_input("Age (years)", min_value=0, max_value=125, value=max(0, min(125, auto_age)), step=1, key="cs_ap2_age"))
            ap_temp = float(st.number_input("Temp (°C)", min_value=0.0, max_value=45.0, value=max(0.0, min(45.0, auto_temp)), step=0.1, key="cs_ap2_temp"))
            ap_map = float(st.number_input("MAP (mmHg)", min_value=0.0, max_value=250.0, value=max(0.0, min(250.0, auto_map)), step=1.0, key="cs_ap2_map"))
            ap_hr = int(st.number_input("HR (bpm)", min_value=0, max_value=300, value=max(0, min(300, auto_hr)), step=1, key="cs_ap2_hr"))
            ap_rr = int(st.number_input("RR (/min)", min_value=0, max_value=80, value=max(0, min(80, auto_rr)), step=1, key="cs_ap2_rr"))
        with ap_c2:
            ap_ph = float(st.number_input("Arterial pH", min_value=0.0, max_value=8.0, value=max(0.0, min(8.0, auto_abg_ph)), step=0.01, format="%.2f", key="cs_ap2_ph"))
            ap_fio2 = float(st.number_input("FiO2 (%)", min_value=0.0, max_value=100.0, value=max(0.0, min(100.0, auto_fio2)), step=1.0, key="cs_ap2_fio2"))
            ap_pao2 = float(st.number_input("PaO2 (mmHg)", min_value=0.0, max_value=600.0, value=max(0.0, min(600.0, auto_pao2)), step=1.0, key="cs_ap2_pao2"))
            ap_paco2 = float(st.number_input("PaCO2 (mmHg)", min_value=0.0, max_value=200.0, value=max(0.0, min(200.0, auto_paco2)), step=1.0, key="cs_ap2_paco2"))
            ap_gcs_hint = " (Intubated — E+M)" if auto_gcs_loc == "Intubated" else ""
            ap_gcs = int(st.number_input(f"GCS (3–15){ap_gcs_hint}", min_value=3, max_value=15, value=max(3, min(15, auto_gcs_score if auto_gcs_score > 0 else 15)), step=1, key="cs_ap2_gcs"))
        with ap_c3:
            ap_na = float(st.number_input("Na (mmol/L)", min_value=0.0, max_value=220.0, value=min(220.0, auto_na), step=1.0, key="cs_ap2_na"))
            ap_k = float(st.number_input("K (mmol/L)", min_value=0.0, max_value=12.0, value=min(12.0, auto_k), step=0.1, key="cs_ap2_k"))
            ap_cr = float(st.number_input("Creatinine (µmol/L)", min_value=0.0, max_value=2000.0, value=min(2000.0, auto_cr), step=5.0, key="cs_ap2_cr"))
            ap_aki = st.checkbox("Acute Renal Failure (doubles Cr pts)", value=False, key="cs_ap2_aki")
            ap_hct = float(st.number_input("Hct (%)", min_value=0.0, max_value=80.0, value=min(80.0, auto_hct), step=0.5, key="cs_ap2_hct"))
            ap_wbc = float(st.number_input("WBC (×10⁹/L)", min_value=0.0, max_value=200.0, value=min(200.0, auto_wbc), step=0.5, key="cs_ap2_wbc"))
        ap_chron_lbl = st.selectbox("Chronic Health Points", ["0 — None", "2 — Elective post-op", "5 — Non-operative / Emergency post-op"], key="cs_ap2_chron")
        ap_chron_pts = int(ap_chron_lbl.split(" ")[0])

        def _s_temp(v): return 0 if v <= 0 else (4 if (v >= 41 or v <= 29.9) else (3 if (39 <= v <= 40.9 or 30 <= v <= 31.9) else (2 if 32 <= v <= 33.9 else (1 if (38.5 <= v <= 38.9 or 34 <= v <= 35.9) else 0))))
        def _s_map(v): return 0 if v <= 0 else (4 if (v >= 160 or v <= 49) else (3 if 130 <= v <= 159 else (2 if (110 <= v <= 129 or 50 <= v <= 69) else 0)))
        def _s_hr(v): return 0 if v <= 0 else (4 if (v >= 180 or v <= 39) else (3 if (140 <= v <= 179 or 40 <= v <= 54) else (2 if (110 <= v <= 139 or 55 <= v <= 69) else 0)))
        def _s_rr(v): return 0 if v <= 0 else (4 if (v >= 50 or v <= 5) else (3 if 35 <= v <= 49 else (2 if 6 <= v <= 9 else (1 if (25 <= v <= 34 or 10 <= v <= 11) else 0))))
        def _s_oxy(f, po, pc):
            if po <= 0: return 0
            if f >= 50:
                aa = ((f / 100.0) * 713.0) - (pc / 0.8) - po
                return 4 if aa >= 500 else (3 if aa >= 350 else (2 if aa >= 200 else 0))
            return 4 if po < 55 else (3 if po <= 60 else (1 if po <= 70 else 0))
        def _s_ph(v): return 0 if v <= 0 else (4 if (v >= 7.7 or v < 7.15) else (3 if (7.6 <= v <= 7.69 or 7.15 <= v <= 7.24) else (2 if 7.25 <= v <= 7.32 else (1 if 7.5 <= v <= 7.59 else 0))))
        def _s_na(v): return 0 if v <= 0 else (4 if (v >= 180 or v <= 110) else (3 if (160 <= v <= 179 or 111 <= v <= 119) else (2 if (155 <= v <= 159 or 120 <= v <= 129) else (1 if 150 <= v <= 154 else 0))))
        def _s_k(v): return 0 if v <= 0 else (4 if (v >= 7.0 or v < 2.5) else (3 if 6.0 <= v <= 6.9 else (2 if 2.5 <= v <= 2.9 else (1 if (5.5 <= v <= 5.9 or 3.0 <= v <= 3.4) else 0))))
        def _s_cr(u, aki):
            if u <= 0: return 0
            mg = u / 88.4
            p = 4 if mg >= 3.5 else (3 if mg >= 2.0 else (2 if (mg >= 1.5 or mg < 0.6) else 0))
            return p * 2 if aki else p
        def _s_hct(v): return 0 if v <= 0 else (4 if (v >= 60 or v < 20) else (2 if (50 <= v <= 59.9 or 20 <= v <= 29.9) else (1 if 46 <= v <= 49.9 else 0)))
        def _s_wbc(v): return 0 if v <= 0 else (4 if (v >= 40 or v < 1) else (2 if (20 <= v <= 39.9 or 1 <= v <= 2.9) else (1 if 15 <= v <= 19.9 else 0)))

        ap_age_pts = 0 if ap_age <= 44 else (2 if ap_age <= 54 else (3 if ap_age <= 64 else (5 if ap_age <= 74 else 6)))
        ap_aps = _s_temp(ap_temp) + _s_map(ap_map) + _s_hr(ap_hr) + _s_rr(ap_rr) + _s_oxy(ap_fio2, ap_pao2, ap_paco2) + _s_ph(ap_ph) + _s_na(ap_na) + _s_k(ap_k) + _s_cr(ap_cr, ap_aki) + _s_hct(ap_hct) + _s_wbc(ap_wbc) + (15 - ap_gcs)
        ap_total = ap_aps + ap_age_pts + ap_chron_pts
        ap_mort = "~4%" if ap_total <= 4 else ("~8%" if ap_total <= 9 else ("~15%" if ap_total <= 14 else ("~25%" if ap_total <= 19 else ("~40%" if ap_total <= 24 else ("~55%" if ap_total <= 29 else ("~73%" if ap_total <= 34 else "~85%"))))))
        st.session_state["apache2_score"] = ap_total
        st.metric("APACHE II Score", f"{ap_total} / 71", delta=f"Est. non-op mortality: {ap_mort}")
        summary_lines.append(f"APACHE II: {ap_total}/71 (est. {ap_mort} non-op)")

    with st.expander("RASS Score — Use: Measure agitation vs sedation depth in ICU/intubated patients", expanded=False):
        rass_opts = [
            "+4 — Combative (overtly combative, immediate danger to staff)",
            "+3 — Very agitated (pulls/removes tubes or catheters, aggressive)",
            "+2 — Agitated (frequent non-purposeful movement, fights ventilator)",
            "+1 — Restless (anxious/apprehensive, movements not aggressive)",
            "0 — Alert and calm",
            "-1 — Drowsy (sustained awakening to voice, eye contact ≥10 s)",
            "-2 — Light sedation (briefly awakens to voice, eye contact <10 s)",
            "-3 — Moderate sedation (movement/eye opening to voice, no eye contact)",
            "-4 — Deep sedation (no response to voice; movement to physical stimulation)",
            "-5 — Unarousable (no response to voice or physical stimulation)",
        ]
        rass_sel = st.selectbox("Select RASS Level", rass_opts, index=4, key="cs_rass")
        rass_val = rass_sel.split(" ")[0]
        st.metric("RASS", rass_val, delta="Target usually 0 to -2" if rass_val in ("0", "-1", "-2") else "Outside light sedation target")
        summary_lines.append(f"RASS: {rass_val}")

    with st.expander("Anion Gap & Delta Ratio — Use: Classify metabolic acidosis & detect mixed acid-base disorders", expanded=False):
        ag1, ag2, ag3, ag4 = st.columns(4)
        with ag1: ag_na = float(st.number_input("Na (mmol/L)", value=auto_na if auto_na > 0 else 140.0, step=1.0, key="cs_ag_na"))
        with ag2: ag_cl = float(st.number_input("Cl (mmol/L)", value=auto_cl if auto_cl > 0 else 104.0, step=1.0, key="cs_ag_cl"))
        with ag3: ag_hco3 = float(st.number_input("HCO₃ (mmol/L)", value=auto_hco3 if auto_hco3 > 0 else 24.0, step=0.5, key="cs_ag_hco3"))
        with ag4: ag_alb = float(st.number_input("Albumin (g/L)", value=auto_alb if auto_alb > 0 else 40.0, step=1.0, key="cs_ag_alb"))
        ag_raw = ag_na - (ag_cl + ag_hco3)
        ag_corr = ag_raw + 0.25 * (40.0 - ag_alb)
        delta_gap = ag_corr - 12.0
        delta_ratio = (delta_gap / (24.0 - ag_hco3)) if (24.0 - ag_hco3) != 0 else 0.0
        if ag_corr <= 12:
            dr_interp = "Normal Anion Gap (consider NAGMA if HCO₃ low)"
        elif delta_ratio < 0.4:
            dr_interp = "Pure NAGMA"
        elif delta_ratio < 1.0:
            dr_interp = "Concurrent HAGMA + NAGMA"
        elif delta_ratio <= 2.0:
            dr_interp = "Pure HAGMA (lactic / keto / uremic / toxic)"
        else:
            dr_interp = "HAGMA + concurrent Metabolic Alkalosis (or chronic resp acidosis)"
        mc1, mc2, mc3 = st.columns(3)
        mc1.metric("Anion Gap (raw)", f"{ag_raw:.1f}")
        mc2.metric("Albumin-Corr AG", f"{ag_corr:.1f}", delta="High (>12)" if ag_corr > 12 else "Normal")
        mc3.metric("Delta Ratio (ΔAG/ΔHCO₃)", f"{delta_ratio:.2f}" if ag_hco3 < 24 else "N/A")
        st.caption(f"Interpretation: **{dr_interp}** | Delta Gap: `{delta_gap:+.1f}`")
        summary_lines.append(f"AG: {ag_raw:.1f} (corr {ag_corr:.1f}), ΔRatio: {delta_ratio:.2f} — {dr_interp}")

    with st.expander("Winter's Formula — Use: Check if respiratory compensation in metabolic acidosis is appropriate", expanded=False):
        wf1, wf2 = st.columns(2)
        with wf1: wf_hco3 = float(st.number_input("HCO₃ (mmol/L)", value=auto_hco3 if auto_hco3 > 0 else 15.0, step=0.5, key="cs_wf_hco3"))
        with wf2: wf_paco2 = float(st.number_input("Measured PaCO₂ (mmHg)", value=auto_paco2 if auto_paco2 > 0 else 30.0, step=1.0, key="cs_wf_paco2"))
        exp_mid = 1.5 * wf_hco3 + 8.0
        exp_lo, exp_hi = exp_mid - 2.0, exp_mid + 2.0
        if wf_paco2 < exp_lo: wf_interp = "Concomitant Respiratory Alkalosis"
        elif wf_paco2 > exp_hi: wf_interp = "Concomitant Respiratory Acidosis (inadequate compensation)"
        else: wf_interp = "Appropriate respiratory compensation"
        st.metric("Expected PaCO₂", f"{exp_lo:.1f} – {exp_hi:.1f} mmHg", delta=wf_interp)
        summary_lines.append(f"Winter's exp PaCO2: {exp_lo:.1f}-{exp_hi:.1f} mmHg ({wf_interp})")

    with st.expander("Serum Osmolality & Osmolar Gap — Use: Screen toxic alcohols, hyperosmolar state, or hyponatremia", expanded=False):
        os1, os2, os3, os4 = st.columns(4)
        with os1: os_na = float(st.number_input("Na (mmol/L)", value=auto_na if auto_na > 0 else 140.0, step=1.0, key="cs_os_na"))
        with os2: os_glu = float(st.number_input("Glucose (mmol/L)", value=auto_gluc if auto_gluc > 0 else 5.5, step=0.1, key="cs_os_glu"))
        with os3: os_urea = float(st.number_input("Urea (mmol/L)", value=auto_urea if auto_urea > 0 else 5.0, step=0.5, key="cs_os_urea"))
        with os4: os_meas = float(st.number_input("Measured Osm (mOsm/kg)", value=0.0, step=1.0, key="cs_os_meas"))
        os_calc = 2.0 * os_na + os_glu + os_urea
        os_gap = (os_meas - os_calc) if os_meas > 0 else None
        st.metric("Calculated Serum Osm", f"{os_calc:.1f} mOsm/kg", delta=(f"Osmolar Gap: {os_gap:+.1f}" if os_gap is not None else "Normal 275–295"))
        if os_gap is not None and os_gap > 10:
            st.warning("Osmolar Gap > 10 — consider methanol, ethylene glycol, isopropanol, ethanol, mannitol, or severe ketoacidosis.")
        summary_lines.append(f"Calc Osm: {os_calc:.1f} mOsm/kg" + (f" (Gap {os_gap:+.1f})" if os_gap is not None else ""))

    with st.expander("Electrolytes Correction (Sodium Deficit, Adrogué-Madias & TTKG) — Use: Safe Na correction & K wasting workup", expanded=False):
        st.markdown("#### Sodium Deficit / Hyponatremia & Hypernatremia Correction")
        el1, el2, el3, el4 = st.columns(4)
        with el1: el_wt = float(st.number_input("Weight (kg)", min_value=20.0, max_value=250.0, value=65.0, step=1.0, key="cs_el_wt"))
        with el2: el_tbw_cat = st.selectbox("TBW Factor", ["0.6 — Adult Male", "0.5 — Adult Female / Elderly Male", "0.45 — Elderly Female"], index=(1 if auto_sex == "Female" else 0), key="cs_el_tbw")
        with el3: el_na = float(st.number_input("Current Na (mmol/L)", value=auto_na if auto_na > 0 else 125.0, step=1.0, key="cs_el_na"))
        with el4: el_tgt = float(st.number_input("Target Na (mmol/L)", value=135.0, step=1.0, key="cs_el_tgt"))
        tbw = el_wt * float(el_tbw_cat.split(" ")[0])
        if el_na < el_tgt:
            na_def = tbw * (el_tgt - el_na)
            fluid_lbl = st.selectbox("Infusate for Adrogué-Madias", ["0.9% NaCl (154 mEq/L)", "3% NaCl (513 mEq/L)", "Hartmann's / RL (130 mEq/L)", "0.45% NaCl (77 mEq/L)", "D5W (0 mEq/L)"], key="cs_el_fl")
            fl_na = int(re.search(r"\((\d+)", fluid_lbl).group(1))
            d_na_per_l = (fl_na - el_na) / (tbw + 1.0)
            st.metric("Total Sodium Deficit", f"{na_def:.0f} mmol", delta=f"ΔNa ≈ {d_na_per_l:+.2f} mmol/L per 1 L {fluid_lbl.split(' (')[0]}")
            st.caption("Chronic hyponatremia safety cap: **≤ 6–8 mmol/L per 24 h** (avoid ODS). TBW = " + f"{tbw:.1f} L.")
            summary_lines.append(f"Na deficit: {na_def:.0f} mmol (ΔNa {d_na_per_l:+.2f}/L {fluid_lbl.split(' (')[0]})")
        elif el_na > el_tgt:
            fwd = tbw * ((el_na / el_tgt) - 1.0)
            st.metric("Free Water Deficit (Hypernatremia)", f"{fwd:.2f} L", delta=f"TBW = {tbw:.1f} L")
            st.caption("Chronic hypernatremia safety cap: **≤ 10 mmol/L per 24 h** (replace half over 24 h, remainder over 48–72 h).")
            summary_lines.append(f"Free water deficit: {fwd:.2f} L")
        else:
            st.info("Current Na equals Target Na.")

        st.markdown("#### TTKG (Transtubular Potassium Gradient)")
        tk1, tk2, tk3, tk4 = st.columns(4)
        with tk1: tk_uk = float(st.number_input("Urine K (mmol/L)", min_value=0.0, value=20.0, step=1.0, key="cs_tk_uk"))
        with tk2: tk_sk = float(st.number_input("Serum K (mmol/L)", min_value=0.1, value=auto_k if auto_k > 0 else 3.0, step=0.1, key="cs_tk_sk"))
        with tk3: tk_uo = float(st.number_input("Urine Osm (mOsm/kg)", min_value=1.0, value=450.0, step=10.0, key="cs_tk_uo"))
        with tk4: tk_so = float(st.number_input("Serum Osm (mOsm/kg)", min_value=1.0, value=285.0, step=5.0, key="cs_tk_so"))
        ttkg = (tk_uk / tk_sk) / (tk_uo / tk_so)
        tk_note = "Hypokalemia + TTKG >4 suggests renal K wasting; Hyperkalemia + TTKG <7 suggests hypoaldosteronism."
        st.metric("TTKG", f"{ttkg:.2f}", delta="Valid only if U_Osm > S_Osm & U_Na > 25")
        st.caption(tk_note)
        summary_lines.append(f"TTKG: {ttkg:.2f}")

    with st.expander("Burch-Wartofsky Point Scale (BWPS) — Use: Diagnose thyroid storm in thyrotoxicosis", expanded=False):
        bw1, bw2 = st.columns(2)
        with bw1:
            bw_t = int(st.selectbox("Temperature (°C)", ["0 — <37.2", "5 — 37.2–37.7", "10 — 37.8–38.2", "15 — 38.3–38.8", "20 — 38.9–39.4", "25 — 39.5–39.9", "30 — ≥40.0"], key="cs_bw_t").split(" ")[0])
            bw_cns = int(st.selectbox("CNS Effects", ["0 — Absent", "10 — Mild (agitation)", "20 — Moderate (delirium/psychosis/extreme lethargy)", "30 — Severe (seizure/coma)"], key="cs_bw_cns").split(" ")[0])
            bw_gi = int(st.selectbox("GI-Hepatic Dysfunction", ["0 — Absent", "10 — Moderate (diarrhea/N/V/abd pain)", "20 — Severe (unexplained jaundice)"], key="cs_bw_gi").split(" ")[0])
        with bw2:
            bw_hr = int(st.selectbox("Heart Rate (bpm)", ["0 — <99", "5 — 99–109", "10 — 110–119", "15 — 120–129", "20 — 130–139", "25 — ≥140"], key="cs_bw_hr").split(" ")[0])
            bw_hf = int(st.selectbox("Heart Failure", ["0 — Absent", "5 — Mild (pedal edema)", "10 — Moderate (bibasal rales)", "15 — Severe (pulmonary edema)"], key="cs_bw_hf").split(" ")[0])
            bw_af = 10 if st.checkbox("Atrial Fibrillation (+10)", key="cs_bw_af") else 0
            bw_prec = 10 if st.checkbox("Precipitant Event (+10)", key="cs_bw_prec") else 0
        bw_total = bw_t + bw_cns + bw_gi + bw_hr + bw_hf + bw_af + bw_prec
        bw_band = "Unlikely (<25)" if bw_total < 25 else ("Impending Thyroid Storm (25–44)" if bw_total < 45 else "Highly Suggestive of Thyroid Storm (≥45)")
        st.metric("BWPS Score", f"{bw_total}", delta=bw_band)
        summary_lines.append(f"BWPS: {bw_total} ({bw_band})")

    with st.expander("Ranson's Criteria — Use: Severity & mortality prediction in acute pancreatitis", expanded=False):
        ra1, ra2 = st.columns(2)
        with ra1:
            st.markdown("**On Admission (5 criteria)**")
            r_age = st.checkbox("Age > 55 years", value=(auto_age > 55), key="cs_ra_age")
            r_wbc = st.checkbox("WBC > 16 ×10⁹/L", value=(auto_wbc > 16), key="cs_ra_wbc")
            r_glu = st.checkbox("Glucose > 11.1 mmol/L (200 mg/dL)", value=(auto_gluc > 11.1), key="cs_ra_glu")
            r_ast = st.checkbox("AST > 250 U/L", value=(auto_ast > 250), key="cs_ra_ast")
            r_ldh = st.checkbox("LDH > 350 U/L", value=(auto_ldh > 350), key="cs_ra_ldh")
        with ra2:
            st.markdown("**At 48 Hours (6 criteria)**")
            r_hct = st.checkbox("Hct drop > 10%", key="cs_ra_hct")
            r_bun = st.checkbox("BUN rise > 1.8 mmol/L (Urea rise > 3.6)", key="cs_ra_bun")
            r_ca = st.checkbox("Serum Ca < 2.0 mmol/L (8 mg/dL)", value=(0 < auto_ca < 2.0), key="cs_ra_ca")
            r_pao2 = st.checkbox("PaO₂ < 60 mmHg", value=(0 < auto_pao2 < 60), key="cs_ra_pao2")
            r_bd = st.checkbox("Base deficit > 4 mEq/L", key="cs_ra_bd")
            r_fl = st.checkbox("Estimated fluid sequestration > 6 L", key="cs_ra_fl")
        ra_total = sum([r_age, r_wbc, r_glu, r_ast, r_ldh, r_hct, r_bun, r_ca, r_pao2, r_bd, r_fl])
        ra_mort = "~1%" if ra_total <= 2 else ("~15%" if ra_total <= 4 else ("~40%" if ra_total <= 6 else "~100%"))
        st.metric("Ranson's Score", f"{ra_total} / 11", delta=f"Est. mortality: {ra_mort}")
        summary_lines.append(f"Ranson's: {ra_total}/11 (est. mort {ra_mort})")

# ==========================================
# TAB 3: RESP
# ==========================================
with tab_resp:
    with st.expander("PERC Rule — Use: Rule out PE in low pre-test probability (<15%) patients", expanded=False):
        pc1, pc2 = st.columns(2)
        with pc1:
            pe_age = st.checkbox("Age ≥ 50 years", value=(auto_age >= 50), key="cs_perc_age")
            pe_hr = st.checkbox("HR ≥ 100 bpm", value=(auto_hr >= 100), key="cs_perc_hr")
            pe_spo2 = st.checkbox("SpO₂ < 95% on room air", value=(0 < auto_spo2 < 95), key="cs_perc_spo2")
            pe_leg = st.checkbox("Unilateral leg swelling", value=False, key="cs_perc_leg")
        with pc2:
            pe_hemo = st.checkbox("Hemoptysis", value=False, key="cs_perc_hemo")
            pe_surg = st.checkbox("Recent surgery / trauma (≤ 4 weeks)", value=False, key="cs_perc_surg")
            pe_vte = st.checkbox("Prior PE or DVT", value=False, key="cs_perc_vte")
            pe_est = st.checkbox("Hormone / estrogen use", value=False, key="cs_perc_est")
        perc_pos = sum([pe_age, pe_hr, pe_spo2, pe_leg, pe_hemo, pe_surg, pe_vte, pe_est])
        perc_lbl = "PERC Negative (0/8)" if perc_pos == 0 else f"PERC Positive ({perc_pos}/8)"
        st.session_state["perc_result"] = perc_lbl
        st.metric("PERC Result", perc_lbl, delta="Rule-out OK" if perc_pos == 0 else "D-dimer / CTPA")
        summary_lines.append(f"PERC: {perc_lbl}")

    with st.expander("PESI & sPESI — Use: 30-day mortality risk stratification in acute PE", expanded=False):
        ps_c1, ps_c2 = st.columns(2)
        with ps_c1:
            ps_age = int(st.number_input("Age (years)", min_value=0, max_value=125, value=max(0, min(125, auto_age)), step=1, key="cs_ps_age"))
            ps_male = st.checkbox("Male sex (+10 PESI)", value=(auto_sex == "Male"), key="cs_ps_male")
            ps_cancer = st.checkbox("History of cancer (+30 PESI / +1 sPESI)", key="cs_ps_cancer")
            ps_hf = st.checkbox("Chronic heart failure (+10 PESI / +1 sPESI*)", value=auto_hf, key="cs_ps_hf")
            ps_lung = st.checkbox("Chronic pulmonary disease (+10 PESI / +1 sPESI*)", value=auto_copd, key="cs_ps_lung")
        with ps_c2:
            ps_hr110 = st.checkbox("Pulse ≥ 110 bpm (+20 PESI / +1 sPESI)", value=(auto_hr >= 110), key="cs_ps_hr")
            ps_sbp100 = st.checkbox("SBP < 100 mmHg (+30 PESI / +1 sPESI)", value=(0 < auto_sbp < 100), key="cs_ps_sbp")
            ps_rr30 = st.checkbox("RR ≥ 30 /min (+20 PESI)", value=(auto_rr >= 30), key="cs_ps_rr")
            ps_temp36 = st.checkbox("Temp < 36°C (+20 PESI)", value=(0 < auto_temp < 36.0), key="cs_ps_temp")
            ps_ams = st.checkbox("Altered mental status (+60 PESI)", value=(auto_gcs_score < 15 or auto_gcs_loc == "Intubated"), key="cs_ps_ams")
            ps_spo290 = st.checkbox("SpO₂ < 90% (+20 PESI / +1 sPESI)", value=(0 < auto_spo2 < 90), key="cs_ps_spo2")
        pesi_total = ps_age + (10 if ps_male else 0) + (30 if ps_cancer else 0) + (10 if ps_hf else 0) + (10 if ps_lung else 0) + (20 if ps_hr110 else 0) + (30 if ps_sbp100 else 0) + (20 if ps_rr30 else 0) + (20 if ps_temp36 else 0) + (60 if ps_ams else 0) + (20 if ps_spo290 else 0)
        pesi_cls = "Class I (≤65)" if pesi_total <= 65 else ("Class II (66–85)" if pesi_total <= 85 else ("Class III (86–105)" if pesi_total <= 105 else ("Class IV (106–125)" if pesi_total <= 125 else "Class V (>125)")))
        spesi_total = (1 if ps_age > 80 else 0) + (1 if ps_cancer else 0) + (1 if (ps_hf or ps_lung) else 0) + (1 if ps_hr110 else 0) + (1 if ps_sbp100 else 0) + (1 if ps_spo290 else 0)
        st.session_state["pesi_score"] = pesi_total
        st.session_state["spesi_score"] = spesi_total
        pm1, pm2 = st.columns(2)
        pm1.metric("Original PESI", f"{pesi_total}", delta=pesi_cls)
        pm2.metric("sPESI", f"{spesi_total} / 6", delta="Low (~1%)" if spesi_total == 0 else "High (~10.9%)")
        summary_lines.append(f"PESI: {pesi_total} ({pesi_cls}) | sPESI: {spesi_total}/6")

# ==========================================
# TAB 4: NEURO
# ==========================================
with tab_neuro:
    with st.expander("NIHSS — Use: Quantify acute ischemic stroke severity (0–42)", expanded=False):
        def _nih(label, opts, key):
            return int(st.selectbox(label, opts, key=key).split(" ")[0])
        nc1, nc2 = st.columns(2)
        with nc1:
            n1a = _nih("1a. LOC", ["0 — Alert", "1 — Drowsy", "2 — Stuporous", "3 — Coma"], "cs_nih_1a")
            n1b = _nih("1b. LOC Questions", ["0 — Both correct", "1 — One correct", "2 — Neither"], "cs_nih_1b")
            n1c = _nih("1c. LOC Commands", ["0 — Both correct", "1 — One correct", "2 — Neither"], "cs_nih_1c")
            n2 = _nih("2. Best Gaze", ["0 — Normal", "1 — Partial gaze palsy", "2 — Forced deviation"], "cs_nih_2")
            n3 = _nih("3. Visual Fields", ["0 — Normal", "1 — Partial hemianopia", "2 — Complete hemianopia", "3 — Bilateral/blind"], "cs_nih_3")
            n4 = _nih("4. Facial Palsy", ["0 — Normal", "1 — Minor", "2 — Partial", "3 — Complete"], "cs_nih_4")
            n5a = _nih("5a. Motor Arm L", ["0 — No drift", "1 — Drift", "2 — Effort vs gravity", "3 — No effort vs gravity", "4 — No movement"], "cs_nih_5a")
            n5b = _nih("5b. Motor Arm R", ["0 — No drift", "1 — Drift", "2 — Effort vs gravity", "3 — No effort vs gravity", "4 — No movement"], "cs_nih_5b")
        with nc2:
            n6a = _nih("6a. Motor Leg L", ["0 — No drift", "1 — Drift", "2 — Effort vs gravity", "3 — No effort vs gravity", "4 — No movement"], "cs_nih_6a")
            n6b = _nih("6b. Motor Leg R", ["0 — No drift", "1 — Drift", "2 — Effort vs gravity", "3 — No effort vs gravity", "4 — No movement"], "cs_nih_6b")
            n7 = _nih("7. Limb Ataxia", ["0 — Absent", "1 — 1 limb", "2 — 2 limbs"], "cs_nih_7")
            n8 = _nih("8. Sensory", ["0 — Normal", "1 — Mild-moderate", "2 — Severe/total"], "cs_nih_8")
            n9 = _nih("9. Language", ["0 — Normal", "1 — Mild-moderate", "2 — Severe", "3 — Mute/global"], "cs_nih_9")
            n10 = _nih("10. Dysarthria", ["0 — Normal", "1 — Mild-moderate", "2 — Severe"], "cs_nih_10")
            n11 = _nih("11. Extinction/Inattention", ["0 — None", "1 — 1 modality", "2 — Profound (>1)"], "cs_nih_11")
        nih_total = n1a + n1b + n1c + n2 + n3 + n4 + n5a + n5b + n6a + n6b + n7 + n8 + n9 + n10 + n11
        nih_band = "No symptoms" if nih_total == 0 else ("Minor" if nih_total <= 4 else ("Moderate" if nih_total <= 15 else ("Moderate-Severe" if nih_total <= 20 else "Severe")))
        st.session_state["nihss_score"] = nih_total
        st.metric("NIHSS Score", f"{nih_total} / 42", delta=nih_band)
        summary_lines.append(f"NIHSS: {nih_total}/42 ({nih_band})")

    with st.expander("CT ASPECTS Score — Use: Early ischemic change burden on non-contrast CT in MCA stroke (0–10)", expanded=False):
        st.caption("Tick each **MCA region showing early ischemic change** (loss of grey-white differentiation / focal swelling). Each ticked region subtracts **1** from 10.")
        ac1, ac2 = st.columns(2)
        with ac1:
            asp_c = st.checkbox("C — Caudate (−1)", key="cs_asp_c")
            asp_ic = st.checkbox("IC — Internal Capsule (−1)", key="cs_asp_ic")
            asp_l = st.checkbox("L — Lentiform Nucleus (−1)", key="cs_asp_l")
            asp_i = st.checkbox("I — Insular Ribbon (−1)", key="cs_asp_i")
            asp_m1 = st.checkbox("M1 — Anterior MCA cortex (−1)", key="cs_asp_m1")
        with ac2:
            asp_m2 = st.checkbox("M2 — MCA cortex lateral to insular ribbon (−1)", key="cs_asp_m2")
            asp_m3 = st.checkbox("M3 — Posterior MCA cortex (−1)", key="cs_asp_m3")
            asp_m4 = st.checkbox("M4 — Anterior superior MCA (above M1) (−1)", key="cs_asp_m4")
            asp_m5 = st.checkbox("M5 — Lateral superior MCA (above M2) (−1)", key="cs_asp_m5")
            asp_m6 = st.checkbox("M6 — Posterior superior MCA (above M3) (−1)", key="cs_asp_m6")
        asp_score = 10 - sum([asp_c, asp_ic, asp_l, asp_i, asp_m1, asp_m2, asp_m3, asp_m4, asp_m5, asp_m6])
        asp_note = "Small/minimal infarct core (≥6 generally favourable for EVT)" if asp_score >= 6 else "Large established core (<6 — higher hemorrhage risk)"
        st.metric("ASPECTS Score", f"{asp_score} / 10", delta=asp_note)
        summary_lines.append(f"CT ASPECTS: {asp_score}/10")

    with st.expander("CFS (Clinical Frailty Scale) — Use: Baseline frailty grading for escalation / discharge planning", expanded=False):
        cfs_opts = [
            "1 — Very Fit (robust, active, energetic)",
            "2 — Well (no active disease symptoms, less fit than 1)",
            "3 — Managing Well (medical problems well controlled)",
            "4 — Living with Very Mild Frailty (symptoms limit activities)",
            "5 — Living with Mild Frailty (needs help with high-order IADLs)",
            "6 — Living with Moderate Frailty (needs help with outside activities/bathing)",
            "7 — Living with Severe Frailty (completely dependent for personal care)",
            "8 — Living with Very Severe Frailty (approaching end of life)",
            "9 — Terminally Ill (life expectancy < 6 months)",
        ]
        cfs_sel = st.selectbox("Select Rockwood CFS", cfs_opts, index=2, key="cs_cfs")
        cfs_num = cfs_sel.split(" ")[0]
        st.metric("Clinical Frailty Scale", f"CFS {cfs_num} / 9", delta=cfs_sel.split(" — ")[1].split(" (")[0])
        summary_lines.append(f"CFS: {cfs_num}/9")

# ==========================================
# TAB 5: PHARMACO
# ==========================================
with tab_pharm:
    with st.expander("Opioid Conversion Table & Calculator — Use: Convert equianalgesic opioid doses safely (MME)", expanded=False):
        op_factors = {
            "Oral Morphine (mg)": 1.0,
            "IV / SC Morphine (mg)": 3.0,
            "Oral Oxycodone (mg)": 1.5,
            "Oral Codeine (mg)": 0.15,
            "Oral Tramadol (mg)": 0.1,
            "Oral Hydromorphone (mg)": 5.0,
            "IV / SC Hydromorphone (mg)": 20.0,
            "IV / SC Fentanyl (mcg)": 0.3,
            "Transdermal Fentanyl (mcg/hr → 24h MME)": 2.4,
        }
        oc1, oc2, oc3 = st.columns(3)
        with oc1: op_src = st.selectbox("From Opioid", list(op_factors.keys()), key="cs_op_src")
        with oc2: op_dose = float(st.number_input("24-hr Total Dose", min_value=0.0, value=30.0, step=5.0, key="cs_op_dose"))
        with oc3: op_dst = st.selectbox("To Opioid", list(op_factors.keys()), index=1, key="cs_op_dst")
        op_reduce = st.slider("Incomplete cross-tolerance dose reduction (%)", 0, 50, 25, 5, key="cs_op_red")
        mme_24h = op_dose * op_factors[op_src]
        equiv_dst = mme_24h / op_factors[op_dst]
        safe_dst = equiv_dst * (1.0 - op_reduce / 100.0)
        om1, om2, om3 = st.columns(3)
        om1.metric("24h Oral Morphine Eq (MME)", f"{mme_24h:.1f} mg")
        om2.metric(f"100% Equiv {op_dst.split(' (')[0]}", f"{equiv_dst:.1f}")
        om3.metric(f"Reduced (−{op_reduce}%)", f"{safe_dst:.1f}")
        st.caption("Reference table (approximate 24-hr equianalgesic ratios):")
        st.dataframe(pd.DataFrame([
            {"Opioid": k, "MME Factor": f"×{v:g}", "≈ 30 mg Oral Morphine": f"{30.0/v:.1f}"}
            for k, v in op_factors.items()
        ]), hide_index=True, use_container_width=True)
        summary_lines.append(f"Opioid conv: {op_dose:g} {op_src} ≈ {mme_24h:.1f} mg PO Morphine → {safe_dst:.1f} {op_dst} (−{op_reduce}%)")

    with st.expander("Steroid Conversion Table & Calculator — Use: Convert equivalent systemic corticosteroid doses", expanded=False):
        st_equiv = {
            "Hydrocortisone": 20.0,
            "Prednisolone / Prednisone": 5.0,
            "Methylprednisolone": 4.0,
            "Triamcinolone": 4.0,
            "Dexamethasone": 0.75,
            "Betamethasone": 0.6,
        }
        sc1, sc2, sc3 = st.columns(3)
        with sc1: s_src = st.selectbox("From Steroid", list(st_equiv.keys()), index=1, key="cs_st_src")
        with sc2: s_dose = float(st.number_input("Dose (mg)", min_value=0.0, value=40.0, step=1.0, key="cs_st_dose"))
        with sc3: s_dst = st.selectbox("To Steroid", list(st_equiv.keys()), index=0, key="cs_st_dst")
        s_out = s_dose * (st_equiv[s_dst] / st_equiv[s_src])
        st.metric(f"Equivalent {s_dst} Dose", f"{s_out:.2f} mg", delta=f"From {s_dose:g} mg {s_src}")
        st.dataframe(pd.DataFrame([
            {"Corticosteroid": "Hydrocortisone", "Equiv Dose": "20 mg", "Mineralocorticoid": "1.0", "Half-life": "Short (8–12 h)"},
            {"Corticosteroid": "Prednisolone / Prednisone", "Equiv Dose": "5 mg", "Mineralocorticoid": "0.8", "Half-life": "Intermediate (12–36 h)"},
            {"Corticosteroid": "Methylprednisolone", "Equiv Dose": "4 mg", "Mineralocorticoid": "0.5", "Half-life": "Intermediate (12–36 h)"},
            {"Corticosteroid": "Triamcinolone", "Equiv Dose": "4 mg", "Mineralocorticoid": "0", "Half-life": "Intermediate (12–36 h)"},
            {"Corticosteroid": "Dexamethasone", "Equiv Dose": "0.75 mg", "Mineralocorticoid": "0", "Half-life": "Long (36–72 h)"},
            {"Corticosteroid": "Betamethasone", "Equiv Dose": "0.6 mg", "Mineralocorticoid": "0", "Half-life": "Long (36–72 h)"},
        ]), hide_index=True, use_container_width=True)
        summary_lines.append(f"Steroid conv: {s_dose:g} mg {s_src} ≈ {s_out:.2f} mg {s_dst}")

    with st.expander("Benzodiazepine Conversion Table & Calculator — Use: Convert equivalent sedative / taper doses", expanded=False):
        bz_equiv = {
            "Diazepam (PO/IV)": 5.0,
            "Lorazepam (PO/IV)": 1.0,
            "Clonazepam (PO)": 0.5,
            "Alprazolam (PO)": 0.5,
            "Midazolam (IV)": 2.5,
            "Temazepam (PO)": 10.0,
            "Oxazepam (PO)": 15.0,
            "Chlordiazepoxide (PO)": 12.5,
        }
        bc1, bc2, bc3 = st.columns(3)
        with bc1: b_src = st.selectbox("From Benzo", list(bz_equiv.keys()), index=1, key="cs_bz_src")
        with bc2: b_dose = float(st.number_input("Dose (mg)", min_value=0.0, value=2.0, step=0.5, key="cs_bz_dose"))
        with bc3: b_dst = st.selectbox("To Benzo", list(bz_equiv.keys()), index=0, key="cs_bz_dst")
        b_out = b_dose * (bz_equiv[b_dst] / bz_equiv[b_src])
        st.metric(f"Equivalent {b_dst} Dose", f"{b_out:.2f} mg", delta=f"From {b_dose:g} mg {b_src}")
        st.dataframe(pd.DataFrame([
            {"Benzodiazepine": "Diazepam", "≈ 5 mg Diazepam": "5 mg", "Duration": "Long (20–100 h)"},
            {"Benzodiazepine": "Lorazepam", "≈ 5 mg Diazepam": "1 mg", "Duration": "Intermediate (10–20 h)"},
            {"Benzodiazepine": "Clonazepam", "≈ 5 mg Diazepam": "0.5 mg", "Duration": "Long (20–50 h)"},
            {"Benzodiazepine": "Alprazolam", "≈ 5 mg Diazepam": "0.5 mg", "Duration": "Short-Int (6–12 h)"},
            {"Benzodiazepine": "Midazolam (IV)", "≈ 5 mg Diazepam": "2.5 mg", "Duration": "Ultra-short (1.5–3 h)"},
            {"Benzodiazepine": "Temazepam", "≈ 5 mg Diazepam": "10 mg", "Duration": "Intermediate (8–20 h)"},
            {"Benzodiazepine": "Oxazepam", "≈ 5 mg Diazepam": "15 mg", "Duration": "Short-Int (5–15 h)"},
            {"Benzodiazepine": "Chlordiazepoxide", "≈ 5 mg Diazepam": "12.5 mg", "Duration": "Long (30–100 h)"},
        ]), hide_index=True, use_container_width=True)
        summary_lines.append(f"Benzo conv: {b_dose:g} mg {b_src} ≈ {b_out:.2f} mg {b_dst}")

# ==========================================
# COPY-READY CLINICAL SCORES SUMMARY
# ==========================================
st.markdown("---")
st.subheader("📋 Copy-Ready Score Summary")
summary_text = "\n".join(summary_lines)
st.session_state["clinical_scores_summary"] = summary_text
st.text_area("Calculated Scores (ready for Ward Note / EHR)", value=summary_text, height=200, key="cs_summary_box")

safe_js_text = summary_text.replace("\\", "\\\\").replace("`", "\\`").replace("$", "\\$")
components.html(
    f"""
    <button id="cs-copy-btn" style="
        width:100%;padding:12px 16px;border:none;border-radius:10px;
        background:#0f766e;color:#fff;font-size:15px;font-weight:600;cursor:pointer;
    ">📋 Copy All Scores</button>
    <script>
    const btn = document.getElementById("cs-copy-btn");
    const txt = `{safe_js_text}`;
    btn.onclick = function() {{
        if (navigator.clipboard && navigator.clipboard.writeText) {{
            navigator.clipboard.writeText(txt).then(function() {{
                btn.innerText = "✅ Copied!";
                setTimeout(function() {{ btn.innerText = "📋 Copy All Scores"; }}, 1800);
            }}).catch(fallbackCopy);
        }} else {{
            fallbackCopy();
        }}
        function fallbackCopy() {{
            const ta = document.createElement("textarea");
            ta.value = txt;
            ta.style.position = "fixed";
            ta.style.opacity = "0";
            document.body.appendChild(ta);
            ta.focus(); ta.select();
            try {{ document.execCommand("copy"); btn.innerText = "✅ Copied!"; }} catch (e) {{}}
            document.body.removeChild(ta);
            setTimeout(function() {{ btn.innerText = "📋 Copy All Scores"; }}, 1800);
        }}
    }};
    </script>
    """,
    height=56,
)
