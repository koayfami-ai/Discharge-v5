import math
import re
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Clinical Scores & Calculators",
    page_icon="🧮",
    layout="wide",
)

# Subtle mobile-friendly styling matching main AIM portal
st.markdown(
    """
    <style>
    .score-banner {
        background: linear-gradient(135deg, #0f766e 0%, #115e59 100%);
        color: #ffffff;
        padding: 14px 18px;
        border-radius: 12px;
        margin-bottom: 14px;
    }
    .score-banner h2 {
        margin: 0 0 4px 0;
        font-size: 1.35rem;
        color: #ffffff;
    }
    .score-banner p {
        margin: 0;
        font-size: 0.9rem;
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
    try:
        return float(val) if val not in (None, "") else float(default)
    except (TypeError, ValueError):
        return float(default)

def _ss_int(key, default=0):
    return int(round(_ss_float(key, default)))

def _ss_bool(key, default=False):
    return bool(st.session_state.get(key, default))

def _latest_lab_num(pkey):
    for ci in range(10, 0, -1):
        rv = str(st.session_state.get(f"sel_{pkey}_d{ci}", "") or "").strip()
        if rv:
            m = re.search(r"(\d+(?:\.\d+)?)", rv)
            if m:
                return float(m.group(1))
    return 0.0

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
auto_map = round((auto_sbp + 2 * auto_dbp) / 3.0, 1) if (auto_sbp > 0 and auto_dbp > 0) else 0.0

auto_htn = _ss_bool("chk_c_htn")
auto_dm = _ss_bool("chk_c_dm") or _ss_bool("chk_p_acute_dm")
auto_hf = _ss_bool("chk_c_hf")
auto_cad = _ss_bool("chk_c_cad")
auto_stroke = _ss_bool("chk_p_stroke_pri") or _ss_bool("chk_s_stroke")
auto_ckd = _ss_bool("chk_c_ckd_early")
auto_copd = _ss_bool("chk_p_copd")

pt_line = f"{pt_name or 'No patient loaded'} | RN: {pt_rn or '—'} | Age: {auto_age if auto_age > 0 else '—'} | Sex: {auto_sex}"
st.markdown(
    f"""
    <div class="score-banner">
        <h2>🧮 Clinical Scores & Calculators</h2>
        <p>{pt_line} — values auto-retrieve from the main Discharge Portal when available.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

summary_lines = []

# ==========================================
# 1. APACHE II (moved out of main app Tab 6)
# ==========================================
with st.expander("1. APACHE II Score (ICU / Severity of Illness)", expanded=False):
    st.caption("Auto-retrieves Age (from MY IC / Tab 1), vitals, ABG, GCS, and latest Tab 4 labs (`d10` → `d1`). Adjust any value if needed.")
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
        ap_gcs_hint = " (Intubated — enter E+M)" if auto_gcs_loc == "Intubated" else ""
        ap_gcs = int(st.number_input(f"GCS (3–15){ap_gcs_hint}", min_value=3, max_value=15, value=max(3, min(15, auto_gcs_score if auto_gcs_score > 0 else 15)), step=1, key="cs_ap2_gcs"))
    with ap_c3:
        ap_na = float(st.number_input("Na (mmol/L)", min_value=0.0, max_value=220.0, value=min(220.0, _latest_lab_num("na")), step=1.0, key="cs_ap2_na"))
        ap_k = float(st.number_input("K (mmol/L)", min_value=0.0, max_value=12.0, value=min(12.0, _latest_lab_num("k")), step=0.1, key="cs_ap2_k"))
        ap_cr = float(st.number_input("Creatinine (umol/L)", min_value=0.0, max_value=2000.0, value=min(2000.0, _latest_lab_num("creat")), step=5.0, key="cs_ap2_cr"))
        ap_aki = st.checkbox("Acute Renal Failure (doubles Cr pts)", value=False, key="cs_ap2_aki")
        ap_hct = float(st.number_input("Hct (%)", min_value=0.0, max_value=80.0, value=min(80.0, _latest_lab_num("hct")), step=0.5, key="cs_ap2_hct"))
        ap_wbc = float(st.number_input("WBC (x10^9/L)", min_value=0.0, max_value=200.0, value=min(200.0, _latest_lab_num("wcc")), step=0.5, key="cs_ap2_wbc"))

    ap_chron_lbl = st.selectbox(
        "Chronic Health Points (severe organ insufficiency / immunocompromised)",
        ["0 — None", "2 — Elective post-op", "5 — Non-operative / Emergency post-op"],
        key="cs_ap2_chron",
    )
    ap_chron_pts = int(ap_chron_lbl.split(" ")[0])

    def _s_temp(v):
        if v <= 0: return 0
        if v >= 41 or v <= 29.9: return 4
        if (39 <= v <= 40.9) or (30 <= v <= 31.9): return 3
        if 32 <= v <= 33.9: return 2
        if (38.5 <= v <= 38.9) or (34 <= v <= 35.9): return 1
        return 0

    def _s_map(v):
        if v <= 0: return 0
        if v >= 160 or v <= 49: return 4
        if 130 <= v <= 159: return 3
        if (110 <= v <= 129) or (50 <= v <= 69): return 2
        return 0

    def _s_hr(v):
        if v <= 0: return 0
        if v >= 180 or v <= 39: return 4
        if (140 <= v <= 179) or (40 <= v <= 54): return 3
        if (110 <= v <= 139) or (55 <= v <= 69): return 2
        return 0

    def _s_rr(v):
        if v <= 0: return 0
        if v >= 50 or v <= 5: return 4
        if 35 <= v <= 49: return 3
        if 6 <= v <= 9: return 2
        if (25 <= v <= 34) or (10 <= v <= 11): return 1
        return 0

    def _s_oxy(fio2_p, pao2_v, paco2_v):
        if pao2_v <= 0: return 0
        if fio2_p >= 50:
            aa = ((fio2_p / 100.0) * 713.0) - (paco2_v / 0.8) - pao2_v
            if aa >= 500: return 4
            if aa >= 350: return 3
            if aa >= 200: return 2
            return 0
        if pao2_v < 55: return 4
        if 55 <= pao2_v <= 60: return 3
        if 61 <= pao2_v <= 70: return 1
        return 0

    def _s_ph(v):
        if v <= 0: return 0
        if v >= 7.7 or v < 7.15: return 4
        if (7.6 <= v <= 7.69) or (7.15 <= v <= 7.24): return 3
        if 7.25 <= v <= 7.32: return 2
        if 7.5 <= v <= 7.59: return 1
        return 0

    def _s_na(v):
        if v <= 0: return 0
        if v >= 180 or v <= 110: return 4
        if (160 <= v <= 179) or (111 <= v <= 119): return 3
        if (155 <= v <= 159) or (120 <= v <= 129): return 2
        if 150 <= v <= 154: return 1
        return 0

    def _s_k(v):
        if v <= 0: return 0
        if v >= 7.0 or v < 2.5: return 4
        if 6.0 <= v <= 6.9: return 3
        if 2.5 <= v <= 2.9: return 2
        if (5.5 <= v <= 5.9) or (3.0 <= v <= 3.4): return 1
        return 0

    def _s_cr(umol_v, aki_flag):
        if umol_v <= 0: return 0
        mg = umol_v / 88.4
        if mg >= 3.5: p = 4
        elif mg >= 2.0: p = 3
        elif mg >= 1.5 or mg < 0.6: p = 2
        else: p = 0
        return p * 2 if aki_flag else p

    def _s_hct(v):
        if v <= 0: return 0
        if v >= 60 or v < 20: return 4
        if (50 <= v <= 59.9) or (20 <= v <= 29.9): return 2
        if 46 <= v <= 49.9: return 1
        return 0

    def _s_wbc(v):
        if v <= 0: return 0
        if v >= 40 or v < 1: return 4
        if (20 <= v <= 39.9) or (1 <= v <= 2.9): return 2
        if 15 <= v <= 19.9: return 1
        return 0

    ap_age_pts = 0 if ap_age <= 44 else (2 if ap_age <= 54 else (3 if ap_age <= 64 else (5 if ap_age <= 74 else 6)))
    ap_gcs_pts = 15 - ap_gcs
    ap_aps = (
        _s_temp(ap_temp) + _s_map(ap_map) + _s_hr(ap_hr) + _s_rr(ap_rr)
        + _s_oxy(ap_fio2, ap_pao2, ap_paco2) + _s_ph(ap_ph) + _s_na(ap_na)
        + _s_k(ap_k) + _s_cr(ap_cr, ap_aki) + _s_hct(ap_hct)
        + _s_wbc(ap_wbc) + ap_gcs_pts
    )
    ap_total = ap_aps + ap_age_pts + ap_chron_pts
    if ap_total <= 4: ap_mort = "~4% non-op"
    elif ap_total <= 9: ap_mort = "~8% non-op"
    elif ap_total <= 14: ap_mort = "~15% non-op"
    elif ap_total <= 19: ap_mort = "~25% non-op"
    elif ap_total <= 24: ap_mort = "~40% non-op"
    elif ap_total <= 29: ap_mort = "~55% non-op"
    elif ap_total <= 34: ap_mort = "~73% non-op"
    else: ap_mort = "~85% non-op"

    st.session_state["apache2_score"] = ap_total
    st.metric("APACHE II Score", f"{ap_total} / 71", delta=f"Est. mortality: {ap_mort}")
    st.caption(f"APS {ap_aps} + Age {ap_age_pts} + Chronic Health {ap_chron_pts}")
    summary_lines.append(f"APACHE II: {ap_total}/71 ({ap_mort})")

# ==========================================
# 2. NIHSS (Stroke Severity, 0–42)
# ==========================================
with st.expander("2. NIHSS (National Institutes of Health Stroke Scale)", expanded=False):
    def _nih(label, opts, key):
        choice = st.selectbox(label, opts, key=key)
        return int(choice.split(" ")[0].replace("+", ""))

    nc1, nc2 = st.columns(2)
    with nc1:
        n1a = _nih("1a. Level of Consciousness", ["0 — Alert", "1 — Not alert; arousable by minor stimulation", "2 — Requires repeated stimulation", "3 — Coma / unresponsive"], "cs_nih_1a")
        n1b = _nih("1b. LOC Questions (month & age)", ["0 — Answers both correctly", "1 — Answers one correctly", "2 — Answers neither correctly"], "cs_nih_1b")
        n1c = _nih("1c. LOC Commands (eyes & grip)", ["0 — Performs both correctly", "1 — Performs one correctly", "2 — Performs neither correctly"], "cs_nih_1c")
        n2 = _nih("2. Best Gaze", ["0 — Normal", "1 — Partial gaze palsy", "2 — Forced deviation / total gaze paresis"], "cs_nih_2")
        n3 = _nih("3. Visual Fields", ["0 — No visual loss", "1 — Partial hemianopia", "2 — Complete hemianopia", "3 — Bilateral hemianopia / blind"], "cs_nih_3")
        n4 = _nih("4. Facial Palsy", ["0 — Normal symmetrical", "1 — Minor paralysis", "2 — Partial paralysis (lower face)", "3 — Complete paralysis"], "cs_nih_4")
        n5a = _nih("5a. Motor Arm — Left", ["0 — No drift", "1 — Drift before 10s", "2 — Some effort against gravity", "3 — No effort against gravity", "4 — No movement"], "cs_nih_5a")
        n5b = _nih("5b. Motor Arm — Right", ["0 — No drift", "1 — Drift before 10s", "2 — Some effort against gravity", "3 — No effort against gravity", "4 — No movement"], "cs_nih_5b")
    with nc2:
        n6a = _nih("6a. Motor Leg — Left", ["0 — No drift", "1 — Drift before 5s", "2 — Some effort against gravity", "3 — No effort against gravity", "4 — No movement"], "cs_nih_6a")
        n6b = _nih("6b. Motor Leg — Right", ["0 — No drift", "1 — Drift before 5s", "2 — Some effort against gravity", "3 — No effort against gravity", "4 — No movement"], "cs_nih_6b")
        n7 = _nih("7. Limb Ataxia", ["0 — Absent", "1 — Present in 1 limb", "2 — Present in 2 limbs"], "cs_nih_7")
        n8 = _nih("8. Sensory", ["0 — Normal", "1 — Mild-to-moderate loss", "2 — Severe / total loss"], "cs_nih_8")
        n9 = _nih("9. Best Language", ["0 — No aphasia", "1 — Mild-to-moderate aphasia", "2 — Severe aphasia", "3 — Mute / global aphasia"], "cs_nih_9")
        n10 = _nih("10. Dysarthria", ["0 — Normal", "1 — Mild-to-moderate", "2 — Severe / unintelligible"], "cs_nih_10")
        n11 = _nih("11. Extinction & Inattention", ["0 — No abnormality", "1 — Visual/tactile/auditory inattention", "2 — Profound hemi-inattention (>1 modality)"], "cs_nih_11")

    nih_total = n1a + n1b + n1c + n2 + n3 + n4 + n5a + n5b + n6a + n6b + n7 + n8 + n9 + n10 + n11
    if nih_total == 0: nih_band = "No stroke symptoms"
    elif nih_total <= 4: nih_band = "Minor stroke"
    elif nih_total <= 15: nih_band = "Moderate stroke"
    elif nih_total <= 20: nih_band = "Moderate-to-severe stroke"
    else: nih_band = "Severe stroke"

    st.session_state["nihss_score"] = nih_total
    st.metric("NIHSS Score", f"{nih_total} / 42", delta=nih_band)
    summary_lines.append(f"NIHSS: {nih_total}/42 ({nih_band})")

# ==========================================
# 3. CHA₂DS₂-VASc (AF Stroke Risk)
# ==========================================
with st.expander("3. CHA₂DS₂-VASc Score (Atrial Fibrillation Stroke Risk)", expanded=False):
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
    is_fem = cv_sc
    if (not is_fem and cv_total >= 2) or (is_fem and cv_total >= 3):
        cv_rec = "OAC recommended"
    elif (not is_fem and cv_total == 1) or (is_fem and cv_total == 2):
        cv_rec = "Consider OAC (individualise)"
    else:
        cv_rec = "Low risk — OAC generally not indicated"

    st.session_state["chads2vasc_score"] = cv_total
    st.metric("CHA₂DS₂-VASc Score", f"{cv_total} / 9", delta=f"{cv_rec} (est. {cv_risk_pct}/yr)")
    summary_lines.append(f"CHA2DS2-VASc: {cv_total}/9 ({cv_rec}, est. {cv_risk_pct}/yr)")

# ==========================================
# 4. HAS-BLED (Major Bleeding Risk on OAC)
# ==========================================
with st.expander("4. HAS-BLED Score (Major Bleeding Risk on Anticoagulation)", expanded=False):
    hb_c1, hb_c2 = st.columns(2)
    with hb_c1:
        hb_h = st.checkbox("H — Uncontrolled Hypertension (SBP > 160 mmHg) (+1)", value=(auto_sbp > 160), key="cs_hb_h")
        hb_a_ren = st.checkbox("A — Abnormal Renal Function (dialysis, transplant, Cr > 200 µmol/L) (+1)", value=(auto_ckd or _latest_lab_num("creat") > 200), key="cs_hb_aren")
        hb_a_liv = st.checkbox("A — Abnormal Liver Function (cirrhosis or Bil > 2x & AST/ALT/ALP > 3x) (+1)", value=False, key="cs_hb_aliv")
        hb_s = st.checkbox("S — Stroke history (+1)", value=auto_stroke, key="cs_hb_s")
    with hb_c2:
        hb_b = st.checkbox("B — Prior major bleeding or predisposition (+1)", value=False, key="cs_hb_b")
        hb_l = st.checkbox("L — Labile INR (TTR < 60% if on warfarin) (+1)", value=False, key="cs_hb_l")
        hb_e = st.checkbox("E — Elderly (Age > 65 years) (+1)", value=(auto_age > 65), key="cs_hb_e")
        hb_d_med = st.checkbox("D — Antiplatelets / NSAIDs (+1)", value=False, key="cs_hb_dmed")
        hb_d_alc = st.checkbox("D — Excess alcohol (≥ 8 drinks/week) (+1)", value=False, key="cs_hb_dalc")

    hb_total = sum([hb_h, hb_a_ren, hb_a_liv, hb_s, hb_b, hb_l, hb_e, hb_d_med, hb_d_alc])
    if hb_total <= 1: hb_band = "Low risk (~1.0%/yr)"
    elif hb_total == 2: hb_band = "Moderate risk (~1.9%/yr)"
    else: hb_band = "High risk (≥3.7%/yr) — address modifiable factors; not alone a reason to withhold OAC"

    st.session_state["hasbled_score"] = hb_total
    st.metric("HAS-BLED Score", f"{hb_total} / 9", delta="High Risk" if hb_total >= 3 else ("Moderate" if hb_total == 2 else "Low"))
    st.caption(hb_band)
    summary_lines.append(f"HAS-BLED: {hb_total}/9 ({'High' if hb_total >= 3 else ('Moderate' if hb_total == 2 else 'Low')} risk)")

# ==========================================
# 5. ASCVD 10-Year Risk (ACC/AHA Pooled Cohort Equations)
# ==========================================
with st.expander("5. ASCVD 10-Year Risk (ACC/AHA Pooled Cohort Equations)", expanded=False):
    st.caption("Validated for primary prevention, ages 40–79. Supports **mmol/L** (Malaysian labs) or **mg/dL**.")
    as_c1, as_c2 = st.columns(2)
    with as_c1:
        as_age = int(st.number_input("Age (40–79 years)", min_value=20, max_value=100, value=max(40, min(79, auto_age if auto_age >= 40 else 55)), step=1, key="cs_as_age"))
        as_sex = st.selectbox("Sex", ["Male", "Female"], index=(1 if auto_sex == "Female" else 0), key="cs_as_sex")
        as_race = st.selectbox("Race / PCE Equation", ["White / Other (Asian incl.)", "African American"], key="cs_as_race")
        as_unit = st.radio("Cholesterol unit", ["mmol/L (Malaysia)", "mg/dL"], horizontal=True, key="cs_as_unit")
    with as_c2:
        if "mmol" in as_unit:
            as_tc_raw = float(st.number_input("Total Cholesterol (mmol/L)", min_value=1.0, max_value=20.0, value=5.2, step=0.1, key="cs_as_tc_mmol"))
            as_hdl_raw = float(st.number_input("HDL Cholesterol (mmol/L)", min_value=0.2, max_value=5.0, value=1.2, step=0.1, key="cs_as_hdl_mmol"))
            as_tc = as_tc_raw * 38.67
            as_hdl = as_hdl_raw * 38.67
        else:
            as_tc = float(st.number_input("Total Cholesterol (mg/dL)", min_value=50.0, max_value=500.0, value=200.0, step=1.0, key="cs_as_tc_mg"))
            as_hdl = float(st.number_input("HDL Cholesterol (mg/dL)", min_value=10.0, max_value=150.0, value=46.0, step=1.0, key="cs_as_hdl_mg"))
        as_sbp = float(st.number_input("Systolic BP (mmHg)", min_value=70.0, max_value=250.0, value=max(70.0, min(250.0, auto_sbp if auto_sbp > 0 else 130.0)), step=1.0, key="cs_as_sbp"))
        as_tx_htn = st.checkbox("On antihypertensive treatment", value=auto_htn, key="cs_as_tx_htn")
        as_dm = st.checkbox("Diabetes Mellitus", value=auto_dm, key="cs_as_dm")
        as_smk = st.checkbox("Current smoker", value=False, key="cs_as_smk")

    if 40 <= as_age <= 79 and as_tc > 0 and as_hdl > 0 and as_sbp > 0:
        ln_age = math.log(as_age)
        ln_tc = math.log(as_tc)
        ln_hdl = math.log(as_hdl)
        ln_sbp = math.log(as_sbp)
        is_aa = as_race.startswith("African")
        if as_sex == "Female" and not is_aa:
            val = (
                -29.799 * ln_age + 4.884 * (ln_age ** 2)
                + 13.540 * ln_tc - 3.114 * ln_age * ln_tc
                - 13.578 * ln_hdl + 3.149 * ln_age * ln_hdl
                + (2.019 * ln_sbp if as_tx_htn else 1.957 * ln_sbp)
                + (7.574 if as_smk else 0.0) + (-1.665 * ln_age if as_smk else 0.0)
                + (0.661 if as_dm else 0.0)
            )
            s0, mean_val = 0.9665, -29.18
        elif as_sex == "Female" and is_aa:
            val = (
                17.114 * ln_age + 0.940 * ln_tc - 18.920 * ln_hdl + 4.475 * ln_age * ln_hdl
                + (29.291 * ln_sbp - 6.432 * ln_age * ln_sbp if as_tx_htn else 27.820 * ln_sbp - 6.087 * ln_age * ln_sbp)
                + (0.691 if as_smk else 0.0) + (0.874 if as_dm else 0.0)
            )
            s0, mean_val = 0.9533, 86.61
        elif as_sex == "Male" and not is_aa:
            val = (
                12.344 * ln_age + 11.853 * ln_tc - 2.664 * ln_age * ln_tc
                - 7.990 * ln_hdl + 1.769 * ln_age * ln_hdl
                + (1.797 * ln_sbp if as_tx_htn else 1.764 * ln_sbp)
                + (7.837 if as_smk else 0.0) + (-1.795 * ln_age if as_smk else 0.0)
                + (0.658 if as_dm else 0.0)
            )
            s0, mean_val = 0.9144, 61.18
        else:
            val = (
                2.469 * ln_age + 0.302 * ln_tc - 0.307 * ln_hdl
                + (1.916 * ln_sbp if as_tx_htn else 1.809 * ln_sbp)
                + (0.549 if as_smk else 0.0) + (0.645 if as_dm else 0.0)
            )
            s0, mean_val = 0.8954, 19.54

        ascvd_pct = (1.0 - (s0 ** math.exp(val - mean_val))) * 100.0
        ascvd_pct = max(0.0, min(100.0, ascvd_pct))
        if ascvd_pct < 5.0: as_cat = "Low (<5%)"
        elif ascvd_pct < 7.5: as_cat = "Borderline (5–7.4%)"
        elif ascvd_pct < 20.0: as_cat = "Intermediate (7.5–19.9%)"
        else: as_cat = "High (≥20%)"

        st.session_state["ascvd_10yr"] = round(ascvd_pct, 1)
        st.metric("10-Year ASCVD Risk", f"{ascvd_pct:.1f}%", delta=as_cat)
        summary_lines.append(f"ASCVD 10-yr: {ascvd_pct:.1f}% ({as_cat})")
    else:
        st.info("ASCVD Pooled Cohort Equations apply to ages 40–79 years.")

# ==========================================
# 6. PERC Rule (PE Rule-Out Criteria)
# ==========================================
with st.expander("6. PERC Rule (Pulmonary Embolism Rule-Out Criteria)", expanded=False):
    st.caption("Use only if pre-test probability of PE is **low (<15%)**. All 8 criteria must be absent to rule out PE.")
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
    if perc_pos == 0:
        perc_lbl = "PERC Negative (0/8)"
        perc_note = "PE safely ruled out if low pre-test probability (<15%)."
    else:
        perc_lbl = f"PERC Positive ({perc_pos}/8)"
        perc_note = "Cannot rule out PE with PERC — consider D-dimer / CTPA."

    st.session_state["perc_result"] = perc_lbl
    st.metric("PERC Result", perc_lbl, delta=("Rule-out OK" if perc_pos == 0 else "Further workup"))
    st.caption(perc_note)
    summary_lines.append(f"PERC: {perc_lbl}")

# ==========================================
# 7. PESI & sPESI (PE Severity Index)
# ==========================================
with st.expander("7. PESI & sPESI (Pulmonary Embolism Severity Index)", expanded=False):
    ps_c1, ps_c2 = st.columns(2)
    with ps_c1:
        ps_age = int(st.number_input("Age (years)", min_value=0, max_value=125, value=max(0, min(125, auto_age)), step=1, key="cs_ps_age"))
        ps_male = st.checkbox("Male sex (+10 PESI)", value=(auto_sex == "Male"), key="cs_ps_male")
        ps_cancer = st.checkbox("History of cancer (+30 PESI / +1 sPESI)", value=False, key="cs_ps_cancer")
        ps_hf = st.checkbox("Chronic heart failure (+10 PESI / +1 sPESI*)", value=auto_hf, key="cs_ps_hf")
        ps_lung = st.checkbox("Chronic pulmonary disease (+10 PESI / +1 sPESI*)", value=auto_copd, key="cs_ps_lung")
    with ps_c2:
        ps_hr110 = st.checkbox("Pulse ≥ 110 bpm (+20 PESI / +1 sPESI)", value=(auto_hr >= 110), key="cs_ps_hr")
        ps_sbp100 = st.checkbox("SBP < 100 mmHg (+30 PESI / +1 sPESI)", value=(0 < auto_sbp < 100), key="cs_ps_sbp")
        ps_rr30 = st.checkbox("Respiratory rate ≥ 30 /min (+20 PESI)", value=(auto_rr >= 30), key="cs_ps_rr")
        ps_temp36 = st.checkbox("Temperature < 36°C (+20 PESI)", value=(0 < auto_temp < 36.0), key="cs_ps_temp")
        ps_ams = st.checkbox("Altered mental status (+60 PESI)", value=(auto_gcs_score < 15 or auto_gcs_loc == "Intubated"), key="cs_ps_ams")
        ps_spo290 = st.checkbox("SpO₂ < 90% (+20 PESI / +1 sPESI)", value=(0 < auto_spo2 < 90), key="cs_ps_spo2")

    pesi_total = (
        ps_age
        + (10 if ps_male else 0)
        + (30 if ps_cancer else 0)
        + (10 if ps_hf else 0)
        + (10 if ps_lung else 0)
        + (20 if ps_hr110 else 0)
        + (30 if ps_sbp100 else 0)
        + (20 if ps_rr30 else 0)
        + (20 if ps_temp36 else 0)
        + (60 if ps_ams else 0)
        + (20 if ps_spo290 else 0)
    )
    if pesi_total <= 65: pesi_cls = "Class I (Very Low, ~0–1.6%)"
    elif pesi_total <= 85: pesi_cls = "Class II (Low, ~1.7–3.5%)"
    elif pesi_total <= 105: pesi_cls = "Class III (Moderate, ~3.2–7.1%)"
    elif pesi_total <= 125: pesi_cls = "Class IV (High, ~4.0–11.4%)"
    else: pesi_cls = "Class V (Very High, ~10.0–24.5%)"

    spesi_total = (
        (1 if ps_age > 80 else 0)
        + (1 if ps_cancer else 0)
        + (1 if (ps_hf or ps_lung) else 0)
        + (1 if ps_hr110 else 0)
        + (1 if ps_sbp100 else 0)
        + (1 if ps_spo290 else 0)
    )
    spesi_risk = "Low Risk (~1.0% 30-day mort)" if spesi_total == 0 else "High Risk (~10.9% 30-day mort)"

    st.session_state["pesi_score"] = pesi_total
    st.session_state["spesi_score"] = spesi_total
    pm1, pm2 = st.columns(2)
    with pm1:
        st.metric("Original PESI", f"{pesi_total}", delta=pesi_cls)
    with pm2:
        st.metric("sPESI", f"{spesi_total} / 6", delta=spesi_risk)
    st.caption("*In sPESI, chronic heart failure and/or chronic pulmonary disease count as a combined +1 max.")
    summary_lines.append(f"PESI: {pesi_total} ({pesi_cls}) | sPESI: {spesi_total}/6 ({'Low' if spesi_total == 0 else 'High'} risk)")

# ==========================================
# COPY-READY CLINICAL SCORES SUMMARY
# ==========================================
st.markdown("---")
st.subheader("📋 Copy-Ready Score Summary")
summary_text = "\n".join(summary_lines)
st.session_state["clinical_scores_summary"] = summary_text
st.text_area("Calculated Scores (ready for Ward Note / EHR)", value=summary_text, height=175, key="cs_summary_box")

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
