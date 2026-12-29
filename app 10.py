
def _filter_dp_lines(dp_lines):
    if not dp_lines:
        return []
    routine_terms = [
        "continue current management",
        "monitor vitals",
        "same plan",
        "for repeat bloods",
        "continue antibiotics"
    ]
    seen = set()
    filtered = []
    for dpline in dp_lines:
        norm = dpline.lower().strip()
        is_first_review = "first review" in norm or "admission" in norm
        if not is_first_review and any(x in norm for x in routine_terms):
            continue
        if norm in seen:
            continue
        seen.add(norm)
        filtered.append(dpline)
    return filtered

import re
import zlib
import streamlit as st

def _w_kw(stretch=True):
    """Returns container width / stretch kwargs compatible with Streamlit 1.40+ and older versions."""
    import inspect
    try:
        sig = inspect.signature(st.button)
        if 'width' in sig.parameters:
            return {'width': 'stretch' if stretch else 'content'}
    except Exception:
        pass
    return {'use_container_width': stretch}

import io
import json
import hashlib
import base64
import os
import time
import datetime

try:
    import pandas as pd
except ImportError:
    pd = None

try:
    import docx
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False
    docx = None

try:
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False

def _apply_draft_to_session_state(data_dict):

    if not isinstance(data_dict, dict):
        return

    for k, v in data_dict.items():

        if _is_system_or_widget_key(k):
            continue

        # Restore Follow-Up Review dates
        if k == "saved_followup_dates" and isinstance(v, dict):

            restored_dates = {}

            for idx, date_value in v.items():

                try:
                    idx = int(idx)
                except (TypeError, ValueError):
                    continue

                if isinstance(date_value, str):
                    try:
                        date_value = datetime.date.fromisoformat(
                            date_value
                        )
                    except ValueError:
                        date_value = None

                restored_dates[idx] = date_value

            st.session_state[k] = restored_dates
            continue

        # Restore ordinary date fields
        if isinstance(v, str) and re.match(
            r"^\d{4}-\d{2}-\d{2}$", v
        ):
            try:
                v = datetime.date.fromisoformat(v)
            except ValueError:
                pass

        st.session_state[k] = v

    # Refresh draft-dependent editors
    st.session_state["draft_restore_version"] = (
        st.session_state.get("draft_restore_version", 0) + 1
    )

    for ed_k in [
        "mob_editor_labs",
        "mob_editor_abg",
        "df_labs_template",
        "df_abg_template"
    ]:
        st.session_state.pop(ed_k, None)


def _try_single_decrypt(payload, password):
    try:
        salt = base64.b64decode(payload['salt'])
        ciphertext = base64.b64decode(payload['ciphertext'])
        key = hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'), salt, 10000, 32)
        keystream = bytearray()
        counter = 0
        while len(keystream) < len(ciphertext):
            h = hashlib.sha256(key + counter.to_bytes(4, 'big')).digest()
            keystream.extend(h)
            counter += 1
        decrypted_bytes = bytes([b ^ k for b, k in zip(ciphertext, keystream)])
        data = json.loads(decrypted_bytes.decode('utf-8'))
        if isinstance(data, dict):
            data.pop('_checksum', None)
            return data
    except Exception:
        pass
    return None

def _decrypt_draft_data(payload, password):
    if not isinstance(payload, dict) or not payload.get('encrypted'):
        return payload
    
    p_clean = password.replace('\u2019', "'").replace('\u2018', "'").replace('\u201d', '"').replace('\u201c', '"').replace('\xa0', ' ')
    strip_chars = "'\"\u2019\u2018\u201d\u201c` "
    p_no_quotes = p_clean.strip(strip_chars)
    
    candidates = [
        password, p_clean, p_no_quotes,
        password.strip(), p_clean.strip(), p_no_quotes.strip(),
        password.lower(), p_clean.lower(), p_no_quotes.lower(),
        password.upper(), p_clean.upper(), p_no_quotes.upper(),
        password.strip().lower(), p_clean.strip().lower(), p_no_quotes.strip().lower(),
        password.strip().upper(), p_clean.strip().upper(), p_no_quotes.strip().upper(),
        password.strip().capitalize(), p_clean.strip().capitalize(), p_no_quotes.strip().capitalize()
    ]
    seen = set()
    for cand in candidates:
        if not cand or cand in seen:
            continue
        seen.add(cand)
        res = _try_single_decrypt(payload, cand)
        if res is not None:
            return res
            
    raise ValueError('Incorrect decryption password or corrupted file.')

EXCLUDED_SYSTEM_KEYS = {
    "authenticated", "ward_passcode", "txt_ward_pass_entry", "txt_new_pass_val",
    "sel_timeout_opt", "timeout_mins", "timed_out", "timeout_elapsed_mins", "last_activity_time",
    "chk_show_passwords", "txt_gen_backup_code", "txt_paste_backup_code",
    "txt_save_draft_passcode", "txt_load_draft_passcode", "txt_enc_load_passcode",
    "upl_draft_file", "upl_std_draft_file", "upl_enc_draft_file", "upl_logo",
    "_checksum"
}

def _is_system_or_widget_key(k):
    if k in EXCLUDED_SYSTEM_KEYS:
        return True
    if k.startswith("mob_editor") or k.startswith("upl_") or k.startswith("btn_") or k.startswith("chk_show_"):
        return True
    if "passcode" in k or "timeout" in k or "backup_code" in k:
        return True
    return False

def _is_continued_home_med(stat):
    return stat == "Currently continued in ward"

def _get_reconciled_meds_data(ss):
    home_meds_list = []
    continued_home_meds = []
    withheld_home_meds = []

    def _add_hm(chk_key, name_prefix, dose_key, stat_key, reason_key, default_dose=""):

        if ss.get(chk_key):

            dose = ss.get(dose_key) or default_dose
            stat = ss.get(stat_key) or ""
            reason = ss.get(reason_key, "") or ""

            # Original home medication
            m_name = f"{name_prefix} {dose}".strip()

            e_str = f"• {m_name} — [{stat or 'Status not selected'}]"

            if reason:
                e_str += f" (Reason: {reason})"

            home_meds_list.append(e_str)

            # Current ward medications
            if _is_continued_home_med(stat):

                ward_med_name = m_name

                # Special handling for Perindopril
                if chk_key == "chk_hm_perin":

                    action = ss.get(
                        "sel_hm_perin_action",
                        "Maintain same dose"
                    )

                    if action in [
                        "Increase dose in ward",
                        "Reduce dose in ward"
                    ]:

                        ward_dose = str(
                            ss.get("txt_hm_perin_ward_dose") or ""
                        ).strip()

                        if ward_dose:
                            ward_med_name = f"Perindopril {ward_dose}"
                        else:
                            ward_med_name = None

                if ward_med_name:
                    continued_home_meds.append(
                        (ward_med_name, stat, reason)
                    )

            elif stat in [
                "Withheld, KIV restart on discharge",
                "Withheld, review later outpt",
                "Discontinued"
            ]:

                withheld_home_meds.append(
                    (m_name, stat, reason)
                )


    _add_hm('chk_hm_perin', 'Perindopril', 'sel_hm_perin_dose', 'sel_hm_perin_stat', 'txt_hm_perin_reason', '4 mg OD')
    _add_hm('chk_hm_entresto', 'Entresto (Sacubitril/Valsartan)', 'sel_hm_entresto_dose', 'sel_hm_entresto_stat', 'txt_hm_entresto_reason', '50 mg BD')
    _add_hm('chk_hm_empa', 'Empagliflozin', 'sel_hm_empa_dose', 'sel_hm_empa_stat', 'txt_hm_empa_reason', '10 mg OD')
    _add_hm('chk_hm_dapa', 'Dapagliflozin', 'sel_hm_dapa_dose', 'sel_hm_dapa_stat', 'txt_hm_dapa_reason', '10 mg OD')
    _add_hm('chk_hm_atorva', 'Atorvastatin', 'sel_hm_atorva_dose', 'sel_hm_atorva_stat', 'txt_hm_atorva_reason', '40 mg OD')
    _add_hm('chk_hm_metformin', 'Metformin', 'sel_hm_metformin_dose', 'sel_hm_metformin_stat', 'txt_hm_metformin_reason', '500 mg BD')

    # SC Insulin
    if ss.get('chk_hm_ins'):
        type1 = ss.get('sel_hm_ins_t1', 'SC Actrapid')
        dose1 = ss.get('txt_hm_ins_d1', '')
        freq1 = ss.get('sel_hm_ins_f1', 'TDS')
        type2 = ss.get('sel_hm_ins_t2', 'None')
        dose2 = ss.get('txt_hm_ins_d2', '')
        freq2 = ss.get('sel_hm_ins_f2', 'ON')
        stat = ss.get('sel_hm_ins_stat', 'Continue in ward and discharge')
        reason = ss.get('txt_hm_ins_reason', '')
        m_name = f"SC Insulin: {type1} {dose1} {freq1}".strip()
        if type2 and type2 != 'None' and dose2.strip():
            m_name += f" + {type2} {dose2} {freq2}"
        e_str = f"• {m_name} — [{stat}]" + (f" (Reason: {reason})" if reason else "")
        home_meds_list.append(e_str)
        if _is_continued_home_med(stat):
            continued_home_meds.append((m_name, stat, reason))
        else:
            withheld_home_meds.append((m_name, stat, reason))
            
    _add_hm('chk_hm_glic_mr','Gliclazide MR','sel_hm_glic_mr_dose','sel_hm_glic_mr_stat',
            'txt_hm_glic_mr_reason','60 mg OD')
    if ss.get('chk_hm_glic_std'):
        dose = ss.get('sel_hm_glic_std_dose', '')
        freq = ss.get('sel_hm_glic_std_freq', '')
        stat = ss.get('sel_hm_glic_std_stat', '')
        reason = ss.get('txt_hm_glic_std_reason', '')

        m_name = f"Gliclazide {dose} {freq}".strip()

        home_meds_list.append(
            f"• {m_name} — [{stat}]"
            + (f" (Reason: {reason})" if reason else "")
        )

        if _is_continued_home_med(stat):
            continued_home_meds.append((m_name, stat, reason))
        else:
            withheld_home_meds.append((m_name, stat, reason))

    _add_hm('chk_hm_glyprin', 'Glyprin (Aspirin)', 'sel_hm_glyprin_dose', 'sel_hm_glyprin_stat', 'txt_hm_glyprin_reason', '100 mg OD')
    _add_hm('chk_hm_spiro', 'Spironolactone', 'sel_hm_spiro_dose', 'sel_hm_spiro_stat', 'txt_hm_spiro_reason', '25 mg OD')
    _add_hm('chk_hm_fruse', 'Frusemide', 'sel_hm_fruse_dose', 'sel_hm_fruse_stat', 'txt_hm_fruse_reason', '40 mg OD')
    _add_hm('chk_hm_amlo', 'Amlodipine', 'sel_hm_amlo_dose', 'sel_hm_amlo_stat', 'txt_hm_amlo_reason', '10 mg OD')
    _add_hm('chk_hm_felodipine', 'Felodipine', 'sel_hm_felod_dose', 'sel_hm_felod_stat', 'txt_hm_felod_reason', '5 mg OD')
    _add_hm('chk_hm_biso', 'Bisoprolol', 'sel_hm_biso_dose', 'sel_hm_biso_stat', 'txt_hm_biso_reason', '2.5 mg OD')
    _add_hm('chk_hm_metop', 'Metoprolol', 'sel_hm_metop_dose', 'sel_hm_metop_stat', 'txt_hm_metop_reason', '50 mg BD')
    _add_hm('chk_hm_carved', 'Carvedilol', 'sel_hm_carved_dose', 'sel_hm_carved_stat', 'txt_hm_carved_reason', '6.25 mg BD')
    _add_hm('chk_hm_prazo', 'Prazosin', 'sel_hm_prazo_dose', 'sel_hm_prazo_stat', 'txt_hm_prazo_reason', '1 mg TDS')
    _add_hm('chk_hm_o_aug', 'Oral Augmentin', 'sel_hm_o_aug_dose', 'sel_hm_o_aug_stat', 'txt_hm_o_aug_reason', '625 mg TDS')
    _add_hm('chk_hm_o_unasyn', 'Oral Unasyn', 'sel_hm_o_unasyn_dose', 'sel_hm_o_unasyn_stat', 'txt_hm_o_unasyn_reason', '375 mg BD')
    _add_hm('chk_hm_o_clinda', 'Oral Clindamycin', 'sel_hm_o_clinda_dose', 'sel_hm_o_clinda_stat', 'txt_hm_o_clinda_reason', '300 mg TDS')
    _add_hm('chk_hm_o_cloxa', 'Oral Cloxacillin', 'sel_hm_o_cloxa_dose', 'sel_hm_o_cloxa_stat', 'txt_hm_o_cloxa_reason', '500 mg QID')
    _add_hm('chk_hm_o_cipro', 'Oral Ciprofloxacin', 'sel_hm_o_cipro_dose', 'sel_hm_o_cipro_stat', 'txt_hm_o_cipro_reason', '500 mg BD')

    # Inhalers Pre-admission
    _add_hm('chk_hm_salb_mdi', 'MDI Salbutamol 100mcg', 'sel_hm_salb_mdi_dose', 'sel_hm_salb_mdi_stat', 'txt_hm_salb_mdi_reason', '2 puffs PRN')
    _add_hm('chk_hm_berodual', 'MDI Berodual', 'sel_hm_berodual_dose', 'sel_hm_berodual_stat', 'txt_hm_berodual_reason', '2 puffs PRN')
    _add_hm('chk_hm_spiriva', 'Respimat Spiriva 2.5mcg', 'sel_hm_spiriva_dose', 'sel_hm_spiriva_stat', 'txt_hm_spiriva_reason', '2 puffs OD')
    _add_hm('chk_hm_spiolto', 'Spiolto Respimat', 'sel_hm_spiolto_dose', 'sel_hm_spiolto_stat', 'txt_hm_spiolto_reason', '2 puffs OD')

    _add_hm('chk_hm_coralen', 'Coralen (Ivabradine)', 'sel_hm_coralen_dose', 'sel_hm_coralen_stat', 'txt_hm_coralen_reason', '5 mg BD')
    _add_hm('chk_hm_plavix', 'Plavix (Clopidogrel)', 'sel_hm_plavix_dose', 'sel_hm_plavix_stat', 'txt_hm_plavix_reason', '75 mg OD')
    _add_hm('chk_hm_brilinta', 'Brilinta (Ticagrelor)', 'sel_hm_brilinta_dose', 'sel_hm_brilinta_stat', 'txt_hm_brilinta_reason', '90 mg BD')
    _add_hm('chk_hm_digoxin', 'Digoxin', 'sel_hm_digoxin_dose', 'sel_hm_digoxin_stat', 'txt_hm_digoxin_reason', '0.125 mg OD')
    _add_hm('chk_hm_verapamil', 'Verapamil', 'sel_hm_verapamil_dose', 'sel_hm_verapamil_stat', 'txt_hm_verapamil_reason', '40 mg TDS')

    # Custom Home Meds
    if ss.get('chk_hm_custom') and ss.get('txt_hm_custom_name'):
        m_name = str(ss.get('txt_hm_custom_name', '')).strip()
        stat = ss.get('sel_hm_custom_stat', 'Continue in ward and discharge')
        reason = ss.get('txt_hm_custom_reason', '')
        if m_name:
            e_str = f"• {m_name} — [{stat}]" + (f" (Reason: {reason})" if reason else "")
            home_meds_list.append(e_str)
            if _is_continued_home_med(stat):
                continued_home_meds.append((m_name, stat, reason))
            else:
                withheld_home_meds.append((m_name, stat, reason))

    # Steroids
    pred_summary = ''
    if ss.get('chk_p_reg'):
        p_ind = ss.get('txt_p_ind', '')
        p_steps = []
        for i_p in range(1, 7):
            f_val = ss.get(f'sel_p_f{i_p}', 'OFF' if i_p > 3 else 'OD')
            if f_val and f_val != 'OFF':
                d_val = ss.get(f'sel_p_d{i_p}', '30 mg' if i_p==1 else ('20 mg' if i_p==2 else '10 mg'))
                dur_val = ss.get(f'sel_p_dur{i_p}', '5 days')
                prefix = f"Step {i_p}: " if i_p == 1 else f"Step {i_p}: Then "
                p_steps.append(f"  - {prefix}Prednisolone {d_val} {f_val} for {dur_val}")
        if p_steps:
            hdr = f"Oral Prednisolone Regimen (Indication: {p_ind}):" if p_ind else "Oral Prednisolone Regimen:"
            pred_summary = hdr + "\n" + "\n".join(p_steps)

    dexa_summary = ''
    if ss.get('chk_d_reg'):
        d_ind = ss.get('txt_d_ind', '')
        d_steps = []
        for i_d in range(1, 5):
            f_val = ss.get(f'sel_d_f{i_d}', 'OFF' if i_d > 2 else 'OD')
            if f_val and f_val != 'OFF':
                d_val = ss.get(f'sel_d_d{i_d}', '6 mg' if i_d==1 else '4 mg')
                dur_val = ss.get(f'sel_d_dur{i_d}', '5 days')
                prefix = f"Step {i_d}: " if i_d == 1 else f"Step {i_d}: Then "
                d_steps.append(f"  - {prefix}Dexamethasone {d_val} {f_val} for {dur_val}")
        if d_steps:
            hdr = f"Oral Dexamethasone Regimen (Indication: {d_ind}):" if d_ind else "Oral Dexamethasone Regimen:"
            dexa_summary = hdr + "\n" + "\n".join(d_steps)

    ste_custom_summary = ''
    if ss.get('chk_ste_custom'):
        ste_det = ss.get('txt_ste_custom', '').strip()
        if ste_det:
            ste_custom_summary = f"Other Steroid Regime: {ste_det}"
            
    live_reconciliation = ss.get("home_med_reconciliation")
            
    if live_reconciliation is not None:
        home_meds_list = live_reconciliation["home_meds_list"]
        continued_home_meds = live_reconciliation["continued_home_meds"]
        withheld_home_meds = live_reconciliation["withheld_home_meds"]

    return {
        'home_meds_list': home_meds_list,
        'continued_home_meds': continued_home_meds,
        'withheld_home_meds': withheld_home_meds,
        'pred_regimen_summary': pred_summary,
        'dexa_regimen_summary': dexa_summary,
        'ste_custom_summary': ste_custom_summary
    }

def _apply_draft_to_session_state(data_dict):
    if not isinstance(data_dict, dict):
        return
    for k, v in data_dict.items():
        if _is_system_or_widget_key(k):
            continue
        # Auto-convert YYYY-MM-DD date strings back to datetime.date objects for date_input widgets
        if isinstance(v, str) and re.match(r'^\d{4}-\d{2}-\d{2}$', v):
            try:
                v = datetime.datetime.strptime(v, '%Y-%m-%d').date()
            except Exception:
                pass
        st.session_state[k] = v
    # Force Streamlit to re-bind st.data_editor with fresh restored values
    st.session_state["draft_restore_version"] = st.session_state.get("draft_restore_version", 0) + 1
    for ed_k in ["mob_editor_labs", "mob_editor_abg", "df_labs_template", "df_abg_template"]:
        if ed_k in st.session_state:
            del st.session_state[ed_k]




def _get_active_inpatient_meds_summary(ss):
    meds = []
    # IV / Injectable & Nebs
    if ss.get('chk_in_unasyn'): meds.append(f"IV Unasyn {ss.get('sel_in_unasyn_d', '1.5g')} {ss.get('sel_in_unasyn_f', 'TDS')}")
    if ss.get('chk_in_aug'): meds.append(f"IV Augmentin {ss.get('sel_in_aug_d', '1.2g')} {ss.get('sel_in_aug_f', 'TDS')}")
    if ss.get('chk_in_cloxa_iv'): meds.append(f"IV Cloxacillin {ss.get('sel_in_cloxa_iv_d', '1g')} {ss.get('sel_in_cloxa_iv_f', 'QID')}")
    if ss.get('chk_in_cefaz_iv'): meds.append(f"IV Cefazolin {ss.get('sel_in_cefaz_iv_d', '1g')} {ss.get('sel_in_cefaz_iv_f', 'TDS')}")
    if ss.get('chk_in_mero'): meds.append(f"IV Meropenem {ss.get('sel_in_mero_d', '1g')} {ss.get('sel_in_mero_f', 'TDS')}")
    if ss.get('chk_in_tazo'): meds.append(f"IV Tazosin {ss.get('sel_in_tazo_d', '4.5g')} {ss.get('sel_in_tazo_f', 'TDS')}")
    if ss.get('chk_in_cefep'): meds.append(f"IV Cefepime {ss.get('sel_in_cefep_d', '1g')} {ss.get('sel_in_cefep_f', 'BD')}")
    if ss.get('chk_in_isoket'): meds.append(f"IV Isoket Infusion {ss.get('sel_in_isoket_rate', '2-20 mg/hr')}")
    if ss.get('chk_in_labetalol'): meds.append(f"IV Labetalol {ss.get('sel_in_labetalol_d', '20mg STAT')}")
    if ss.get('chk_in_ceftri'): meds.append(f"IV Ceftriaxone {ss.get('sel_in_ceftri_d', '1g')} {ss.get('sel_in_ceftri_f', 'OD')}")
    if ss.get('chk_in_fortum'): meds.append(f"IV Fortum {ss.get('sel_in_fortum_d', '1g')} {ss.get('sel_in_fortum_f', 'TDS')}")
    if ss.get('chk_in_hcort'): meds.append(f"IV Hydrocortisone {ss.get('sel_in_hcort_d', '100mg')} {ss.get('sel_in_hcort_f', 'TDS')}")
    if ss.get('chk_in_dexain'): meds.append(f"IV Dexamethasone {ss.get('sel_in_dexain_d', '6mg')} {ss.get('sel_in_dexain_f', 'OD')}")
    if ss.get('chk_in_panto'): meds.append(f"IV Pantoprazole {ss.get('sel_in_panto_d', '40mg')} {ss.get('sel_in_panto_f', 'OD')}")
    
    # Respiratory / Inhalers & IV Salbutamol
    if ss.get('chk_in_salb_iv'): meds.append(f"IVI Salbutamol {ss.get('sel_in_salb_iv_d', '5 mcg/min')}")
    if ss.get('chk_in_salb'): meds.append(f"Neb Salbutamol {ss.get('sel_in_salb_f', 'QID')}")
    if ss.get('chk_in_comb_neb'): meds.append(f"Neb Combivent {ss.get('sel_in_comb_f', 'QID')}")
    if ss.get('chk_in_gtn_neb'): meds.append("Neb GTN 5mg PRN")
    if ss.get('chk_in_pulm'): meds.append(f"Neb Pulmicort {ss.get('sel_in_pulm_d', '0.5mg BD')}")
    if ss.get('chk_in_acyclo'): meds.append(f"IV Acyclovir {ss.get('sel_in_acyclo_d', '500mg')} {ss.get('sel_in_acyclo_f', 'TDS')}")
    if ss.get('chk_in_salb_mdi'): meds.append(f"MDI Salbutamol {ss.get('sel_in_salb_mdi_f', '2 puffs PRN')}")
    if ss.get('chk_in_berodual'): meds.append(f"MDI Berodual {ss.get('sel_in_berodual_f', '2 puffs PRN')}")
    if ss.get('chk_in_spiriva'): meds.append(f"Respimat Spiriva {ss.get('sel_in_spiriva_f', '2 puffs OD')}")
    if ss.get('chk_in_spiolto'): meds.append(f"Spiolto Respimat {ss.get('sel_in_spiolto_f', '2 puffs OD')}")
    
    # Oral Meds
    if ss.get('chk_in_o_isordil'): meds.append(f"Oral Isordil 10mg {ss.get('sel_in_o_isordil_f', 'TDS')}")
    if ss.get('chk_in_o_imdur'): meds.append(f"Oral Imdur {ss.get('sel_in_o_imdur_d', '60mg')} OD")
    if ss.get('chk_in_o_vastarel'): meds.append("Oral Vastarel (Trimetazidine) 20mg TDS")
    if ss.get('chk_in_o_vildag'): meds.append(f"Oral Vildagliptin 50mg {ss.get('sel_in_o_vildag_f', 'BD')}")
    if ss.get('chk_in_o_aug'): meds.append(f"Oral Augmentin {ss.get('sel_in_o_aug_d', '625mg')} {ss.get('sel_in_o_aug_f', 'TDS')}")
    if ss.get('chk_in_o_unasyn'): meds.append(f"Oral Unasyn {ss.get('sel_in_o_unasyn_d', '375mg')} {ss.get('sel_in_o_unasyn_f', 'BD')}")
    if ss.get('chk_in_o_clinda'): meds.append(f"Oral Clindamycin {ss.get('sel_in_o_clinda_d', '300mg')} {ss.get('sel_in_o_clinda_f', 'TDS')}")
    if ss.get('chk_in_o_cloxa'): meds.append(f"Oral Cloxacillin {ss.get('sel_in_o_cloxa_d', '500mg')} {ss.get('sel_in_o_cloxa_f', 'QID')}")
    if ss.get('chk_in_o_cipro'): meds.append(f"Oral Ciprofloxacin {ss.get('sel_in_o_cipro_d', '500mg')} {ss.get('sel_in_o_cipro_f', 'BD')}")
    if ss.get('chk_in_o_felod'): meds.append(f"Oral Felodipine {ss.get('sel_in_o_felod_d', '5mg')} {ss.get('sel_in_o_felod_f', 'OD')}")
    if ss.get('chk_in_o_amlo'): meds.append(f"Oral Amlodipine {ss.get('sel_in_o_amlo_d', '5mg')} {ss.get('sel_in_o_amlo_f', 'OD')}")
    if ss.get('chk_in_o_prazo'): meds.append(f"Oral Prazosin {ss.get('sel_in_o_prazo_d', '1mg')} {ss.get('sel_in_o_prazo_f', 'BD')}")
    if ss.get('chk_in_o_biso'): meds.append(f"Oral Bisoprolol {ss.get('sel_in_o_biso_d', '2.5mg')} {ss.get('sel_in_o_biso_f', 'OD')}")
    if ss.get('chk_in_o_metop'): meds.append(f"Oral Metoprolol {ss.get('sel_in_o_metop_d', '50mg')} {ss.get('sel_in_o_metop_f', 'BD')}")
    if ss.get('chk_in_o_carved'): meds.append(f"Oral Carvedilol {ss.get('sel_in_o_carved_d', '6.25mg')} {ss.get('sel_in_o_carved_f', 'BD')}")
    if ss.get('chk_in_o_spiro'): meds.append(f"Oral Spironolactone {ss.get('sel_in_o_spiro_d', '25mg')} {ss.get('sel_in_o_spiro_f', 'OD')}")
    if ss.get('chk_in_o_fruse'): meds.append(f"Oral Frusemide {ss.get('sel_in_o_fruse_d', '40mg')} {ss.get('sel_in_o_fruse_f', 'OD')}")
    if ss.get('chk_in_o_dapa'): meds.append(f"Oral Dapagliflozin {ss.get('sel_in_o_dapa_d', '10mg')} {ss.get('sel_in_o_dapa_f', 'OD')}")
    if ss.get('chk_in_o_empa'): meds.append(f"Oral Empagliflozin {ss.get('sel_in_o_empa_d', '10mg')} {ss.get('sel_in_o_empa_f', 'OD')}")
    if ss.get('chk_in_o_plavix'): meds.append("Oral Plavix (Clopidogrel) 75mg OD")
    if ss.get('chk_in_o_brilinta'): meds.append(f"Oral Brilinta {ss.get('sel_in_o_bril_d', '90mg BD')}")
    
    custom = str(ss.get('txt_inmed_custom') or '').strip()

    if custom:
        meds.append(f"Others/Infusions: {custom}")
        
    return ", ".join(meds) if meds else "As prescribed on chart"

# ==========================================
# CONFIRMED DISCHARGE MEDICATIONS FORMATTER
# ==========================================
def _get_confirmed_discharge_meds_summary(ss):

    meds = ss.get("confirmed_discharge_meds", []) or []
    pending = ss.get("pending_discharge_meds", []) or []

    lines = ["FINAL CONFIRMED DISCHARGE MEDICATIONS:"]

    count = 0

    for med in meds:

        original = str(
            med.get("original") or ""
        ).strip()

        regimen = str(
            med.get("regimen") or ""
        ).strip()

        decision = str(
            med.get("decision") or ""
        ).strip()

        reason = str(
            med.get("reason") or ""
        ).strip()

        if not original or not regimen:
            continue

        count += 1

        lines.append(f"\n{count}. Medication: {original}")
        lines.append(f"   Confirmed Discharge Regimen: {regimen}")
        lines.append(f"   Decision: {decision}")

        if reason:
            lines.append(f"   Reason/Notes: {reason}")

    if count == 0:
        lines.append("No complete confirmed discharge medications recorded.")

    if pending:
        lines.append("\nPENDING MEDICATION DECISIONS:")

        for name in pending:
            lines.append(f"- {name}")

    return "\n".join(lines)

# ==========================================
# COMPLETED POCUS SUMMARY HELPER
# ==========================================

def _get_completed_pocus_summary(ss):

    findings = []

    if ss.get("sel_pocus_heart_status") == "Done":
        detail = str(ss.get("txt_pocus_heart", "") or "").strip()
        findings.append(
            f"Cardiac: {detail or 'Performed; findings not recorded'}"
        )

    if ss.get("sel_pocus_lung_status") == "Done":
        detail = str(ss.get("txt_pocus_lung", "") or "").strip()
        lus = ss.get("num_lus_score")

        text = f"Lung: {detail or 'Performed; findings not recorded'}"

        if lus is not None:
            text += f" | LUS: {lus}"

        findings.append(text)

    if ss.get("sel_pocus_vessels_status") == "Done":
        ivc = ss.get("num_ivc_diam")
        coll = ss.get("sel_ivc_coll", "Not Examined")
        vexus = ss.get("sel_vexus_grade", "Not Done")

        parts = []

        if ivc is not None:
            parts.append(f"IVC: {ivc} cm")

        if coll != "Not Examined":
            parts.append(f"Collapsibility: {coll}")

        if vexus != "Not Done":
            parts.append(f"VExUS: {vexus}")

        findings.append(
            "Vascular: "
            + (", ".join(parts) or "Performed; findings not recorded")
        )

    if ss.get("sel_dvt_status") == "Done":
        detail = str(ss.get("txt_dvt_remarks", "") or "").strip()
        findings.append(
            f"DVT assessment: {detail or 'Performed; findings not recorded'}"
        )

    return "\n".join(findings)

def _get_new_discharge_meds(ss):

    med_map = [
        ("Pantoprazole", "chk_m_panto", "40mg OD"),
        ("Calcium Carbonate", "chk_m_caco3",
         f"{ss.get('sel_caco_dose', '1 g')} {ss.get('sel_caco_freq', 'BD')}"),
        ("Rocaltrol", "chk_m_rocal",
         f"{ss.get('sel_rocal_dose', '0.25 mcg')} {ss.get('sel_rocal_freq', 'OD')}"),
        ("SGLT2i", "chk_m_sglt2",
         ss.get("sel_sglt2_choice", "Dapagliflozin 10mg OD")),
        ("Spironolactone", "chk_m_spiro",
         f"{ss.get('sel_spiro_dose', '25 mg')} {ss.get('sel_spiro_freq', 'OD')}"),
        ("Frusemide", "chk_m_fruse",
         f"{ss.get('sel_fruse_dose', '40 mg')} {ss.get('sel_fruse_freq', 'OD')}"),
        ("Amlodipine", "chk_m_amlo",
         f"{ss.get('sel_amlo_dose', '5 mg')} {ss.get('sel_amlo_freq', 'OD')}"),
        ("Glyprin / Aspirin", "chk_m_glyprin", "100mg OD"),
        ("Atorvastatin", "chk_m_atorva",
         f"{ss.get('sel_atorva_dose', '40 mg')} {ss.get('sel_atorva_freq', 'ON')}"),
        ("Bisoprolol", "chk_m_biso",
         f"{ss.get('sel_biso_dose', '2.5 mg')} {ss.get('sel_biso_freq', 'OD')}"),
        ("Perindopril", "chk_m_perin",
         f"{ss.get('sel_perin_dose', '4 mg')} {ss.get('sel_perin_freq', 'OD')}"),
        ("ARNI", "chk_m_arni",
         f"{ss.get('sel_arni_dose', '50 mg')} {ss.get('sel_arni_freq', 'BD')}"),
        ("Metformin", "chk_m_metformin",
         f"{ss.get('sel_met_form', 'IR')} {ss.get('sel_met_dose', '500 mg')} {ss.get('sel_met_freq', 'BD')}"),
        ("Gliclazide", "chk_m_gliclazide",
         f"{ss.get('sel_glic_form', 'MR')} {ss.get('sel_glic_dose', '60 mg')} {ss.get('sel_glic_freq', 'OD')}"),
        ("Prazosin", "chk_m_prazosin",
         f"{ss.get('sel_prazo_dose', '1 mg')} {ss.get('sel_prazo_freq', 'TDS')}"),
        ("Zincofer", "chk_m_zincofer",
         f"{ss.get('sel_zinc_dose', '1 tablet')} {ss.get('sel_zinc_freq', 'OD')}"),
        ("Vitamins", "chk_m_vit",
         f"{ss.get('sel_vit_dose', '1 tablet')} {ss.get('sel_vit_freq', 'OD')}"),
        ("Syp Morphine", "chk_m_morphine",
         f"{ss.get('txt_morph_dose', '5mg')} {ss.get('sel_morph_freq', 'PRN')}"),
        ("Paracetamol", "chk_m_pcm",
         f"{ss.get('sel_pcm_dose', '1 g')} {ss.get('sel_pcm_freq', 'QID PRN')}")
    ]

    selected = []

    for name, key, dose in med_map:
        if ss.get(key, False):
            selected.append((name, dose))

    return selected


def _on_click_copy_live(text_key):
    patient_name = st.session_state.get('patient_name', '')
    rn_mrn = st.session_state.get('rn_mrn', '')
    ward_bed = st.session_state.get('ward_bed', '')
    vmo_name = st.session_state.get('txt_vmo_name', '') or st.session_state.get('txt_vmo_name_tab7', '') or 'Dr Carmen Koay Gaik Bee'
    
    dt_val = st.session_state.get('dt_wr_first') or st.session_state.get('dt_wr_first_block')
    review_date_str = dt_val.strftime('%d/%m/%Y') if dt_val else '14/12/2026'

    numbered_prob_text = _get_numbered_problem_list_text(st.session_state)
    hx_str = st.session_state.get('txt_history', '').strip()

    mult_frailty_top = st.session_state.get('mult_frailty', [])
    frailty_sel_top = ', '.join(mult_frailty_top) if isinstance(mult_frailty_top, list) else str(mult_frailty_top)
    nyha_top = st.session_state.get('sel_nyha_mets', '')
    notes_top = st.session_state.get('txt_func_notes', '')

    func_parts = []
    if frailty_sel_top: func_parts.append(f"Mobility / Frailty: {frailty_sel_top}")
    if nyha_top and nyha_top != "Not Specified": func_parts.append(f"NYHA / Capacity: {nyha_top}")
    if notes_top: func_parts.append(f"ADL Notes: {notes_top}")
    func_summary_str = " | ".join(func_parts) if func_parts else "NIL recorded"

    live_gcs_loc = st.session_state.get('sel_gcs_loc', 'Active / Alert')
    live_gcs_num = st.session_state.get('num_gcs_score', 0)
    live_color = st.session_state.get('sel_pt_color', 'Pink')
    live_resp_list = st.session_state.get('mult_resp_pattern', ['Normal'])
    live_resp_str = ", ".join(live_resp_list) if isinstance(live_resp_list, list) and live_resp_list else "Normal"
    exam_txt = st.session_state.get('txt_examination', '').strip()

    live_hr = st.session_state.get('num_hr_bpm', 0)
    live_sbp = st.session_state.get('num_sbp_mmHg', 0)
    live_dbp = st.session_state.get('num_dbp_mmHg', 0)
    live_rr = st.session_state.get('num_rr_min', 0)
    live_spo2 = st.session_state.get('num_spo2_pct', 0)
    live_fio2 = st.session_state.get('num_fio2_pct', 0)
    live_pao2 = st.session_state.get('num_pao2_mmHg', 0.0)
    live_paco2 = st.session_state.get('num_paco2_mmHg', 0.0)
    live_ph = st.session_state.get('num_abg_ph', 0.0)
    live_target_m = st.session_state.get('num_target_map', 0.0)

    live_p_vol = st.session_state.get('sel_pulse_vol', 'Normal')
    live_p_rhythm = st.session_state.get('sel_pulse_rhythm', 'Regular')
    gcs_str = f"GCS {live_gcs_num}/15 ({live_gcs_loc})" if live_gcs_num > 0 else f"LOC: {live_gcs_loc}"

    l_map = round(live_dbp + (live_sbp - live_dbp) / 3.0, 1) if (live_sbp > 0 and live_dbp > 0) else 0.0
    l_si = round(live_hr / live_sbp, 2) if (live_hr > 0 and live_sbp > 0) else 0.0
    fio2_calc = live_fio2 if live_fio2 > 0 else 21
    l_pf = round(live_pao2 / (fio2_calc / 100.0), 1) if live_pao2 > 0 else 0.0
    l_sf = round((live_spo2 / fio2_calc) * 100.0, 1) if live_spo2 > 0 else 0.0
    l_rox = round((live_spo2 / fio2_calc) / (live_rr if live_rr > 0 else 1.0), 2) if (live_spo2 > 0 and live_rr > 0) else 0.0
    target_m_val = live_target_m if live_target_m > 0 else 65.0
    m_stat = "Target Met" if l_map >= target_m_val else f"Below Target ({target_m_val})"

    ino_needed = st.session_state.get('sel_inotropes_needed', 'No')
    ino_list = st.session_state.get('mult_inotropes_ward', [])
    active_ino_list = [x for x in ino_list if x != 'Nil / None'] if isinstance(ino_list, list) else []
    ino_rem = st.session_state.get('txt_inotropes_remarks', '').strip()

    g_d = str(st.session_state.get('txt_inotropes_max_dose', '') or '').strip()
    if not g_d: g_d = str(st.session_state.get('txt_plan_ino_final_dose', '') or '').strip()
    if not g_d and st.session_state.get('num_inp_wt_dose'):
        calc_d_val = st.session_state.get('num_inp_wt_dose')
        if float(calc_d_val or 0) > 0: g_d = f"{calc_d_val} mcg/kg/min"

    g_r = str(st.session_state.get('txt_inotropes_max_rate', '') or '').strip()
    if not g_r and st.session_state.get('num_inp_rate_val'):
        calc_r_val = st.session_state.get('num_inp_rate_val')
        if float(calc_r_val or 0) > 0: g_r = f"{calc_r_val} mL/hr"
    
    ino_item_strings = []
    for item_name in active_ino_list:
        k_s = item_name.lower().replace(' ', '_').replace('/', '_')
        d_v = str(st.session_state.get(f"txt_ino_dose_{k_s}", "") or "").strip()
        r_v = str(st.session_state.get(f"txt_ino_rate_{k_s}", "") or "").strip()
        
        if not d_v: d_v = g_d
        if not r_v: r_v = g_r

        item_str = item_name
        sub = []
        if d_v:
            if not any(u in d_v.lower() for u in ['mcg', 'mg', 'u', 'unit']):
                d_v += " u/min" if 'vasopressin' in item_name.lower() else " mcg/kg/min"
            sub.append(f"Dose: {d_v}")
        if r_v:
            if not any(u in r_v.lower() for u in ['ml', 'hr']):
                r_v += " mL/hr"
            sub.append(f"Rate: {r_v}")
        if sub: item_str += f" ({' | '.join(sub)})"
        ino_item_strings.append(item_str)
        
    if not ino_item_strings and ino_needed == 'Yes':
        sub = []
        if g_d: sub.append(f"Dose: {g_d}")
        if g_r: sub.append(f"Rate: {g_r}")
        if sub: ino_item_strings.append(f"Inotropes ({' | '.join(sub)})")
        
    ino_full_summary = " | ".join(ino_item_strings) if ino_item_strings else ""
    inotropes_phrase = " Inotropes: Off / None" if (ino_needed != 'Yes' or not ino_full_summary) else f" Inotropes: {ino_full_summary}"
    
    live_crt = st.session_state.get('num_crt_sec', 0.0)
    live_lac = st.session_state.get('num_serum_lactate', 0.0)
    live_dxt = st.session_state.get('txt_dxt', '').strip()
    live_ketone = st.session_state.get('txt_ketone', '').strip()
    live_uo = st.session_state.get('txt_uo', '').strip()

    hr_line = f"HR {live_hr} bpm ({live_p_vol}, {live_p_rhythm})" if live_hr > 0 else "HR 90 bpm (Normal, Regular)"
    bp_line = f"BP {live_sbp}/{live_dbp} mmHg (MAP {l_map} mmHg [{m_stat}]{inotropes_phrase} | Shock Index {l_si})" if (live_sbp > 0 and live_dbp > 0) else f"BP 120/80 mmHg (MAP 93.3 mmHg [Target Met]{inotropes_phrase} | Shock Index 0.75)"
    rr_line = f"RR {live_rr}/min ({live_resp_str})" if live_rr > 0 else "RR 18/min (Normal)"
    
    spo2_val_str = f"SpO2 {live_spo2}% (FiO2 {fio2_calc}%" if live_spo2 > 0 else "SpO2 98% (FiO2 21%"
    if l_pf > 0:
        spo2_val_str += f", P/F {l_pf}, ROX {l_rox})"
    else:
        spo2_val_str += ", P/F 381.0, ROX 0.26)"
    
    ph_line = f"pH {live_ph}, Periphery: {live_color}" if live_ph > 0 else f"pH 7.4, Periphery: {live_color}"
    
    gcs_crt_line = f"{gcs_str}"
    if live_crt > 0: gcs_crt_line += f", CRT {live_crt}s"
    if live_lac > 0: gcs_crt_line += f", Lactate {live_lac} mmol/L"
    
    mon_items = []
    if live_dxt: mon_items.append(f"DXT: {live_dxt}")
    if live_ketone: mon_items.append(f"Ketone: {live_ketone}")
    if live_uo: mon_items.append(f"U/O: {live_uo}")
    if mon_items:
        gcs_crt_line += f" | {', '.join(mon_items)}"

    pocus_heart_status = st.session_state.get('sel_pocus_heart_status', 'Not Done')
    live_pocus_h = st.session_state.get('txt_pocus_heart', '').strip()
    cardiac_str = f"Cardiac: {live_pocus_h}" if (pocus_heart_status == 'Done' and live_pocus_h) else "Cardiac: Examined / Normal"

    pocus_lung_status = st.session_state.get('sel_pocus_lung_status', 'Not Done')
    rad_lung_mode = st.session_state.get('rad_lung_mode', '12-Zone Assessment (Score /36)')
    live_pocus_l = st.session_state.get('txt_pocus_lung', '').strip()
    live_lus_score = st.session_state.get('num_lus_score', 0)
    lung_str = f"LUS ({rad_lung_mode}): {live_lus_score}" + (f" ({live_pocus_l})" if live_pocus_l else "") if pocus_lung_status == 'Done' else "Lung: Examined / Normal"

    pocus_vessels_status = st.session_state.get('sel_pocus_vessels_status', 'Not Done')
    live_ivc_d = st.session_state.get('num_ivc_diam', 0.0)
    live_ivc_c = st.session_state.get('sel_ivc_coll', 'Not Examined')
    live_vexus = st.session_state.get('sel_vexus_grade', 'Not Done')
    vessels_str = f"IVC: {live_ivc_d}cm ({live_ivc_c}) [{live_vexus}]" if pocus_vessels_status == 'Done' else "IVC: Normal / Collapsible"

    interp_fluid_hemo = st.session_state.get('txt_interp_fluid_hemo_status', '').strip()
    interp_overall = st.session_state.get('txt_overall_interpretation', '').strip()

    interp_parts = []
    if interp_fluid_hemo: interp_parts.append(f"Fluid/Hemo Status: {interp_fluid_hemo}")
    if interp_overall: interp_parts.append(f"Master Impression: {interp_overall}")
    pocus_interp_str = " | ".join(interp_parts) if interp_parts else "See POCUS notes"

    pocus_line_str = f"{cardiac_str} | {lung_str} | {vessels_str}"

    live_resus_rec = st.session_state.get('sel_resus_recommendation', 'Full Code')
    resus_plan_notes = st.session_state.get('txt_resus_discussion', '').strip() or st.session_state.get('txt_sec12_others', '').strip() or 'Full active ward resuscitation & management'

    latest_ix_summary = _get_latest_investigations_reviewed_summary(st.session_state)
    labs_plan_str = ", ".join(
        st.session_state.get("mult_plan_ix_1", [])
        + st.session_state.get("mult_plan_ix_2", [])
    )
    img_plan_str = ", ".join(
        st.session_state.get("mult_plan_img_1", [])
        + st.session_state.get("mult_plan_img_2", [])
    )

    meds_summary_str = _get_active_inpatient_meds_summary(st.session_state) or "As prescribed on chart"

    iv_given = st.session_state.get('sel_iv_fluid_given', 'No')
    live_drip_type = st.session_state.get('sel_fluid_type', 'Nil / None')
    live_ivd_reg = st.session_state.get('txt_ivd_regime', '').strip()
    fluid_targets = st.session_state.get('mult_fluid_target', ['Aim Neutral'])
    fluid_target_str = ", ".join(fluid_targets) if isinstance(fluid_targets, list) and fluid_targets else "Aim Neutral"
    fluid_plan_str = f"Aim balance: {fluid_target_str}"
    if iv_given == 'Yes' and live_drip_type != 'Nil / None':
        fluid_plan_str = f"IVD {live_drip_type} ({live_ivd_reg if live_ivd_reg else 'Maintenance'}) | {fluid_plan_str}"

    plan_resp = _get_dynamic_resp_plan(st.session_state)

    plan_ino_action = st.session_state.get('sel_plan_ino_action', 'Keep Same')
    plan_cvs = st.session_state.get('txt_plan_cvs', '').strip()
    if not plan_cvs:
        plan_cvs = f"Action: {plan_ino_action} | Inotropes: Off / None"
    plan_fluid = st.session_state.get('txt_plan_fluid', '').strip() or fluid_plan_str
    plan_dm = st.session_state.get('txt_plan_dm', '').strip() or "None / Not Required"
    plan_family = st.session_state.get('txt_plan_family', '').strip()
    plan_abx = st.session_state.get('txt_plan_abx', '').strip() or "Cont current ABX regimen"
    
    plan_standard = st.session_state.get('txt_plan_standard', '').strip() or 'Chest physio, Deep breathing exercise, Limb physio, Rest in bed, VTE prophylaxis as charted'

    plan_dis_date = st.session_state.get('txt_plan_dis_date', '').strip()
    mult_fup_plan = st.session_state.get('mult_fup_plan', [])
    fup_str = ", ".join(mult_fup_plan) if isinstance(mult_fup_plan, list) and mult_fup_plan else "AIM Rapid Review Clinic follow-up in 2 weeks"
    plan_dis_fup = st.session_state.get('txt_plan_dis_fup', '').strip() or fup_str
    ss = st.session_state
    # DXT TOP-UP CHART SUMMARY

    insulin = ss.get("sel_dxt_insulin", "")
    chart = ss.get("sel_dxt_chart", "")

    dxt_summary = ""

    if chart == "Chart 1":

        dxt_summary = (
            f"DXT Top-Up Chart 1 - {insulin}\n"
            f"8-12 mmol/L: {ss.get('dxt_c1_a', 0)} units\n"
            f"12.1-16 mmol/L: {ss.get('dxt_c1_b', 6)} units\n"
            f"16.1-20 mmol/L: {ss.get('dxt_c1_c', 8)} units\n"
            f"20.1-24 mmol/L: {ss.get('dxt_c1_d', 10)} units\n"
            f">24 mmol/L: Inform MO"
        )

    elif chart == "Chart 2":

        dxt_summary = (
            f"DXT Top-Up Chart 2 - {insulin}\n"
            f"8-14 mmol/L: {ss.get('dxt_c2_a', 4)} units\n"
            f"14.1-20 mmol/L: {ss.get('dxt_c2_b', 6)} units\n"
            f"20.1-24 mmol/L: {ss.get('dxt_c2_c', 8)} units\n"
            f">24 mmol/L: Inform MO"
        )

    elif chart == "Custom":

        dxt_summary = (
            f"DXT Top-Up Custom Chart - {insulin}\n"
            f"{ss.get('txt_dxt_custom', '')}"
        )

    # ========================================
    # DRAINAGE / ASPIRATE SUMMARY
    # ========================================

    drainage_summary = ""

    if ss.get("chk_drainage", False):

        drain_type = ss.get("sel_drain_type") or ""
        drain_output = ss.get("num_drain_output")
        drain_appearance = ss.get("sel_drain_appearance") or ""
        drain_remarks = str(
            ss.get("txt_drain_remarks") or ""
        ).strip()

        if drain_type:

            drainage_summary = (
                f"\nDrainage / Aspirate: {drain_type}"
            )

            if drain_output is not None:
                drainage_summary += (
                    f" | Output: {drain_output} mL/24h"
                )

            if drain_appearance:
                drainage_summary += (
                    f" | Appearance: {drain_appearance}"
                )

            if drain_remarks:
                drainage_summary += (
                    f"\nRemarks: {drain_remarks}"
                )


    plan_acute_block = f"""A. Acute Management Plan
1) Respiratory & Oxygenation: {plan_resp}
2) Circulatory & Inotropes: {plan_cvs}
3) Fluid Strategy & Balance: {plan_fluid} {drainage_summary}
 | IV & Oral Meds: {meds_summary_str}
4) Glycemic Management: {plan_dm}
DXT Top-Up: {dxt_summary}"""
    if plan_family:
        plan_acute_block += f"\n5) Family Communication & Direction of Care: {plan_family}"
        plan_acute_block += f"\n6) Antibiotics: {plan_abx}\n"
        plan_acute_block += f"\n7) Standard Supportive Care: {plan_standard}"

    plan_dis_block = f"""\n\nB. Long Term / Discharge Plan
1) Target Discharge Date: {plan_dis_date if plan_dis_date else 'KIV upon clinical stability'}
2) Continued Follow-Up: {plan_dis_fup}
3) Prepare Discharge Summary
4) Pharmacist Counselling"""

    st.session_state[text_key] = f"""ACUTE INTERNAL MEDICINE — WARD ROUND REVIEW NOTE

Patient: {patient_name or 'NIL'} | RN/MRN: {rn_mrn or 'NIL'} | Ward/Bed: {ward_bed or 'NIL'}
Physician: {vmo_name} | Review Date: {review_date_str}
--------------------------------------------------------------------------------
📌 WARD REVIEW [{review_date_str}]

• 1. Problem List & Clinical History:
{numbered_prob_text}

Clinical History (Hx): {hx_str if hx_str else 'NIL'}

Functional Status & Capacity:
• {func_summary_str}

• 2. VS, Hemodynamics, General Condition & Physical Exam (O/E):
• General Condition: {live_gcs_loc} (GCS {live_gcs_num}/15), Color: {live_color}, Resp Pattern: {live_resp_str}
• Physical Examination (O/E): {exam_txt if exam_txt else 'Alert, pink. Chest clear, CVS S1 S2, Abdomen soft.'}
• Vitals & Hemodynamics:
  {hr_line}
  {bp_line}
  {rr_line}
  {spo2_val_str}
  {ph_line}
  {gcs_crt_line}

• 3. Bedside POCUS & Diagnostics:
• POCUS & VExUS: {pocus_line_str}
• Clinical Interpretation: {pocus_interp_str}

• 4. Resuscitation Directive & Ceiling of Care:
• Directive: {live_resus_rec} | Plan: {resus_plan_notes}

• 5. Recent / Latest Investigations & Diagnostics Reviewed:
{latest_ix_summary}

• 6. Planned Repeat Investigations & Imaging:
• Selected Repeat Labs: {labs_plan_str}
• Selected Repeat Imaging: {img_plan_str}

• 7. Ward Round Management Plan:
{plan_acute_block}
{plan_dis_block}
"""


def _get_p_u(item):
    if isinstance(item, (tuple, list)):
        p = item[0]
        u = item[1] if len(item) > 1 else ""
        return p, u
    return str(item), ""


def _get_export_context(ss):
    mult_frailty_top = ss.get('mult_frailty', [])
    frailty_sel_top = ', '.join(mult_frailty_top) if isinstance(mult_frailty_top, list) else str(mult_frailty_top)
    nyha_top = ss.get('sel_nyha_mets', '')
    notes_top = ss.get('txt_func_notes', '')

    labs_summary, img_summary = _get_planned_ix_and_img_summary(ss)
    func_parts = []
    if frailty_sel_top:
        func_parts.append(f"Mobility / Frailty: {frailty_sel_top}")
    if nyha_top and nyha_top != "Not Specified":
        func_parts.append(f"NYHA / Exercise Capacity: {nyha_top}")
    if notes_top:
        func_parts.append(f"Remarks: {notes_top}")
    func_summary_str = " | ".join(func_parts) if func_parts else "NIL recorded"

    num_sbp_mmHg = ss.get('num_sbp_mmHg', 0)
    num_dbp_mmHg = ss.get('num_dbp_mmHg', 0)
    num_hr_bpm = ss.get('num_hr_bpm', 0)
    num_pao2_mmHg = ss.get('num_pao2_mmHg', 0.0)
    num_fio2_pct = ss.get('num_fio2_pct', 0)
    num_spo2_pct = ss.get('num_spo2_pct', 0)
    num_rr_min = ss.get('num_rr_min', 0)
    num_paco2_mmHg = ss.get('num_paco2_mmHg', 0.0)

    calc_map = round(num_dbp_mmHg + (num_sbp_mmHg - num_dbp_mmHg) / 3.0, 1) if num_sbp_mmHg > 0 else 0.0
    calc_shock_index = round(num_hr_bpm / num_sbp_mmHg, 2) if num_sbp_mmHg > 0 else 0.0
    calc_pf_ratio = round(num_pao2_mmHg / (num_fio2_pct / 100.0), 1) if num_fio2_pct > 0 else 0.0
    calc_sf_ratio = round((num_spo2_pct / num_fio2_pct) * 100.0, 1) if num_fio2_pct > 0 else 0.0
    calc_rox_index = round((num_spo2_pct / num_fio2_pct) / (num_rr_min if num_rr_min > 0 else 1.0), 2) if num_fio2_pct > 0 else 0.0

    num_target_map = ss.get('num_target_map', 0.0)
    target_m_val = num_target_map if num_target_map > 0 else 65.0
    m_stat = "Target Met" if calc_map >= target_m_val else f"Below Target ({target_m_val})"


    # TCA / Follow-up variables (Calculated early for format templates)
    tca_kk_dt = ss.get('dt_tca_kk')
    tca_kk_txt = ss.get('txt_tca_kk', '').strip()
    tca_kk_str = tca_kk_dt.strftime('%d/%m/%Y') if tca_kk_dt else (tca_kk_txt if tca_kk_txt else 'Nil / Not Set')
    
    tca_subspec_dt = ss.get('dt_tca_subspec')
    tca_subspec_str = tca_subspec_dt.strftime('%d/%m/%Y') if tca_subspec_dt else 'Nil / Not Set'
    tca_subspec_name = ss.get('txt_tca_subspec_name', '').strip()

    tca_img_dt = ss.get('dt_tca_imaging')
    tca_img_str = tca_img_dt.strftime('%d/%m/%Y') if tca_img_dt else 'Nil / Not Set'
    tca_img_type = ss.get('txt_tca_imaging_type', '').strip()

    tca_intervention_dt = ss.get('dt_tca_intervention')
    tca_intervention_str = tca_intervention_dt.strftime('%d/%m/%Y') if tca_intervention_dt else 'Nil / Not Set'
    tca_intervention_type = ss.get('txt_tca_intervention_type', '').strip()

    tca_special_ix_dt = ss.get('dt_tca_special_ix')
    tca_special_ix_str = tca_special_ix_dt.strftime('%d/%m/%Y') if tca_special_ix_dt else 'Nil / Not Set'
    tca_special_ix_type = ss.get('txt_tca_special_ix_type', '').strip()

    # 7-Point Plan & Repeat Ix Variables (Defined early for summary formats)
    p_resp = ss.get('txt_plan_resp', '').strip()
    p_cvs = ss.get('txt_plan_cvs', '').strip()
    p_feed = ss.get('txt_plan_feeding', '').strip()
    p_fluid = ss.get('txt_plan_fluid', '').strip()
    p_abx = ss.get('txt_plan_abx', '').strip()
    p_tca = ss.get('txt_plan_tca', '').strip()
    p_hd = ss.get('txt_plan_hd', '').strip()

    rpt_labs = ss.get('txt_rpt_labs', '').strip()
    dt_rpt_labs = ss.get('dt_rpt_labs')
    dt_labs_str = dt_rpt_labs.strftime('%d/%m/%Y') if dt_rpt_labs else ''

    rpt_img = ss.get('txt_rpt_imaging', '').strip()
    dt_rpt_img = ss.get('dt_rpt_imaging')
    dt_img_str = dt_rpt_img.strftime('%d/%m/%Y') if dt_rpt_img else ''

    plan_dis_dt = ss.get('dt_plan_dis_target')
    plan_dis_date = plan_dis_dt.strftime('%d/%m/%Y') if plan_dis_dt else ''
    plan_dis_fup = ss.get('txt_plan_dis_fup', '').strip()


    # Demographics & Metadata
    patient_name = ss.get('patient_name', '')
    rn_mrn = ss.get('rn_mrn', '')
    ic_passport = ss.get('ic_passport', '')
    age_sex = ss.get('age_sex', '')
    
    adm_dt = ss.get('adm_date')
    adm_date = adm_dt.strftime('%d/%m/%Y') if adm_dt else ''
    
    dis_dt = ss.get('dis_date')
    dis_date = dis_dt.strftime('%d/%m/%Y') if dis_dt else ''
    
    referral_place = ss.get('referral_place', '')
    referral_other = ss.get('referral_other', '')
    ward_bed = ss.get('ward_bed', '')
    vmo_name = ss.get('txt_vmo_name', '') or ss.get('txt_vmo_name_tab7', '')
    attending_dr = ss.get('attending_dr', '')
    subspec_team = ss.get('subspec_team', '')
    contact_num = ss.get('contact_num', '')
    caretaker = ss.get('caretaker', '')
    address = ss.get('address', '')
    
    # Primary Problems & Diagnoses
    p_ccf = ss.get('chk_p_ccf', False)
    p_apo = ss.get('chk_p_apo', False)
    p_copd = ss.get('chk_p_copd', False)
    p_bronch = ss.get('chk_p_bronch', False)
    bronch_type = ss.get('sel_bronch_type', '')
    bronch_detail = ss.get('txt_bronch_detail', '')
    p_ild = ss.get('chk_p_ild', False)
    ild_type = ss.get('sel_ild_type', '')
    ild_detail = ss.get('txt_ild_detail', '')
    p_sepsis = ss.get('chk_p_sepsis', False)
    sepsis_source = ss.get('txt_sepsis_source', '')
    p_poisoning = ss.get('chk_p_poisoning', False)
    poisoning_detail = ss.get('txt_poisoning_detail', '')
    p_pneu = ss.get('chk_p_pneu', False)
    pneu_type = ss.get('sel_pneu_type', '')
    pneu_detail = ss.get('txt_pneu_detail', '')
    p_snake = ss.get('chk_p_snake', False)
    snake_detail = ss.get('txt_snake_detail', '')
    p_acs = ss.get('chk_p_acs', False)
    acs_type = ss.get('sel_acs_type', '')
    acs_timi = ss.get('txt_acs_timi', '')
    p_pe = ss.get('chk_p_pe', False)
    pe_category = ss.get('sel_pe_cat_2026', '')
    pe_resp_mod = ss.get('sel_pe_resp_mod_2026', '')
    p_stroke_pri = ss.get('chk_p_stroke_pri', False)
    stroke_type = ss.get('sel_stroke_type_pri', '')
    stroke_subtype = ss.get('sel_stroke_ischemic_sub', '') or ss.get('txt_stroke_hem_detail', '')
    nihss_score = ss.get('txt_nihss_score', '')
    p_withdrawal = ss.get('chk_p_withdrawal', False)
    withdrawal_type = ss.get('sel_withdrawal_type', '')
    p_seizure = ss.get('chk_p_seizure', False)
    seizure_type = ss.get('sel_seizure_type', '')
    seizure_detail = ss.get('txt_seizure_detail', '')
    p_syncope = ss.get('chk_p_syncope', False)
    syncope_remarks = ss.get('txt_p_syncope_remarks', '')
    p_biliary_sepsis = ss.get('chk_p_biliary_sepsis', False)
    biliary_subtypes = ss.get('mult_p_biliary_subtype', []) or []
    biliary_remarks = ss.get('txt_p_biliary_remarks', '')
    p_arrhythmia = ss.get('chk_p_arrhythmia', False)
    p_arrhythmia_detail = ss.get('txt_p_arrhythmia_detail', '')
    other_primary = ss.get('txt_other_primary', '')
    
    # Secondary Problems
    s_acs = ss.get('chk_s_acs', False)
    s_aki = ss.get('chk_s_aki', False)
    aki_cause = ss.get('txt_aki_cause', '')
    s_ards = ss.get('chk_s_ards', False)
    ards_severity = ss.get('sel_ards_sev', '')
    s_rv_dys = ss.get('chk_s_rv_dys', False)
    s_arrhythmia = ss.get('chk_s_arrhythmia', False)
    arrhythmia_detail = ss.get('txt_arrhythmia_detail', '')
    s_stroke = ss.get('chk_s_stroke', False)
    s_stroke_detail = ss.get('txt_s_stroke_detail', '')
    s_pe_sec = ss.get('chk_s_pe_sec', False)
    s_pe_detail = ss.get('txt_s_pe_detail', '')
    other_secondary = ss.get('txt_other_secondary', '')
    
    # Comorbidities
    c_hf = ss.get('chk_c_hf', False)
    hf_stage = ss.get('sel_hf_stage', '')
    hf_subtype = ss.get('sel_hf_subtype', '')
    hf_detail = ss.get('txt_hf_detail_pre', '') or ss.get('txt_hf_detail_symp', '') or ss.get('txt_hf_detail_adv', '') or ss.get('txt_hf_detail_atrisk', '')
    c_ckd_early = ss.get('chk_c_ckd_early', False)
    ckd_baseline = ss.get('txt_ckd_baseline', '')
    ckd_stage_early = ss.get('sel_ckd_stage_early', '')
    ckd_stage_sel = ckd_stage_early
    c_esrf = ss.get('chk_c_esrf', False)
    esrf_cat = ss.get('sel_esrf_cat', '')
    esrf_detail = ss.get('txt_esrf_detail', '')
    c_cad = ss.get('chk_c_cad', False)
    cad_detail = ss.get('txt_cad_detail', '')
    c_dm = ss.get('chk_c_dm', False)
    dm_detail = ss.get('txt_dm_detail', '')
    c_htn = ss.get('chk_c_htn', False)
    other_comorb = ss.get('txt_other_comorb', '')
    
    mult_frailty = ss.get('mult_frailty', [])
    frailty_selected = ', '.join(mult_frailty) if isinstance(mult_frailty, list) else str(mult_frailty)
    nyha_mets = ss.get('sel_nyha_mets', '')
    func_notes = ss.get('txt_func_notes', '')
    
    # Presentation & Oxygenation
    presentation = ss.get('txt_presentation', '')
    max_o2_modality = ss.get('sel_max_o2', 'Room Air')
    max_fio2 = ss.get('txt_max_fio2', '21')
    o2_duration = ss.get('txt_o2_duration', '')
    o2_conc_dis = ss.get('sel_o2_conc', 'No')
    o2_conc_duration = ss.get('txt_o2_conc_dur', '')
    
    dt_o2_w = ss.get('dt_o2_weaned')
    str_o2_w_date = dt_o2_w.strftime('%d/%m/%Y') if dt_o2_w else ''
    txt_o2_w_det = ss.get('txt_o2_weaned_detail', '').strip()
    
    o2_wean_parts = []
    if txt_o2_w_det: o2_wean_parts.append(txt_o2_w_det)
    if str_o2_w_date: o2_wean_parts.append(f"on {str_o2_w_date}")
    o2_wean_milestone_str = " | ".join(o2_wean_parts) if o2_wean_parts else f"Weaned to {max_o2_modality}"
    
    inotropes_ward = ss.get('mult_inotropes_ward', [])
    inotropes_remarks = ss.get('txt_inotropes_remarks', '')
    dt_ino_off = ss.get('txt_inotropes_off_dt')
    str_ino_off_date = dt_ino_off.strftime('%d/%m/%Y') if dt_ino_off else ''
    ino_off_parts = []
    if str_ino_off_date: ino_off_parts.append(f"Inotropes OFF on {str_ino_off_date}")
    if inotropes_remarks: ino_off_parts.append(f"({inotropes_remarks})")
    inotropes_off_milestone_str = " ".join(ino_off_parts) if ino_off_parts else "Inotropes OFF: Weaned / Off in ward"
    active_ino_export = [x for x in inotropes_ward if x and x != 'Nil / None'] if isinstance(inotropes_ward, list) else []
    
    g_d = str(ss.get('txt_inotropes_max_dose', '') or '').strip()
    if not g_d: g_d = str(ss.get('txt_plan_ino_final_dose', '') or '').strip()
    if not g_d and ss.get('num_inp_wt_dose'):
        calc_d_val = ss.get('num_inp_wt_dose')
        if float(calc_d_val or 0) > 0: g_d = f"{calc_d_val} mcg/kg/min"

    g_r = str(ss.get('txt_inotropes_max_rate', '') or '').strip()
    if not g_r and ss.get('num_inp_rate_val'):
        calc_r_val = ss.get('num_inp_rate_val')
        if float(calc_r_val or 0) > 0: g_r = f"{calc_r_val} mL/hr"

    ino_exp_parts = []
    for item_name in active_ino_export:
        k_s = item_name.lower().replace(' ', '_').replace('/', '_')
        d_v = str(ss.get(f"txt_ino_dose_{k_s}", "") or "").strip()
        r_v = str(ss.get(f"txt_ino_rate_{k_s}", "") or "").strip()
        
        if not d_v: d_v = g_d
        if not r_v: r_v = g_r

        item_str = item_name
        sub = []
        if d_v:
            if not any(u in d_v.lower() for u in ['mcg', 'mg', 'u', 'unit']):
                d_v += " u/min" if 'vasopressin' in item_name.lower() else " mcg/kg/min"
            sub.append(f"Dose: {d_v}")
        if r_v:
            if not any(u in r_v.lower() for u in ['ml', 'hr']):
                r_v += " mL/hr"
            sub.append(f"Rate: {r_v}")
        if sub: item_str += f" ({' | '.join(sub)})"
        ino_exp_parts.append(item_str)
        
    if not ino_exp_parts and (g_d or g_r):
        sub = []
        if g_d: sub.append(f"Dose: {g_d}")
        if g_r: sub.append(f"Rate: {g_r}")
        if sub: ino_exp_parts.append(f"Inotropes ({', '.join(sub)})")
        
    inotropes_str = " | ".join(ino_exp_parts) if ino_exp_parts else 'Nil in ward'
    if inotropes_remarks and inotropes_str != 'Nil in ward':
        inotropes_str += f' [{inotropes_remarks}]'
        
    mult_diet_plan = ss.get('mult_diet_plan', ['Low Salt Diet'])
    txt_so_fluid_balance_aim = ss.get('txt_so_fluid_balance_aim', '')
    chk_so_salt = 'Low Salt Diet' in mult_diet_plan or ss.get('chk_so_salt', False)
    chk_so_dm_diet = 'Diabetic (DM) Diet' in mult_diet_plan or ss.get('chk_so_dm_diet', False)
    chk_so_cbg = ss.get('chk_so_cbg', True)
    txt_so_dxt_target = ss.get('txt_so_dxt_target', '4 - 10 mmol/L')
    chk_so_vte = ss.get('chk_so_vte', True)
    so_vte_detail = ss.get('sel_so_vte_detail', '')
    chk_so_cardiac_mon = ss.get('chk_so_cardiac_mon', False)
    chk_so_io = ss.get('chk_so_io', True)
    chk_so_weight = ss.get('chk_so_weight', False)
    chk_so_fluid_res = ss.get('chk_so_fluid_res', False)
    so_fluid_res_amount = ss.get('sel_fluid_res_amount', '')
    so_notes = ss.get('txt_so_notes', '')
    
    inmed_summary = _get_active_inpatient_meds_summary(ss)
    inmed_list = [m for m in inmed_summary.split(', ') if m and m != 'As prescribed on chart']
    inmed_custom = ss.get('txt_inmed_custom', '')
    
    dialysis_needed = ss.get('sel_dialysis_needed', 'No')
    dialysis_mode = ss.get('sel_dialysis_mode', '')
    dial_dt = ss.get('dt_dialysis')
    dialysis_date = dial_dt.strftime('%d/%m/%Y') if dial_dt else ''
    renal_recovery = ss.get('sel_renal_recovery', '')
    
    proc_pleural = ss.get('chk_proc_pleural', False)
    proc_ascitic = ss.get('chk_proc_ascitic', False)
    proc_lp = ss.get('chk_proc_lumbar', False)
    proc_cvl = ss.get('chk_proc_cvl', False)
    proc_hd_cath = ss.get('chk_proc_bmat', False)
    proc_others_chk = False
    
    cxr_findings = ss.get('txt_cxr', '')
    ecg_findings = ss.get('txt_ecg', '')
    other_ix = ss.get('txt_other_rad', '')
    
    resus_code_selected = ss.get('sel_resus_recommendation', 'Full Code')
    resus_notes = ss.get('txt_resus_discussion', '')
    Advance_directive = ss.get('sel_adv_directive', 'Not Discussed')
    ceiling_str = resus_code_selected if isinstance(resus_code_selected, str) else ', '.join(resus_code_selected)
    
    med_dict = _get_reconciled_meds_data(ss)
    home_meds_list = med_dict['home_meds_list']
    continued_home_meds = med_dict['continued_home_meds']
    withheld_home_meds = med_dict['withheld_home_meds']
    pred_regimen_summary = med_dict['pred_regimen_summary'] or ss.get('txt_pred_summary', '')
    dexa_regimen_summary = med_dict['dexa_regimen_summary'] or ss.get('txt_dexa_summary', '')
    ste_custom_summary = med_dict.get('ste_custom_summary', '')
    
    chk_p_reg = bool(pred_regimen_summary)
    chk_d_reg = bool(dexa_regimen_summary)
    chk_ste_custom = bool(ste_custom_summary)
    ste_custom = ste_custom_summary
    
    adm_dt_val = ss.get('lbl_adm_date')
    date_adm_str = adm_dt_val.strftime('%d/%m/%Y') if adm_dt_val else 'Admission'
    mid1_dt_val = ss.get('lbl_mid1_date')
    date_mid1_str = mid1_dt_val.strftime('%d/%m/%Y') if mid1_dt_val else 'Ward Day 1'
    mid2_dt_val = ss.get('lbl_mid2_date')
    date_mid2_str = mid2_dt_val.strftime('%d/%m/%Y') if mid2_dt_val else 'Ward Day 2'
    mid3_dt_val = ss.get('lbl_mid3_date')
    date_mid3_str = mid3_dt_val.strftime('%d/%m/%Y') if mid3_dt_val else 'Ward Day 3'
    dis_dt_val = ss.get('lbl_dis_date')
    date_dis_str = dis_dt_val.strftime('%d/%m/%Y') if dis_dt_val else 'Predischarge'
    
    dp_lines = []
    txt_first = ss.get('txt_wr_first', '').strip()
    dt_first = ss.get('dt_wr_first_block') or ss.get('dt_wr_first')
    str_first = dt_first.strftime('%d/%m/%Y') if dt_first else ''
    if txt_first: dp_lines.append(f'• Ward First Review ({str_first if str_first else "Admission"}): {txt_first}')
    
    txt_predis = ss.get('txt_wr_predis', '').strip()
    dt_predis = ss.get('dt_wr_predis')
    str_predis = dt_predis.strftime('%d/%m/%Y') if dt_predis else ''
    if txt_predis: dp_lines.append(f'• Predischarge Review ({str_predis if str_predis else "Discharge Day"}): {txt_predis}')

    p_ccf = ss.get('chk_p_ccf', False)
    p_apo = ss.get('chk_p_apo', False)
    p_copd = ss.get('chk_p_copd', False)
    p_bronch = ss.get('chk_p_bronch', False)
    bronch_type = ss.get('sel_bronch_type', '')
    bronch_detail = ss.get('txt_bronch_detail', '')
    p_ild = ss.get('chk_p_ild', False)
    ild_type = ss.get('sel_ild_type', '')
    ild_detail = ss.get('txt_ild_detail', '')
    p_sepsis = ss.get('chk_p_sepsis', False)
    sepsis_source = ss.get('txt_sepsis_source', '')
    p_poisoning = ss.get('chk_p_poisoning', False)
    poisoning_detail = ss.get('txt_poisoning_detail', '')
    p_pneu = ss.get('chk_p_pneu', False)
    pneu_type = ss.get('sel_pneu_type', '')
    pneu_detail = ss.get('txt_pneu_detail', '')
    p_snake = ss.get('chk_p_snake', False)
    snake_detail = ss.get('txt_snake_detail', '')
    p_acs = ss.get('chk_p_acs', False)
    acs_type = ss.get('sel_acs_type', '')
    acs_timi = ss.get('txt_acs_timi', '')
    p_pe = ss.get('chk_p_pe', False)
    pe_category = ss.get('sel_pe_cat_2026', '')
    pe_resp_mod = ss.get('sel_pe_resp_mod_2026', '')
    p_stroke_pri = ss.get('chk_p_stroke_pri', False)
    stroke_type = ss.get('sel_stroke_type_pri', '')
    stroke_subtype = ss.get('sel_stroke_ischemic_sub', '') or ss.get('txt_stroke_hem_detail', '')
    nihss_score = ss.get('txt_nihss_score', '')
    p_withdrawal = ss.get('chk_p_withdrawal', False)
    withdrawal_type = ss.get('sel_withdrawal_type', '')
    p_seizure = ss.get('chk_p_seizure', False)
    seizure_type = ss.get('sel_seizure_type', '')
    seizure_detail = ss.get('txt_seizure_detail', '')
    p_syncope = ss.get('chk_p_syncope', False)
    syncope_remarks = ss.get('txt_p_syncope_remarks', '')
    p_biliary_sepsis = ss.get('chk_p_biliary_sepsis', False)
    biliary_subtypes = ss.get('mult_p_biliary_subtype', []) or []
    biliary_remarks = ss.get('txt_p_biliary_remarks', '')
    p_arrhythmia = ss.get('chk_p_arrhythmia', False)
    p_arrhythmia_detail = ss.get('txt_p_arrhythmia_detail', '')
    other_primary = ss.get('txt_other_primary', '')
    
    # Secondary Problems
    s_acs = ss.get('chk_s_acs', False)
    s_aki = ss.get('chk_s_aki', False)
    aki_cause = ss.get('txt_aki_cause', '')
    s_ards = ss.get('chk_s_ards', False)
    ards_severity = ss.get('sel_ards_sev', '')
    s_rv_dys = ss.get('chk_s_rv_dys', False)
    s_arrhythmia = ss.get('chk_s_arrhythmia', False)
    arrhythmia_detail = ss.get('txt_arrhythmia_detail', '')
    s_stroke = ss.get('chk_s_stroke', False)
    s_stroke_detail = ss.get('txt_s_stroke_detail', '')
    s_pe_sec = ss.get('chk_s_pe_sec', False)
    s_pe_detail = ss.get('txt_s_pe_detail', '')
    other_secondary = ss.get('txt_other_secondary', '')
    
    # Comorbidities
    c_hf = ss.get('chk_c_hf', False)
    hf_stage = ss.get('sel_hf_stage', '')
    hf_subtype = ss.get('sel_hf_subtype', '')
    hf_detail = ss.get('txt_hf_detail_pre', '') or ss.get('txt_hf_detail_symp', '') or ss.get('txt_hf_detail_adv', '') or ss.get('txt_hf_detail_atrisk', '')
    c_ckd_early = ss.get('chk_c_ckd_early', False)
    ckd_baseline = ss.get('txt_ckd_baseline', '')
    ckd_stage_early = ss.get('sel_ckd_stage_early', '')
    ckd_stage_sel = ckd_stage_early
    c_esrf = ss.get('chk_c_esrf', False)
    esrf_cat = ss.get('sel_esrf_cat', '')
    esrf_detail = ss.get('txt_esrf_detail', '')
    c_cad = ss.get('chk_c_cad', False)
    cad_detail = ss.get('txt_cad_detail', '')
    c_dm = ss.get('chk_c_dm', False)
    dm_detail = ss.get('txt_dm_detail', '')
    c_htn = ss.get('chk_c_htn', False)
    other_comorb = ss.get('txt_other_comorb', '')
    
    mult_frailty = ss.get('mult_frailty', [])
    frailty_selected = ', '.join(mult_frailty) if isinstance(mult_frailty, list) else str(mult_frailty)
    nyha_mets = ss.get('sel_nyha_mets', '')
    func_notes = ss.get('txt_func_notes', '')
    
    # Presentation & Oxygenation
    presentation = ss.get('txt_presentation', '')
    max_o2_modality = ss.get('sel_max_o2', 'Room Air')
    max_fio2 = ss.get('txt_max_fio2', '21')
    o2_duration = ss.get('txt_o2_duration', '')
    o2_conc_dis = ss.get('sel_o2_conc', 'No')
    o2_conc_duration = ss.get('txt_o2_conc_dur', '')
    
    dt_o2_w = ss.get('dt_o2_weaned')
    str_o2_w_date = dt_o2_w.strftime('%d/%m/%Y') if dt_o2_w else ''
    txt_o2_w_det = ss.get('txt_o2_weaned_detail', '').strip()
    
    o2_wean_parts = []
    if txt_o2_w_det: o2_wean_parts.append(txt_o2_w_det)
    if str_o2_w_date: o2_wean_parts.append(f"on {str_o2_w_date}")
    o2_wean_milestone_str = " | ".join(o2_wean_parts) if o2_wean_parts else f"Weaned to {max_o2_modality}"
    
    inotropes_ward = ss.get('mult_inotropes_ward', [])
    inotropes_remarks = ss.get('txt_inotropes_remarks', '')
    dt_ino_off = ss.get('txt_inotropes_off_dt')
    str_ino_off_date = dt_ino_off.strftime('%d/%m/%Y') if dt_ino_off else ''
    ino_off_parts = []
    if str_ino_off_date: ino_off_parts.append(f"Inotropes OFF on {str_ino_off_date}")
    if inotropes_remarks: ino_off_parts.append(f"({inotropes_remarks})")
    inotropes_off_milestone_str = " ".join(ino_off_parts) if ino_off_parts else "Inotropes OFF: Weaned / Off in ward"
    active_ino_export = [x for x in inotropes_ward if x and x != 'Nil / None'] if isinstance(inotropes_ward, list) else []
    ino_exp_parts = []
    for item_name in active_ino_export:
        k_s = item_name.lower().replace(' ', '_').replace('/', '_')
        d_v = str(ss.get(f"txt_ino_dose_{k_s}", "") or "").strip()
        r_v = str(ss.get(f"txt_ino_rate_{k_s}", "") or "").strip()
        item_str = item_name
        sub = []
        if d_v:
            if not any(u in d_v.lower() for u in ['mcg', 'mg', 'u', 'unit']):
                d_v += " u/min" if 'vasopressin' in item_name.lower() else " mcg/kg/min"
            sub.append(f"Dose: {d_v}")
        if r_v:
            if not any(u in r_v.lower() for u in ['ml', 'hr']):
                r_v += " mL/hr"
            sub.append(f"Rate: {r_v}")
        if sub: item_str += f" ({', '.join(sub)})"
        ino_exp_parts.append(item_str)
        
    if not ino_exp_parts and ss.get('txt_inotropes_max_dose'):
        g_d = ss.get('txt_inotropes_max_dose', '').strip()
        g_r = ss.get('txt_inotropes_max_rate', '').strip()
        if g_d: ino_exp_parts.append(f"Dose: {g_d}")
        if g_r: ino_exp_parts.append(f"Rate: {g_r}")
        
    inotropes_str = " | ".join(ino_exp_parts) if ino_exp_parts else 'Nil in ward'
    if inotropes_remarks and inotropes_str != 'Nil in ward':
        inotropes_str += f' [{inotropes_remarks}]'
        
    mult_diet_plan = ss.get('mult_diet_plan', ['Low Salt Diet'])
    txt_so_fluid_balance_aim = ss.get('txt_so_fluid_balance_aim', '')
    chk_so_salt = 'Low Salt Diet' in mult_diet_plan or ss.get('chk_so_salt', False)
    chk_so_dm_diet = 'Diabetic (DM) Diet' in mult_diet_plan or ss.get('chk_so_dm_diet', False)
    chk_so_cbg = ss.get('chk_so_cbg', True)
    txt_so_dxt_target = ss.get('txt_so_dxt_target', '4 - 10 mmol/L')
    chk_so_vte = ss.get('chk_so_vte', True)
    so_vte_detail = ss.get('sel_so_vte_detail', '')
    chk_so_cardiac_mon = ss.get('chk_so_cardiac_mon', False)
    chk_so_io = ss.get('chk_so_io', True)
    chk_so_weight = ss.get('chk_so_weight', False)
    chk_so_fluid_res = ss.get('chk_so_fluid_res', False)
    so_fluid_res_amount = ss.get('sel_fluid_res_amount', '')
    so_notes = ss.get('txt_so_notes', '')
    
    inmed_summary = _get_active_inpatient_meds_summary(ss)
    inmed_list = [m for m in inmed_summary.split(', ') if m and m != 'As prescribed on chart']
    inmed_custom = ss.get('txt_inmed_custom', '')
    
    dialysis_needed = ss.get('sel_dialysis_needed', 'No')
    dialysis_mode = ss.get('sel_dialysis_mode', '')
    dial_dt = ss.get('dt_dialysis')
    dialysis_date = dial_dt.strftime('%d/%m/%Y') if dial_dt else ''
    renal_recovery = ss.get('sel_renal_recovery', '')
    
    proc_pleural = ss.get('chk_proc_pleural', False)
    proc_ascitic = ss.get('chk_proc_ascitic', False)
    proc_lp = ss.get('chk_proc_lumbar', False)
    proc_cvl = ss.get('chk_proc_cvl', False)
    proc_hd_cath = ss.get('chk_proc_bmat', False)
    proc_others_chk = False
    
    cxr_findings = ss.get('txt_cxr', '')
    ecg_findings = ss.get('txt_ecg', '')
    other_ix = ss.get('txt_other_rad', '')
    
    resus_code_selected = ss.get('sel_resus_recommendation', 'Full Code')
    resus_notes = ss.get('txt_resus_discussion', '')
    Advance_directive = ss.get('sel_adv_directive', 'Not Discussed')
    ceiling_str = resus_code_selected if isinstance(resus_code_selected, str) else ', '.join(resus_code_selected)
    
    med_dict = _get_reconciled_meds_data(ss)
    home_meds_list = med_dict['home_meds_list']
    continued_home_meds = med_dict['continued_home_meds']
    withheld_home_meds = med_dict['withheld_home_meds']
    pred_regimen_summary = med_dict['pred_regimen_summary'] or ss.get('txt_pred_summary', '')
    dexa_regimen_summary = med_dict['dexa_regimen_summary'] or ss.get('txt_dexa_summary', '')
    ste_custom_summary = med_dict.get('ste_custom_summary', '')
    
    chk_p_reg = bool(pred_regimen_summary)
    chk_d_reg = bool(dexa_regimen_summary)
    chk_ste_custom = bool(ste_custom_summary)
    ste_custom = ste_custom_summary
    
    adm_dt_val = ss.get('lbl_adm_date')
    date_adm_str = adm_dt_val.strftime('%d/%m/%Y') if adm_dt_val else 'Admission'
    mid1_dt_val = ss.get('lbl_mid1_date')
    date_mid1_str = mid1_dt_val.strftime('%d/%m/%Y') if mid1_dt_val else 'Ward Day 1'
    mid2_dt_val = ss.get('lbl_mid2_date')
    date_mid2_str = mid2_dt_val.strftime('%d/%m/%Y') if mid2_dt_val else 'Ward Day 2'
    mid3_dt_val = ss.get('lbl_mid3_date')
    date_mid3_str = mid3_dt_val.strftime('%d/%m/%Y') if mid3_dt_val else 'Ward Day 3'
    dis_dt_val = ss.get('lbl_dis_date')
    date_dis_str = dis_dt_val.strftime('%d/%m/%Y') if dis_dt_val else 'Predischarge'
    
    dp_lines = []
    txt_first = ss.get('txt_wr_first', '').strip()
    dt_first = ss.get('dt_wr_first_block') or ss.get('dt_wr_first')
    str_first = dt_first.strftime('%d/%m/%Y') if dt_first else ''
    if txt_first: dp_lines.append(f'• Ward First Review ({str_first if str_first else "Admission"}): {txt_first}')
    
    txt_predis = ss.get('txt_wr_predis', '').strip()
    dt_predis = ss.get('dt_wr_predis')
    str_predis = dt_predis.strftime('%d/%m/%Y') if dt_predis else ''
    if txt_predis: dp_lines.append(f'• Predischarge Review ({str_predis if str_predis else "Discharge Day"}): {txt_predis}')
    
    fu_cnt = ss.get('followup_review_count', 0)
    for i_fu in range(fu_cnt):
        t_fu = ss.get(f'txt_wr_followup_{i_fu}', '').strip()
        d_fu = ss.get(f'dt_wr_followup_{i_fu}')
        s_fu = d_fu.strftime('%d/%m/%Y') if d_fu else ''
        if t_fu: dp_lines.append(f'• Progress Review #{i_fu+1} ({s_fu if s_fu else "Ward Day"}): {t_fu}')
        
    proc_summary_lines = []
    
    # Referral Plan Fields
    ref_reason = ss.get('txt_ref_reason', '')
    ref_target_facility = ss.get('txt_ref_target_facility', '')
    ref_target_dept = ss.get('txt_ref_target_dept', '')
    ref_urgency = ss.get('sel_ref_urgency', 'Routine')
    
    # Emergency POCUS & Scans
    ed_by_list = ss.get('mult_ed_pocus_by', ['ED'])
    ed_by_str = ", ".join(ed_by_list) if isinstance(ed_by_list, list) and ed_by_list else "ED"
    txt_custom_ed_by = ss.get('txt_ed_pocus_by_custom', '').strip()
    ed_pocus_performer = f"{ed_by_str} ({txt_custom_ed_by})" if txt_custom_ed_by else ed_by_str
    ed_scan_findings = ss.get('txt_ed_scan_findings', '')
    
    pocus_heart = ss.get('txt_pocus_heart', '')
    pocus_lung = ss.get('txt_pocus_lung', '')
    pocus_vessels = f'IVC {ss.get("num_ivc_diam", 1.8)}cm ({ss.get("sel_ivc_coll", "Collapsible >50%")}) [{ss.get("sel_vexus_grade", "Grade 0")}]'
    pocus_plr = f'VTI Δ {round(((ss.get("num_vti_post", 21.0) - ss.get("num_vti_pre", 18.0)) / ss.get("num_vti_pre", 18.0)) * 100.0, 1) if ss.get("num_vti_pre", 18.0) > 0 else 0.0}% ({ss.get("txt_plr_comment", "Fluid Responsive")})'
    pocus_others = ss.get('txt_pocus_abd', '')
    # Clinical & USG Interpretation
    interp_fluid_st = ss.get('sel_interp_fluid_st', 'Euvolemic')
    interp_usg_dx = ss.get('txt_interp_usg_dx', '').strip()
    interp_cardiac = ss.get('txt_interp_cardiac_fn', '').strip()
    interp_lung = ss.get('txt_interp_lung', '').strip()
    interp_overall = ss.get('txt_overall_interpretation', '').strip()
    
    interp_parts = [f"Fluid Status: {interp_fluid_st}"]
    if interp_usg_dx: interp_parts.append(f"USG Dx: {interp_usg_dx}")
    if interp_cardiac: interp_parts.append(f"Cardiac Fn: {interp_cardiac}")
    if interp_lung: interp_parts.append(f"Lung Interp: {interp_lung}")
    if interp_overall: interp_parts.append(f"Master Impression: {interp_overall}")
    
    pocus_interp = " | ".join(interp_parts)
    
    int_o2 = ss.get('txt_int_o2', '')
    int_o2_remarks = ss.get('txt_int_o2_remarks', '')
    int_fluid = ss.get('txt_int_fluid', '')
    int_fluid_remarks = ss.get('txt_int_fluid_remarks', '')
    int_inotropes = ss.get('txt_int_inotropes', '')
    int_inotropes_acute_remarks = ss.get('txt_int_inotropes_acute_remarks', '')
    
    # M-home values for reconciliation table in DOCX/PDF
    m_panto = ss.get('chk_m_panto', False)
    val_panto = "40mg OD (Fixed)" if m_panto else ""
    
    m_caco3 = ss.get('chk_m_caco3', False)
    val_caco3 = f"{ss.get('sel_caco_dose', '1 g')} {ss.get('sel_caco_freq', 'BD')}" if m_caco3 else ""
    
    m_rocal = ss.get('chk_m_rocal', False)
    val_rocal = f"{ss.get('sel_rocal_dose', '0.25 mcg')} {ss.get('sel_rocal_freq', 'OD')}" if m_rocal else ""
    
    m_sglt2 = ss.get('chk_m_sglt2', False)
    val_sglt2 = ss.get('sel_sglt2_choice', 'Dapagliflozin 10mg OD') if m_sglt2 else ""
    
    m_spiro = ss.get('chk_m_spiro', False)
    val_spiro = f"{ss.get('sel_spiro_dose', '25 mg')} {ss.get('sel_spiro_freq', 'OD')}" if m_spiro else ""
    
    m_fruse = ss.get('chk_m_fruse', False)
    val_fruse = f"{ss.get('sel_fruse_dose', '40 mg')} {ss.get('sel_fruse_freq', 'OD')}" if m_fruse else ""
    
    m_amlo = ss.get('chk_m_amlo', False)
    val_amlo = f"{ss.get('sel_amlo_dose', '5 mg')} {ss.get('sel_amlo_freq', 'OD')}" if m_amlo else ""
    
    m_glyprin = ss.get('chk_m_glyprin', False)
    val_glyprin = "1 tablet (100mg) OD (Fixed)" if m_glyprin else ""
    
    m_atorva = ss.get('chk_m_atorva', False)
    val_atorva = f"{ss.get('sel_atorva_dose', '40 mg')} {ss.get('sel_atorva_freq', 'ON')}" if m_atorva else ""
    
    m_biso = ss.get('chk_m_biso', False)
    val_biso = f"{ss.get('sel_biso_dose', '2.5 mg')} {ss.get('sel_biso_freq', 'OD')}" if m_biso else ""
    
    m_perin = ss.get('chk_m_perin', False)
    val_perin = f"{ss.get('sel_perin_dose', '4 mg')} {ss.get('sel_perin_freq', 'OD')}" if m_perin else ""
    
    m_arni = ss.get('chk_m_arni', False)
    val_arni = f"{ss.get('sel_arni_dose', '50 mg')} {ss.get('sel_arni_freq', 'BD')}" if m_arni else ""
    
    m_metformin = ss.get('chk_m_metformin', False)
    val_metformin = f"{ss.get('sel_met_form', 'IR')} {ss.get('sel_met_dose', '500 mg')} {ss.get('sel_met_freq', 'BD')}" if m_metformin else ""
    
    m_gliclazide = ss.get('chk_m_gliclazide', False)
    val_gliclazide = f"{ss.get('sel_glic_form', 'MR')} {ss.get('sel_glic_dose', '60 mg')} {ss.get('sel_glic_freq', 'OD')}" if m_gliclazide else ""
    
    m_insulin = ss.get('chk_m_insulin', False)
    val_insulin = ""
    if m_insulin:
        t1, d1, f1 = ss.get('sel_ins_t1', 'SC Actrapid'), ss.get('txt_ins_d1', '8u'), ss.get('sel_ins_f1', 'TDS')
        val_insulin = f"{t1} {d1} {f1}"
        t2, d2, f2 = ss.get('sel_ins_t2', 'None'), ss.get('txt_ins_d2', ''), ss.get('sel_ins_f2', 'ON')
        if t2 and t2 != 'None' and d2.strip():
            val_insulin += f" + {t2} {d2} {f2}"
            
    m_prazosin = ss.get('chk_m_prazosin', False)
    val_prazosin = f"{ss.get('sel_prazo_dose', '1 mg')} {ss.get('sel_prazo_freq', 'TDS')}" if m_prazosin else ""
    
    m_zincofer = ss.get('chk_m_zincofer', False)
    val_zincofer = f"{ss.get('sel_zinc_dose', '1 tablet')} {ss.get('sel_zinc_freq', 'OD')}" if m_zincofer else ""
    
    m_vit = ss.get('chk_m_vit', False)
    val_vit = f"{ss.get('sel_vit_dose', '1 tablet')} {ss.get('sel_vit_freq', 'OD')}" if m_vit else ""
    
    m_morphine = ss.get('chk_m_morphine', False)
    val_morphine = f"{ss.get('txt_morph_dose', '5mg')} {ss.get('sel_morph_freq', 'PRN')}" if m_morphine else ""
    
    m_pcm = ss.get('chk_m_pcm', False)
    val_pcm = f"{ss.get('sel_pcm_dose', '1 g')} {ss.get('sel_pcm_freq', 'QID PRN')}" if m_pcm else ""
    
    med_custom = ss.get('txt_med_custom', '').strip()

    lab_params = [
        ("Hb", "g/dL"), ("Hct", "%"), ("Wcc", "x10^9/L"), ("Lymp", "% / count"), ("Plt", "x10^9/L"),
        ("Urea", "mmol/L"), ("Creat", "umol/L"), ("Na", "mmol/L"), ("K", "mmol/L"), ("Cl", "mmol/L"),
        ("Mg", "mmol/L"), ("PO4", "mmol/L"), ("Ca / Alb-Ca", "mmol/L"), ("ALT", "U/L"), ("AST", "U/L"),
        ("Bilirubin", "umol/L"), ("Alk Phos", "U/L"), ("Albumin", "g/L"), ("Coag", "PT/aPTT/INR"),
        ("CRP", "mg/L"), ("Troponin", "ng/L"), ("NT-proBNP", "pg/mL"), ("Lactate", "mmol/L"),
        ("Procalcitonin / D-Dimer", "ng/mL")
    ]
    lab_inputs = {}
    for item in lab_params:
        p, u = _get_p_u(item)
        p_key = p.lower().replace('/', '_').replace(' ', '_').replace('-', '_')
        v1 = str(ss.get(f"sel_{p_key}_d1", "") or "")
        v2 = str(ss.get(f"sel_{p_key}_d2", "") or "")
        v3 = str(ss.get(f"sel_{p_key}_d3", "") or "")
        v4 = str(ss.get(f"sel_{p_key}_d4", "") or "")
        v5 = str(ss.get(f"sel_{p_key}_d5", "") or "")
        lab_inputs[p] = (p, u, v1, v2, v3, v4, v5)

    for c_i in range(1, 6):
        c_lbl = str(ss.get(f"txt_custom_ix_lbl_{c_i}", "") or "").strip()
        cv1 = str(ss.get(f"txt_custom_ix_v1_{c_i}", "") or "")
        cv2 = str(ss.get(f"txt_custom_ix_v2_{c_i}", "") or "")
        cv3 = str(ss.get(f"txt_custom_ix_v3_{c_i}", "") or "")
        cv4 = str(ss.get(f"txt_custom_ix_v4_{c_i}", "") or "")
        cv5 = str(ss.get(f"txt_custom_ix_v5_{c_i}", "") or "")
        if c_lbl or cv1 or cv2 or cv3 or cv4 or cv5:
            p_title = c_lbl if c_lbl else f"Other Ix #{c_i}"
            lab_inputs[p_title] = (p_title, "Custom", cv1, cv2, cv3, cv4, cv5)

    abg_params = [
        ("FiO2 (%)", "txt_abg_fio2"),
        ("pH", "txt_abg_ph"),
        ("PaO2 (mmHg)", "txt_abg_pao2"),
        ("PaCO2 (mmHg)", "txt_abg_paco2"),
        ("HCO3- (mmol/L)", "txt_abg_hco3"),
        ("BE (Base Excess)", "txt_abg_be"),
        ("Lactate (mmol/L)", "txt_abg_lac")
    ]
    abg_inputs = {}
    has_abg = False
    for label, key_prefix in abg_params:
        vals = []
        for col_i in range(1, 11):
            val_a = str(ss.get(f"{key_prefix}_{col_i}", "") or "")
            vals.append(val_a)
            if val_a: has_abg = True
        abg_inputs[label] = tuple(vals)

    abg_times = [
        str(ss.get("txt_abg_time_1", "ABG #1") or "ABG #1"),
        str(ss.get("txt_abg_time_2", "ABG #2") or "ABG #2"),
        str(ss.get("txt_abg_time_3", "ABG #3") or "ABG #3"),
        str(ss.get("txt_abg_time_4", "ABG #4") or "ABG #4"),
        str(ss.get("txt_abg_time_5", "ABG #5") or "ABG #5"),
        str(ss.get("txt_abg_time_6", "ABG #6") or "ABG #6"),
        str(ss.get("txt_abg_time_7", "ABG #7") or "ABG #7"),
        str(ss.get("txt_abg_time_8", "ABG #8") or "ABG #8"),
        str(ss.get("txt_abg_time_9", "ABG #9") or "ABG #9"),
        str(ss.get("txt_abg_time_10", "ABG #10") or "ABG #10"),
    ]
    active_abg_indices = [idx for idx in range(10) if any(abg_inputs[lbl][idx] for lbl in abg_inputs)]
    if not active_abg_indices: active_abg_indices = [0, 1, 2, 3, 4]

    cs_table_entries = []
    has_cs = False
    for i in range(1, 11):
        spec = str(ss.get(f"txt_cs_spec_{i}", "") or "").strip()
        dt = str(ss.get(f"txt_cs_date_{i}", "") or "").strip()
        org = str(ss.get(f"txt_cs_org_{i}", "") or "").strip()
        abx = str(ss.get(f"txt_cs_abx_{i}", "") or "").strip()
        if dt or org or abx:
            has_cs = True
            cs_table_entries.append((spec or f"Specimen #{i}", dt, org, abx))
    
    logo_file = ss.get('upl_logo', None)
    title = "ACUTE INTERNAL MEDICINE DISCHARGE SUMMARY"
    
    return locals()



def _get_patient_renal_function(ss):
    pt_age_val = 65
    try:
        pt_age_str = ss.get('age_sex', '65')
        age_match = re.search(r'\d+', str(pt_age_str))
        if age_match: pt_age_val = int(age_match.group(0))
    except Exception: pt_age_val = 65

    scr_val_umol = 0.0
    creat_keys = [
        'sel_creat_d1', 'sel_creat_d2', 'sel_creat_d3', 'sel_creat_d4', 'sel_creat_d5',
        'sel_ca___alb_ca_d1', 'sel_ca___alb_ca_d2', 'sel_ca___alb_ca_d3', 'sel_ca___alb_ca_d4', 'sel_ca___alb_ca_d5',
        'sel_ca_alb_ca_d1', 'sel_ca_alb_ca_d2', 'sel_ca_alb_ca_d3', 'sel_ca_alb_ca_d4', 'sel_ca_alb_ca_d5',
        'txt_scr', 'txt_creat', 'sel_creatinine_d1', 'sel_creat_adm'
    ]
    for k in creat_keys:
        val = ss.get(k)
        if val is not None and str(val).strip():
            m = re.search(r'(\d+(?:\.\d+)?)', str(val))
            if m:
                parsed_num = float(m.group(1))
                if parsed_num > 0:
                    if parsed_num < 25.0:
                        scr_val_umol = round(parsed_num * 88.4, 1)
                    else:
                        scr_val_umol = parsed_num
                    break

    if scr_val_umol <= 0:
        return None, None

    pt_wt_kg = float(ss.get('num_pt_weight_kg', 60.0))
    is_female = 'f' in str(ss.get('age_sex', '')).lower() or 'female' in str(ss.get('age_sex', '')).lower()
    
    # Cockcroft-Gault CrCl
    calc_crcl = round(((140 - pt_age_val) * pt_wt_kg) / (0.814 * scr_val_umol) * (0.85 if is_female else 1.0), 1) if scr_val_umol > 0 else None
    
    # 2021 CKD-EPI eGFR
    scr_mg_dl = scr_val_umol / 88.4
    kappa = 0.7 if is_female else 0.9
    alpha = -0.241 if is_female else -0.302
    gender_mult = 1.012 if is_female else 1.0
    min_scr = min(scr_mg_dl / kappa, 1.0)
    max_scr = max(scr_mg_dl / kappa, 1.0)
    calc_egfr_ckdepi = round(142 * (min_scr ** alpha) * (max_scr ** -1.200) * (0.9938 ** pt_age_val) * gender_mult, 1)
    
    return calc_crcl, calc_egfr_ckdepi




def _get_dynamic_resp_plan(ss):
    parts = []
    
    ox_notes = ss.get('txt_plan_resp_oxy', '').strip()
    if ox_notes:
        parts.append(ox_notes)
        
    o2_wean = ss.get('txt_o2_weaned_detail', '').strip()
    dt_o2_w = ss.get('dt_o2_weaned')
    str_o2_w = dt_o2_w.strftime('%d/%m/%Y') if dt_o2_w else ''
    if o2_wean:
        w_str = f"O2 Weaning: {o2_wean}" + (f" on {str_o2_w}" if str_o2_w else "")
        if w_str not in parts:
            parts.append(w_str)

    max_fio2_val = ss.get('txt_max_fio2', '').strip()
    o2_dur_val = ss.get('txt_o2_duration', '').strip()
    if max_fio2_val and not o2_wean:
        parts.append(f"Oxygen Status: {max_fio2_val}" + (f" ({o2_dur_val})" if o2_dur_val else ""))
            
    resp_order = ss.get('sel_resp_support_plan', 'None')
    if resp_order and resp_order != "None":
        if resp_order == "Keep current oxygen":
            keep_spec = ss.get('txt_keep_oxy_spec', '').strip()
            parts.append(f"Keep Oxygen: {keep_spec if keep_spec else 'Current modality'}")
        else:
            parts.append(f"Oxygen Order: {resp_order}")
            
    if ss.get('chk_prop_up', True):
        parts.append("Prop up patient (45°)")
        
    txt_custom_resp = ss.get('txt_plan_resp', '').strip()
    if txt_custom_resp and txt_custom_resp not in parts:
        parts.append(txt_custom_resp)
        
    nebs = []
    if ss.get('chk_plan_comb_neb'):
        act = ss.get('sel_plan_comb_neb', 'Continue')
        freq = ss.get('sel_plan_comb_freq', '4 hrly')
        nebs.append(f"Neb Combivent {act} ({freq})")
    if ss.get('chk_plan_salb_neb'):
        act = ss.get('sel_plan_salb_neb', 'Continue')
        freq = ss.get('sel_plan_salb_freq', '4 hrly')
        nebs.append(f"Neb Salbutamol {act} ({freq})")
    if ss.get('chk_plan_pulm_neb'):
        act = ss.get('sel_plan_pulm_neb', 'Continue')
        freq = ss.get('sel_plan_pulm_freq', 'BD')
        nebs.append(f"Neb Pulmicort {act} ({freq})")
    if nebs:
        parts.append("Nebs: " + " | ".join(nebs))
        
    if not parts:
        return "Prop up patient (45°), Chest physiotherapy, Monitor SpO2"
    return " | ".join(parts)


def _get_planned_ix_and_img_summary(ss):
    labs_parts = []
    
    ix1 = ss.get('mult_plan_ix_1', [])
    dt_ix1 = ss.get('dt_plan_ix_date_1')
    dt_ix1_str = dt_ix1.strftime('%d/%m/%Y') if dt_ix1 else ''
    if ix1:
        s = ", ".join(ix1)
        if dt_ix1_str: s += f" ({dt_ix1_str})"
        labs_parts.append(s)
        
    ix2 = ss.get('mult_plan_ix_2', [])
    dt_ix2 = ss.get('dt_plan_ix_date_2')
    dt_ix2_str = dt_ix2.strftime('%d/%m/%Y') if dt_ix2 else ''
    if ix2:
        s = ", ".join(ix2)
        if dt_ix2_str: s += f" ({dt_ix2_str})"
        labs_parts.append(s)
        
    special_ix = ss.get('txt_plan_ix_special', '').strip()
    if special_ix:
        labs_parts.append(f"Special: {special_ix}")
        
    rpt_labs = ss.get('txt_rpt_labs', '').strip()
    dt_rpt = ss.get('dt_rpt_labs')
    dt_rpt_str = dt_rpt.strftime('%d/%m/%Y') if dt_rpt else ''
    if rpt_labs and rpt_labs not in labs_parts:
        labs_parts.append(f"{rpt_labs}" + (f" ({dt_rpt_str})" if dt_rpt_str else ""))
        
    legacy_ix = ss.get('mult_plan_ix', [])
    dt_legacy_ix = ss.get('dt_plan_ix_date')
    dt_legacy_ix_str = dt_legacy_ix.strftime('%d/%m/%Y') if dt_legacy_ix else ''
    if isinstance(legacy_ix, list) and legacy_ix and not labs_parts:
        s = ", ".join(legacy_ix)
        if dt_legacy_ix_str: s += f" ({dt_legacy_ix_str})"
        labs_parts.append(s)
    
    
    labs_summary = " | ".join(labs_parts)

    img_parts = []
    
    img1 = ss.get('mult_plan_img_1', [])
    dt_img1 = ss.get('dt_plan_img_date_1')
    dt_img1_str = dt_img1.strftime('%d/%m/%Y') if dt_img1 else ''
    if img1:

        s = ", ".join(img1)
        if dt_img1_str: s += f" ({dt_img1_str})"
        img_parts.append(s)
        
    img2 = ss.get('mult_plan_img_2', [])
    dt_img2 = ss.get('dt_plan_img_date_2')
    dt_img2_str = dt_img2.strftime('%d/%m/%Y') if dt_img2 else ''
    if img2:


        s = ", ".join(img2)
        if dt_img2_str: s += f" ({dt_img2_str})"
        img_parts.append(s)
        
    img_rem = ss.get('txt_plan_img_remarks', '').strip()
    if img_rem:
        img_parts.append(f"Remarks: {img_rem}")
        
    rpt_img = ss.get('txt_rpt_imaging', '').strip()
    dt_rpt_img = ss.get('dt_rpt_imaging')
    dt_rpt_img_str = dt_rpt_img.strftime('%d/%m/%Y') if dt_rpt_img else ''
    if rpt_img and rpt_img not in img_parts:
        img_parts.append(f"{rpt_img}" + (f" ({dt_rpt_img_str})" if dt_rpt_img_str else ""))
        
    legacy_img = ss.get('mult_plan_img', [])
    dt_legacy_img = ss.get('dt_plan_img_date')
    dt_legacy_img_str = dt_legacy_img.strftime('%d/%m/%Y') if dt_legacy_img else ''
    if isinstance(legacy_img, list) and legacy_img and not img_parts:
        s = ", ".join(legacy_img)
        if dt_legacy_img_str: s += f" ({dt_legacy_img_str})"
        img_parts.append(s)
        
    

    img_summary = " | ".join(img_parts)


    return labs_summary, img_summary


def _get_numbered_problem_list_text(ss):
    pri_list = []
    if ss.get('chk_p_ccf'): pri_list.append("Decompensated Heart Failure")
    if ss.get('chk_p_apo'): pri_list.append("Acute Pulmonary Edema")
    if ss.get('chk_p_copd'): pri_list.append("Acute Exacerbation of COPD / Asthma")
    if ss.get('chk_p_bronchitis'): pri_list.append("Acute Bronchitis")
    if ss.get('chk_p_bronch'):
        b_type = ss.get('sel_bronch_type', '')
        b_det = ss.get('txt_bronch_detail', '').strip()
        pri_list.append(f"Bronchiectasis ({b_type})" if b_type else ("Bronchiectasis" + (f": {b_det}" if b_det else "")))
    if ss.get('chk_p_ild'):
        i_type = ss.get('sel_ild_type', '')
        pri_list.append(f"Interstitial Lung Disease ({i_type})" if i_type else "Interstitial Lung Disease (ILD)")
    if ss.get('chk_p_sepsis'):
        src = ss.get('txt_sepsis_source', '').strip()
        pri_list.append(f"Severe Sepsis secondary to: {src}" if src else "Sepsis / Septic Shock")
    if ss.get('chk_p_poisoning'):
        det = ss.get('txt_poisoning_detail', '').strip()
        pri_list.append(f"Poisoning / Overdose: {det}" if det else "Poisoning / Overdose")
    if ss.get('chk_p_pneu'):
        p_type = ss.get('sel_pneu_type', '')
        orgs = ss.get('mult_pneu_org', [])
        o_str = ", ".join(orgs) if isinstance(orgs, list) and orgs else ""
        det = ss.get('txt_pneu_org_det', '').strip()
        if det: o_str += f" ({det})" if o_str else det
        p_str = f"Severe Pneumonia ({p_type})" if p_type else "Severe Pneumonia"
        if o_str: p_str += f" [Organism: {o_str}]"
        pri_list.append(p_str)
    if ss.get('chk_p_snake'):
        s_env = ss.get('sel_snake_enven', 'None')
        det = ss.get('txt_snake_detail', '').strip()
        pri_list.append(f"Snake Bite with Envenomation ({s_env})" if s_env != 'None' else "Snake Bite")
    if ss.get('chk_p_acs'):
        acs_t = ss.get('sel_acs_type', '')
        acs_timi = ss.get('txt_acs_timi', '')
        pri_list.append(f"Acute Coronary Syndrome ({acs_t}){f' - TIMI/Echo: {acs_timi}' if acs_timi else ''}")
    
    if ss.get('chk_p_pe'):
        pe_cat = ss.get('sel_pe_cat_2026', '')
        pri_list.append(f"Pulmonary Embolism ({pe_cat})" if pe_cat else "Pulmonary Embolism")
    if ss.get('chk_p_stroke_pri'):
        st_t = ss.get('sel_stroke_type_pri', '')
        st_sub = ss.get('sel_stroke_ischemic_sub', '') or ss.get('txt_stroke_hem_detail', '')
        nihss = ss.get('txt_nihss_score', '')
        pri_list.append(f"Acute Stroke ({st_t}): {st_sub}{f' [NIHSS: {nihss}]' if nihss else ''}")
    if ss.get('chk_p_withdrawal'):
        w_t = ss.get('sel_withdrawal_type', '')
        pri_list.append(f"Drug Withdrawal ({w_t})" if w_t else "Drug Withdrawal")
    if ss.get('chk_p_seizure'):
        s_t = ss.get('sel_seizure_type', '')
        s_det = ss.get('txt_seizure_detail', '').strip()
        pri_list.append(f"Seizures ({s_t}){f': {s_det}' if s_det else ''}" if s_t else "Seizures")
    if ss.get("chk_p_syncope"):
        remarks = str(
            ss.get("txt_p_syncope_remarks", "") or ""
        ).strip()

        pri_list.append(
            f"Syncope: {remarks}" if remarks else "Syncope"
        )
    if ss.get("chk_p_biliary_sepsis"):

        subtypes = ss.get("mult_p_biliary_subtype", []) or []
        remarks = str(
            ss.get("txt_p_biliary_remarks", "") or ""
        ).strip()

        diagnosis = "Acute Biliary Sepsis"

        if subtypes:
            diagnosis += f" ({', '.join(subtypes)})"

        if remarks:
            diagnosis += f": {remarks}"

        pri_list.append(diagnosis)

    other_pri = ss.get('txt_other_primary', '').strip()
    if other_pri: pri_list.append(f"Others: {other_pri}")


    sec_list = []
    if ss.get('chk_s_aki'):
        aki_c = ss.get('txt_aki_cause', '').strip()
        sec_list.append(f"AKI due to: {aki_c if aki_c else 'Hypoperfusion / Diagnosed'}")
    if ss.get('chk_s_ards'):
        ards_s = ss.get('sel_ards_sev', '')
        sec_list.append(f"ARDS ({ards_s if ards_s else 'Diagnosed'})")
    if ss.get('chk_s_rv_dys'): sec_list.append("Right Ventricular Dysfunction / Failure")
    if ss.get('chk_s_arrhythmia'):
        arr_d = ss.get('txt_arrhythmia_detail', '').strip()
        sec_list.append(f"Cardiac Arrhythmia: {arr_d if arr_d else 'Diagnosed'}")
    if ss.get('chk_s_stroke'):
        st_d = ss.get('txt_s_stroke_detail', '').strip()
        sec_list.append(f"Stroke (Secondary){f': {st_d}' if st_d else ''}")
    if ss.get('chk_s_pe_sec'):
        pe_d = ss.get('txt_s_pe_detail', '').strip()
        sec_list.append(f"Pulmonary Embolism (Secondary){f': {pe_d}' if pe_d else ''}")
    if ss.get("chk_s_acs"):
        sec_list.append("Secondary Acute Coronary Syndrome")
    if ss.get('chk_c_hf'):
        hf_st = ss.get('sel_hf_stage', '')
        hf_sub = ss.get('sel_hf_subtype', '')
        hf_d = ss.get('txt_hf_detail_pre', '').strip() or ss.get('txt_hf_detail_symp', '').strip() or ss.get('txt_hf_detail_adv', '').strip() or ss.get('txt_hf_detail_atrisk', '').strip() or ss.get('txt_hf_detail', '').strip()
        hf_str = f"Heart Failure ({hf_st})" if hf_st else "Heart Failure"
        if hf_sub: hf_str += f" [{hf_sub}]"
        if hf_d: hf_str += f": {hf_d}"
        sec_list.append(hf_str)
    if ss.get('chk_c_ckd_early'):
        ckd_st = ss.get('sel_ckd_stage_early', '')
        ckd_b = ss.get('txt_ckd_baseline', '').strip()
        sec_list.append(f"CKD ({ckd_st}){f' - Baseline Creat: {ckd_b}' if ckd_b else ''}")
    if ss.get('chk_c_esrf'):
        e_cat = ss.get('sel_esrf_cat', '')
        e_d = ss.get('txt_esrf_detail', '').strip()
        sec_list.append(f"ESRF ({e_cat}){f': {e_d}' if e_d else ''}")
    if ss.get('chk_c_cad'):
        cad_d = ss.get('txt_cad_detail', '').strip()
        sec_list.append(f"Coronary Artery Disease (CAD): {cad_d if cad_d else 'Diagnosed'}")
    if ss.get('chk_c_dm'):
        dm_d = ss.get('txt_dm_detail', '').strip()
        sec_list.append(f"Diabetes Mellitus (DM): {dm_d if dm_d else 'Diagnosed'}")
    if ss.get('chk_c_htn'): sec_list.append("Hypertension (HTN)")
    other_sec = ss.get('txt_other_secondary', '').strip() or ss.get('txt_other_comorb', '').strip()
    if other_sec: sec_list.append(f"Others / Comorbidities: {other_sec}")

    # ==========================================
    # CONTINUOUS NUMBERED PROBLEM LIST
    # ==========================================

    all_problems = pri_list + sec_list

    if not all_problems:
        return "1. No diagnoses selected"

    return "\n".join(
        f"{idx}. {problem}"
        for idx, problem in enumerate(all_problems, start=1)
    )


def _get_latest_investigations_reviewed_summary(ss):
    lines = []
    
    # 1. Latest Bloods / Labs
    lab_params = [
        ("Hb", "g/dL"), ("Wcc", "x10^9/L"), ("Plt", "x10^9/L"),
        ("Urea", "mmol/L"), ("Creat", "umol/L"), ("Na", "mmol/L"),
        ("K", "mmol/L"), ("CRP", "mg/L"), ("Lactate", "mmol/L")
    ]
    latest_labs = []
    for p, u in lab_params:
        p_key = p.lower().replace('/', '_').replace(' ', '_').replace('-', '_')
        vals = [str(ss.get(f"sel_{p_key}_d{i}", "") or "").strip() for i in range(1, 6)]
        non_empty = [v for v in vals if v]
        if non_empty:
            if len(non_empty) > 1:
                latest_labs.append(f"{p} ({' -> '.join(non_empty[-2:])})")
            else:
                latest_labs.append(f"{p} {non_empty[-1]}")
                
    if latest_labs:
        lines.append("• Latest Labs: " + ", ".join(latest_labs))
    else:
        dxt_v = ss.get('txt_dxt', '').strip()
        ket_v = ss.get('txt_ketone', '').strip()
        lac_v = ss.get('num_serum_lactate', 0.0)
        bed_labs = []
        if dxt_v: bed_labs.append(f"DXT {dxt_v}")
        if ket_v: bed_labs.append(f"Ketone {ket_v}")
        if lac_v > 0: bed_labs.append(f"Lactate {lac_v} mmol/L")
        if bed_labs:
            lines.append("• Latest Bedside Labs: " + ", ".join(bed_labs))

    # 2. ABG
    live_ph = ss.get('num_abg_ph', 0.0)
    live_pao2 = ss.get('num_pao2_mmHg', 0.0)
    live_paco2 = ss.get('num_paco2_mmHg', 0.0)
    if live_ph > 0 or live_pao2 > 0 or live_paco2 > 0:
        lines.append(f"• Latest ABG: pH {live_ph if live_ph > 0 else 7.40}, PaO2 {live_pao2 if live_pao2 > 0 else 80} mmHg, PaCO2 {live_paco2 if live_paco2 > 0 else 40} mmHg")

    # 3. ECG & Imaging Findings
    ecg = ss.get('txt_ecg', '').strip()
    cxr = ss.get('txt_cxr', '').strip() or ss.get('txt_cxr_findings', '').strip()
    oth_img = ss.get('txt_other_rad', '').strip() or ss.get('other_imaging', '').strip()
    if ecg: lines.append(f"• ECG Findings: {ecg}")
    if cxr: lines.append(f"• CXR Findings: {cxr}")
    if oth_img: lines.append(f"• Other Imaging: {oth_img}")

    # 4. Blood C&S
    cs_org = ss.get('txt_cs_org_1', '').strip()
    if cs_org: lines.append(f"• Culture & Sensitivity: {cs_org}")

    if not lines:
        return "• Latest Labs & Imaging: Reviewed on chart / pending repeat"
        
    return "\n".join(lines)


def _get_active_problem_list_summary(ss):
    probs = []
    # Primary Diagnoses
    if ss.get('chk_p_ccf'): probs.append("Decompensated Heart Failure")
    if ss.get('chk_p_apo'): probs.append("Acute Pulmonary Edema")
    if ss.get('chk_p_copd'): probs.append("Acute Exacerbation of COPD")
    if ss.get('chk_p_bronchitis'): probs.append("Acute Bronchitis")
    if ss.get('chk_p_bronch'):
        b_type = ss.get('sel_bronch_type', '')
        b_det = ss.get('txt_bronch_detail', '').strip()
        probs.append(f"Bronchiectasis ({b_type})" if b_type else ("Bronchiectasis" + (f" - {b_det}" if b_det else "")))
    if ss.get('chk_p_ild'):
        i_type = ss.get('sel_ild_type', '')
        probs.append(f"Interstitial Lung Disease ({i_type})" if i_type else "Interstitial Lung Disease (ILD)")
    if ss.get('chk_p_sepsis'):
        src = ss.get('txt_sepsis_source', '').strip()
        organs = ss.get('mult_sepsis_organ', [])
        o_str = ", ".join(organs) if isinstance(organs, list) and organs else ""
        detail_str = f"Source: {src}" if src else ""
        if o_str: detail_str += f" | Organs: {o_str}"
        probs.append(f"Sepsis / Septic Shock ({detail_str})" if detail_str else "Sepsis / Septic Shock")
    if ss.get('chk_p_poisoning'):
        det = ss.get('txt_poisoning_detail', '').strip()
        probs.append(f"Poisoning / Overdose ({det})" if det else "Poisoning / Overdose")
    if ss.get('chk_p_pneu'):
        p_type = ss.get('sel_pneu_type', '')
        orgs = ss.get('mult_pneu_org', [])
        o_str = ", ".join(orgs) if isinstance(orgs, list) and orgs else ""
        det = ss.get('txt_pneu_org_det', '').strip()
        if det: o_str += f" ({det})" if o_str else det
        p_str = f"Pneumonia ({p_type})" if p_type else "Pneumonia"
        if o_str: p_str += f" [Organism: {o_str}]"
        probs.append(p_str)
    if ss.get('chk_p_snake'):
        s_env = ss.get('sel_snake_enven', 'None')
        det = ss.get('txt_snake_detail', '').strip()
        env_str = f"Envenomation: {s_env}" if s_env != "None" else ""
        if det: env_str += f" ({det})" if env_str else det
        probs.append(f"Snake Bite ({env_str})" if env_str else "Snake Bite")
    if ss.get('chk_p_alf'):
        cause = ss.get('txt_alf_cause', '').strip()
        underlying = ss.get('sel_alf_underlying', '')
        u_str = f"Underlying: {underlying}" if underlying else ""
        if cause: u_str += f" | Trigger: {cause}" if u_str else f"Trigger: {cause}"
        probs.append(f"Decompensated Acute / Chronic Liver Failure ({u_str})" if u_str else "Decompensated Acute / Chronic Liver Failure")
    # ==========================================
    # ADDITIONAL PRIMARY DIAGNOSES
    # ==========================================

    if ss.get("chk_p_syncope"):
        remarks = str(
            ss.get("txt_p_syncope_remarks", "") or ""
        ).strip()

        probs.append(
            f"Syncope: {remarks}" if remarks else "Syncope"
        )

    if ss.get("chk_p_biliary_sepsis"):
        subtypes = ss.get("mult_p_biliary_subtype", []) or []
        remarks = str(
            ss.get("txt_p_biliary_remarks", "") or ""
        ).strip()

        diagnosis = "Acute Biliary Sepsis"

        if subtypes:
            diagnosis += f" ({', '.join(subtypes)})"

        if remarks:
            diagnosis += f": {remarks}"

        probs.append(diagnosis)

    if ss.get("chk_p_arrhythmia"):
        detail = str(
            ss.get("txt_p_arrhythmia_detail", "") or ""
        ).strip()

        probs.append(
            f"Cardiac Arrhythmia: {detail}"
            if detail
            else "Cardiac Arrhythmia"
        )

    if ss.get('chk_p_acs'):
        acs_t = ss.get('sel_acs_type', '')
        probs.append(f"Acute Coronary Syndrome ({acs_t})" if acs_t else "Acute Coronary Syndrome (ACS)")
    if ss.get('chk_p_pe'):
        pe_cat = ss.get('sel_pe_cat_2026', '')
        probs.append(f"Pulmonary Embolism ({pe_cat})" if pe_cat else "Pulmonary Embolism (PE)")
    if ss.get('chk_p_stroke_pri'):
        st_t = ss.get('sel_stroke_type_pri', '')
        probs.append(f"Acute Stroke ({st_t})" if st_t else "Acute Stroke")

    # Secondary Problems
    if ss.get("chk_s_acs"):
        probs.append("Secondary Acute Coronary Syndrome")
    if ss.get('chk_s_aki'):
        cause = ss.get('txt_aki_cause', '').strip()
        probs.append(f"Acute Kidney Injury (Etiology: {cause})" if cause else "Acute Kidney Injury (AKI)")
    if ss.get('chk_s_ards'):
        sev = ss.get('sel_ards_sev', '')
        probs.append(f"ARDS ({sev})" if sev else "Acute Respiratory Distress Syndrome (ARDS)")
    if ss.get('chk_s_rv_dys'): probs.append("Right Ventricular Dysfunction / Failure")
    if ss.get('chk_s_arrhythmia'):
        det = ss.get('txt_arrhythmia_detail', '').strip()
        probs.append(f"Cardiac Arrhythmia ({det})" if det else "Cardiac Arrhythmia")

    # Comorbidities
    if ss.get('chk_c_hf'):
        stage = ss.get('sel_hf_stage', '')
        subtype = ss.get('sel_hf_subtype', '')
        det = ss.get('txt_hf_detail_symp', '').strip() or ss.get('txt_hf_detail_adv', '').strip()
        hf_str = f"Heart Failure ({stage}" + (f", {subtype}" if subtype else "") + (f" - {det}" if det else "") + ")"
        probs.append(hf_str)

    custom_p = ss.get('txt_custom_primary_problems', '').strip() or ss.get('txt_other_primary', '').strip()
    if custom_p: probs.append(f"Other: {custom_p}")

    return ", ".join(probs) if probs else "Nil active acute problems selected"

# Using main _get_active_inpatient_meds_summary helper defined above

def _get_antibiotic_renal_dosing(drug_name, crcl):
    import math
    try:
        crcl = float(crcl)
        if not math.isfinite(crcl) or crcl <= 0:
            crcl = None
    except (TypeError, ValueError, OverflowError):
        crcl = None
    
    if crcl is None:
        return {
        
            "normal": "Refer to approved dosing guideline",
            "rec": "CrCl unavailable - renal dosing cannot be calculated",
            "hd": "Refer to approved dialysis dosing guideline",
            "notes": "Enter valid renal function data and verify dosing with the clinical pharmacist."
            }
            
    try: crcl = float(crcl) if crcl is not None else 100.0
    except Exception: crcl = 100.0
        
    dosing_db = {
        "IV Tazosin (Piperacillin/Tazobactam)": {
            "normal": "4.5g QID (q6h)",
            "rec": "4.5g QID" if crcl > 40 else ("3.375g QID (q6h)" if crcl >= 20 else "2.25g QID (q6h)"),
            "hd": "2.25g QID (dose post-HD)",
            "notes": "Reconstitute in 100 mL N/S over 4 hours."
        },
        "IV Augmentin (Co-amoxiclav)": {
            "normal": "1.2g TDS (q8h)",
            "rec": "1.2g TDS" if crcl >= 30 else ("1.2g BD (q12h)" if crcl >= 10 else "1.2g OD or 600mg BD"),
            "hd": "1.2g STAT, then 600mg OD + 600mg post-HD",
            "notes": "Reduce dose in renal impairment."
        },
        "IV Meropenem": {
            "normal": "1g TDS (q8h)",
            "rec": "1g TDS" if crcl > 50 else ("1g BD (q12h)" if crcl >= 26 else ("500mg BD (q12h)" if crcl >= 10 else "500mg OD (q24h)")),
            "hd": "500mg OD (administer post-HD)",
            "notes": "Infuse in 100 mL N/S over 3 hours."
        },
        "IV Cefepime": {
            "normal": "2g TDS (q8h)",
            "rec": "2g TDS" if crcl > 50 else ("1g TDS (q8h)" if crcl >= 30 else ("1g BD (q12h)" if crcl >= 11 else "1g OD (q24h)")),
            "hd": "1g OD (give dose post-HD)",
            "notes": "Infuse over 3-4 hours."
        },
        "IV Ceftriaxone (Rocephin)": {
            "normal": "1g–2g OD (q24h)",
            "rec": "1g–2g OD (No renal adjustment needed)",
            "hd": "1g–2g OD",
            "notes": "Dual hepatic/biliary elimination."
        },
        "IV / Oral Unasyn (Ampicillin/Sulbactam)": {
            "normal": "3g QID (q6h)",
            "rec": "3g QID" if crcl >= 30 else ("3g BD (q12h)" if crcl >= 15 else "3g OD (q24h)"),
            "hd": "1.5g–3g OD (give post-HD)",
            "notes": "Reconstituted in 100 mL N/S over 30-60 minutes."
        },
        "IV Vancomycin": {
            "normal": "15–20 mg/kg q8–12h",
            "rec": "15–20 mg/kg q8–12h" if crcl >= 50 else ("15–20 mg/kg q24h" if crcl >= 20 else "25–30 mg/kg Loading dose, then TDM trough levels"),
            "hd": "Post-HD trough guided dosing",
            "notes": "Target trough 15–20 mcg/mL."
        },
        "IV Cefazolin": {
            "normal": "1g–2g TDS (q8h)",
            "rec": "1g–2g TDS" if crcl >= 50 else ("1g BD (q12h)" if crcl >= 25 else "500mg–1g OD"),
            "hd": "1g post-HD",
            "notes": "Surgical prophylaxis & MSSA coverage."
        },
        "IV Ceftazidime (Fortum)": {
            "normal": "1g–2g TDS (q8h)",
            "rec": "1g–2g TDS" if crcl >= 50 else ("1g BD (q12h)" if crcl >= 31 else "1g OD (q24h)"),
            "hd": "1g loading, then 500mg post-HD",
            "notes": "Pseudomonas coverage."
        },
        "IV / Oral Ciprofloxacin": {
            "normal": "400mg IV BD / 500mg PO BD",
            "rec": "400mg IV BD" if crcl >= 50 else ("400mg IV BD" if crcl >= 30 else "200–400mg IV OD"),
            "hd": "200–400mg IV OD post-HD",
            "notes": "Adjust in severe CKD."
        },
        "IV / Oral Levofloxacin": {
            "normal": "500mg–750mg OD",
            "rec": "500mg–750mg OD" if crcl >= 50 else ("500mg initial, then 250mg q24h" if crcl >= 20 else "500mg initial, then 250mg q48h"),
            "hd": "500mg initial, then 250mg q48h post-HD",
            "notes": "Respiratory fluoroquinolone."
        },
        "IV Acyclovir": {
            "normal": "5–10 mg/kg q8h",
            "rec": "5–10 mg/kg q8h" if crcl >= 50 else ("5–10 mg/kg q12h" if crcl >= 25 else "5–10 mg/kg q24h"),
            "hd": "2.5–5 mg/kg q24h post-HD",
            "notes": "Ensure adequate IV hydration."
        }
    }
    return dosing_db.get(drug_name, {
        "normal": "Standard Dosing",
        "rec": f"Consult clinical pharmacist for CrCl {crcl:.1f} mL/min",
        "hd": "Dose post-HD",
        "notes": "Monitor renal profile."
    })

def _on_click_blank_template(text_key):
    st.session_state[text_key] = (
        "• 1. Problem List & Clinical History: \n"
        "• 2. VS, Hemodynamics, General Condition & Physical Exam (O/E): \n"
        "• 3. Bedside POCUS & Diagnostics: \n"
        "• 4. Resuscitation Directive & Ceiling of Care: \n"
        "• 5. Recent / Latest Investigations Reviewed: \n"
        "• 6. Planned Repeat Investigations & Imaging: \n"
        "• 7. Ward Round Management Plan:\n"
        "A. Acute Plan:\n"
        "1) Respiratory & Oxygenation: \n"
        "2) Circulatory & Inotropes: \n"
        "3) Fluid Strategy & Balance: \n"
        "4) Glycemic Management: \n"
        "5) Antibiotics: \n"
        "6) Standard Supportive Care: \n\n"
        "B. Long Term / Discharge Plan:\n"
        "1) Target Discharge Date: \n"
        "2) Continued Follow-Up: \n"
        "3) Prepare Discharge Summary\n"
        "4) Pharmacist Counselling"
    )

def _reset_all_session_state():
    st.session_state.clear()

# --- Ward Access Passcode & Security Lock ---
if "ward_passcode" not in st.session_state:
    st.session_state["ward_passcode"] = "AIM2026"

if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False

if "last_activity_time" not in st.session_state:
    st.session_state["last_activity_time"] = time.time()

if "timeout_mins" not in st.session_state:
    st.session_state["timeout_mins"] = 15

# Check Automatic Session Timeout
now_time = time.time()
if st.session_state.get("authenticated", False):
    timeout_val = st.session_state.get("timeout_mins", 15)
    if timeout_val > 0:
        elapsed_sec = now_time - st.session_state.get("last_activity_time", now_time)
        if elapsed_sec > (timeout_val * 60):
            st.session_state["authenticated"] = False
            st.session_state["timed_out"] = True
            st.session_state["timeout_elapsed_mins"] = int(elapsed_sec / 60)
        else:
            st.session_state["last_activity_time"] = now_time

# Sidebar Security Panel
with st.sidebar:
    st.markdown("### 🔒 Ward Security Controls")
    if st.session_state["authenticated"]:
        st.success("🟢 Status: Portal Unlocked")
        
        # Timeout Setting Dropdown
        timeout_options = {
            "15 minutes (Default)": 15,
            "5 minutes": 5,
            "10 minutes": 10,
            "30 minutes": 30,
            "Disabled": 0
        }
        cur_mins = st.session_state.get("timeout_mins", 15)
        default_idx = 0
        opt_keys = list(timeout_options.keys())
        for idx, key_name in enumerate(opt_keys):
            if timeout_options[key_name] == cur_mins:
                default_idx = idx
                break
        
        sel_timeout_str = st.selectbox(
            "⏱️ Auto-Lock Inactivity Timeout",
            opt_keys,
            index=default_idx,
            key="sel_timeout_opt"
        )
        st.session_state["timeout_mins"] = timeout_options[sel_timeout_str]
        
        if st.button("🔒 Lock Portal / Log Out", **_w_kw(True)):
            st.session_state["authenticated"] = False
            st.rerun()
            
        st.markdown("---")
        with st.expander("🔑 Change Ward Passcode"):
            new_pass = st.text_input("New Passcode", type="password", key="txt_new_pass_val")
            if st.button("Update Passcode", **_w_kw(True)):
                if new_pass.strip():
                    st.session_state["ward_passcode"] = new_pass.strip()
                    st.success("Passcode updated successfully!")
                else:
                    st.error("Passcode cannot be blank.")
    else:
        st.warning("🔴 Status: Portal Locked")

# Passcode Gate Check
if not st.session_state.get("authenticated", False):
    st.markdown("## 🔐 Ward Access Passcode Required")
    
    if st.session_state.get("timed_out", False):
        st.warning(f"⏰ **Session Timed Out**: Portal was automatically locked after {st.session_state.get('timeout_elapsed_mins', 15)} minutes of inactivity to protect patient confidentiality. Enter passcode to resume.")
    else:
        st.info("🏥 **AIM Discharge & Referral Portal** — Access is restricted to authorized medical officers. Please enter the Ward Access Passcode below to unlock patient records.")
    
    col_l1, col_l2 = st.columns([2, 1])
    with col_l1:
        input_pass = st.text_input("Enter Ward Access Passcode", type="password", key="txt_ward_pass_entry")
    with col_l2:
        st.write("")
        st.write("")
        if st.button("🔓 Unlock Portal", **_w_kw(True)):
            if input_pass == st.session_state.get("ward_passcode", "AIM2026"):
                st.session_state["authenticated"] = True
                st.session_state["timed_out"] = False
                st.session_state["last_activity_time"] = time.time()
                st.success("Access Granted! Loading portal...")
                st.rerun()
            else:
                st.error("❌ Incorrect Passcode. (Default Passcode: AIM2026)")
    st.caption("💡 *Default Passcode: **AIM2026** (Can be customized in the Ward Security Controls sidebar).*")
    st.stop()

# --- Save / Load Session Draft Expander ---
with st.expander("💾 Save / Load Session Draft (Backup & Restore Work)", expanded=False):
    st.caption("⚡ **Choose from 2 draft backup & restore methods below:**")
    
    tab_d1, tab_d2 = st.tabs([
        "📄 Standard Draft File (.json — No Password)",
        "🔒 Encrypted Draft File (.json — Password Protected)"
    ])
    
    # Build current session state draft dictionary
    draft_dict = {}
    for k, v in st.session_state.items():
        if _is_system_or_widget_key(k):
            continue
        if isinstance(v, (str, int, float, bool, list, dict)):
            draft_dict[k] = v
        elif hasattr(v, 'strftime'):
            draft_dict[k] = v.strftime('%Y-%m-%d')

    rn_val = st.session_state.get('rn_mrn', 'Draft')
    
    # TAB 1: STANDARD DRAFT FILE (UNENCRYPTED)
    with tab_d1:
        c_std1, c_std2 = st.columns(2)
        with c_std1:
            st.markdown("**Download Standard Draft File (.json)**")
            st.caption("Standard  file that downloads in 1 click and restores in 1 click without any password requirement.")
            std_draft_bytes = json.dumps(
                draft_dict,
                indent=2,
                default=lambda obj: (
                    obj.isoformat()
                    if isinstance(
                        obj,
                        (datetime.date, datetime.datetime)
                    )
                    else str(obj)
                )
            ).encode("utf-8")

            st.download_button(
                label="💾 Download Standard Draft (.json)",
                data=std_draft_bytes,
                file_name=f"AIM_Draft_{rn_val if rn_val else 'Patient'}_Standard.json",
                mime="application/json",
                **_w_kw(True)
            )
            st.caption("📱 **Mobile/Tablet Tip**: On phones/iPads, **Press & Hold (Long Press)** the button and select **'Download Linked File'** so the browser downloads it in background without navigating away from the app.")

            
        with c_std2:
            st.markdown("**Restore Standard Draft File (.json)**")
            st.caption("Upload a standard  draft file to restore your patient form.")
            std_uploaded_file = st.file_uploader("Select standard .json draft file", type=["json"], key="upl_std_draft_file")
            if std_uploaded_file is not None:
                if st.button("📂 Apply Standard Draft to Form", **_w_kw(True)):
                    try:
                        std_uploaded_file.seek(0)
                        raw_payload = json.load(std_uploaded_file)
                        if isinstance(raw_payload, dict) and raw_payload.get("encrypted"):
                            st.warning("⚠️ This file is password-encrypted. Please use Tab 2 ('Encrypted Draft File') to enter password.")
                        elif isinstance(raw_payload, dict):
                            _apply_draft_to_session_state(raw_payload)
                            st.success("✅ Standard draft loaded successfully! Form updated.")
                            st.rerun()
                        else:
                            st.error("❌ Invalid draft JSON format.")
                    except Exception as ex:
                        st.error(f"❌ Failed to load file: {ex}")

    # TAB 2: PASSWORD-PROTECTED ENCRYPTED DRAFT
    with tab_d2:
        show_pwd = st.checkbox("👁️ Show Passwords (Unmask text to check for typos)", key="chk_show_passwords")
        pwd_field_type = "default" if show_pwd else "password"
        
        c_enc1, c_enc2 = st.columns(2)
        with c_enc1:
            st.markdown("**Save Encrypted Draft File (.json)**")
            st.caption("Protects patient data inside the JSON file with SHA-256 encryption.")
            save_draft_pass = st.text_input("Set Draft Encryption Password", type=pwd_field_type, key="txt_save_draft_passcode")
            if save_draft_pass.strip():
                enc_payload = _encrypt_draft_data(draft_dict, save_draft_pass.strip())
                enc_json_bytes = json.dumps(enc_payload, indent=2).encode('utf-8')
            else:
                
                enc_json_bytes = json.dumps(draft_dict, indent=2, default=lambda obj: (obj.isoformat() 
                                                                                       if isinstance(obj, (datetime.date, datetime.datetime))
                                                                                       else str(obj))
                                           ).encode("utf-8")
                st.download_button(
                label="🔒 Download Encrypted Draft (.json)",
                data=enc_json_bytes,
                file_name=f"AIM_Draft_{rn_val if rn_val else 'Patient'}_Encrypted.json",
                mime="application/json",
                **_w_kw(True)
            )
            st.caption("📱 **Mobile/Tablet Tip**: On phones/iPads, **Press & Hold (Long Press)** the button and select **'Download Linked File'** so the browser downloads it in background without navigating away from the app.")

            
        with c_enc2:
            st.markdown("**Restore Encrypted Draft File (.json)**")
            st.caption("Upload your encrypted  file and enter your password.")
            enc_uploaded_file = st.file_uploader("Select encrypted .json file", type=["json"], key="upl_enc_draft_file")
            if enc_uploaded_file is not None:
                try:
                    enc_uploaded_file.seek(0)
                    raw_payload = json.load(enc_uploaded_file)
                    if isinstance(raw_payload, dict) and raw_payload.get("encrypted"):
                        st.info("🔒 **This draft is password-protected.** Enter the password used when saving.")
                        load_draft_pass = st.text_input("Enter Draft Decryption Password", type=pwd_field_type, key="txt_enc_load_passcode")
                        if st.button("🔓 Decrypt & Apply Encrypted Draft", **_w_kw(True)):
                            if not load_draft_pass.strip():
                                st.warning("⚠️ Please enter your decryption password.")
                            else:
                                try:
                                    decrypted_data = _decrypt_draft_data(raw_payload, load_draft_pass.strip())
                                    _apply_draft_to_session_state(decrypted_data)
                                    st.success("✅ Draft decrypted and loaded successfully! Form updated.")
                                    st.rerun()
                                except Exception as e:
                                    st.error("❌ Decryption failed: Password mismatch or file corrupted. Try enabling '👁️ Show Passwords' above to check for typos or capitalization.")
                    else:
                        if st.button("📂 Apply Unencrypted Draft to Form", **_w_kw(True)):
                            _apply_draft_to_session_state(raw_payload)
                            st.success("✅ Draft loaded successfully! Form updated.")
                            st.rerun()
                except Exception as e:
                    st.error(f"❌ Failed to parse draft file: {e}")

col_title, col_reset = st.columns([3.5, 1])
with col_title:
    st.title("🏥 Acute Internal Medicine — Discharge & Referral Portal")
    st.caption("Customized for AIM patients & Rapid Review Clinic | Fast, Structured & HIPAA/PDPA Offline Ready")
with col_reset:
    st.write("")
    st.button("🧹 Clear All / Reset Form", on_click=_reset_all_session_state, **_w_kw(True))

# Tabs for input
tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8 = st.tabs([
    "1. Demographics",
    "2. Problem List & Comorbidities",
    "3. Presentation & Initial Acute Interventions",
    "4. Lab & Imaging Trends",
    "5. Inpatient Medications & Treatment",
    "6. Ward Clinical Progress & Daily Rounds",
    "7. Discharge Medications & Reconciliation",
    "8. Review & Export"
])

with tab1:
    st.header("1. Patient Demographics")
    col1, col2 = st.columns(2)
    with col1:
        patient_name = st.text_input("Patient Full Name", value="", key="patient_name")
        rn_mrn = st.text_input("RN / MRN", value="", key="rn_mrn")
        ic_passport = st.text_input("NRIC / Passport No.", value="", key="ic_passport")
        age_sex = st.text_input("Age/Gender", value="", key="age_sex")
        contact_num = st.text_input("Patient/Caretaker Contact No.", value="", key="contact_num")
        caretaker = st.text_input("Caretaker Name & Relationship", value="", key="caretaker")
    with col2:
        adm_date = st.date_input("Admission Date", key="adm_date")
        dis_date = st.date_input("Date of Discharge (Leave blank if Unknown / Inpatient)", value=None, format="DD/MM/YYYY", key="dis_date")
        referral_place = st.selectbox(
            "Referral Source", 
            ["ED", "Private Hospital/Private Clinic", "Klinik Kesihatan (KK)", "Ambulance", "Transfer from Other Wards HBM", "Transfer from Hospitals Cluster Perai", "Transfer from Hospitals of different Clusters", "Others"],
            key="referral_place"
        )
        referral_other = st.text_input("Specify Source", value="", key="referral_other")
        ward_bed = st.text_input("Ward / Bed No.", value="", key="ward_bed")
        vmo_name = st.text_input("Medical Officer (MO) / Specialist", value="", key="txt_vmo_name", placeholder="e.g. Dr Carmen Koay Gaik Bee / Attending MO")
        attending_dr = st.text_input("Attending Doctor / Team", value="", key="attending_dr")
        subspec_team = st.text_input("Subspecialty Team(s) Involved", value="", key="subspec_team")
        address = st.text_area("Patient Address", value="", key="address")
        st.markdown("---")
        st.markdown("### 🏥 Department / Hospital Logo")
        logo_file = st.file_uploader("Upload Hospital / Department Logo (Optional PNG/JPG for exports)", type=["png", "jpg", "jpeg"], key="upl_logo")
        if logo_file:
            st.image(logo_file, caption="Hospital Logo Preview", width=150)

with tab2:
    st.header("2. Problem List & Clinical Diagnoses")
    st.info("💡 Sub-options appear dynamically ONLY when a problem is checked.")
    st.subheader("Primary Diagnosis/Problems")
    col_p1, col_p2 = st.columns(2)
    with col_p1:
        p_ccf = st.checkbox("Decompensated Heart Failure", key="chk_p_ccf")
        p_apo = st.checkbox("Acute Pulmonary Edema", key="chk_p_apo")
        p_copd = st.checkbox("Acute Exacerbation of COPD", key="chk_p_copd")
        p_ba = st.checkbox("Acute Severe Asthma", key="chk_p_ba")
        p_bronchitis = st.checkbox("Acute Bronchitis", key="chk_p_bronchitis")
        
        p_bronch = st.checkbox("Bronchiectasis", key="chk_p_bronch")
        bronch_type = ""
        bronch_detail = ""
        if p_bronch:
            bronch_type = st.selectbox("Bronchiectasis Type", ["Infective exacerbation", "Non-infective / Baseline"], key="sel_bronch_type")
            bronch_detail = st.text_input("Sputum / Culture / HRCT Findings", value="", key="txt_bronch_detail")

        p_ild = st.checkbox("Interstitial Lung Disease (ILD)", key="chk_p_ild")
        ild_type = ""
        ild_detail = ""
        if p_ild:
            ild_type = st.selectbox("ILD Subtype", ["IPF", "NSIP", "DAD (Diffuse Alveolar Damage)", "COP", "Post-infectious ILD", "CTD-ILD", "Hypersensitivity Pneumonitis", "Sarcoidosis", "Unclassified"], key="sel_ild_type")
            ild_detail = st.text_input("HRCT / Autoimmune / Treatment Details", value="", key="txt_ild_detail")

        p_sepsis = st.checkbox("Sepsis / Septic Shock", key="chk_p_sepsis")
        sepsis_source = ""
        sepsis_organ = []
        if p_sepsis:
            sepsis_source = st.text_input("Infection Source / Site", value="", key="txt_sepsis_source")
            sepsis_organ = st.multiselect("Organ Involvement / Dysfunction", ["Renal", "Liver", "Heart", "Lung", "Brain", "Others"], key="mult_sepsis_organ")

        p_poisoning = st.checkbox("Poisoning / Overdose", key="chk_p_poisoning")
        poisoning_detail = ""
        if p_poisoning:
            poisoning_detail = st.text_input("Substance / Toxin & Details", value="", key="txt_poisoning_detail")

        p_pneu = st.checkbox("Pneumonia", key="chk_p_pneu")
        pneu_type = ""
        pneu_detail = ""
        pneu_org = []
        pneu_org_det = ""
        if p_pneu:
            pneu_type = st.selectbox("Pneumonia Category", ["Community Acquired (CAP)", "Hospital Acquired (HAP)", "Ventilator Associated (VAP)", "Aspiration Pneumonia"], key="sel_pneu_type")
            pneu_org = st.multiselect("Organism Identified / Suspected", ["Streptococcus pneumoniae", "Klebsiella pneumoniae", "Pseudomonas aeruginosa", "Staphylococcus aureus", "Acinetobacter baumannii", "Mycoplasma pneumoniae", "Legionella", "Viral (Influenza / COVID-19)", "Others"], key="mult_pneu_org")
            pneu_org_det = st.text_input("Organism Sensitivity / Culture Details", value="", key="txt_pneu_org_det")
            pneu_detail = st.text_input("CURB-65 / Severity / Radiologic Details", value="", key="txt_pneu_detail")

        p_snake = st.checkbox("Snake Bite", key="chk_p_snake")
        snake_detail = ""
        snake_enven = ""
        if p_snake:
            snake_enven = st.selectbox("Envenomation Status", ["None", "With local envenomation", "Systemic envenomation"], key="sel_snake_enven")
            snake_detail = st.text_input("Snake Species / Antivenom Administered", value="", key="txt_snake_detail")

        p_alf = st.checkbox("Decompensated Acute / Chronic Liver Failure", key="chk_p_alf")
        alf_cause = ""
        alf_underlying = ""
        if p_alf:
            alf_cause = st.text_input("Etiology / Triggering Cause", value="", key="txt_alf_cause", placeholder="e.g. SBP, GI Bleed, Alcohol binge, Drug-induced")
            alf_underlying = st.selectbox("Underlying Liver Condition", ["Liver cirrhosis / chronic liver failure due to Alcohol", "Hepatitis B / C Viral Cirrhosis", "NASH / MASLD", "Autoimmune Hepatitis / PBC", "Metabolic / Hemochromatosis / Wilson's", "Drug-Induced Liver Injury (DILI)", "Non-cirrhotic / Acute Liver Failure", "Others"], key="sel_alf_underlying")
# ==========================================
        # PRIMARY: SYNCOPE
        # ==========================================

        p_syncope = st.checkbox(
            "Syncope",
            key="chk_p_syncope"
        )

        if p_syncope:
            st.text_area(
                "Syncope Remarks / Suspected Cause",
                key="txt_p_syncope_remarks",
                placeholder="e.g. Suspected cardiac cause, seizure, TIA"
            )

        # ==========================================
        # PRIMARY: ACUTE BILIARY SEPSIS
        # ==========================================

        p_biliary_sepsis = st.checkbox(
            "Acute Biliary Sepsis",
            key="chk_p_biliary_sepsis"
        )

        if p_biliary_sepsis:

            st.multiselect(
                "Biliary / Pancreatic Diagnoses",
                [
                    "Cholecystitis",
                    "Cholangitis",
                    "Pancreatitis"
                ],
                key="mult_p_biliary_subtype"
            )

            st.text_area(
                "Biliary Sepsis Remarks",
                key="txt_p_biliary_remarks"
            )

    with col_p2:
        # ==========================================
        # PRIMARY CARDIAC ARRHYTHMIA
        # ==========================================

        p_arrhythmia = st.checkbox(
            "Primary Cardiac Arrhythmia",
            key="chk_p_arrhythmia"
        )

        if p_arrhythmia:
            st.text_input(
                "Primary Arrhythmia Type / Details",
                key="txt_p_arrhythmia_detail",
                placeholder="e.g. AF with RVR, SVT, complete heart block"
            )

        p_acs = st.checkbox("Acute Coronary Syndrome (ACS)", key="chk_p_acs")
        acs_type = ""
        acs_timi = ""
        if p_acs:
            acs_type = st.selectbox("ACS Classification", ["STEMI", "NSTEMI", "Unstable Angina"], key="sel_acs_type")
            acs_timi = st.text_input("Culprit Vessel / Echo / TIMI Score", value="", key="txt_acs_timi")

        p_pe = st.checkbox("Pulmonary Embolism (PE)", key="chk_p_pe")
        pe_category = ""
        pe_resp_mod = ""
        if p_pe:
            pe_category = st.selectbox("PESI / Risk Category (2026)", [
                "Category A: Low Risk - Subclinical / Asymptomatic",
                "Category B1: Symptomatic — Subsegmental (Single/multiple)",
                "Category B2: Symptomatic — Non-subsegmental",
                "Category C1: Low-Intermediate Risk - Normal Biomarkers & No RV Dysfunction",
                "Category C2: Intermediate-High Risk - Elevated Cardiac Biomarkers",
                "Category D1: Incipient Cardiopulmonary Failure — Transient hypotension",
                "Category D2: Incipient Cardiopulmonary Failure — Normotensive shock",
                "Category E1: Cardiopulmonary Failure — Recurrent/persistent hypotension",
                "Category E2: Cardiopulmonary Failure — Refractory shock or cardiac arrest",
            ], key="sel_pe_cat_2026")

        p_stroke_pri = st.checkbox("Acute Stroke", key="chk_p_stroke_pri")
        stroke_type = ""
        stroke_subtype = ""
        nihss_score = ""
        if p_stroke_pri:
            stroke_type = st.selectbox("Stroke Classification", ["Ischemic", "Hemorrhagic"], key="sel_stroke_type_pri")
            if stroke_type == "Ischemic":
                stroke_subtype = st.selectbox("Ischemic Subtype (Oxford / BAMFORD)", ["LACI (Lacunar Infarct)", "PACI (Partial Anterior Circulation Infarct)", "TACI (Total Anterior Circulation Infarct)", "POCI (Posterior Circulation Infarct)"], key="sel_stroke_ischemic_sub")
            else:
                stroke_subtype = st.text_input("Hemorrhagic Stroke Details", value="", key="txt_stroke_hem_detail")
            nihss_score = st.text_input("NIHSS Score / Severity at Presentation", value="", key="txt_nihss_score")

        p_seizure = st.checkbox("Seizures / Status Epilepticus", key="chk_p_seizure")
        seizure_type = ""
        seizure_detail = ""
        if p_seizure:
            seizure_type = st.selectbox("Seizure Type", ["Generalized Tonic-Clonic (GTC)", "Focal Seizure", "Status Epilepticus", "Absence / Myoclonic", "Provoked", "New Onset / Unclassified"], key="sel_seizure_type")
            seizure_detail = st.text_input("Seizure Details / Meds", value="", key="txt_seizure_detail")

        other_primary = st.text_area("Others (Primary Diagnoses)", value="", key="txt_other_primary")

    st.subheader("Secondary Problems")
    col_s1, col_s2 = st.columns(2)
    with col_s1:
        s_aki = st.checkbox("Acute Kidney Injury (AKI)", key="chk_s_aki")
        aki_cause = ""
        if s_aki:
            aki_cause = st.text_input("AKI Etiology", value="", key="txt_aki_cause")
            
        s_ards = st.checkbox("Acute Respiratory Distress Syndrome (ARDS)", key="chk_s_ards")
        ards_severity = ""
        if s_ards:
            ards_severity = st.selectbox("ARDS Severity", ["Mild", "Moderate", "Severe"], key="sel_ards_sev")

        s_rv_dys = st.checkbox("Right Ventricular Dysfunction / Failure", key="chk_s_rv_dys")

    with col_s2:
        s_acs = st.checkbox(
            "Secondary Acute Coronary Syndrome",
            key="chk_s_acs"
        )

        s_arrhythmia = st.checkbox("Cardiac Arrhythmia", key="chk_s_arrhythmia")
        arrhythmia_detail = ""
        if s_arrhythmia:
            arrhythmia_detail = st.text_input("Arrhythmia type", value="", key="txt_arrhythmia_detail")
            
        s_stroke = st.checkbox("Stroke (Ischemic/Hemorrhagic)", key="chk_s_stroke")
        s_stroke_detail = ""
        if s_stroke:
            s_stroke_detail = st.text_input("Stroke details", value="", key="txt_s_stroke_detail")

        s_pe_sec = st.checkbox("Pulmonary Embolism", key="chk_s_pe_sec")
        s_pe_detail = ""
        if s_pe_sec:
            s_pe_detail = st.text_input("Pulmonary Embolism details", value="", key="txt_s_pe_detail")

    other_secondary = st.text_area("Additional Problems", value="", key="txt_other_secondary")

    st.subheader("Comorbidities")
    col_c1, col_c2 = st.columns(2)
    with col_c1:
        # Heart Failure (4-Stage Classification)
        c_hf = st.checkbox("Heart Failure", key="chk_c_hf")
        hf_stage = ""
        hf_subtype = ""
        hf_detail = ""
        if c_hf:
            c_h1, c_h2 = st.columns([1.2, 1])
            with c_h1:
                hf_stage = st.selectbox("HF Classification / Stage", ["At Risk HF", "Pre-HF", "Symptomatic HF", "Advanced HF"], key="sel_hf_stage")
                if hf_stage in ["Symptomatic HF", "Advanced HF"]:
                    hf_subtype = st.selectbox("EF Subtype", ["HFrEF (LVEF < 50%)", "HFpEF (LVEF > 50%)"], key="sel_hf_subtype")
            with c_h2:
                if hf_stage == "At Risk HF":
                    hf_detail = st.text_input("Risk Factors / Notes", value="", key="txt_hf_detail_atrisk", placeholder="e.g. HTN, DM, ASCVD risk")
                elif hf_stage == "Pre-HF":
                    hf_detail = st.text_input("Echo / Structural / Biomarker Findings", value="", key="txt_hf_detail_pre", placeholder="e.g. LVH, Elevated NT-proBNP")
                elif hf_stage == "Symptomatic HF":
                    hf_detail = st.text_input("LVEF %, NYHA Class & Echo Details", value="", key="txt_hf_detail_symp", placeholder="e.g. LVEF 35%, NYHA Class III, Ischemic CM")
                elif hf_stage == "Advanced HF":
                    hf_detail = st.text_input("LVEF %, Inotrope / Advanced HF Details", value="", key="txt_hf_detail_adv", placeholder="e.g. LVEF 25%, Recurrent admissions, Inotrope dependent")

        # Split CKD vs Advanced CKD / ESRF
        c_ckd_early = st.checkbox("Chronic Kidney Disease (CKD Stage 1–4)", key="chk_c_ckd_early")
        ckd_stage_sel = ""
        ckd_baseline = ""
        if c_ckd_early:
            c_ck1, c_ck2 = st.columns([1.2, 1])
            with c_ck1:
                ckd_stage_sel = st.selectbox("CKD Stage", ["Stage 1 (eGFR ≥90)", "Stage 2 (eGFR 60–89)", "Stage 3a (eGFR 45–59)", "Stage 3b (eGFR 30–44)", "Stage 4 (Severe, eGFR 15–29)"], key="sel_ckd_stage_early")
            with c_ck2:
                ckd_baseline = st.text_input("Baseline Creatinine (umol/L) & Etiology", value="", key="txt_ckd_baseline", placeholder="e.g. Baseline Cr 160 umol/L, DKD")

        c_esrf = st.checkbox("Advanced CKD / ESRF (Stage 5 / Dialysis-Dependent)", key="chk_c_esrf")
        esrf_cat = ""
        esrf_detail = ""
        if c_esrf:
            c_es1, c_es2 = st.columns([1.2, 1])
            with c_es1:
                esrf_cat = st.selectbox("Dialysis / Stage 5 Status", ["Stage 5 Non-Dialysis (eGFR <15)", "ESRF on Regular Hemodialysis (HD)", "ESRF on Peritoneal Dialysis (CAPD/APD)", "ESRF Conservative / Pre-dialysis"], key="sel_esrf_cat")
            with c_es2:
                esrf_detail = st.text_input("Baseline Creatinine, Schedule & Access", value="", key="txt_esrf_detail", placeholder="e.g. HD Mon/Wed/Fri, Right Arm AVF")

        c_cad = st.checkbox("Coronary Artery Disease", key="chk_c_cad")
        cad_detail = ""
        if c_cad:
            cad_detail = st.text_input("ASCVD Risk Score", value="", key="txt_cad_detail")

    with col_c2:
        c_dm = st.checkbox("Diabetes Mellitus", key="chk_c_dm")
        dm_detail = ""
        if c_dm:
            dm_detail = st.text_input("HbA1c % & Target Organ Damage", value="", key="txt_dm_detail")

        c_htn = st.checkbox("Hypertension", key="chk_c_htn")

    other_comorb = st.text_area("Other Comorbidities", value="", key="txt_other_comorb")

    st.subheader("Functional Status & Functional Capacity")
    col_f1, col_f2 = st.columns(2)
    with col_f1:
        frailty_selected = st.multiselect(
            "Frailty / Baseline Mobility Status (Select all that apply)",
            ["Independent", "Partially dependent", "Homebound", "Wheelchair-bound", "Fully bedridden"],
            key="mult_frailty"
        )

    with col_f2:
        nyha_mets = st.selectbox(
            "Functional Capacity",
            [
                "Not Specified",
                "NYHA Class I (No limitation / > 4 METS)",
                "NYHA Class II (Slight limitation / ~4 METS)",
                "NYHA Class III (Marked limitation / < 4 METS)",
                "NYHA Class IV (Severe limitation / Symptoms at rest / < 2 METS)"
            ],
            key="sel_nyha_mets"
        )
        func_notes = st.text_input("Remarks", value="", key="txt_func_notes")

with tab3:
    st.header("3. Main Presentation & Initial Acute Interventions")
    
    st.subheader("Main Presentation & Associated Symptoms/Signs")
    presentation = st.text_area("Main Presentation & Associated Symptoms/Signs", value="", key="txt_presentation", height=120, placeholder="e.g. 68yo male presented with severe shortness of breath, fever x 3 days, cough with rusty sputum...")
        
    st.markdown("#### 🚑 Initial Acute Interventions (ED / Admission)")
    col_int1, col_int2 = st.columns(2)
    with col_int1:
        int_o2 = st.text_input("Oxygen Therapy", value="", key="txt_int_o2")
        int_o2_remarks = st.text_input("Oxygen Therapy Remarks", value="", key="txt_int_o2_remarks", placeholder="e.g. Started on HFNC 60L 0.6 in ED, weaned to RA in ward")
        int_fluid = st.text_input("Fluid Bolus & Maintenance", value="", key="txt_int_fluid")
        int_fluid_remarks = st.text_input("Fluid Bolus & Maintenance Remarks", value="", key="txt_int_fluid_remarks", placeholder="e.g. 500ml Normal Saline bolus + 500ml maintenance in ED")
        int_inotropes = st.text_input("Inotropes / Vasopressors", value="", key="txt_int_inotropes")
        int_inotropes_acute_remarks = st.text_input("Inotropes / Vasopressors Remarks", value="", key="txt_int_inotropes_acute_remarks", placeholder="e.g. Noradrenaline initiated in ED, stopped on Day 1")



    with col_int2:
        st.markdown("**Bedside Scan (POCUS)**")
        mult_ed_pocus_by = st.multiselect("Scan Performed By (Select all that apply)", ["Med", "ED", "Anest", "Surg", "Ortho", "O&G", "Others"], default=["ED"], key="mult_ed_pocus_by")
        ed_pocus_by = ", ".join(mult_ed_pocus_by) if mult_ed_pocus_by else "ED"
        txt_ed_pocus_by_custom = st.text_input("Specify Performer Name/Team (Optional)", value="", key="txt_ed_pocus_by_custom")
        ed_pocus_performer = txt_ed_pocus_by_custom if txt_ed_pocus_by_custom else ed_pocus_by
        
        ed_scan_findings = st.text_area("Scan Findings", value="", key="txt_ed_scan_findings", placeholder="e.g. Bilateral B-lines at lung bases, IVC 2.1cm non-collapsible, no pericardial effusion")



with tab4:
    st.header("4. Investigations & Diagnostic Trends")
    st.caption("5 Serial Timestamps across admission, ward progress, and predischarge.")

    # Initialize Master Persistent Dictionaries in Session State
    if "stored_lab_data" not in st.session_state:
        st.session_state["stored_lab_data"] = {}
    if "stored_abg_data" not in st.session_state:
        st.session_state["stored_abg_data"] = {}

    st.subheader("1. Select 5 Serial Date Headers for Investigation Trend Tables")
    col_d1, col_d2, col_d3 = st.columns(3)
    with col_d1:
        dt_adm = st.date_input("Admission Date", value=None, format="DD/MM/YYYY", key="lbl_adm_date")
        date_adm_str = dt_adm.strftime("%d/%m/%Y") if dt_adm else "Admission"
    with col_d2:
        dt_m1 = st.date_input("Ward Day 1", value=None, format="DD/MM/YYYY", key="lbl_mid1_date")
        date_mid1_str = dt_m1.strftime("%d/%m/%Y") if dt_m1 else "Ward Day 1"
    with col_d3:
        dt_m2 = st.date_input("Ward Day 2", value=None, format="DD/MM/YYYY", key="lbl_mid2_date")
        date_mid2_str = dt_m2.strftime("%d/%m/%Y") if dt_m2 else "Ward Day 2"

    col_d4, col_d5 = st.columns(2)
    with col_d4:
        dt_m3 = st.date_input("Ward Day 3", value=None, format="DD/MM/YYYY", key="lbl_mid3_date")
        date_mid3_str = dt_m3.strftime("%d/%m/%Y") if dt_m3 else "Ward Day 3"
    with col_d5:
        dt_dis = st.date_input("Predischarge Date", value=None, format="DD/MM/YYYY", key="lbl_dis_date")
        date_dis_str = dt_dis.strftime("%d/%m/%Y") if dt_dis else "Predischarge"

    st.markdown("---")

    entry_mode = st.radio(
        "Select Layout for Your Device:",
        ["📱 Mobile Touch Grid (Scrollable Spreadsheet - Best for Phones)", "💻 Desktop Grid (Individual Columns)"],
        horizontal=True,
        key="lab_entry_mode"
    )

    # -------------------------------------------------------------
    # 🩸 SEPARATED TABLE 1: SERIAL ARTERIAL BLOOD GAS (ABG) FLOWSHEET
    # -------------------------------------------------------------
    st.subheader("🩸 Serial Arterial Blood Gas (ABG) Flowsheet (10-Column Table)")
    st.caption("⚡ Enter up to 10 serial ABG timestamps and values below (e.g. ABG #1 to ABG #10). Columns with data will automatically compile into your exports.")

    with st.expander("⏱️ Optional: Customize ABG Date/Time Headers (10 Columns)", expanded=False):
        st.markdown("**Draws #1 to #5:**")
        cabg1, cabg2, cabg3, cabg4, cabg5 = st.columns(5)
        with cabg1: abg_time_1 = st.text_input("ABG #1", value="ABG #1", key="txt_abg_time_1")
        with cabg2: abg_time_2 = st.text_input("ABG #2", value="ABG #2", key="txt_abg_time_2")
        with cabg3: abg_time_3 = st.text_input("ABG #3", value="ABG #3", key="txt_abg_time_3")
        with cabg4: abg_time_4 = st.text_input("ABG #4", value="ABG #4", key="txt_abg_time_4")
        with cabg5: abg_time_5 = st.text_input("ABG #5", value="ABG #5", key="txt_abg_time_5")

        st.markdown("**Draws #6 to #10:**")
        cabg6, cabg7, cabg8, cabg9, cabg10 = st.columns(5)
        with cabg6: abg_time_6 = st.text_input("ABG #6", value="ABG #6", key="txt_abg_time_6")
        with cabg7: abg_time_7 = st.text_input("ABG #7", value="ABG #7", key="txt_abg_time_7")
        with cabg8: abg_time_8 = st.text_input("ABG #8", value="ABG #8", key="txt_abg_time_8")
        with cabg9: abg_time_9 = st.text_input("ABG #9", value="ABG #9", key="txt_abg_time_9")
        with cabg10: abg_time_10 = st.text_input("ABG #10", value="ABG #10", key="txt_abg_time_10")

    abg_times = [
        st.session_state.get("txt_abg_time_1", "ABG #1") or "ABG #1",
        st.session_state.get("txt_abg_time_2", "ABG #2") or "ABG #2",
        st.session_state.get("txt_abg_time_3", "ABG #3") or "ABG #3",
        st.session_state.get("txt_abg_time_4", "ABG #4") or "ABG #4",
        st.session_state.get("txt_abg_time_5", "ABG #5") or "ABG #5",
        st.session_state.get("txt_abg_time_6", "ABG #6") or "ABG #6",
        st.session_state.get("txt_abg_time_7", "ABG #7") or "ABG #7",
        st.session_state.get("txt_abg_time_8", "ABG #8") or "ABG #8",
        st.session_state.get("txt_abg_time_9", "ABG #9") or "ABG #9",
        st.session_state.get("txt_abg_time_10", "ABG #10") or "ABG #10",
    ]
    abg_time_1, abg_time_2, abg_time_3, abg_time_4, abg_time_5, abg_time_6, abg_time_7, abg_time_8, abg_time_9, abg_time_10 = abg_times

    abg_params = [
        ("FiO2 (%)", "txt_abg_fio2"),
        ("pH", "txt_abg_ph"),
        ("PaO2 (mmHg)", "txt_abg_pao2"),
        ("PaCO2 (mmHg)", "txt_abg_paco2"),
        ("HCO3- (mmol/L)", "txt_abg_hco3"),
        ("BE (Base Excess)", "txt_abg_be"),
        ("Lactate (mmol/L)", "txt_abg_lac")
    ]

    abg_inputs = {}

    if entry_mode == "📱 Mobile Touch Grid (Scrollable Spreadsheet - Best for Phones)":
        st.caption("💡 Tip: Enter ABG parameter values across 10 columns for each draw in this interactive spreadsheet table.")
        if pd is not None:
            cfg_abg = {"Parameter": st.column_config.TextColumn("Parameter", disabled=True)}
            for idx_a, t_lbl in enumerate(abg_times, start=1):
                cfg_abg[f"Col{idx_a}"] = st.column_config.TextColumn(t_lbl)

            abg_rows = []
            for label, key_prefix in abg_params:
                r = {"Parameter": label}
                for col_i in range(1, 11):
                    r[f"Col{col_i}"] = st.session_state.get(f"{key_prefix}_{col_i}", "")
                abg_rows.append(r)

            df_abg_init = pd.DataFrame(abg_rows)

            edited_abg_df = st.data_editor(
                df_abg_init,
                column_config=cfg_abg,
                num_rows="fixed",
                **_w_kw(True),
                key=f"mob_editor_abg_{st.session_state.get('draft_restore_version', 0)}"
            )

            for idx, row in edited_abg_df.iterrows():
                p_name = str(row.get("Parameter", "")).strip()
                matching_prefix = next((kp for lbl, kp in abg_params if lbl == p_name), None)
                vals = []
                for col_i in range(1, 11):
                    v = str(row.get(f"Col{col_i}", "")) if row.get(f"Col{col_i}") is not None else ""
                    vals.append(v)
                    if matching_prefix:
                        st.session_state[f"{matching_prefix}_{col_i}"] = v
                if p_name:
                    abg_inputs[p_name] = tuple(vals)
        else:
            st.warning("Pandas is required for spreadsheet view. Reverting to form field view below.")

    if not abg_inputs:
        for label, key_prefix in abg_params:
            st.markdown(f"**{label}**")
            st.caption("Draws #1 to #5:")
            c1, c2, c3, c4, c5 = st.columns(5)
            k1 = f"{key_prefix}_1"
            k2 = f"{key_prefix}_2"
            k3 = f"{key_prefix}_3"
            k4 = f"{key_prefix}_4"
            k5 = f"{key_prefix}_5"
            v1 = c1.text_input(f"{label} Col 1", value=st.session_state.get(k1, ""), key=k1, label_visibility="collapsed", placeholder=abg_time_1)
            v2 = c2.text_input(f"{label} Col 2", value=st.session_state.get(k2, ""), key=k2, label_visibility="collapsed", placeholder=abg_time_2)
            v3 = c3.text_input(f"{label} Col 3", value=st.session_state.get(k3, ""), key=k3, label_visibility="collapsed", placeholder=abg_time_3)
            v4 = c4.text_input(f"{label} Col 4", value=st.session_state.get(k4, ""), key=k4, label_visibility="collapsed", placeholder=abg_time_4)
            v5 = c5.text_input(f"{label} Col 5", value=st.session_state.get(k5, ""), key=k5, label_visibility="collapsed", placeholder=abg_time_5)
            
            st.caption("Draws #6 to #10:")
            c6, c7, c8, c9, c10 = st.columns(5)
            k6 = f"{key_prefix}_6"
            k7 = f"{key_prefix}_7"
            k8 = f"{key_prefix}_8"
            k9 = f"{key_prefix}_9"
            k10 = f"{key_prefix}_10"
            v6 = c6.text_input(f"{label} Col 6", value=st.session_state.get(k6, ""), key=k6, label_visibility="collapsed", placeholder=abg_time_6)
            v7 = c7.text_input(f"{label} Col 7", value=st.session_state.get(k7, ""), key=k7, label_visibility="collapsed", placeholder=abg_time_7)
            v8 = c8.text_input(f"{label} Col 8", value=st.session_state.get(k8, ""), key=k8, label_visibility="collapsed", placeholder=abg_time_8)
            v9 = c9.text_input(f"{label} Col 9", value=st.session_state.get(k9, ""), key=k9, label_visibility="collapsed", placeholder=abg_time_9)
            v10 = c10.text_input(f"{label} Col 10", value=st.session_state.get(k10, ""), key=k10, label_visibility="collapsed", placeholder=abg_time_10)
            
            abg_inputs[label] = (v1, v2, v3, v4, v5, v6, v7, v8, v9, v10)

    st.markdown("---")

    # -------------------------------------------------------------
    # 🧪 SEPARATED TABLE 2: MAIN LABORATORY FLOWSHEET
    # -------------------------------------------------------------
    st.subheader("🧪 Laboratory Investigations Trend Table (Separated Table)")
    st.caption("5 Serial Date Columns: Admission → Ward Day 1 → Ward Day 2 → Ward Day 3 → Predischarge Date")

    lab_params = [
        ("Hb", "g/dL"), ("Hct", "%"), ("Wcc", "x10^9/L"), ("Lymp", "% / count"), ("Plt", "x10^9/L"),
        ("Urea", "mmol/L"), ("Creat", "umol/L"), ("Na", "mmol/L"), ("K", "mmol/L"), ("Cl", "mmol/L"),
        ("Mg", "mmol/L"), ("PO4", "mmol/L"), ("Ca / Alb-Ca", "mmol/L"), ("ALT", "U/L"), ("AST", "U/L"),
        ("Bilirubin", "umol/L"), ("Alk Phos", "U/L"), ("Albumin", "g/L"), ("Coag", "PT/aPTT/INR"),
        ("CRP", "mg/L"), ("Troponin", "ng/L"), ("NT-proBNP", "pg/mL"), ("Lactate", "mmol/L"),
        ("Procalcitonin / D-Dimer", "ng/mL")
    ]
 
            
    lab_inputs = {}
    
    if entry_mode == "📱 Mobile Touch Grid (Scrollable Spreadsheet - Best for Phones)":
        st.caption(
            "Enter serial values across columns for each lab parameter.")
        
        if pd is not None:
            cfg_labs = {
                "Parameter": st.column_config.TextColumn(
                    "Parameter", disabled=True),
                "Unit": st.column_config.TextColumn(
                    "Unit", disabled=True),"Col1": st.column_config.TextColumn(date_adm_str),
            "Col2": st.column_config.TextColumn(date_mid1_str),
            "Col3": st.column_config.TextColumn(date_mid2_str),
            "Col4": st.column_config.TextColumn(date_mid3_str),
                "Col5": st.column_config.TextColumn(date_dis_str)
            }

            lab_rows = []

            for item in lab_params:
                p, u = _get_p_u(item)
                p_key = (
                    p.lower()
                    .replace("/", "_")
                    .replace(" ", "_")
                    .replace("-", "_")
                )

                lab_rows.append({
                    "Parameter": p,
                    "Unit": u,
                    "Col1": st.session_state.get(f"sel_{p_key}_d1", ""),
                    "Col2": st.session_state.get(f"sel_{p_key}_d2", ""),
                    "Col3": st.session_state.get(f"sel_{p_key}_d3", ""),
                    "Col4": st.session_state.get(f"sel_{p_key}_d4", ""),
                    "Col5": st.session_state.get(f"sel_{p_key}_d5", "")
                })

            df_labs_init = pd.DataFrame(lab_rows)

            edited_labs_df = st.data_editor(
                df_labs_init,
                column_config=cfg_labs,
                num_rows="fixed",
                hide_index=True,
                **_w_kw(True),
                key=f"mob_editor_labs_{st.session_state.get('draft_restore_version', 0)}"
            )

            for idx, row in edited_labs_df.iterrows():
                p_name = str(row.get("Parameter", "")).strip()
                p_unit = str(row.get("Unit", "")).strip()
                p_key = (
                    p_name.lower()
                    .replace("/", "_")
                    .replace(" ", "_")
                    .replace("-", "_")
                )
                values = []
                for i in range(1, 6):
                    val = row.get(f"Col{i}", "")
                    val = "" if pd.isna(val) else str(val)
                    
    st.session_state[f"sel_{p_key}_d{i}"] = val
    values.append(val)
    
    if p_name:
        lab_inputs[p_name] = (
            p_name,
            p_unit,
            *values
            )

    else:
        st.warning(
            "Pandas is required for spreadsheet view. "
            "Reverting to form field view below."
        )
            
    if not lab_inputs:
        for item in lab_params:
            p, u = _get_p_u(item)
            p_key = p.lower().replace('/', '_').replace(' ', '_').replace('-', '_')
                
    st.markdown(f"**{p}** ({u})")
    c1, c2, c3, c4, c5 = st.columns(5)
    k1 = f"sel_{p_key}_d1"
    k2 = f"sel_{p_key}_d2"
    k3 = f"sel_{p_key}_d3"
    k4 = f"sel_{p_key}_d4"
    k5 = f"sel_{p_key}_d5"
    v1 = c1.text_input(f"{p} Col 1", value=st.session_state.get(k1, ""), key=k1, label_visibility="collapsed", placeholder=date_adm_str)
    v2 = c2.text_input(f"{p} Col 2", value=st.session_state.get(k2, ""), key=k2, label_visibility="collapsed", placeholder=date_mid1_str)
    v3 = c3.text_input(f"{p} Col 3", value=st.session_state.get(k3, ""), key=k3, label_visibility="collapsed", placeholder=date_mid2_str)
    v4 = c4.text_input(f"{p} Col 4", value=st.session_state.get(k4, ""), key=k4, label_visibility="collapsed", placeholder=date_mid3_str)
    v5 = c5.text_input(f"{p} Col 5", value=st.session_state.get(k5, ""), key=k5, label_visibility="collapsed", placeholder=date_dis_str)
        
    lab_inputs[p] = (p, u, v1, v2, v3, v4, v5)

    st.markdown("---")

    st.markdown("#### 🔬 Other Investigations & Custom Lab Parameters (Other Ix)")

    st.caption(
        "Enter up to 5 custom investigations, "
        "each with 5 serial laboratory results."
    )

    for c_i in range(1, 6):

        c_label_col, c_vals_col = st.columns([1.5, 3.5])

        with c_label_col:

            k_lbl = f"txt_custom_ix_lbl_{c_i}"

            c_ix_lbl = st.text_input(
                f"Other Ix #{c_i} Name & Unit",
                key=k_lbl,
                placeholder="e.g. Serum Amylase (U/L)"
            )

        with c_vals_col:

            c1, c2, c3, c4, c5 = st.columns(5)

            cv1 = c1.text_input(
                f"Custom Ix #{c_i} Col 1",
                key=f"txt_custom_ix_v1_{c_i}",
                label_visibility="collapsed",
                placeholder=date_adm_str
            )

            cv2 = c2.text_input(
                f"Custom Ix #{c_i} Col 2",
                key=f"txt_custom_ix_v2_{c_i}",
                label_visibility="collapsed",
                placeholder=date_mid1_str
            )

            cv3 = c3.text_input(
                f"Custom Ix #{c_i} Col 3",
                key=f"txt_custom_ix_v3_{c_i}",
                label_visibility="collapsed",
                placeholder=date_mid2_str
            )

            cv4 = c4.text_input(
                f"Custom Ix #{c_i} Col 4",
                key=f"txt_custom_ix_v4_{c_i}",
                label_visibility="collapsed",
                placeholder=date_mid3_str
            )

            cv5 = c5.text_input(
                f"Custom Ix #{c_i} Col 5",
                key=f"txt_custom_ix_v5_{c_i}",
                label_visibility="collapsed",
                placeholder=date_dis_str
            )

        p_title = (
            c_ix_lbl.strip()
            if c_ix_lbl.strip()
            else f"Other Ix #{c_i}"
        )

        if c_ix_lbl.strip() or any([cv1, cv2, cv3, cv4, cv5]):

            lab_inputs[p_title] = (
                p_title,
                "Custom",
                cv1,
                cv2,
                cv3,
                cv4,
                cv5
            )

    st.markdown("---")
    st.subheader("🧫 Culture & Sensitivity (C&S) & Antibiotics Trend Table")
    st.caption("Record microbiological culture & sensitivity findings row by row across collection dates:")

    default_specs = [
        "Blood C&S #1", "Blood C&S #2", "Sputum C&S", "Tracheal Aspirate (TA) C&S",
        "BAL C&S", "Urine C&S", "Peri-CVL C&S", "CVL Lumen C&S", "Wound Swab C&S", "Other C&S"
    ]

    cs_table_entries = []
    st.markdown("**Specimen / Test | Collection Date | Organism / Finding | Antibiotics Given / Sensitivity**")

    for i in range(1, 11):
        def_spec = default_specs[i-1] if i <= len(default_specs) else f"Specimen #{i}"
        c_s1, c_s2, c_s3, c_s4 = st.columns([1.5, 1.0, 2.0, 2.0])
        with c_s1:
            spec_val = st.text_input(f"Specimen #{i}", value=st.session_state.get(f"txt_cs_spec_{i}", def_spec), key=f"txt_cs_spec_{i}", label_visibility="collapsed")
        with c_s2:
            date_val = st.text_input(f"Date #{i}", value=st.session_state.get(f"txt_cs_date_{i}", ""), key=f"txt_cs_date_{i}", label_visibility="collapsed", placeholder="e.g. 05/12")
        with c_s3:
            org_val = st.text_input(f"Organism #{i}", value=st.session_state.get(f"txt_cs_org_{i}", ""), key=f"txt_cs_org_{i}", label_visibility="collapsed", placeholder="e.g. Staph aureus / NG")
        with c_s4:
            abx_val = st.text_input(f"Antibiotic #{i}", value=st.session_state.get(f"txt_cs_abx_{i}", ""), key=f"txt_cs_abx_{i}", label_visibility="collapsed", placeholder="e.g. Cloxacillin / Sensitive")

        if date_val.strip() or org_val.strip() or abx_val.strip():
            cs_table_entries.append((spec_val.strip() or f"Specimen #{i}", date_val.strip(), org_val.strip(), abx_val.strip()))
            
with tab5:
    calc_crcl, calc_egfr_ckdepi = _get_patient_renal_function(st.session_state)
    st.header("5. Inpatient Medications & Treatment Administered")
    st.caption("⚡ Select inpatient medications administered. Configure Dose, Frequency, Date Start, and Date Complete to dynamically compile into summary outputs!")

    tab_m1, tab_m2 = st.tabs(["💉 Antibiotic Renal Dosing Calculator", "💊 Inpatient IV, Nebuliser & Oral Medications"])

    with tab_m1:
        st.markdown("### 💉 Interactive Antibiotic Renal Dosing Calculator")
        st.caption("⚡ Calculate live Cockcroft-Gault CrCl and CKD-EPI eGFR on the spot to get recommended antibiotic renal dosing!")

        st.markdown("#### 🧮 Live Patient Renal Function Calculator")
        c_calc1, c_calc2, c_calc3, c_calc4 = st.columns(4)
        with c_calc1:
            calc_age_in = st.number_input("Age (years)", min_value=18, max_value=120, value=int(st.session_state.get("calc_pt_age", 65)), key="num_abx_calc_age")
        with c_calc2:
            calc_gender_in = st.selectbox("Gender", ["Male", "Female"], index=1 if 'f' in str(st.session_state.get('age_sex', '')).lower() or 'female' in str(st.session_state.get('age_sex', '')).lower() else 0, key="sel_abx_calc_gender")
        with c_calc3:
            calc_wt_in = st.number_input("Weight (kg)", min_value=20.0, max_value=250.0, value=float(st.session_state.get("num_pt_weight_kg", 60.0)), step=0.5, key="num_abx_calc_wt")
        with c_calc4:
            live_scr = 0.0
            for k in ['sel_creat_d1', 'sel_creat_d2', 'sel_creat_d3', 'sel_creat_d4', 'sel_creat_d5', 'txt_scr', 'txt_creat']:
                v_raw = str(st.session_state.get(k, '')).strip()
                if v_raw:
                    m_v = re.search(r'(\d+(?:\.\d+)?)', v_raw)
                    if m_v:
                        val_flt = float(m_v.group(1))
                        if val_flt > 0:
                            live_scr = val_flt if val_flt >= 25.0 else round(val_flt * 88.4, 1)
                            break
            calc_scr_in = st.number_input("Serum Creatinine (umol/L)", min_value=0.0, max_value=2000.0, value=float(live_scr), step=5.0, key="num_abx_calc_scr")

        if calc_scr_in > 0:
            is_fem = (calc_gender_in == "Female")
            live_calc_crcl = round(((140 - calc_age_in) * calc_wt_in) / (0.814 * calc_scr_in) * (0.85 if is_fem else 1.0), 1)
            scr_mg = calc_scr_in / 88.4
            kappa = 0.7 if is_fem else 0.9
            alpha = -0.241 if is_fem else -0.302
            g_mult = 1.012 if is_fem else 1.0
            min_s = min(scr_mg / kappa, 1.0)
            max_s = max(scr_mg / kappa, 1.0)
            live_calc_egfr = round(142 * (min_s ** alpha) * (max_s ** -1.200) * (0.9938 ** calc_age_in) * g_mult, 1)
        else:
            live_calc_crcl = calc_crcl
            live_calc_egfr = calc_egfr_ckdepi

        c_m_res1, c_m_res2 = st.columns(2)
        with c_m_res1:
            st.metric("Cockcroft-Gault CrCl", f"{live_calc_crcl} mL/min" if live_calc_crcl is not None else "N/A (Enter Creatinine)")
        with c_m_res2:
            st.metric("2021 CKD-EPI eGFR", f"{live_calc_egfr} mL/min/1.73m²" if live_calc_egfr is not None else "N/A (Enter Creatinine)")

        st.markdown("---")

        c_abx1, c_abx2 = st.columns([1, 1.5])
        with c_abx1:
            sel_abx_drug = st.selectbox("Select Inpatient Antibiotic to Check Renal Dosing", ["IV Tazosin (Piperacillin/Tazobactam)", "IV Augmentin (Co-amoxiclav)", "IV Meropenem", "IV Cefepime", "IV Ceftriaxone (Rocephin)", "IV / Oral Unasyn (Ampicillin/Sulbactam)", "IV Vancomycin", "IV Cefazolin", "IV Ceftazidime (Fortum)", "IV / Oral Ciprofloxacin", "IV / Oral Levofloxacin", "IV Acyclovir"], key="sel_abx_calc_drug")
        with c_abx2:
            abx_info = _get_antibiotic_renal_dosing(sel_abx_drug, live_calc_crcl)
            crcl_disp = f"{live_calc_crcl} mL/min" if live_calc_crcl is not None else "N/A"
            egfr_disp = f"{live_calc_egfr} mL/min/1.73m²" if live_calc_egfr is not None else "N/A"
            if live_calc_crcl is None: 
                st.error(
                    "CrCl unavailable. Renal-dose recommendation withheld. "
                    "Enter valid renal function data.")

            st.info(f"""
            **{sel_abx_drug} Renal Dosing Guide:**
            • **Patient Live CrCl:** {crcl_disp} (CKD-EPI eGFR: {egfr_disp})
            • **Standard Normal Dose:** {abx_info['normal']}
            • **💡 Recommended Dose for CrCl {crcl_disp}:** **{abx_info['rec']}**
            • **Dialysis (HD) Dose:** {abx_info['hd']}
            • **Clinical Notes:** {abx_info['notes']}
            """)
        # ===== ANTIBIOTIC + CULTURE REVIEW CHART =====

        st.markdown("---")
        st.markdown("### 🧫 Antibiotic & Culture Review")
        
        st.markdown("#### Current Antibiotic Renal-Dosing Guide")
        st.write(f"Antibiotic: {sel_abx_drug}")
        st.write(f"CrCl: {crcl_disp}")
        st.write(f"Renal-Dosing Guide: {abx_info['rec']}")
        st.markdown("#### Culture & Sensitivity Results")
        
        culture_rows = []
        for i in range(1, 11):
            specimen = st.session_state.get(f"txt_cs_spec_{i}", "")
            date = st.session_state.get(f"txt_cs_date_{i}", "")
            organism = st.session_state.get(f"txt_cs_org_{i}", "")
            antibiotic = st.session_state.get(f"txt_cs_abx_{i}", "")
            
            if date or organism or antibiotic: 
                culture_rows.append({"Specimen": specimen, "Date": date,
                    "Organism": organism, "Antibiotic / Sensitivity": antibiotic})
                    
        if culture_rows:
            st.dataframe(culture_rows, use_container_width=True, hide_index=True)
        else: 
            st.info("No culture results recorded.")
        

    with tab_m2:

        st.subheader("💊 Pre-Admission / Home Medications Reconciliation")

        st.caption(
            "Record original home medications, ward dose adjustments, "
            "withheld medications and proposed discharge changes."
        )

        home_meds_list = []
        continued_home_meds = []
        withheld_home_meds = []

        kiv_discharge_meds = []
        outpatient_review_meds = []
        discontinued_home_meds = []

        hm_statuses = [
            "Currently continued in ward",
            "Withheld, KIV restart on discharge",
            "Withheld, review later outpt",
            "Discontinued"
        ]

        hm_dose_actions = [
            "Maintain same dose",
            "Increase dose in ward",
            "Reduce dose in ward"
        ]

        # ==========================================
        # REUSABLE HOME MEDICATION FUNCTION
        # ==========================================

        def render_home_med(
            label,
            prefix,
            chk_key,
            dose_key,
            stat_key,
            reason_key,
            dose_options,
            freq_key=None,
            freq_options=None
        ):

            selected = st.checkbox(
                label,
                key=chk_key
            )

            if not selected:
                return

            c_d, c_s = st.columns([2, 1])

            home_dose = c_d.selectbox(
                "Original Home Dose",
                dose_options,
                key=dose_key
            )

            if freq_key and freq_options:
                home_freq = c_d.selectbox(
                    "Original Home Frequency",
                    freq_options,
                    key=freq_key
                )
                home_regimen = f"{home_dose} {home_freq}"
            else:
                home_regimen = home_dose

            status = c_s.selectbox(
                "Action / Status",
                hm_statuses,
                index=None,
                placeholder="Select status",
                key=stat_key
            )

            reason = st.text_input(
                "Reason for Status Change / Notes",
                key=reason_key,
                placeholder="Clinical reason / dose adjustment"
            )

            original_med = f"{prefix} {home_regimen}"

            # ======================================
            # A. CURRENTLY CONTINUED IN WARD
            # ======================================

            if status == "Currently continued in ward":

                action = st.selectbox(
                    "Ward Dose Adjustment",
                    hm_dose_actions,
                    key=f"{chk_key}_ward_action"
                )

                if action == "Maintain same dose":

                    ward_dose = home_regimen

                else:

                    ward_dose = st.text_input(
                        "New Ward Dose & Frequency",
                        key=f"{chk_key}_ward_dose",
                        placeholder="Enter actual prescribed ward dose"
                    ).strip()

                if ward_dose:

                    ward_med = f"{prefix} {ward_dose}"

                    st.info(
                        f"Current Ward Medication: {ward_med}"
                    )

                    continued_home_meds.append(
                        (
                            ward_med,
                            status,
                            reason
                        )
                    )

                else:
                    st.warning(
                        "Enter the actual ward dose and frequency."
                    )

            # ======================================
            # B. KIV RESTART ON DISCHARGE
            # ======================================

            elif status == "Withheld, KIV restart on discharge":

                st.warning(
                    "Currently withheld. "
                    "Discharge restart requires prescriber review."
                )

                discharge_dose = st.text_input(
                    "Proposed Discharge Dose & Frequency",
                    key=f"{chk_key}_discharge_dose",
                    placeholder="May differ from original home dose"
                )

                approved = st.checkbox(
                    "Restart approved by prescriber",
                    key=f"{chk_key}_restart_approved"
                )

                withheld_home_meds.append(
                    (original_med, status, reason)
                )

                kiv_discharge_meds.append(
                    (
                        original_med,
                        discharge_dose,
                        approved,
                        reason
                    )
                )

                if approved and not discharge_dose.strip():
                    st.error(
                        "Enter and verify the discharge regimen "
                        "before preparing a prescription."
                    )

            # ======================================
            # C. WITHHELD - OUTPATIENT REVIEW
            # ======================================

            elif status == "Withheld, review later outpt":

                withheld_home_meds.append(
                    (original_med, status, reason)
                )

                outpatient_review_meds.append(
                    (original_med, reason)
                )

                st.info(
                    "Medication withheld pending outpatient review."
                )

            # ======================================
            # D. DISCONTINUED
            # ======================================

            elif status == "Discontinued":

                withheld_home_meds.append(
                    (original_med, status, reason)
                )

                discontinued_home_meds.append(
                    (original_med, reason)
                )

                st.info("Medication discontinued.")

            # ======================================
            # ORIGINAL HOME MEDICATION HISTORY
            # ======================================

            if status:

                entry = f"• {original_med} — [{status}]"

                if reason:
                    entry += f" (Reason: {reason})"

                home_meds_list.append(entry)

            else:
                st.warning("Select a medication status.")

            st.markdown("---")


        # ==========================================
        # MEDICATION SELECTION
        # ==========================================

        col_hm1, col_hm2 = st.columns(2)

        with col_hm1:

            # 1. Perindopril
            render_home_med(
                "Perindopril",
                "Perindopril",
                "chk_hm_perin",
                "sel_hm_perin_dose",
                "sel_hm_perin_stat",
                "txt_hm_perin_reason",
                ["4 mg OD", "2 mg OD", "6 mg OD", "8 mg OD"]
            )

            # 2. Entresto
            render_home_med(
                "Entresto (Sacubitril / Valsartan)",
                "Entresto (Sacubitril/Valsartan)",
                "chk_hm_entresto",
                "sel_hm_entresto_dose",
                "sel_hm_entresto_stat",
                "txt_hm_entresto_reason",
                [
                    "50 mg BD",
                    "25 mg BD",
                    "100 mg BD",
                    "150 mg BD",
                    "200 mg BD"
                ]
            )

            # 3. Empagliflozin
            render_home_med(
                "Empagliflozin",
                "Empagliflozin",
                "chk_hm_empa",
                "sel_hm_empa_dose",
                "sel_hm_empa_stat",
                "txt_hm_empa_reason",
                ["10 mg OD", "12.5 mg OD", "25 mg OD"]
            )

            # 4. Dapagliflozin
            render_home_med(
                "Dapagliflozin",
                "Dapagliflozin",
                "chk_hm_dapa",
                "sel_hm_dapa_dose",
                "sel_hm_dapa_stat",
                "txt_hm_dapa_reason",
                ["10 mg OD"]
            )

            # 5. Atorvastatin
            render_home_med(
                "Atorvastatin",
                "Atorvastatin",
                "chk_hm_atorva",
                "sel_hm_atorva_dose",
                "sel_hm_atorva_stat",
                "txt_hm_atorva_reason",
                [
                    "40 mg OD",
                    "10 mg OD",
                    "20 mg OD",
                    "80 mg OD"
                ]
            )

            # 6. Metformin
            render_home_med(
                "Metformin",
                "Metformin",
                "chk_hm_metformin",
                "sel_hm_metformin_dose",
                "sel_hm_metformin_stat",
                "txt_hm_metformin_reason",
                [
                    "500 mg BD",
                    "1 g BD",
                    "500 mg TDS",
                    "850 mg BD",
                    "1 g TDS",
                    "500 mg OD",
                    "1 g OD"
                ]
            )

            # 7. Gliclazide MR
            render_home_med(
                "Gliclazide MR",
                "Gliclazide MR",
                "chk_hm_glic_mr",
                "sel_hm_glic_mr_dose",
                "sel_hm_glic_mr_stat",
                "txt_hm_glic_mr_reason",
                [
                    "30 mg OD",
                    "60 mg OD",
                    "90 mg OD",
                    "120 mg OD"
                ]
            )

        with col_hm2:

            # 8. Gliclazide Standard
            render_home_med(
                "Gliclazide (Standard)",
                "Gliclazide",
                "chk_hm_glic_std",
                "sel_hm_glic_std_dose",
                "sel_hm_glic_std_stat",
                "txt_hm_glic_std_reason",
                ["40 mg", "80 mg", "120 mg", "160 mg"],
                "sel_hm_glic_std_freq",
                ["OD", "BD"]
            )

            # 9. Glyprin
            render_home_med(
                "Glyprin (Aspirin)",
                "Glyprin (Aspirin)",
                "chk_hm_glyprin",
                "sel_hm_glyprin_dose",
                "sel_hm_glyprin_stat",
                "txt_hm_glyprin_reason",
                ["100 mg OD"]
            )

            # 10. Spironolactone
            render_home_med(
                "Spironolactone",
                "Spironolactone",
                "chk_hm_spiro",
                "sel_hm_spiro_dose",
                "sel_hm_spiro_stat",
                "txt_hm_spiro_reason",
                [
                    "25 mg",
                    "12.5 mg",
                    "37.5 mg",
                    "50 mg",
                    "75 mg",
                    "100 mg"
                ],
                "sel_hm_spiro_freq",
                ["OD", "BD"]
            )

            # 11. Frusemide
            render_home_med(
                "Frusemide",
                "Frusemide",
                "chk_hm_fruse",
                "sel_hm_fruse_dose",
                "sel_hm_fruse_stat",
                "txt_hm_fruse_reason",
                ["40 mg", "20 mg", "60 mg", "80 mg"],
                "sel_hm_fruse_freq",
                ["OD", "BD", "TDS", "QID"]
            )

            # 12. Amlodipine
            render_home_med(
                "Amlodipine",
                "Amlodipine",
                "chk_hm_amlo",
                "sel_hm_amlo_dose",
                "sel_hm_amlo_stat",
                "txt_hm_amlo_reason",
                ["10 mg OD", "5 mg OD"]
            )

            # 13. Felodipine
            render_home_med(
                "Felodipine",
                "Felodipine",
                "chk_hm_felodipine",
                "sel_hm_felod_dose",
                "sel_hm_felod_stat",
                "txt_hm_felod_reason",
                ["5 mg", "10 mg"],
                "sel_hm_felod_freq",
                ["OD", "BD"]
            )

            # 14. Bisoprolol
            render_home_med(
                "Bisoprolol",
                "Bisoprolol",
                "chk_hm_biso",
                "sel_hm_biso_dose",
                "sel_hm_biso_stat",
                "txt_hm_biso_reason",
                [
                    "2.5 mg OD",
                    "1.25 mg OD",
                    "3.75 mg OD",
                    "5 mg OD",
                    "7.5 mg OD",
                    "10 mg OD"
                ]
            )


        # ==========================================
        # 15. SUBCUTANEOUS INSULIN
        # ==========================================

        st.markdown("#### Subcutaneous Insulin")

        chk_hm_ins = st.checkbox(
            "Subcutaneous Insulin",
            key="chk_hm_ins"
        )

        if chk_hm_ins:

            insulin_types = [
                "SC Actrapid",
                "SC NovoRapid",
                "SC Insulatard",
                "SC Mixtard",
                "SC Glargine / Lantus",
                "SC Humalog",
                "SC Levemir"
            ]

            insulin_freq = [
                "TDS", "BD", "ON", "OD", "QID"
            ]

            st.caption("Original Home Insulin Regimen")

            c1, c2, c3 = st.columns([1.5, 1, 1])

            ins_t1 = c1.selectbox(
                "Insulin Type #1",
                insulin_types,
                key="sel_hm_ins_t1"
            )

            ins_d1 = c2.text_input(
                "Dose #1",
                key="txt_hm_ins_d1",
                placeholder="e.g. 8 units"
            )

            ins_f1 = c3.selectbox(
                "Frequency #1",
                insulin_freq,
                key="sel_hm_ins_f1"
            )

            c1, c2, c3 = st.columns([1.5, 1, 1])

            ins_t2 = c1.selectbox(
                "Insulin Type #2 (Optional)",
                ["None"] + insulin_types,
                key="sel_hm_ins_t2"
            )

            ins_d2 = c2.text_input(
                "Dose #2",
                key="txt_hm_ins_d2"
            )

            ins_f2 = c3.selectbox(
                "Frequency #2",
                insulin_freq,
                key="sel_hm_ins_f2"
            )

            ins_status = st.selectbox(
                "Insulin Medication Status",
                hm_statuses,
                index=None,
                placeholder="Select status",
                key="sel_hm_ins_stat"
            )

            ins_reason = st.text_input(
                "Reason for Insulin Status Change",
                key="txt_hm_ins_reason"
            )

            insulin_parts = []

            if ins_d1.strip():
                insulin_parts.append(
                    f"{ins_t1} {ins_d1.strip()} {ins_f1}"
                )

            if ins_t2 != "None" and ins_d2.strip():
                insulin_parts.append(
                    f"{ins_t2} {ins_d2.strip()} {ins_f2}"
                )

            original_insulin = (
                " + ".join(insulin_parts)
                if insulin_parts
                else ""
            )

            if not original_insulin:
                st.warning("Enter the original insulin regimen.")

            if ins_status and original_insulin:

                home_meds_list.append(
                    f"• {original_insulin} — [{ins_status}]"
                )

            if ins_status == "Currently continued in ward":

                ins_action = st.selectbox(
                    "Ward Insulin Dose Adjustment",
                    hm_dose_actions,
                    key="chk_hm_ins_ward_action"
                )

                if ins_action == "Maintain same dose":
                    ward_insulin = original_insulin
                else:
                    ward_insulin = st.text_area(
                        "Actual Ward Insulin Regimen",
                        key="chk_hm_ins_ward_dose",
                        placeholder="Enter full insulin type, dose and timing"
                    ).strip()

                if ward_insulin:
                    continued_home_meds.append(
                        (
                            ward_insulin,
                            ins_status,
                            ins_reason
                        )
                    )

                    st.info(
                        f"Current Ward Insulin: {ward_insulin}"
                    )
                else:
                    st.warning("Ward insulin regimen not recorded.")

            elif ins_status == "Withheld, KIV restart on discharge":

                discharge_insulin = st.text_area(
                    "Proposed Discharge Insulin Regimen",
                    key="chk_hm_ins_discharge_dose"
                )

                approved_insulin = st.checkbox(
                    "Insulin restart approved by prescriber",
                    key="chk_hm_ins_restart_approved"
                )

                withheld_home_meds.append(
                    (original_insulin, ins_status, ins_reason)
                )

                kiv_discharge_meds.append(
                    (
                        original_insulin,
                        discharge_insulin,
                        approved_insulin,
                        ins_reason
                    )
                )

            elif ins_status in [
                "Withheld, review later outpt",
                "Discontinued"
            ]:

                withheld_home_meds.append(
                    (original_insulin, ins_status, ins_reason)
                )

                if ins_status == "Discontinued":
                    discontinued_home_meds.append(
                        (original_insulin, ins_reason)
                    )
                else:
                    outpatient_review_meds.append(
                        (original_insulin, ins_reason)
                    )


        # ==========================================
        # 16. OTHER HOME MEDICATIONS
        # ==========================================

        st.markdown("#### Other Pre-Admission Medications")

        chk_hm_custom = st.checkbox(
            "Other Pre-Admission Home Medications",
            key="chk_hm_custom"
        )

        if chk_hm_custom:

            custom_name = st.text_input(
                "Original Medication & Dose Details",
                key="txt_hm_custom_name",
                placeholder="e.g. Symbicort 160/4.5 2 puffs BD"
            )

            custom_status = st.selectbox(
                "Action / Status",
                hm_statuses,
                index=None,
                placeholder="Select status",
                key="sel_hm_custom_stat"
            )

            custom_reason = st.text_input(
                "Reason for Status Change",
                key="txt_hm_custom_reason"
            )

            if custom_name.strip() and custom_status:

                home_meds_list.append(
                    f"• {custom_name} — [{custom_status}]"
                )

                if custom_status == "Currently continued in ward":

                    custom_action = st.selectbox(
                        "Ward Dose Adjustment",
                        hm_dose_actions,
                        key="chk_hm_custom_ward_action"
                    )

                    if custom_action == "Maintain same dose":
                        custom_ward = custom_name
                    else:
                        custom_ward = st.text_input(
                            "Actual Ward Medication & Dose",
                            key="chk_hm_custom_ward_dose"
                        )

                    if custom_ward.strip():
                        continued_home_meds.append(
                            (
                                custom_ward,
                                custom_status,
                                custom_reason
                            )
                        )

                else:
                    withheld_home_meds.append(
                        (
                            custom_name,
                            custom_status,
                            custom_reason
                        )
                    )

                    if custom_status == "Withheld, KIV restart on discharge":

                        custom_discharge = st.text_input(
                            "Proposed Discharge Medication & Dose",
                            key="chk_hm_custom_discharge_dose"
                        )

                        custom_approved = st.checkbox(
                            "Restart approved by prescriber",
                            key="chk_hm_custom_restart_approved"
                        )

                        kiv_discharge_meds.append(
                            (
                                custom_name,
                                custom_discharge,
                                custom_approved,
                                custom_reason
                            )
                        )

                    elif custom_status == "Withheld, review later outpt":
                        outpatient_review_meds.append(
                            (custom_name, custom_reason)
                        )

                    elif custom_status == "Discontinued":
                        discontinued_home_meds.append(
                            (custom_name, custom_reason)
                        )


        # ==========================================
        # LIVE MEDICATION RECONCILIATION PREVIEW
        # ==========================================

        if home_meds_list:

            with st.expander(
                "📋 Live Pre-Admission Medications Reconciliation Preview",
                expanded=True
            ):

                st.markdown("**Original Home Medications:**")

                for item in home_meds_list:
                    st.markdown(item)

                st.markdown("---")

                st.markdown(
                    "**Current Ward Medications:**"
                )

                if continued_home_meds:

                    for name, status, reason in continued_home_meds:

                        st.markdown(
                            f"• {name} [{status}]"
                        )

                else:
                    st.caption("No continued ward medications recorded.")

                st.markdown("---")

                st.markdown("**KIV Restart on Discharge:**")

                for name, proposed, approved, reason in kiv_discharge_meds:

                    approval_text = (
                        "Approved for prescription review"
                        if approved and str(proposed).strip()
                        else "Pending prescription decision"
                    )

                    st.markdown(
                        f"• {name}: "
                        f"Proposed discharge regimen: "
                        f"{proposed or 'Not recorded'} "
                        f"[{approval_text}]"
                    )

                st.markdown("---")

                st.markdown("**Withheld for Outpatient Review:**")

                for name, reason in outpatient_review_meds:
                    st.markdown(
                        f"• {name}"
                    )

                st.markdown("**Discontinued:**")

                for name, reason in discontinued_home_meds:
                    st.markdown(
                        f"• {name}"
                    )

        # Store reconciliation data separately from widget keys
        st.session_state["home_med_reconciliation"] = {
            "home_meds_list": home_meds_list.copy(),
            "continued_home_meds": continued_home_meds.copy(),
            "withheld_home_meds": withheld_home_meds.copy(),
            "kiv_discharge_meds": kiv_discharge_meds.copy(),
            "outpatient_review_meds": outpatient_review_meds.copy(),
            "discontinued_home_meds": discontinued_home_meds.copy()
        }

        st.markdown("---")

        
        inmed_list = []
        
        st.markdown("#### 💉 Inpatient IV & Injectable Medications")
        ci_1, ci_2 = st.columns(2)
        
        with ci_1:
            # 1. IV Unasyn
            chk_unasyn = st.checkbox("IV Unasyn (Ampicillin/Sulbactam)", key="chk_in_unasyn")
            if chk_unasyn:
                c_d, c_f = st.columns(2)
                u_dose = c_d.selectbox("Dose", ["1.5g", "3g", "4.5g"], key="sel_in_unasyn_d")
                u_freq = c_f.selectbox("Freq", ["OD", "BD", "TDS", "QID", "4 hrly"], key="sel_in_unasyn_f")
                inmed_list.append(f"• IV Unasyn {u_dose} {u_freq}")

            # 2. IV Augmentin
            chk_aug = st.checkbox("IV Augmentin (Co-amoxiclav)", key="chk_in_aug")
            if chk_aug:
                c_d, c_f = st.columns(2)
                aug_dose = c_d.selectbox("Dose", ["1.2g", "600mg"], key="sel_in_aug_d")
                aug_freq = c_f.selectbox("Freq", ["BD", "TDS", "QID"], key="sel_in_aug_f")
                inmed_list.append(f"• IV Augmentin {aug_dose} {aug_freq}")

            # 3. IV Cloxacillin
            chk_cloxa_iv = st.checkbox("IV Cloxacillin", key="chk_in_cloxa_iv")
            if chk_cloxa_iv:
                c_d, c_f = st.columns(2)
                cloxa_iv_dose = c_d.selectbox("Dose", ["1 g", "2 g", "500 mg"], key="sel_in_cloxa_iv_d")
                cloxa_iv_freq = c_f.selectbox("Freq", ["QID", "TDS", "BD", "4 hrly"], key="sel_in_cloxa_iv_f")
                inmed_list.append(f"• IV Cloxacillin {cloxa_iv_dose} {cloxa_iv_freq}")

            # 4. IV Cefazolin
            chk_cefaz_iv = st.checkbox("IV Cefazolin", key="chk_in_cefaz_iv")
            if chk_cefaz_iv:
                c_d, c_f = st.columns(2)
                cefaz_iv_dose = c_d.selectbox("Dose", ["1 g", "2 g", "500 mg"], key="sel_in_cefaz_iv_d")
                cefaz_iv_freq = c_f.selectbox("Freq", ["TDS", "BD", "OD"], key="sel_in_cefaz_iv_f")
                inmed_list.append(f"• IV Cefazolin {cefaz_iv_dose} {cefaz_iv_freq}")

            # 5. IV Meropenem
            chk_mero = st.checkbox("IV Meropenem", key="chk_in_mero")
            if chk_mero:
                c_d, c_f = st.columns(2)
                mero_dose = c_d.selectbox("Dose", ["1g", "500 mg", "2g"], key="sel_in_mero_d")
                mero_freq = c_f.selectbox("Freq", ["TDS", "BD", "OD"], key="sel_in_mero_f")
                inmed_list.append(f"• IV Meropenem {mero_dose} {mero_freq}")

            # 6. IV Tazosin
            chk_tazo = st.checkbox("IV Tazosin (Piperacillin/Tazobactam)", key="chk_in_tazo")
            if chk_tazo:
                c_d, c_f = st.columns(2)
                tazo_dose = c_d.selectbox("Dose", ["4.5g", "3.375g", "2.25g"], key="sel_in_tazo_d")
                tazo_freq = c_f.selectbox("Freq", ["TDS", "QID", "BD"], key="sel_in_tazo_f")
                inmed_list.append(f"• IV Tazosin {tazo_dose} {tazo_freq}")

            # 7. IV Cefepime
            chk_cefep = st.checkbox("IV Cefepime", key="chk_in_cefep")
            if chk_cefep:
                c_d, c_f = st.columns(2)
                cefep_dose = c_d.selectbox("Dose", ["2g", "1g"], key="sel_in_cefep_d")
                cefep_freq = c_f.selectbox("Freq", ["TDS", "BD", "OD"], key="sel_in_cefep_f")
                inmed_list.append(f"• IV Cefepime {cefep_dose} {cefep_freq}")

            # 8. IV Isoket Infusion
            chk_isoket = st.checkbox("IV Isoket Infusion (Glyceryl Trinitrate / Isosorbide Dinitrate)", key="chk_in_isoket")
            if chk_isoket:
                isoket_rate = st.selectbox("Infusion Rate Range", ["2 mg/hr", "5 mg/hr", "10 mg/hr", "15 mg/hr", "20 mg/hr (Max)"], key="sel_in_isoket_rate")
                inmed_list.append(f"• IV Isoket Infusion at {isoket_rate}")

            # 9. IV Labetalol
            chk_labetalol = st.checkbox("IV Labetalol", key="chk_in_labetalol")
            if chk_labetalol:
                labetalol_d = st.selectbox("Dosing", ["20mg STAT", "50mg STAT", "20-80mg IV bolus", "2 mg/min infusion", "5 mg/min infusion"], key="sel_in_labetalol_d")
                inmed_list.append(f"• IV Labetalol {labetalol_d}")

        with ci_2:
            # 10. IV Ceftriaxone
            chk_ceftri = st.checkbox("IV Ceftriaxone (Rocephin)", key="chk_in_ceftri")
            if chk_ceftri:
                c_d, c_f = st.columns(2)
                ceftri_dose = c_d.selectbox("Dose", ["1g", "2g"], key="sel_in_ceftri_d")
                ceftri_freq = c_f.selectbox("Freq", ["OD", "BD"], key="sel_in_ceftri_f")
                inmed_list.append(f"• IV Ceftriaxone {ceftri_dose} {ceftri_freq}")

            # 11. IV Ceftazidime (Fortum)
            chk_fortum = st.checkbox("IV Ceftazidime (Fortum)", key="chk_in_fortum")
            if chk_fortum:
                c_d, c_f = st.columns(2)
                fortum_dose = c_d.selectbox("Dose", ["1g", "2g", "500mg"], key="sel_in_fortum_d")
                fortum_freq = c_f.selectbox("Freq", ["TDS", "BD", "OD"], key="sel_in_fortum_f")
                inmed_list.append(f"• IV Ceftazidime {fortum_dose} {fortum_freq}")

            # 12. IV Hydrocortisone
            chk_hcort = st.checkbox("IV Hydrocortisone", key="chk_in_hcort")
            if chk_hcort:
                c_d, c_f = st.columns(2)
                hcort_dose = c_d.selectbox("Dose", ["100mg", "50mg", "200mg"], key="sel_in_hcort_d")
                hcort_freq = c_f.selectbox("Freq", ["TDS", "QID", "BD", "STAT"], key="sel_in_hcort_f")
                inmed_list.append(f"• IV Hydrocortisone {hcort_dose} {hcort_freq}")

            # 13. IV Dexamethasone
            chk_dexain = st.checkbox("IV Dexamethasone", key="chk_in_dexain")
            if chk_dexain:
                c_d, c_f = st.columns(2)
                dexain_dose = c_d.selectbox("Dose", ["6mg", "8mg", "4mg"], key="sel_in_dexain_d")
                dexain_freq = c_f.selectbox("Freq", ["OD", "BD"], key="sel_in_dexain_f")
                inmed_list.append(f"• IV Dexamethasone {dexain_dose} {dexain_freq}")

            # 14. IV Pantoprazole
            chk_panto = st.checkbox("IV Pantoprazole", key="chk_in_panto")
            if chk_panto:
                c_d, c_f = st.columns(2)
                panto_dose = c_d.selectbox("Dose", ["40mg", "80mg STAT"], key="sel_in_panto_d")
                panto_freq = c_f.selectbox("Freq", ["OD", "BD", "Infusion 8mg/hr"], key="sel_in_panto_f")
                inmed_list.append(f"• IV Pantoprazole {panto_dose} {panto_freq}")

            # 15. Nebulisers
            chk_salb = st.checkbox("Neb Salbutamol 2.5mg", key="chk_in_salb")
            if chk_salb:
                salb_freq = st.selectbox("Salbutamol Freq", ["QID", "4 hrly", "2 hrly", "STAT"], key="sel_in_salb_f")
                inmed_list.append(f"• Neb Salbutamol {salb_freq}")

            chk_comb_neb = st.checkbox("Neb Combivent (Ipraprom)", key="chk_in_comb_neb")
            if chk_comb_neb:
                comb_freq = st.selectbox("Combivent Freq", ["QID", "4 hrly", "TDS", "BD", "STAT"], key="sel_in_comb_f")
                inmed_list.append(f"• Neb Combivent {comb_freq}")

            chk_gtn_neb = st.checkbox("Neb GTN 5mg PRN", key="chk_in_gtn_neb")
            if chk_gtn_neb:
                inmed_list.append("• Neb GTN 5mg PRN")

            chk_pulm = st.checkbox("Neb Pulmicort (Budesonide)", key="chk_in_pulm")
            if chk_pulm:
                pulm_dose = st.selectbox("Pulmicort Dose", ["0.5mg BD", "0.5mg OD", "1mg BD", "2mg BD", "3mg BD"], key="sel_in_pulm_d")
                inmed_list.append(f"• Neb Pulmicort {pulm_dose}")

            chk_acyclo = st.checkbox("IV Acyclovir", key="chk_in_acyclo")
            if chk_acyclo:
                c_d, c_f = st.columns(2)
                acyclo_dose = c_d.selectbox("Dose", ["500mg", "250mg", "10 mg/kg"], key="sel_in_acyclo_d")
                acyclo_freq = c_f.selectbox("Freq", ["TDS", "BD", "OD"], key="sel_in_acyclo_f")
                inmed_list.append(f"• IV Acyclovir {acyclo_dose} {acyclo_freq}")

            # 19. IVI Salbutamol
            chk_salb_iv = st.checkbox("IVI Salbutamol (IV Salbutamol Infusion / STAT)", key="chk_in_salb_iv")
            if chk_salb_iv:
                c_d = st.selectbox("Infusion Dose / Rate", ["5 mcg/min", "10 mcg/min", "250 mcg STAT over 10 min", "500 mcg STAT"], key="sel_in_salb_iv_d")
                inmed_list.append(f"• IVI Salbutamol {c_d}")

            # 20. MDI Salbutamol
            chk_salb_mdi = st.checkbox("MDI Salbutamol 100mcg", key="chk_in_salb_mdi")
            if chk_salb_mdi:
                c_f = st.selectbox("Freq", ["2 puffs PRN", "2 puffs QID", "2 puffs TDS"], key="sel_in_salb_mdi_f")
                inmed_list.append(f"• MDI Salbutamol {c_f}")

            # 21. MDI Berodual
            chk_berodual = st.checkbox("MDI Berodual (Fenoterol / Ipratropium)", key="chk_in_berodual")
            if chk_berodual:
                c_f = st.selectbox("Freq", ["2 puffs PRN", "2 puffs QID", "2 puffs TDS"], key="sel_in_berodual_f")
                inmed_list.append(f"• MDI Berodual {c_f}")

            # 22. Respimat Spiriva
            chk_spiriva = st.checkbox("Respimat Spiriva (Tiotropium 2.5mcg)", key="chk_in_spiriva")
            if chk_spiriva:
                c_f = st.selectbox("Freq", ["2 puffs OD"], key="sel_in_spiriva_f")
                inmed_list.append(f"• Respimat Spiriva {c_f}")

            # 23. Spiolto Respimat
            chk_spiolto = st.checkbox("Spiolto Respimat (Tiotropium / Olodaterol)", key="chk_in_spiolto")
            if chk_spiolto:
                c_f = st.selectbox("Freq", ["2 puffs OD"], key="sel_in_spiolto_f")
                inmed_list.append(f"• Spiolto Respimat {c_f}")

        st.markdown("---")
        st.markdown("#### 💊 Inpatient Oral Medications Administered")
        co_1, co_2 = st.columns(2)
        with co_1:
            # 1. Oral Isordil
            chk_o_isordil = st.checkbox("Oral Isordil (Isosorbide Dinitrate) 10mg", key="chk_in_o_isordil")
            if chk_o_isordil:
                o_isordil_f = st.selectbox("Freq", ["TDS", "BD", "OD"], key="sel_in_o_isordil_f")
                inmed_list.append(f"• Oral Isordil 10mg {o_isordil_f}")

            # Plavix & Brilinta
            chk_in_o_plavix = st.checkbox("Oral Plavix (Clopidogrel) 75mg", key="chk_in_o_plavix")
            if chk_in_o_plavix:
                inmed_list.append("• Oral Plavix 75mg OD")

            chk_in_o_brilinta = st.checkbox("Oral Brilinta (Ticagrelor)", key="chk_in_o_brilinta")
            if chk_in_o_brilinta:
                b_d = st.selectbox("Brilinta Dose", ["90mg BD", "60mg BD"], key="sel_in_o_bril_d")
                inmed_list.append(f"• Oral Brilinta {b_d}")

            # 2. Oral Imdur
            chk_o_imdur = st.checkbox("Oral Imdur (Isosorbide Mononitrate)", key="chk_in_o_imdur")
            if chk_o_imdur:
                o_imdur_d = st.selectbox("Dose", ["60mg", "30mg", "90mg", "120mg"], key="sel_in_o_imdur_d")
                inmed_list.append(f"• Oral Imdur {o_imdur_d} OD")

            # 3. Oral Vastarel
            chk_o_vastarel = st.checkbox("Oral Vastarel (Trimetazidine) 20mg", key="chk_in_o_vastarel")
            if chk_o_vastarel:
                inmed_list.append("• Oral Vastarel 20mg TDS")

            # 4. Oral Vildagliptin
            chk_o_vildag = st.checkbox("Oral Vildagliptin 50mg", key="chk_in_o_vildag")
            if chk_o_vildag:
                o_vildag_f = st.selectbox("Freq", ["BD", "OD"], key="sel_in_o_vildag_f")
                inmed_list.append(f"• Oral Vildagliptin 50mg {o_vildag_f}")

            # 5. Oral Augmentin
            chk_o_aug = st.checkbox("Oral Augmentin (Co-amoxiclav)", key="chk_in_o_aug")
            if chk_o_aug:
                o_aug_d = st.selectbox("Dose", ["625mg", "1g", "375mg"], key="sel_in_o_aug_d")
                o_aug_f = st.selectbox("Freq", ["TDS", "BD"], key="sel_in_o_aug_f")
                inmed_list.append(f"• Oral Augmentin {o_aug_d} {o_aug_f}")

            # 6. Oral Unasyn
            chk_o_unasyn = st.checkbox("Oral Unasyn (Sultamicillin)", key="chk_in_o_unasyn")
            if chk_o_unasyn:
                o_unasyn_d = st.selectbox("Dose", ["375mg", "750mg"], key="sel_in_o_unasyn_d")
                o_unasyn_f = st.selectbox("Freq", ["BD", "TDS"], key="sel_in_o_unasyn_f")
                inmed_list.append(f"• Oral Unasyn {o_unasyn_d} {o_unasyn_f}")

        with co_2:
            # 7. Oral Clindamycin
            chk_o_clinda = st.checkbox("Oral Clindamycin", key="chk_in_o_clinda")
            if chk_o_clinda:
                o_clinda_d = st.selectbox("Dose", ["300mg", "150mg", "450mg"], key="sel_in_o_clinda_d")
                o_clinda_f = st.selectbox("Freq", ["TDS", "QID", "BD"], key="sel_in_o_clinda_f")
                inmed_list.append(f"• Oral Clindamycin {o_clinda_d} {o_clinda_f}")

            # 8. Oral Cloxacillin
            chk_o_cloxa = st.checkbox("Oral Cloxacillin", key="chk_in_o_cloxa")
            if chk_o_cloxa:
                o_cloxa_d = st.selectbox("Dose", ["500mg", "250mg", "1g"], key="sel_in_o_cloxa_d")
                o_cloxa_f = st.selectbox("Freq", ["QID", "TDS"], key="sel_in_o_cloxa_f")
                inmed_list.append(f"• Oral Cloxacillin {o_cloxa_d} {o_cloxa_f}")

            # 9. Oral Ciprofloxacin
            chk_o_cipro = st.checkbox("Oral Ciprofloxacin", key="chk_in_o_cipro")
            if chk_o_cipro:
                o_cipro_d = st.selectbox("Dose", ["500mg", "250mg", "750mg"], key="sel_in_o_cipro_d")
                o_cipro_f = st.selectbox("Freq", ["BD", "OD"], key="sel_in_o_cipro_f")
                inmed_list.append(f"• Oral Ciprofloxacin {o_cipro_d} {o_cipro_f}")

            # 10. Oral Prednisolone
            chk_o_pred = st.checkbox("Oral Prednisolone", key="chk_in_o_pred")
            if chk_o_pred:
                o_pred_d = st.selectbox("Dose", ["30mg", "40mg", "20mg", "10mg", "5mg"], key="sel_in_o_pred_d")
                o_pred_f = st.selectbox("Freq", ["OD"], key="sel_in_o_pred_f")
                inmed_list.append(f"• Oral Prednisolone {o_pred_d} {o_pred_f}")

        txt_inmed_custom = st.text_area("Other Inpatient Medications / Infusions Administered", value="", key="txt_inmed_custom", placeholder="e.g. IV Magnesium Sulfate 2g STAT, IV Potassium Chloride 40 mmol infusion, VRIII Insulin")
# ==========================================
# INDEPENDENT WARD REVIEW CLINICAL STORAGE
# ==========================================

WARD_REVIEW_FIELDS = [
    "txt_first_attending_mo",
    "txt_examination",
    "sel_cardiac_monitor",
    "txt_cardiac_monitor_remarks",
    "sel_pt_color",
    "mult_resp_pattern",
    "sel_pulse_vol",
    "sel_pulse_rhythm",
    "sel_gcs_loc",
    "num_gcs_score",
    "num_hr_bpm",
    "num_rr_min",
    "num_sbp_mmHg",
    "num_dbp_mmHg",
    "num_target_map",
    "num_spo2_pct",
    "num_fio2_pct",
    "num_pao2_mmHg",
    "num_paco2_mmHg",
    "num_abg_ph",
    "num_crt_sec",
    "num_serum_lactate",
    "txt_dxt",
    "txt_ketone",
    "txt_uo",
    "txt_sec2_others",
    "txt_ecg",
    "txt_ecg_remark",
    "chk_hfnc_rox",
    "rox_spo2_2",
    "rox_fio2_2",
    "rox_rr_2",
    "rox_spo2_6",
    "rox_fio2_6",
    "rox_rr_6",
    "rox_spo2_12",
    "rox_fio2_12",
    "rox_rr_12"
]
WARD_REVIEW_FIELDS.extend(['calc_ino_add_forward', 'calc_ino_add_reverse', 'calc_ino_desired_dose', 'calc_ino_reverse_rate', 'chk_resp_propup_45', 'ino_round_action', 'ino_round_off', 'ino_round_prev_dose_override', 'ino_round_prev_rate_override', 'ino_target_dbp', 'ino_target_map', 'mult_inotropes_ward', 'num_pt_wt_ino', 'resp_barometric', 'resp_curr_fio2', 'resp_curr_modality', 'resp_curr_paco2', 'resp_curr_pao2', 'resp_prev_fio2', 'resp_prev_modality', 'resp_prev_paco2', 'resp_prev_pao2', 'resp_rq', 'sel_inotropes_needed', 'sel_resp_oxygen_action', 'txt_inotropes_off_dt', 'txt_inotropes_remarks', 'txt_inotropes_s_dt', 'txt_resp_o2_new', 'txt_resp_o2_previous', 'txt_resp_o2_remarks', 'txt_resp_o2_target'])

def _review_keys(ss):
    """Include dynamic inotrope agent fields as review-specific data."""
    return set(WARD_REVIEW_FIELDS) | {k for k in ss if k.startswith(("txt_ino_dose_", "txt_ino_rate_", "ino_round_", "calc_ino_"))}



def _save_current_ward_review():
    ss = st.session_state

    review_id = ss.get("_active_ward_review_id")

    if review_id is None:
        return

    records = ss.setdefault("ward_review_records", {})

    records[review_id] = {
        key: ss[key]
        for key in _review_keys(ss)
        if key in ss
    }


def _switch_ward_review():
    ss = st.session_state

    # Save the review currently being edited
    _save_current_ward_review()

    review_type = ss.get(
        "sel_ward_review_type",
        "First Ward Review"
    )

    if review_type == "First Ward Review":
        new_id = "first"
    else:
        idx = ss.get("sel_tab6a_followup_index", 0)
        new_id = f"followup_{idx}"

    records = ss.setdefault("ward_review_records", {})

    # Clear previous review's clinical widget values
    for key in _review_keys(ss):
        ss.pop(key, None)

    # Restore saved values for selected review
    saved = records.get(new_id, {})

    for key, value in saved.items():
        ss[key] = value

    ss["_active_ward_review_id"] = new_id

with tab6:
    calc_crcl, calc_egfr_ckdepi = _get_patient_renal_function(st.session_state)

    st.header("6. Ward Clinical Progress & Daily Rounds")

    st.caption("Navigate through the 6 structured Ward Progress sub-tabs below:")

    tab_w1, tab_w2, tab_w3, tab_w4, tab_w5, tab_w6 = st.tabs([
        "A. Clinical Assessment",
        "B. POCUS & Haemodynamics",
        "C. Procedures & Dialysis",
        "D. Ward General Care",
        "E. Ward Progress & Predischarge Plan",
        "F. Medication Confirmation & Final Discharge"
    ])
    
    def _save_followup_date(idx):
        ss = st.session_state
        widget_key = f"_fu_date_widget_{idx}"
        selected_date = ss.get(widget_key)

        saved_dates = ss.setdefault("saved_followup_dates", {})
        saved_dates[idx] = selected_date
        
        ss[f"dt_wr_followup_{idx}"] = selected_date



    with tab_w1:

        st.subheader("📌 Ward Clinical Assessment & Review")

        # ==========================================
        # WARD REVIEW TYPE
        # ==========================================
        if "_active_ward_review_id" not in st.session_state:
            st.session_state["_active_ward_review_id"] = "first"

        sel_ward_review_type = st.radio(
            "Select Ward Review Type",
            [
                "First Ward Review",
                "Follow-Up Ward Review"
            ],
            horizontal=True,
            key="sel_ward_review_type",
            on_change=_switch_ward_review)

        # ==========================================
        # REVIEW DATE
        # ==========================================

        if sel_ward_review_type == "First Ward Review":

            # ==========================================
            # RESTORE FIRST WARD REVIEW DATE SAFELY
            # ==========================================

            saved_first = (
                st.session_state.get("first_ward_review_snapshot")
                or {}
            )

            saved_first_date = saved_first.get("review_date")

            current_first_date = st.session_state.get("dt_wr_first")

            def _parse_first_review_date(value):

                if isinstance(value, datetime.datetime):
                    return value.date()

                if isinstance(value, datetime.date):
                    return value

                if isinstance(value, str):

                    value = value.strip()

                    if not value:
                        return None

                    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):

                        try:
                            return datetime.datetime.strptime(
                                value, fmt
                            ).date()
                        except ValueError:
                            continue

                return None

            # Prefer existing date, otherwise use saved snapshot
            restored_date = (
                _parse_first_review_date(current_first_date)
                or _parse_first_review_date(saved_first_date)
            )

            # Ensure widget state is a date object or None
            st.session_state["dt_wr_first"] = restored_date

            dt_wr_first = st.date_input(
                "First Ward Review Date",
                value=None,
                format="DD/MM/YYYY",
                key="dt_wr_first"
            )

            review_date_str = (
                dt_wr_first.strftime("%d/%m/%Y")
                if dt_wr_first else ""
            )

            st.info(
                "First Ward Review selected. "
                "Record the initial ward assessment."
            )


        else:

            st.markdown("#### Follow-Up Ward Review Date")

            fu_count = st.session_state.get(
                "followup_review_count", 1
            )

            # ==========================================
            # ADD ANOTHER FOLLOW-UP REVIEW
            # ==========================================

            if st.button(
                "➕ Add Another Follow-Up Ward Review",
                key="btn_add_fu_tab6a"
            ):
                st.session_state["followup_review_count"] = (
                    st.session_state.get("followup_review_count", 1) + 1
                )
                st.rerun()

            selected_fu_idx = st.selectbox(
                "Select Follow-Up Review",
                list(range(fu_count)),
                format_func=lambda i: f"Follow-Up Review #{i + 1}",
                key="sel_tab6a_followup_index",
                on_change=_switch_ward_review
            )


            # ==========================================
            # PERMANENT FOLLOW-UP REVIEW DATE STORAGE
            # ==========================================

            # ==========================================
            # FOLLOW-UP DATE: INDEPENDENT PERSISTENT STATE
            # ==========================================

            saved_dates = st.session_state.setdefault(
                "saved_followup_dates", {}
            )

            widget_key = f"_fu_date_widget_{selected_fu_idx}"

            # Retrieve date using either integer or string key
            saved_date = saved_dates.get(
                selected_fu_idx,
                saved_dates.get(str(selected_fu_idx))
            )

            # Convert restored JSON date string to Python date
            if isinstance(saved_date, str):
                try:
                    saved_date = datetime.date.fromisoformat(saved_date)
                except ValueError:
                    saved_date = None


            # Restore date before creating widget
            if (
                widget_key not in st.session_state
                or st.session_state[widget_key] is None
            ):
                st.session_state[widget_key] = saved_date

            dt_wr_followup = st.date_input(
                f"Follow-Up Review #{selected_fu_idx + 1} Date",
                format="DD/MM/YYYY",
                key=widget_key,
                on_change=_save_followup_date,
                args=(selected_fu_idx,)
            )

            # Use saved date for display and export
            effective_date = saved_dates.get(selected_fu_idx)

            if effective_date is None:
                effective_date = dt_wr_followup

            st.session_state[
                f"dt_wr_followup_{selected_fu_idx}"
            ] = effective_date

            review_date_str = (
                effective_date.strftime("%d/%m/%Y")
                if effective_date else ""
            )

            st.info(
                "Follow-Up Ward Review selected. "
                f"Review date: {review_date_str or 'Not recorded'}"
            )


        first_attending_mo = st.text_input(
            "Mo Incharged",
            key="txt_first_attending_mo"
        )

        st.markdown("#### 1. General Condition & Physical Examination (O/E)")
        txt_examination = st.text_area("General Condition & Physical Examination)", value="", key="txt_examination", placeholder="e.g. Alert, pink, non-jaundiced. Chest: Bilateral coarse crepitive rhonchi at bases. CVS: S1 S2 dual, no murmur. Abdomen: Soft, non-tender, no hepatosplenomegaly. Legs: Mild bilateral pitting edema.")

        st.markdown("#### 2. Vitals, Hemodynamics & Bedside Monitoring")
        # ==========================================
        # CARDIAC MONITORING
        # ==========================================


        st.markdown("**🫀 Cardiac Monitoring**")

        sel_cardiac_monitor = st.selectbox(
            "Cardiac Monitoring",
            [
                "Not Required",
                "Continuous Cardiac Monitoring",
                "Intermittent Cardiac Monitoring",
                "Telemetry Monitoring"
            ],
            index=None,
            placeholder="Select monitoring type",
            key="sel_cardiac_monitor"
        )

        txt_cardiac_monitor_remarks = st.text_area(
            "Cardiac Monitoring Findings / Remarks",
            key="txt_cardiac_monitor_remarks",
            placeholder="Document rhythm, arrhythmias, heart rate trends and monitoring findings",
            height=100
        )


        

        col_v1, col_v2, col_v3 = st.columns(3)
        with col_v1:
            sel_pt_color = st.selectbox(
                "Periphery / Color",
                ["Pink", "Pale", "Flushed", "Jaundiced", "Cyanosed"],
                index=None,
                placeholder="Select finding",
                key="sel_pt_color")

            mult_resp_pattern = st.multiselect(
                "Respiratory Pattern (Select all that apply)",
                [
                    "Labored", "Tachypnoeic", "Kussmaul",
                    "Cheyne-Stokes", "Mouth breathing",
                    "Purse lip", "Abdominal breathing",
                    "Shallow", "Normal / Unlabored"
                ],
                default=[],
                key="mult_resp_pattern")

            sel_pulse_vol = st.selectbox(
                "Pulse Volume",
                ["Normal", "Bounding", "Fair", "Feeble", "Not detected"],
                index=None,
                placeholder="Select finding",
                key="sel_pulse_vol")

            sel_pulse_rhythm = st.selectbox(
                "Pulse Rhythm",
                ["Regular", "Regularly Irregular", "Irregularly Irregular"],
                index=None,
                placeholder="Select finding",
                key="sel_pulse_rhythm")


        with col_v2:
            sel_gcs_loc = st.selectbox(
                "Level of Consciousness",
                [
                    "Active / Alert", "Lethargy", "Stupor",
                    "Agitated", "Drowsy", "Unresponsive"
                ],
                index=None,
                placeholder="Select finding",
                key="sel_gcs_loc")

            num_gcs_score = st.number_input("GCS Score (3–15)", min_value=0, max_value=15, value=0, step=1, key="num_gcs_score")
            num_hr_bpm = st.number_input("Heart Rate (bpm)", min_value=0, max_value=300, value=0, key="num_hr_bpm")
            num_rr_min = st.number_input("Respiratory Rate (/min)", min_value=0, max_value=80, value=0, key="num_rr_min")
            num_sbp_mmHg = st.number_input("Systolic BP (mmHg)", min_value=0, max_value=300, value=0, key="num_sbp_mmHg")
            num_dbp_mmHg = st.number_input("Diastolic BP (mmHg)", min_value=0, max_value=200, value=0, key="num_dbp_mmHg")

        with col_v3:
            num_target_map = st.number_input("Target MAP (mmHg)", min_value=0.0, max_value=120.0, value=0.0, step=5.0, key="num_target_map")
            num_spo2_pct = st.number_input("SpO2 (%)", min_value=0, max_value=100, value=0, key="num_spo2_pct")
            num_fio2_pct = st.number_input("FiO2 (%)", min_value=0, max_value=100, value=0, key="num_fio2_pct")
            num_pao2_mmHg = st.number_input("PaO2 (mmHg) [from ABG]", min_value=0.0, max_value=500.0, value=0.0, step=1.0, key="num_pao2_mmHg")
            num_paco2_mmHg = st.number_input("PaCO2 (mmHg) [from ABG]", min_value=0.0, max_value=150.0, value=0.0, step=1.0, key="num_paco2_mmHg")
            num_abg_ph = st.number_input("pH [ABG]", min_value=0.00, max_value=8.00, value=0.00, step=0.01, format="%.2f", key="num_abg_ph")
            
            c_crt1, c_crt2 = st.columns(2)
            with c_crt1:
                num_crt_sec = st.number_input("Capillary Refill Time - CRT (sec)", min_value=0.0, max_value=10.0, value=0.0, step=0.5, key="num_crt_sec")
            with c_crt2:
                num_serum_lactate = st.number_input("Serum Lactate (mmol/L)", min_value=0.0, max_value=30.0, value=0.0, step=0.1, key="num_serum_lactate")
                
        st.markdown("**Bedside Glucose, Ketone & Urine Output:**")
        txt_dxt = st.text_input("Bedside DXT (mmol/L)", value="", key="txt_dxt", placeholder="e.g. 7.8 mmol/L")
        txt_ketone = st.text_input("Blood Ketone (mmol/L)", value="", key="txt_ketone", placeholder="e.g. 0.2 mmol/L")
        txt_uo = st.text_input("Urine Output - U/O (mL/hr or mL/24h)", value="", key="txt_uo", placeholder="e.g. 50 mL/hr, 1200 mL/24h")
        txt_sec2_others = st.text_input("Section 2 Remarks / Additional Vitals Notes", value="", key="txt_sec2_others", placeholder= "e.g. Temperature trend, CRT remarks, peripheral perfusion")
            
        st.subheader("🫀 ECG")
            
        txt_ecg = st.text_area("ECG Findings", key="txt_ecg", height=150)
        txt_ecg_remark = st.text_area("ECG Impression", key="txt_ecg_remark", height=80)

                                            
        st.markdown("---")

    # ==========================================
        # AUTO HAEMODYNAMIC CALCULATIONS
        # ==========================================

        calc_map = (
            round(num_dbp_mmHg + (num_sbp_mmHg - num_dbp_mmHg) / 3.0, 1)
            if num_sbp_mmHg > 0 else 0.0)

        calc_shock_index = (
            round(num_hr_bpm / num_sbp_mmHg, 2)
            if num_sbp_mmHg > 0 else 0.0)

        calc_dsi = (
            round(num_hr_bpm / num_dbp_mmHg, 2)
            if num_hr_bpm > 0 and num_dbp_mmHg > 0
            else None)

        calc_pf_ratio = (
            round(num_pao2_mmHg / (num_fio2_pct / 100.0), 1)
            if num_fio2_pct > 0 else 0.0)

        calc_sf_ratio = (
            round((num_spo2_pct / num_fio2_pct) * 100.0, 1)
            if num_fio2_pct > 0 else 0.0)

        calc_rox_index = (
            round(
                (num_spo2_pct / (num_fio2_pct / 100.0)) / num_rr_min,
                2)
            if num_fio2_pct > 0 and num_rr_min > 0
            else 0.0)

        pA_O2 = (
            (num_fio2_pct / 100.0) * (760.0 - 47.0)
            - (num_paco2_mmHg / 0.8))

        calc_aa_gradient = round(
            pA_O2 - num_pao2_mmHg, 1)

        # ==========================================
        # HAEMODYNAMIC METRICS
        # ==========================================

        c_m1, c_m2, c_m3 = st.columns(3)

        with c_m1:

            st.metric(
                "Calculated MAP",
                f"{calc_map} mmHg"
            )

            st.metric(
                "Shock Index (HR/SBP)",
                f"{calc_shock_index}"
            )

            st.metric(
                "Diastolic Shock Index (HR/DBP)",
                f"{calc_dsi:.2f}"
                if calc_dsi is not None
                else "Not recorded"
            )

        with c_m2:

            st.metric(
                "P/F Ratio (PaO2/FiO2)",
                f"{calc_pf_ratio}"
            )

            st.metric(
                "ROX Index",
                f"{calc_rox_index}"
            )

        with c_m3:

            st.metric(
                "A-a Gradient",
                f"{calc_aa_gradient} mmHg"
            )

            st.caption(
                "Patient CrCl & eGFR are calculated "
                "in Tab 5."
            )

        # ==========================================
        # SERIAL HFNC ROX MONITORING
        # ==========================================

        st.markdown(
            "#### Serial ROX Monitoring (HFNC Only)"
        )

        chk_hfnc_rox = st.checkbox(
            "Patient receiving HFNC - record serial ROX",
            key="chk_hfnc_rox"
        )

        if chk_hfnc_rox:

            st.caption(
                "Enter observations at 2, 6 and 12 hours "
                "after HFNC initiation."
            )

            for hour in [2, 6, 12]:

                st.markdown(
                    f"**ROX at {hour} hours**"
                )

                c1, c2, c3 = st.columns(3)

                with c1:

                    spo2 = st.number_input(
                        f"SpO2 (%) at {hour}h",
                        min_value=0,
                        max_value=100,
                        value=0,
                        key=f"rox_spo2_{hour}"
                    )

                with c2:

                    fio2 = st.number_input(
                        f"FiO2 (%) at {hour}h",
                        min_value=0,
                        max_value=100,
                        value=0,
                        key=f"rox_fio2_{hour}"
                    )

                with c3:

                    rr = st.number_input(
                        f"RR (/min) at {hour}h",
                        min_value=0,
                        max_value=80,
                        value=0,
                        key=f"rox_rr_{hour}"
                    )

                if spo2 > 0 and fio2 > 0 and rr > 0:

                    rox = round(
                        (spo2 / (fio2 / 100.0)) / rr,
                        2
                    )

                    st.metric(
                        f"ROX at {hour}h",
                        f"{rox:.2f}"
                    )

                else:

                    st.info(
                        f"ROX {hour}h: Awaiting complete observations."
                    )

        st.markdown("---")

    # ==========================================
        # SAVE FIRST WARD REVIEW SNAPSHOT
        # ==========================================

        st.markdown("### 💾 Save Ward Review")

        # ==========================================
        # CHECK SAVED FIRST WARD REVIEW
        # ==========================================

        saved_review = st.session_state.get(
            "first_ward_review_snapshot"
        )

        if saved_review:

            st.success("✅ First Ward Review snapshot is saved!")

            with st.expander(
                "📋 View Saved First Ward Review",
                expanded=False
            ):
                st.json(saved_review)

        else:

            st.warning(
                "No First Ward Review snapshot saved yet."
            )

        if sel_ward_review_type == "First Ward Review":

            if st.button(
                "Save First Ward Review Snapshot",
                key="btn_save_first_ward_review"
            ):

                first_review_snapshot = {
                    "review_date": (
                        dt_wr_first.strftime("%d/%m/%Y")
                        if dt_wr_first else ""
                    ),
                    "attending_mo": st.session_state.get(
                        "txt_first_attending_mo", ""
                    ),
                    "examination": st.session_state.get(
                        "txt_examination", ""
                    ),
                    "gcs": st.session_state.get(
                        "num_gcs_score", 0
                    ),
                    "hr": st.session_state.get(
                        "num_hr_bpm", 0
                    ),
                    "sbp": st.session_state.get(
                        "num_sbp_mmHg", 0
                    ),
                    "dbp": st.session_state.get(
                        "num_dbp_mmHg", 0
                    ),
                    "rr": st.session_state.get(
                        "num_rr_min", 0
                    ),
                    "spo2": st.session_state.get(
                        "num_spo2_pct", 0
                    ),
                    "fio2": st.session_state.get(
                        "num_fio2_pct", 0
                    ),
                    "ecg": st.session_state.get(
                        "txt_ecg", ""
                    ),
                    "ecg_impression": st.session_state.get(
                        "txt_ecg_remark", ""
                    ),
                    "map": calc_map,
                    "shock_index": calc_shock_index,
                    "dsi": calc_dsi,
                    "pf_ratio": calc_pf_ratio,
                    "rox_index": calc_rox_index,
                    "respiratory_inotrope_settings": {k: st.session_state[k] for k in _review_keys(st.session_state) if k in st.session_state and k.startswith(("resp_", "ino_", "calc_ino_", "sel_resp_", "txt_resp_", "sel_inotropes_", "mult_inotropes_", "txt_inotropes_", "txt_ino_"))}
                }

                st.session_state[
                    "first_ward_review_snapshot"
                ] = first_review_snapshot

                st.success(
                    "First Ward Review snapshot saved successfully."
                )
                # ==========================================
        # SAVE INDIVIDUAL FOLLOW-UP REVIEW SNAPSHOT
        # ==========================================

        if sel_ward_review_type == "Follow-Up Ward Review":

            if "followup_review_snapshots" not in st.session_state:
                st.session_state["followup_review_snapshots"] = {}

            if st.button(
                "💾 Save This Follow-Up Ward Review",
                key="btn_save_selected_followup_review"
            ):

                fu_snapshot = {
                    "review_number": selected_fu_idx + 1,
                    "review_date": review_date_str,
                    "attending_mo": st.session_state.get(
                        "txt_first_attending_mo", ""
                    ),
                    "examination": st.session_state.get(
                        "txt_examination", ""
                    ),
                    "gcs": st.session_state.get(
                        "num_gcs_score", 0
                    ),
                    "hr": st.session_state.get(
                        "num_hr_bpm", 0
                    ),
                    "sbp": st.session_state.get(
                        "num_sbp_mmHg", 0
                    ),
                    "dbp": st.session_state.get(
                        "num_dbp_mmHg", 0
                    ),
                    "rr": st.session_state.get(
                        "num_rr_min", 0
                    ),
                    "spo2": st.session_state.get(
                        "num_spo2_pct", 0
                    ),
                    "fio2": st.session_state.get(
                        "num_fio2_pct", 0
                    ),
                    "ecg": st.session_state.get(
                        "txt_ecg", ""
                    ),
                    "ecg_impression": st.session_state.get(
                        "txt_ecg_remark", ""
                    ),
                    "map": calc_map,
                    "shock_index": calc_shock_index,
                    "dsi": calc_dsi,
                    "pf_ratio": calc_pf_ratio,
                    "rox_index": calc_rox_index,
                    "respiratory_inotrope_settings": {k: st.session_state[k] for k in _review_keys(st.session_state) if k in st.session_state and k.startswith(("resp_", "ino_", "calc_ino_", "sel_resp_", "txt_resp_", "sel_inotropes_", "mult_inotropes_", "txt_inotropes_", "txt_ino_"))}
                }

                st.session_state["followup_review_snapshots"][
                    selected_fu_idx
                ] = fu_snapshot

                st.success(
                    f"Follow-Up Review #{selected_fu_idx + 1} saved successfully."
                )


    with tab_w2:
        st.subheader(
            "🩺 Section 5: POCUS, Circulatory & Respiratory Support")


        st.markdown("#### 1. Lung POCUS (12-Zone Score /36 vs Anterior 8-Zone /24)")
        sel_pocus_lung_status = st.selectbox(
            "Lung POCUS Assessment Status",
            ["Not Done", "Done"],
            key="sel_pocus_lung_status"
        )

        if sel_pocus_lung_status == "Done":
            col_lp1, col_lp2 = st.columns(2)

            with col_lp1:
                rad_lung_mode = st.radio(
                    "Lung POCUS Assessment Mode",
                    ["12-Zone Assessment (Score /36)", "Anterior 8-Zone Assessment (/24)"],
                    key="rad_lung_mode"
                )

                num_lus_score = st.number_input(
                    "Lung Ultrasound Score (LUS)",
                    min_value=0,
                    max_value=36 if "12" in rad_lung_mode else 24,
                    value=0,
                    step=1,
                    key="num_lus_score"
                )

            with col_lp2:
                txt_pocus_lung = st.text_area(
                    "Lung POCUS Zone Findings & Details",
                    value="",
                    key="txt_pocus_lung",
                    placeholder="e.g. R1-R4: A-lines; R5-R6 & L5-L6: Coalescent B-lines with small subpleural consolidation"
                )

        st.markdown("#### 2. Vascular POCUS & VExUS Grading")
        sel_pocus_vessels_status = st.selectbox(
            "Vascular / IVC POCUS Status",
            ["Not Done", "Done"],
            key="sel_pocus_vessels_status"
        )

        if sel_pocus_vessels_status == "Done":
            c_vp1, c_vp2 = st.columns(2)

            with c_vp1:
                num_ivc_diam = st.number_input(
                    "IVC Diameter (cm)",
                    min_value=0.0,
                    max_value=5.0,
                    value=0.0,
                    step=0.1,
                    key="num_ivc_diam"
                )

                sel_ivc_coll = st.selectbox(
                    "IVC Collapsibility",
                    ["Not Examined", "Collapsible >50%", "Collapsible <50%", "Distended"],
                    key="sel_ivc_coll"
                )

            with c_vp2:
                sel_vexus_grade = st.selectbox(
                    "VExUS Overall Venous Congestion Grade",
                    [
                        "Not Done",
                        "None / Grade 0",
                        "Mild Venous Congestion (Grade 1)",
                        "Moderate Venous Congestion (Grade 2)",
                        "Severe Venous Congestion (Grade 3)"
                    ],
                    key="sel_vexus_grade"
                )

        st.markdown("#### 3. Deep Vein Assessment (DVT POCUS)")
        sel_dvt_status = st.selectbox(
            "DVT POCUS Assessment Status",
            ["Not Done", "Done"],
            key="sel_dvt_status"
        )

        if sel_dvt_status == "Done":
            col_dvt1, col_dvt2 = st.columns(2)

            with col_dvt1:
                sel_pop_l = st.selectbox(
                    "Popliteal Vein Left",
                    ["Compressible", "Non-compressible", "Not Examined"],
                    key="sel_pop_l"
                )

                sel_pop_r = st.selectbox(
                    "Popliteal Vein Right",
                    ["Compressible", "Non-compressible", "Not Examined"],
                    key="sel_pop_r"
                )

            with col_dvt2:
                sel_fem_l = st.selectbox(
                    "Femoral Vein Left",
                    ["Compressible", "Non-compressible", "Not Examined"],
                    key="sel_fem_l"
                )

                sel_fem_r = st.selectbox(
                    "Femoral Vein Right",
                    ["Compressible", "Non-compressible", "Not Examined"],
                    key="sel_fem_r"
                )

                txt_dvt_remarks = st.text_input(
                    "DVT POCUS Remarks / Findings",
                    value="",
                    key="txt_dvt_remarks",
                    placeholder="e.g. Suspicious thrombus in Right Popliteal Vein, non-compressible"
                )

        st.markdown("#### 4. Cardiac POCUS & Dynamic Haemodynamics")
        sel_pocus_heart_status = st.selectbox("Cardiac POCUS Status", ["Not Done", "Done"], key="sel_pocus_heart_status")
        if sel_pocus_heart_status == "Done":
            txt_pocus_heart = st.text_area("Cardiac POCUS Findings (LV EF%, RV size/strain, Pericardial fluid, Valves)", value="", key="txt_pocus_heart", placeholder="e.g. Visually moderately impaired LV EF ~35%, normal RV size, no pericardial effusion")
            sel_vti_status = st.selectbox("VTI / PLR Challenge Assessment Status", ["Not Done", "Done"], key="sel_vti_status")
            if sel_pocus_heart_status == "Done" and st.session_state.get("sel_vti_status", "Not Done") == "Done":
                col_plr1, col_plr2, col_plr3 = st.columns(3)
                with col_plr1:
                    num_vti_pre = st.number_input("VTI Pre-PLR / Challenge (cm)", min_value=0.0, max_value=50.0, value=0.0, step=0.5, key="num_vti_pre")
                    num_sv_pre = st.number_input("Stroke Volume Pre (mL)", min_value=0.0, max_value=200.0, value=0.0, step=1.0, key="num_sv_pre")
                    num_co_pre = st.number_input("Cardiac Output Pre (L/min)", min_value=0.0, max_value=20.0, value=0.0, step=0.1, key="num_co_pre")
                with col_plr2:
                    num_vti_post = st.number_input("VTI Post-PLR / Challenge (cm)", min_value=0.0, max_value=50.0, value=0.0, step=0.5, key="num_vti_post")
                    num_sv_post = st.number_input("Stroke Volume Post (mL)", min_value=0.0, max_value=200.0, value=0.0, step=1.0, key="num_sv_post")
                    num_co_post = st.number_input("Cardiac Output Post (L/min)", min_value=0.0, max_value=20.0, value=0.0, step=0.1, key="num_co_post")
                        
                vti_chg_pct = round(((num_vti_post - num_vti_pre) / num_vti_pre) * 100.0, 1) if num_vti_pre > 0 else 0.0
                sv_chg_pct = round(((num_sv_post - num_sv_pre) / num_sv_pre) * 100.0, 1) if num_sv_pre > 0 else 0.0
                co_chg_pct = round(((num_co_post - num_co_pre) / num_co_pre) * 100.0, 1) if num_co_pre > 0 else 0.0
                            
                with col_plr3:
                    st.metric("Δ VTI % Post-PLR", f"{vti_chg_pct}%", delta="Fluid Responsive (>10-15%)" if vti_chg_pct >= 10.0 else "Non-Responsive (<10%)")
            
                if sel_pocus_heart_status == "Done" and st.session_state.get("sel_vti_status", "Not Done") == "Done":
                    st.caption(f"Δ SV: {sv_chg_pct}% | Δ CO: {co_chg_pct}% post-PLR")

                txt_plr_comment = st.text_input("Fluid Responsiveness / Tolerance Comment", value="", key="txt_plr_comment", placeholder="e.g. Fluid Responsive (ΔVTI 16.7%), Fluid Tolerant")

        st.markdown("### 🧠 Clinical, Fluid Status, Hemodynamic Interpretations")
        txt_interp_fluid_hemo_status = st.text_area("Fluid & Hemodynamic Status", value="", key="txt_interp_fluid_hemo_status", placeholder="e.g. Hypervolemic with venous congestion (VExUS Grade 2), fluid responsive on PLR challenge")
        txt_overall_interpretation = st.text_area("Overall Clinical Interpretation & Master Impression", value="", key="txt_overall_interpretation", placeholder="e.g. Acute Decompensated Heart Failure secondary to NSTEMI with AKI Stage 2")
        txt_sec5_others = st.text_input("Section 5 POCUS Remarks / Additional Scan Notes", value="", key="txt_sec5_others", placeholder="e.g. Other organ POCUS, pleural effusion tap notes, serial VExUS comparison...")

        st.markdown("---")
    # ==========================================
        # CIRCULATORY SUPPORT
        # ==========================================

        st.subheader("💓 Circulatory Support")
      

    # --- Section 8: Inotropic / Vasopressor Support & Interactive Calculator ---
        st.subheader("🚑 Section 8: Inotropic / Vasopressor Support & Interactive Calculator")
        sel_inotropes_needed = st.selectbox("Inotropes / Vasopressors Required in Ward?", ["No", "Yes"], key="sel_inotropes_needed")
        
        if sel_inotropes_needed == "Yes":
            st.markdown("#### Pre-intervention haemodynamics")
            st.number_input("Target MAP (mmHg)", min_value=0.0, max_value=200.0, value=0.0, step=1.0, key="ino_target_map", help="0 means no target entered")
            st.number_input("Target DBP (mmHg)",
                min_value=0.0,
                max_value=150.0,
                value=0.0,
                step=1.0,
                key="ino_target_dbp",
                help="0 means no target entered"
            )

            def ino_observation_inputs(prefix, heading):
                st.markdown(f"#### {heading}")
                c1, c2, c3 = st.columns(3)
                with c1:
                    sbp = st.number_input("SBP (mmHg)", min_value=0.0, max_value=350.0, value=0.0, key=f"ino_{prefix}_sbp")
                    dbp = st.number_input("DBP (mmHg)", min_value=0.0, max_value=250.0, value=0.0, key=f"ino_{prefix}_dbp")
                with c2:
                    hr = st.number_input("HR (bpm)", min_value=0.0, max_value=300.0, value=0.0, key=f"ino_{prefix}_hr")
                    # Automatically estimate MAP from SBP and DBP
                    if sbp > 0 and dbp > 0 and sbp >= dbp:

                        calculated_map = (
                            sbp + (2 * dbp)
                        ) / 3

                        st.metric(
                            "Calculated MAP",
                            f"{calculated_map:.1f} mmHg"
                        )

                    else:
                        calculated_map = None
                        st.caption("MAP: awaiting valid BP")

                    # Store calculated MAP for ward-round summary
                    st.session_state[
                        f"ino_{prefix}_map"
                    ] = calculated_map

                with c3:
                    st.number_input("CRT (seconds)", min_value=0.0, max_value=30.0, value=0.0, step=0.5, key=f"ino_{prefix}_crt")
                    st.multiselect("Mental status",["Not recorded",
                                                    "Alert",
                                                    "Lethargic",
                                                    "Drowsy",
                                                    "Agitated",
                                                    "Confused",
                                                    "Responds to voice",
                                                    "Responds to pain",
                                                    "Unresponsive",
                                                    "Intubated",
                                                    "Other"
                                                   ],
                                   key=f"ino_{prefix}_mental")

                st.caption(f"Shock index: {hr/sbp:.2f}" if sbp > 0 and hr > 0 else "Shock index: awaiting HR and SBP")
                st.caption(f"Diastolic shock index: {hr/dbp:.2f}" if dbp > 0 and hr > 0 else "Diastolic shock index: awaiting HR and DBP")
                st.text_area("Other haemodynamic findings", key=f"ino_{prefix}_hemodynamics", height=65)
                
            ino_observation_inputs(
                "pre",
                "Previous / Pre-adjustment Observations")

            mult_inotropes_ward = st.multiselect(
                "Highest Inotropes / Vasopressors Required in Ward",
                [
                    "Nil / None",
                    "IV Noradrenaline",
                    "IV Dobutamine",
                    "IV Vasopressin",
                    "IV Adrenaline",
                    "IV Dopamine",
                    "IV Milrinone",
                    "IV Isoprenaline"
                ],
                key="mult_inotropes_ward"
            )

            active_ino_selected = [
                x for x in mult_inotropes_ward
                if x != "Nil / None"
            ]

            if active_ino_selected:

                st.markdown(
                    "**Configure Individual Inotrope Dosage & Infusion Pump Rate (One by One):**"
                )

                for idx_ino, ino_item in enumerate(
                    active_ino_selected, start=1
                ):

                    k_slug = (
                        ino_item.lower()
                        .replace(" ", "_")
                        .replace("/", "_")
                    )

                    c_ino_d1, c_ino_d2 = st.columns(2)

                    with c_ino_d1:
                        st.text_input(
                            f"{idx_ino}. {ino_item} Dosage (mcg/kg/min or u/min)",
                            key=f"txt_ino_dose_{k_slug}",
                            placeholder="e.g. 0.2 mcg/kg/min or 0.03 u/min"
                        )

                    with c_ino_d2:
                        st.text_input(
                            f"{idx_ino}. {ino_item} Infusion Pump Rate (mL/hr)",
                            key=f"txt_ino_rate_{k_slug}",
                            placeholder="e.g. 8.0 mL/hr"
                        )

            else:

                st.info("No active inotropes selected.")

# ==========================================
            # INOTROPE DATES & REMARKS
            # ==========================================

            col_ino1, col_ino2 = st.columns(2)

            with col_ino1:
                txt_inotropes_s_dt = st.date_input(
                    "Inotropes Start Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="txt_inotropes_s_dt"
                )

            with col_ino2:
                txt_inotropes_off_dt = st.date_input(
                    "Inotropes Off Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="txt_inotropes_off_dt"
                )

            txt_inotropes_remarks = st.text_input(
                "Ward Inotropes / Vasopressors Remarks (Max Dose & Duration)",
                value="",
                key="txt_inotropes_remarks",
                placeholder="e.g. Max dose, duration and weaning details"
            )

            txt_sec8_others = st.text_input(
                "Section 8 Inotropes Remarks / Additional Support Notes",
                value="",
                key="txt_sec8_others"
            )


        with st.expander("💡 Inotrope & Vasopressor Dosage Guidelines Reference", expanded=False):

            st.markdown("""
            * ⭐ **Adrenaline Standard High-Concentration Dilution**: `6 mg in 50 mL NS` (120 mcg/mL) | Standard dose: `0.01 – 0.05 mcg/kg/min` | High: `0.05 – 0.5 mcg/kg/min`
            * ⭐ **Noradrenaline Double Strength (NE DS)**: `8 mg in 50 mL NS` (160 mcg/mL) | Standard dose: `0.01 – 1 mcg/kg/min` | High dose: `1 – 3 mcg/kg/min`
            * ⭐ **Dobutamine Standard Dilution**: `250 mg in 50 mL NS` (5 mg/mL) | Standard dose: `2 – 5 mcg/kg/min` | High dose: `5.1 – 20 mcg/kg/min`
            * **Noradrenaline Single Strength (NE SS)**: `4 mg in 50 mL NS` (80 mcg/mL)
            * **Dopamine**: Standard: `1 – 3 mcg/kg/min` | High dose: `3 – 20 mcg/kg/min` (Dilution: 200mg/50ml or 400mg/50ml)
            * **Vasopressin**: Fixed rate: `0.01 – 0.03 unit/min` (vasoplegic shock) | Higher dose: `0.04 unit/min` (RV failure) | Standard: `0.4 unit/hr = 1 mL/hr` (20u in 50mL NS)
            """)
            
            st.markdown("### 🧮 Interactive Inotrope & Vasopressor Dosage Calculator")
            rad_calc_mode = st.radio("Calculator Mode", ["Desired Dose (mcg/kg/min) ➔ Required Infusion Rate (mL/hr)", "Infusion Rate (mL/hr) ➔ Delivered Dose (mcg/kg/min)"], key="rad_calc_mode")
            col_calc1, col_calc2 = st.columns(2)
            with col_calc1:
                sel_vp_agent = st.selectbox("Select Agent & Dilution", [
                    "Noradrenaline Double Strength (8 mg in 50 mL NS = 160 mcg/mL)",
                    "Noradrenaline Single Strength (4 mg in 50 mL NS = 80 mcg/mL)",
                    "Adrenaline High Conc (6 mg in 50 mL NS = 120 mcg/mL)",
                    "Adrenaline Standard (1 mg in 50 mL NS = 20 mcg/mL)",
                    "Dobutamine Standard (250 mg in 50 mL NS = 5000 mcg/mL)",
                    "Dobutamine Double Conc (500 mg in 50 mL NS = 10000 mcg/mL)",
                    "Vasopressin (20 units in 50 mL NS = 0.4 units/mL)",
                    "Dopamine Standard (200 mg in 50 mL NS = 4000 mcg/mL)",
                    "Dopamine Double Conc (400 mg in 50 mL NS = 8000 mcg/mL)"
                ], key="sel_vp_agent")
            
            pt_wt_ino = st.number_input("Patient Body Weight (kg)", min_value=10.0, max_value=250.0, value=float(st.session_state.get("num_pt_weight_kg", 60.0)), step=0.5, key="num_pt_wt_ino")
            
            with col_calc2:
                # Concentrations are derived from the selected final-volume preparation.
                if "Noradrenaline Double" in sel_vp_agent:
                    agent, conc = "Noradrenaline", 160.0
                elif "Noradrenaline" in sel_vp_agent:
                    agent, conc = "Noradrenaline", 80.0
                elif "Dobutamine Double" in sel_vp_agent:
                    agent, conc = "Dobutamine", 10000.0
                elif "Dobutamine" in sel_vp_agent:
                    agent, conc = "Dobutamine", 5000.0
                elif "Adrenaline High Conc" in sel_vp_agent:
                    agent, conc = "Adrenaline", 120.0
                elif "Adrenaline" in sel_vp_agent:
                    agent, conc = "Adrenaline", 20.0
                elif "Vasopressin" in sel_vp_agent:
                    agent, conc = "Vasopressin", 0.4
                elif "Dopamine Double" in sel_vp_agent:
                    agent, conc = "Dopamine", 8000.0
                else:
                    agent, conc = "Dopamine", 4000.0

                fixed = agent == "Vasopressin"
                nonweight = (agent == "Adrenaline" and st.checkbox(
                    "Non-weight-based adrenaline (mcg/min)", key="calc_adrenaline_nonweight"))
                dose_unit = "units/min" if fixed else ("mcg/min" if nonweight else "mcg/kg/min")
                st.caption(f"{agent}: {conc:g} {'units/mL' if fixed else 'mcg/mL'}")

                def tier(d):
                    if d <= 0:
                        return "No dose entered"
                    if fixed:
                        return "Fixed reference" if 0.01 <= d <= 0.03 else ("Higher reference" if 0.03 < d <= 0.04 else "Outside reference")
                    if nonweight:
                        return "Non-weight-based: check prescribed reference"
                    if agent == "Adrenaline" and 0.5 < d <= 1.0:
                        return "Post-cardiac arrest resuscitation care dose (user-supplied reference classification)"
                    limits = {
                        "Noradrenaline": (0.01, 1, 3),
                        "Adrenaline": (0.01, 0.05, 0.5),
                        "Dobutamine": (2, 5, 20),
                        "Dopamine": (1, 3, 20),
                    }
                    low, standard, maximum = limits[agent]
                    if not low <= d <= maximum:
                        return "Outside reference"
                    if agent == "Dopamine" and 3 < d <= 10:
                        return "Intermediate"
                    return "Standard" if d <= standard else "High"

                def to_rate(d):
                    return d * (1 if fixed or nonweight else pt_wt_ino) * 60 / conc

                def to_dose(r):
                    return r * conc / (60 * (1 if fixed or nonweight else pt_wt_ino))

                st.caption("Confirm the actual prepared concentration, prescribed dose, dosing weight and pump settings independently.")
                if not (fixed or nonweight):
                    st.caption("BMI >30 kg/m²: supplied reference charts specify ideal body weight for initial weight-based calculations.")
                # Button callbacks run before Streamlit recreates the active
                # inotrope text widgets, avoiding session-state mutation errors.
                st.markdown("#### Previous infusion before ward-round change")
                prev_slug = ("IV " + agent).lower().replace(" ", "_")
                stored_prev_dose = st.session_state.get(f"txt_ino_dose_{prev_slug}", "")
                stored_prev_rate = st.session_state.get(f"txt_ino_rate_{prev_slug}", "")
                st.caption(f"Active record: {stored_prev_dose or 'not recorded'} | {stored_prev_rate or 'not recorded'}")
                prev_col1, prev_col2 = st.columns(2)
                with prev_col1:
                    st.text_input("Previous dose (include unit)", key="ino_round_prev_dose_override", placeholder=stored_prev_dose or "e.g. 0.10 mcg/kg/min")
                with prev_col2:
                    st.text_input("Previous pump rate (mL/hr)", key="ino_round_prev_rate_override", placeholder=stored_prev_rate or "e.g. 2.25")
                st.caption("Leave blank to use the existing active-inotrope record; otherwise enter both previous values.")
                st.markdown("#### Ward-round inotrope action")
                action = st.selectbox("Action", ["Initiate", "Continue Same", "Increase", "Reduce", "Off"], key="ino_round_action")
                
                def apply_ward_round(drug, dose, rate, unit):
                    drug_label = "IV " + drug
                    slug = drug_label.lower().replace(" ", "_").replace("/", "_")
                    ss = st.session_state
                    action_now = ss.get("ino_round_action", "Initiate")
                    status_now = "Implemented"
                    prior_dose = ss.get("ino_round_prev_dose_override", "").strip() or ss.get(f"txt_ino_dose_{slug}", "")
                    prior_rate = ss.get("ino_round_prev_rate_override", "").strip() or ss.get(f"txt_ino_rate_{slug}", "")
                    if bool(ss.get("ino_round_prev_dose_override", "").strip()) != bool(ss.get("ino_round_prev_rate_override", "").strip()):
                        ss["ino_round_feedback"] = "Enter both previous dose and rate for manual override."
                        return
                    if action_now in ("Increase", "Reduce", "Off") and not prior_dose:
                        ss["ino_round_feedback"] = "Previous dose not recorded; confirm baseline before applying."
                        return
                    if action_now == "Continue Same": 
                        dose = previous_dose
                        rate = previous_rate
                    if action_now == "Increase" and prior_dose:
                        try:
                            if float(prior_dose.split()[0]) >= dose:
                                ss["ino_round_feedback"] = "New dose is not above recorded previous dose."
                                return
                        except (ValueError, IndexError):
                            pass
                    if action_now == "Reduce" and prior_dose:
                        try:
                            if float(prior_dose.split()[0]) <= dose:
                                ss["ino_round_feedback"] = "New dose is not below recorded previous dose."
                                return
                        except (ValueError, IndexError):
                            pass
                    entry = {
                        "drug": drug_label, "action": action_now, "status": status_now,
                        "previous_dose": prior_dose, "previous_rate": prior_rate, "target_map": ss.get("ino_target_map", 0),
                        "target_dbp": ss.get("ino_target_dbp", 0),
                        "new_dose": "Off" if action_now == "Off" else f"{dose:.4f} {unit}",
                        "new_rate": "Off" if action_now == "Off" else f"{rate:.3f} mL/hr",
                        "pre_map": ss.get("ino_pre_map", ""),
                        "post_map": ss.get("ino_post_map", ""),
                        "target_map": ss.get("ino_target_map", 0),
                        "pre_sbp": ss.get("ino_pre_sbp", 0), "pre_dbp": ss.get("ino_pre_dbp", 0),
                        "post_sbp": ss.get("ino_post_sbp", 0), "post_dbp": ss.get("ino_post_dbp", 0),
                        "pre_si": round(ss["ino_pre_hr"] / ss["ino_pre_sbp"], 3) if ss.get("ino_pre_sbp", 0) and ss.get("ino_pre_hr", 0) else None,
                        "post_si": round(ss["ino_post_hr"] / ss["ino_post_sbp"], 3) if ss.get("ino_post_sbp", 0) and ss.get("ino_post_hr", 0) else None,
                        "pre_dsi": round(ss["ino_pre_hr"] / ss["ino_pre_dbp"], 3) if ss.get("ino_pre_dbp", 0) and ss.get("ino_pre_hr", 0) else None,
                        "post_dsi": round(ss["ino_post_hr"] / ss["ino_post_dbp"], 3) if ss.get("ino_post_dbp", 0) and ss.get("ino_post_hr", 0) else None,
                        "pre_crt": ss.get("ino_pre_crt", 0), "post_crt": ss.get("ino_post_crt", 0),
                        "pre_mental": ", ".join(ss.get("ino_pre_mental", [])),
                        "post_mental": ", ".join(ss.get("ino_post_mental", [])),
                    }
                    history = list(ss.get("ino_ward_round_changes", []))
                    history.append(entry)
                    ss["ino_ward_round_changes"] = history
                    if status_now == "Implemented":
                        selected = [x for x in ss.get("mult_inotropes_ward", []) if x != "Nil / None"]
                        if action_now == "Off":
                            selected = [x for x in selected if x != drug_label]
                        else:
                            if drug_label not in selected:
                                selected.append(drug_label)
                            ss[f"txt_ino_dose_{slug}"] = entry["new_dose"]
                            ss[f"txt_ino_rate_{slug}"] = entry["new_rate"]
                        ss["mult_inotropes_ward"] = selected
                        ss["sel_inotropes_needed"] = "Yes"
                    ss["ino_round_feedback"] = f"{status_now} {action_now.lower()} recorded for {drug_label}."

                if action == "Off":
                    st.button("Record Off / stop action", key="ino_round_off",
                              on_click=apply_ward_round, args=(agent, 0.0, 0.0, dose_unit))
                if st.session_state.get("ino_round_feedback"):
                    st.info(st.session_state["ino_round_feedback"])

                if "Desired Dose" in rad_calc_mode:
                    d = st.number_input(f"Desired dose ({dose_unit})", min_value=0.0, value=0.0, step=0.01, format="%.4f", key="calc_ino_desired_dose")
                    if d > 0:
                        st.metric("Calculated pump rate", f"{to_rate(d):.3f} mL/hr")
                        st.info(f"Dose reference: {tier(d)}")
                        st.button("Record ward-round action / apply if implemented",
                                  key="calc_ino_add_forward", on_click=apply_ward_round,
                                  args=(agent, d, to_rate(d), dose_unit))
                else:
                    r = st.number_input("Pump rate (mL/hr)", min_value=0.0, value=0.0, step=0.1, format="%.3f", key="calc_ino_reverse_rate")
                    if r > 0:
                        d = to_dose(r)
                        st.metric(f"Delivered dose ({dose_unit})", f"{d:.4f}")
                        st.info(f"Dose reference: {tier(d)}")
                        st.button("Record ward-round action / apply if implemented",
                                  key="calc_ino_add_reverse", on_click=apply_ward_round,
                                  args=(agent, d, r, dose_unit))

                with st.expander("Extended titration reference matrix"):
                    doses = {
                        "Noradrenaline": [0.05, 0.1, 0.5, 1, 2, 3],
                        "Dobutamine": [2, 5, 10, 15, 20],
                        "Dopamine": [1, 3, 5, 10, 20],
                        "Adrenaline": [0.01, 0.05, 0.1, 0.5, 0.75, 1],
                        "Vasopressin": [0.01, 0.02, 0.03, 0.04],
                    }[agent]
                    if nonweight:
                        doses = [1, 5, 10, 20, 40]
                    st.dataframe([{f"Dose ({dose_unit})": x, "Rate (mL/hr)": round(to_rate(x), 3), "Reference tier": tier(x)} for x in doses], hide_index=True, use_container_width=True)

                if agent == "Adrenaline":
                    with st.expander("Adrenaline: post-cardiac arrest care references"):
                        st.markdown("""
                        **User-supplied reference classification:** >0.5–1 mcg/kg/min, labelled *Post-cardiac arrest resuscitation care dose*.
                        This is an infusion reference category, not the ACLS cardiac-arrest IV/IO bolus regimen.

                        - Peberdy MA, Callaway CW, Neumar RW, et al. *Part 9: Post–Cardiac Arrest Care: 2010 American Heart Association Guidelines for CPR and ECC*. Circulation. 2010;122(18 suppl 3):S768–S786. DOI: [10.1161/CIRCULATIONAHA.110.971002](https://doi.org/10.1161/CIRCULATIONAHA.110.971002).
                        - Rittenberger JC, Callaway CW. *Post-cardiac arrest management in adults*. UpToDate, accessed 15 September 2020 (citation supplied by user).
                        - Manufacturer's prescribing information: confirm the specific product and indication.

                        **Source distinction:** These citations are retained as requested; the precise >0.5–1 mcg/kg/min *post-arrest* classification has not been verified from the cited AHA paper. Manufacturer labelling supports a broader IV infusion range for septic shock, not this specific post-arrest tier.
                        """)

            st.markdown("---")

        if st.session_state.get("sel_inotropes_needed") == "Yes":
            # Current/post observations use the same fields and calculations.
            ino_observation_inputs(
                "post",
                "Current / Post-adjustment Observations")


        with st.expander("Ward-round Inotrope Adjustments", expanded=True):
            changes = st.session_state.get("ino_ward_round_changes", [])
            if changes:
                st.dataframe(changes, hide_index=True, use_container_width=True)
            else:
                st.caption("No ward-round changes recorded.")

        st.markdown("### 📋 Live Active Inotropes & Vasopressors Summary")

        st.caption(
            "⚡ All vasopressors selected above are automatically "
            "compiled into your live active medication list:"
        )

        ino_act_list = st.session_state.get("mult_inotropes_ward", [])
        active_ino_items = [
            x for x in ino_act_list
            if x != "Nil / None"
        ]

        ino_rem_text = st.session_state.get(
            "txt_inotropes_remarks", ""
        ).strip()

        if active_ino_items:

            summary_parts = []

            for item_name in active_ino_items:

                k_s = (
                    item_name.lower()
                    .replace(" ", "_")
                    .replace("/", "_")
                )

                d_v = str(
                    st.session_state.get(
                        f"txt_ino_dose_{k_s}", ""
                    ) or ""
                ).strip()

                r_v = str(
                    st.session_state.get(
                        f"txt_ino_rate_{k_s}", ""
                    ) or ""
                ).strip()

                item_str = item_name
                sub = []

                if d_v:
                    if not any(
                        u in d_v.lower()
                        for u in ["mcg", "mg", "u", "unit"]
                    ):
                        d_v += (
                            " u/min"
                            if "vasopressin" in item_name.lower()
                            else " mcg/kg/min"
                        )

                    sub.append(f"Dose: {d_v}")

                if r_v:
                    if not any(
                        u in r_v.lower()
                        for u in ["ml", "hr"]
                    ):
                        r_v += " mL/hr"

                    sub.append(f"Rate: {r_v}")

                if sub:
                    item_str += f" ({', '.join(sub)})"

                summary_parts.append(item_str)

            # Outside the for loop
            full_callout_str = " | ".join(summary_parts)

            if ino_rem_text:
                full_callout_str += f" [{ino_rem_text}]"

            st.success(
                "**Active Inotropes & Vasopressors (Dose & Rate):** "
                f"{full_callout_str}"
            )

        else:
            st.info("No active inotropes currently selected.")

          # ==========================================
        # RESPIRATORY & OXYGENATION MANAGEMENT
        # ==========================================

        st.subheader("🫁 Respiratory & Oxygenation")

        # Independent previous/current respiratory observations (not linked to treatment orders).
        with st.expander("FiO2 and ABG trend: previous vs current", expanded=True):
            st.caption("Previous setting and calculation first, followed by current/planned setting and calculation. Planned calculations are hypothetical unless based on a matched ABG.")
            barometric = st.number_input("Atmospheric pressure (mmHg)", min_value=500.0, max_value=800.0, value=760.0, step=1.0, key="resp_barometric")
            rq = st.number_input("Respiratory quotient (RQ)", min_value=0.6, max_value=1.2, value=0.8, step=0.05, key="resp_rq")
            respiratory_results = {}
            for title, prefix in (("Previous", "resp_prev"), ("Current / planned", "resp_curr")):
                with st.container(border=True):
                    st.markdown(f"### {title} oxygen setting")
                    modality = st.selectbox(f"{title} oxygen support", ["Not recorded", "RA (Room air)", "NPO (Nasal prongs)", "Nasal cannula", "Simple mask", "HFM", "VMO", "Venturi mask", "Non-rebreather mask", "HFNC", "NIV", "Intubated", "Other"], key=f"{prefix}_modality")
                    fio2 = st.number_input(f"{title} FiO2 (%)", min_value=0, max_value=100, value=0, step=1, key=f"{prefix}_fio2")
                    pao2 = st.number_input(f"{title} PaO2 (mmHg)", min_value=0.0, max_value=800.0, value=0.0, step=1.0, key=f"{prefix}_pao2")
                    paco2 = st.number_input(f"{title} PaCO2 (mmHg)", min_value=0.0, max_value=200.0, value=0.0, step=1.0, key=f"{prefix}_paco2")
                    if modality == "RA (Room air)" and fio2 != 21:
                        st.warning("Room air requires FiO2 21%. Set FiO2 to 21% for valid calculations.")
                    if modality == "RA (Room air)" and fio2 == 21:
                        st.caption("Room air selected (FiO2 21%).")
                    result = {"pf": None, "pao_alv": None, "aa": None}
                    if fio2 and fio2 < 21:
                        st.warning("FiO2 below 21%: verify the entered oxygen mixture.")
                    if fio2 >= 21 and (modality != "RA (Room air)" or fio2 == 21) and pao2 > 0:
                        result["pf"] = pao2 / (fio2 / 100.0)
                    if fio2 >= 21 and (modality != "RA (Room air)" or fio2 == 21) and paco2 > 0:
                        result["pao_alv"] = (fio2 / 100.0) * (barometric - 47.0) - paco2 / rq
                        if pao2 > 0:
                            result["aa"] = result["pao_alv"] - pao2
                    st.markdown("**Calculated oxygenation**")
                    for label, field, unit in (("P/F ratio", "pf", "mmHg"), ("Alveolar PO2", "pao_alv", "mmHg"), ("A-a gradient", "aa", "mmHg")):
                        val = result[field]
                        st.metric(label, f"{val:.1f} {unit}" if val is not None else "Not calculated")
                    respiratory_results[title] = result
                if title == "Previous":
                    st.markdown("### Decide next oxygen support")
                    
                    sel_oxygen_action = st.selectbox("Oxygen Support Action",[
                        "None",
                        "Initiate",
                        "Maintain",
                        "Escalate",
                        "Wean",
                        "Stop"], index=None, placeholder="Select action",
                                                     key="sel_resp_oxygen_action")
                    chk_prop_up_45 = st.checkbox("Prop up patient", value=False, key="chk_resp_propup_45")
                    
                    if sel_oxygen_action and sel_oxygen_action != "None":
                        txt_o2_target = st.text_input("Target SpO₂ / Oxygenation Aim", key="txt_resp_o2_target")
                        
                        txt_o2_remarks = st.text_area("Oxygen Escalation / Weaning Remarks", key="txt_resp_o2_remarks")
        
            # ==========================================
            # RESPIRATORY OXYGENATION TREND TABLE
            # ==========================================

            st.markdown("### 📊 Respiratory Oxygenation Trend")

            prev = respiratory_results["Previous"]
            curr = respiratory_results["Current / planned"]

            def format_resp_value(value):
                if value is None:
                    return "N/A"
                return f"{value:.1f}"

            trend_data = {
                "Parameter": [
                    "P/F Ratio",
                    "Alveolar PO₂ (mmHg)",
                    "A–a Gradient (mmHg)"
                ],
                "Previous": [
                    format_resp_value(prev["pf"]),
                    format_resp_value(prev["pao_alv"]),
                    format_resp_value(prev["aa"])
                ],
                "Current / Planned": [
                    format_resp_value(curr["pf"]),
                    format_resp_value(curr["pao_alv"]),
                    format_resp_value(curr["aa"])
                ]
            }

            st.dataframe(
                trend_data,
                hide_index=True,
                use_container_width=True
            )


            # ===== NEBULISATION MANAGEMENT =====

            st.markdown(
                "**Inpatient Nebulisation Therapy Orders (Check to Configure):**")

            c_neb1, c_neb2 = st.columns(2)

            # ===== COLUMN 1 =====
            with c_neb1:

                chk_plan_comb_neb = st.checkbox(
                    "Neb Combivent",
                    key="chk_plan_comb_neb"
                )

                if chk_plan_comb_neb:
                    sel_plan_comb_neb = st.selectbox(
                        "Combivent Action",
                        ["Start", "Continue", "Increase", "Reduce", "Off"],
                        index=0,
                        key="sel_plan_comb_neb"
                    )

                    sel_plan_comb_freq = st.selectbox(
                        "Combivent Freq",
                        ["4 hrly", "QID", "TDS", "BD", "STAT"],
                        key="sel_plan_comb_freq"
                    )

                chk_plan_salb_neb = st.checkbox(
                    "Neb Salbutamol",
                    key="chk_plan_salb_neb"
                )

                if chk_plan_salb_neb:
                    sel_plan_salb_neb = st.selectbox(
                        "Salbutamol Action",
                        ["Start", "Continue", "Increase", "Reduce", "Off"],
                        index=0,
                        key="sel_plan_salb_neb")

                    sel_plan_salb_freq = st.selectbox(
                        "Salbutamol Freq",
                        ["QID", "4 hrly", "2 hrly", "hrly", "STAT"],
                        key="sel_plan_salb_freq")
                    
                chk_plan_pulm_neb = st.checkbox(
                    "Neb Pulmicort",
                    key="chk_plan_pulm_neb")
                    
                if chk_plan_pulm_neb:
                    sel_plan_pulm_neb = st.selectbox(
                        "Pulmicort Action",
                        ["Start", "Continue", "Increase", "Reduce", "Off"],
                        index=0,
                        key="sel_plan_pulm_neb")

                    sel_plan_pulm_dose = st.selectbox(
                        "Pulmicort Dose",
                        ["0.5mg BD", "1mg BD", "2mg BD", "3mg BD"],
                        key="sel_plan_pulm_dose")

            # ===== COLUMN 2 =====
            with c_neb2:

                chk_plan_gtn_neb = st.checkbox("Neb GTN", key="chk_plan_gtn_neb")

                if chk_plan_gtn_neb:
                    sel_plan_gtn_neb = st.selectbox(
                        "GTN Action",
                        ["5mg PRN", "5mg QID", "Off"],
                        index=0,
                        key="sel_plan_gtn_neb")

                chk_plan_adren_neb = st.checkbox(
                    "Neb Adrenaline",
                    key="chk_plan_adren_neb")

                if chk_plan_adren_neb:
                    sel_plan_adren_neb = st.selectbox(
                        "Adrenaline Action",
                        ["STAT", "Off"],
                        index=0,
                        key="sel_plan_adren_neb")
                    
                chk_plan_saline_neb = st.checkbox("Neb Hypertonic Saline", key="chk_plan_saline_neb")
                
                if chk_plan_saline_neb:
                    sel_plan_saline_neb = st.selectbox("Hypertonic Saline Action", ["STAT", "Off"], index=0, key="sel_plan_saline_neb")




    with tab_w3:
        st.subheader("🖼️ Section 6: Radiological Investigations")
        col_rad1, col_rad2 = st.columns(2)
        with col_rad1:
            txt_cxr = st.text_area("CXR Findings", value="", key="txt_cxr", placeholder="e.g. Cardiomegaly, bilateral cephalisation, batwing pulmonary edema")
        with col_rad2:
            txt_other_rad = st.text_area("Other Imagings (CT / Echo / MRI / Ultrasound)", value="", key="txt_other_rad", placeholder="e.g. Formal Echo: LVEF 30%, severe MR, TR Vmax 3.2 m/s")
            txt_sec6_others = st.text_input("Section 6 Radiology Remarks / Additional Notes", value="", key="txt_sec6_others", placeholder="e.g. Previous imaging comparison, pending official radiologist report...")

        st.markdown("---")

        # --- Section 7: Fluid Management & Electrolytes Supplementation ---
        st.subheader("💧 Section 7: Fluid Management & Electrolytes Supplementation")
        sel_iv_fluid_given = st.selectbox("IV Fluid Given in Ward?", ["No", "Yes"], key="sel_iv_fluid_given")
        if sel_iv_fluid_given == "Yes":
            col_f1, col_f2 = st.columns(2)
            with col_f1:
                sel_fluid_type = st.selectbox("Type of Drip / IV Fluid", ["Nil / None", "NS 0.9%", "Half Saline (0.45% Saline)", "1/4 Saline", "D5W", "D10W", "Sterofundin", "Plasmalyte", "Albumin 20%", "NSD5", "NSD10", "D5HS", "D5 1/4 Saline", "D10HS", "D10 1/4 Saline", "D20%"], key="sel_fluid_type")
                dt_off_drip = st.date_input("Date Off Drip / Discontinued", value=None, format="DD/MM/YYYY", key="dt_off_drip")
                txt_ivd_regime = st.text_input("Fluid Infusion Rate & Regime", value="", key="txt_ivd_regime", placeholder="e.g. 80 mL/hr continuous, Plasmalyte 500 mL over 4 hours")
                txt_fluid_bolus = st.text_input("Fluid Bolus Administered", value="", key="txt_fluid_bolus", placeholder="e.g. Plasmalyte 250 mL STAT, NS 500 mL bolus over 30 min")

            with col_f2:
                mult_fluid_target = st.multiselect("Fluid Strategy Target (Select all that apply)", ["Nil / None", "Aim Positive", "Aim Neutral", "Aim Negative", "Slow decongestion", "Rapid decongestion", "Decongest when perfusion better"], default=["Aim Neutral"], key="mult_fluid_target")
                txt_fluid_vol_target = st.text_input("Target Net Fluid Volume (mL)", value="", key="txt_fluid_vol_target", placeholder="e.g. Net -500 mL/24h, Neutral balance (0 mL/24h)")
                txt_fluid_mgmt_plan = st.text_area("Fluid Management Plan & Remarks", value="", key="txt_fluid_mgmt_plan", placeholder="e.g. Step down IV Frusemide 40mg BD, restrict oral fluid 1.5L/24h")
                
    
    # ===== DRAINAGE / ASPIRATE CHART =====

        st.markdown("#### 💧 Drainage / Aspirate Chart")

        chk_drainage = st.checkbox(
            "Drainage / Aspirate Present",
            key="chk_drainage"
        )

        if chk_drainage:

            col_d1, col_d2, col_d3 = st.columns(3)

            with col_d1:
                sel_drain_type = st.selectbox(
                    "Drainage Type",
                    [
                        "Chest Drain",
                        "Peritoneal Drain",
                        "NG Aspirate",
                        "Nephrostomy",
                        "Other"
                    ],
                    key="sel_drain_type"
                )

            with col_d2:
                num_drain_output = st.number_input(
                    "Drainage Output (mL/24h)",
                    min_value=0,
                    max_value=20000,
                    value=0,
                    key="num_drain_output"
                )

            with col_d3:
                sel_drain_appearance = st.selectbox(
                    "Drainage Appearance",
                    [
                        "Not Specified",
                        "Serous",
                        "Haemoserous",
                        "Bloodstained",
                        "Purulent",
                        "Bilious",
                        "Frank blood",
                        "Milky",
                        "Other"
                    ],
                    key="sel_drain_appearance"
                )

            txt_drain_remarks = st.text_area(
                "Drainage / Aspirate Remarks",
                key="txt_drain_remarks",
                height=80
            )

        # ===== ELECTROLYTES REFERENCE =====

        st.markdown("#### 🧪 Electrolytes Reference Guide Table")

        st.table({
            "Electrolyte": [
                "Potassium (K+)",
                "Magnesium (Mg2+)",
                "Phosphate (PO4)",
                "Calcium (Ca2+)"
            ],
            "High Risk Patient Target": [
                "4.0 – 4.5 mmol/L",
                "1.0 – 1.5 mmol/L",
                "0.8 – 1.5 mmol/L",
                "2.20 – 2.45 mmol/L"
            ],
            "Usual Patient Target": [
                "3.5 – 5.0 mmol/L",
                "0.8 – 1.0 mmol/L",
                "0.8 – 1.5 mmol/L",
                "2.15 – 2.45 mmol/L"
            ]
        })

        st.markdown("---")


        st.markdown("---")
        # --- Section 8B: Highest Oxygen Therapy During Ward Stay / Admission ---
        st.subheader("🫁 Highest Oxygen Therapy During Ward Stay / Admission")
        
        st.caption("⚡ Record highest oxygen modality, FiO2/flow rate, and duration required during ward stay or admission:")
        col_ho1, col_ho2 = st.columns(2)
        with col_ho1:
            sel_max_o2 = st.selectbox(
            "Highest Oxygen Modality Required in Ward",
                ["Room Air", "Nasal Cannula (NC)", "Venturi Mask", "High Flow Mask (HFM)", "High Flow Nasal Cannula (HFNC)", "Non-Invasive Ventilation (NIV / BiPAP / CPAP)", "Mechanical Ventilation (EETT / Intubated)"],
                key="sel_max_o2"
            )
            txt_max_fio2 = st.text_input("Highest FiO2 / Flow Rate", value="", key="txt_max_fio2", placeholder="e.g. 60%, 40L/min, 15L/min, 21%")
            txt_o2_duration = st.text_input("Duration at Highest Oxygenation", value="", key="txt_o2_duration", placeholder="e.g. 2 days, 24 hours")
            
        st.markdown("**🌬️ Low-Flow Oxygen Weaning Milestone:**")
        dt_o2_weaned = st.date_input("Date Weaned to Low-Flow O2 / Room Air", value=None, format="DD/MM/YYYY", key="dt_o2_weaned")
        txt_o2_weaned_detail = st.text_input("Oxygen Weaning Details", value="", key="txt_o2_weaned_detail", placeholder="e.g. Weaned to NC 2L/min on 07/12/2026, maintaining SpO2 > 95%")

        with col_ho2:
            sel_o2_conc = st.selectbox("Oxygen Concentrator / Domiciliary O2 Needed on Discharge?", ["No", "Yes"], key="sel_o2_conc")
            txt_o2_conc_dur = st.text_input("Concentrator Flow & Duration Details", value="", key="txt_o2_conc_dur", placeholder="e.g. NC 2L/min overnight, 2L/min PRN")

        st.markdown("---")

    with tab_w4:
        st.subheader("🥗 Section 9: Diet, Nutrition & Enteral Calculator")
        
    # Height & Weight Auto-Calculator
        c_nw1, c_nw2, c_nw3 = st.columns(3)
    
        with c_nw1:
            num_pt_height_cm = st.number_input("Patient Height (cm)", min_value=100.0, max_value=250.0, value=float(st.session_state.get("num_pt_height_cm", 165.0)), step=0.5, key="num_pt_height_cm")
        with c_nw2:
            num_pt_weight_kg = st.number_input("Patient Actual Weight (kg)", min_value=10.0, max_value=250.0, value=float(st.session_state.get("num_pt_weight_kg", 60.0)), step=0.5, key="num_pt_actual_wt_diet")
        with c_nw3:
            is_female = 'f' in str(st.session_state.get('age_sex', '')).lower() or 'female' in str(st.session_state.get('age_sex', '')).lower()
            calc_ibw = round(45.5 + 0.91 * (num_pt_height_cm - 152.4), 1) if is_female else round(50.0 + 0.91 * (num_pt_height_cm - 152.4), 1)
            calc_abw = round(calc_ibw + 0.4 * (num_pt_weight_kg - calc_ibw), 1) if num_pt_weight_kg > calc_ibw else num_pt_weight_kg
            st.metric("Ideal Weight (IBW)", f"{calc_ibw} kg", delta=f"Adjusted (ABW): {calc_abw} kg")
        
            rad_wt_basis = st.radio("Select Weight Basis for Nutritional Targets:", ["Actual Weight", "Adjusted Body Weight (ABW)", "Ideal Body Weight (IBW)"], key="rad_wt_basis")
            sel_wt = num_pt_weight_kg if rad_wt_basis == "Actual Weight" else (calc_abw if "Adjusted" in rad_wt_basis else calc_ibw)

        col_nut1, col_nut2 = st.columns(2)
        with col_nut1:
            txt_nut_fluid = st.text_input("Fluid Target / Balance", value="", key="txt_nut_fluid", placeholder="e.g. 1.5L / 24h or Restricted 1.2L")
            num_nut_protein = st.number_input("Protein Target (g/kg/day)", min_value=0.4, max_value=2.5, value=1.2, step=0.1, key="num_nut_protein")
            tot_protein = round(sel_wt * num_nut_protein, 1)
            st.caption(f"⚡ Calculated Total Daily Protein: **{tot_protein} g/day** ({sel_wt} kg × {num_nut_protein} g/kg)")

            num_nut_carbs = st.number_input("Carbohydrates Target (g/kg/day)", min_value=1.0, max_value=7.0, value=3.0, step=0.5, key="num_nut_carbs")
            tot_carbs = round(sel_wt * num_nut_carbs, 1)
        
        
        st.caption(f"⚡ Calculated Total Daily Carbs: **{tot_carbs} g/day**")

        with col_nut2:
            num_nut_fat = st.number_input("Fat Target (g/kg/day)", min_value=0.5, max_value=2.5, value=1.0, step=0.1, key="num_nut_fat")
            tot_fat = round(sel_wt * num_nut_fat, 1)
            
        st.caption(f"⚡ Calculated Total Daily Fat: **{tot_fat} g/day**")

        num_nut_cal = st.number_input("Calories Target (kcal/kg/day)", min_value=10.0, max_value=45.0, value=25.0, step=1.0, key="num_nut_cal")
        tot_cal = round(sel_wt * num_nut_cal, 0)
        st.caption(f"⚡ Calculated Total Daily Calories: **{tot_cal} kcal/day** (*70% in first 48 hrs = {round(tot_cal*0.7,0)} kcal*)")

        txt_nut_remarks = st.text_input("Nutritional Plan Remarks", value="", key="txt_nut_remarks", placeholder="e.g. Enteral feeding formula Nepro HP 200ml 4 hourly, step up as tolerated")

        st.markdown("**Swallowing Test / Speech Therapy (ST) Status:**")
        sel_swallowing_test = st.selectbox("Swallowing Test / ST Status", ["Not Done", "Pass (Oral Diet Allowed)", "Failed / NPO / Speech Therapy Referral"], key="sel_swallowing_test")

        st.markdown("---")

        st.subheader("🩸 Glucose monitoring and glycemic mx")
        c_dm1, c_dm2 = st.columns(2)
        with c_dm1:
            txt_so_dxt_target = st.text_input("Target DXT Range (mmol/L)", value="4.0 - 10.0 mmol/L", key="txt_so_dxt_target")
            sel_dxt_freq = st.selectbox("DXT Monitoring Frequency", ["OFF", "QID", "TDS", "BD", "OD", "4 hrly", "2 hrly", "1 hrly", "hrly"], key="sel_dxt_freq")
            sel_inpatient_glycemic_regime = st.selectbox("Inpatient Glycemic Regime", ["None / Not Required", "OHA Only", "Basal Regime", "Basal Plus", "Basal-Bolus Regime", "VRII Infusion", "Fixed Rate Insulin Infusion", "Pre-mixed Mixtard BD"], key="sel_inpatient_glycemic_regime")
        if sel_inpatient_glycemic_regime == "Fixed Rate Insulin Infusion":
            txt_fixed_rate_dose = st.text_input("Fixed Rate Infusion Rate / Dose", value="", key="txt_fixed_rate_dose", placeholder="e.g. Actrapid 2 units/hr fixed infusion")
        
        st.markdown("**1. Basal / Intermediate Insulin Selection:**")
        c_b1, c_b2 = st.columns([1.5, 1])
        
        with c_b1:
            sel_basal_type = st.selectbox("Basal Agent & Timing", ["None / Off", "SC Insulatard BD", "SC Insulatard ON", "SC Insulatard OM", "SC Glargine OM", "SC Glargine ON", "SC Glargine BD", "SC Mixtard BD", "SC Mixtard OM/ON"], key="sel_basal_type")
        with c_b2:
            txt_basal_dose_val = st.text_input("Basal Dosage Details", value="", key="txt_basal_dose_val", placeholder="e.g. 14 units")

        st.markdown("**2. Prandial / Short-Acting Insulin Selection:**")
        c_pr1, c_pr2 = st.columns([1.5, 1])
        with c_pr1:
            sel_type2_act = st.selectbox("Short-Acting Agent & Timing", ["None / Off", "SC Actrapid TDS", "SC Novorapid TDS", "SC Actrapid pre-breakfast", "SC Actrapid pre-lunch", "SC Actrapid pre-dinner", "SC Novorapid pre-breakfast", "SC Novorapid pre-lunch", "SC Novorapid pre-dinner", "As per top-up chart"], key="sel_type2_act")
        with c_pr2:
            txt_prandial_dose_val = st.text_input("Prandial Dosage Details", value="", key="txt_prandial_dose_val", placeholder="e.g. 6 units")

        st.markdown("**3. VRII Infusion Selection:**")
        
        c_vr_a, c_vr_b = st.columns([1.5, 1])
        with c_vr_a:
            sel_vrii_action = st.selectbox("VRII Action", ["None / Off", "Cont VRII", "Increase VRII to Scale", "Reduce VRII to Scale", "Off VRII"], key="sel_vrii_action")
        with c_vr_b:
            txt_vrii_scale_val = st.text_input("Scale / Dosage Details", value="", key="txt_vrii_scale_val", placeholder="e.g. Scale 2 [0.05 u/kg/hr]")
            
            sel_discharge_glycemic_plan = st.multiselect("Long Term Glycemic Plan on Discharge", ["BIDs", "OHA Only", "Mixtard Regime", "Basal-Bolus Regime", "Diet Control Only"], key="sel_discharge_glycemic_plan")
            txt_dis_glycemic_dose_val = st.text_input("Discharge Glycemic Dosage Details", value="", key="txt_dis_glycemic_dose_val", placeholder="e.g. Glargine 12u ON + Metformin 500mg")

                                                      
        # ===== DXT TOP-UP CHART =====

        st.markdown("### 💉 DXT Top-Up Chart")

        sel_rapid_insulin = st.selectbox(
            "Insulin Type",
            ["SC Actrapid", "SC Novorapid"],
            key="sel_dxt_insulin"
        )

        sel_dxt_chart = st.selectbox(
            "Chart Type",
            ["Chart 1", "Chart 2", "Custom"],
            key="sel_dxt_chart"
        )

        dxt_summary = ""

        # ===== CHART 1 =====
        if sel_dxt_chart == "Chart 1":

            st.markdown("#### Chart 1")

            c1, c2 = st.columns(2)

            with c1:
                dxt_c1_a = st.number_input(
                    "8 - 12 mmol/L",
                    min_value=0,
                    max_value=50,
                    value=0,
                    key="dxt_c1_a"
                )

                dxt_c1_b = st.number_input(
                    "12.1 - 16 mmol/L",
                    min_value=0,
                    max_value=50,
                    value=6,
                    key="dxt_c1_b"
                )

            with c2:
                dxt_c1_c = st.number_input(
                    "16.1 - 20 mmol/L",
                    min_value=0,
                    max_value=50,
                    value=8,
                    key="dxt_c1_c"
                )

                dxt_c1_d = st.number_input(
                    "20.1 - 24 mmol/L",
                    min_value=0,
                    max_value=50,
                    value=10,
                    key="dxt_c1_d"
                )

            st.warning(">24 mmol/L : Inform MO")

            dxt_summary = (
                f"{sel_rapid_insulin} - Chart 1\n"
                f"8 - 12 mmol/L: {dxt_c1_a} units\n"
                f"12.1 - 16 mmol/L: {dxt_c1_b} units\n"
                f"16.1 - 20 mmol/L: {dxt_c1_c} units\n"
                f"20.1 - 24 mmol/L: {dxt_c1_d} units\n"
                ">24 mmol/L: Inform MO"
            )

        # ===== CHART 2 =====
        elif sel_dxt_chart == "Chart 2":

            st.markdown("#### Chart 2")

            dxt_c2_a = st.number_input(
                "8 - 14 mmol/L",
                min_value=0,
                max_value=50,
                value=4,
                key="dxt_c2_a"
            )

            dxt_c2_b = st.number_input(
                "14.1 - 20 mmol/L",
                min_value=0,
                max_value=50,
                value=6,
                key="dxt_c2_b"
            )

            dxt_c2_c = st.number_input(
                "20.1 - 24 mmol/L",
                min_value=0,
                max_value=50,
                value=8,
                key="dxt_c2_c"
            )

            st.warning(">24 mmol/L : Inform MO")

            dxt_summary = (
                f"{sel_rapid_insulin} - Chart 2\n"
                f"8 - 14 mmol/L: {dxt_c2_a} units\n"
                f"14.1 - 20 mmol/L: {dxt_c2_b} units\n"
                f"20.1 - 24 mmol/L: {dxt_c2_c} units\n"
                ">24 mmol/L: Inform MO"
            )

        # ===== CUSTOM CHART =====
        elif sel_dxt_chart == "Custom":

            st.markdown("#### Custom DXT Top-Up Chart")

            txt_dxt_custom = st.text_area(
                "Custom DXT Top-Up Chart",
                key="txt_dxt_custom",
                height=120
            )

            dxt_summary = (
                f"{sel_rapid_insulin} - Custom Chart\n"
                f"{txt_dxt_custom.strip() or 'Not specified'}"
            )

                                                      
                                                                            
        if sel_inpatient_glycemic_regime == "VRII Infusion":
            col_vr1, col_vr2 = st.columns(2)
            with col_vr1:
                sel_vrii_scale = st.selectbox("VRII Scale (1–8 / Custom)", ["Scale 1", "Scale 2", "Scale 3", "Scale 4", "Scale 5", "Scale 6", "Scale 7", "Scale 8", "Custom Scale"], key="sel_vrii_scale")
                st.caption("⚡ **Fixed VRII Scale Unit**: `units/kg/hr` + Basal Insulin")
            with col_vr2:
                txt_vrii_custom_regime = st.text_input("Custom VRII Regime / Adjustment Details", value="", key="txt_vrii_custom_regime", placeholder="e.g. Start VRII Scale 2 at 0.05 u/kg/hr, top-up Glargine 12u ON")
            
                txt_vrii_remarks = st.text_input("VRII / Glycemic Adjustment Remarks", value="", key="txt_vrii_remarks", placeholder="e.g. Adjust VRII scale if DXT > 14 mmol/L persistently")

        st.markdown("---")

        # --- Section 10: Renal Replacement Therapy (RRT) & Dialysis ---
        st.subheader("🩸 Section 10: Renal Replacement Therapy (RRT) & Dialysis")

        sel_dialysis_needed = st.selectbox("Inpatient Dialysis / RRT Required?", ["No", "Yes"], key="sel_dialysis_needed")

        if sel_dialysis_needed == "Yes":
            col_d1, col_d2 = st.columns(2)
            with col_d1:
                sel_dialysis_mode = st.selectbox("Dialysis Mode", [
                "IHD (Intermittent Hemodialysis)",
                "SLEDD-F / SLED (Sustained Low-Efficiency Diafiltration)",
                "SCUF (Slow Continuous Ultrafiltration)",
                "CRRT (CVVH / CVVHD / CVVHDF)",
                "Special regime Hemoperfusion",
                "Acute PD",
                "PD Cycler",
                "Continue own PD via Tenckhoff",
                "Conservative / Non-Dialysis"
            ], key="sel_dialysis_mode")
                c_vas1, c_vas2 = st.columns(2)
                with c_vas1:
                    sel_vascatheter = st.selectbox("Vascular Access / Catheter Site", ["None / Not Applicable", "Right IJC", "Left IJC", "Right Femoral", "Left Femoral", "Cuffed Catheter (Permcath)", "AVF (AV Fistula)"], key="sel_vascatheter")
                dt_line_in = st.date_input("Line / Catheter Insertion Date", value=None, format="DD/MM/YYYY", key="dt_line_in")
                dt_line_out = st.date_input("Line / Catheter Removal Date", value=None, format="DD/MM/YYYY", key="dt_line_out")
                with c_vas2:
                    dt_hd_start = st.date_input("HD / Dialysis Start Date", value=None, format="DD/MM/YYYY", key="dt_hd_start")
                dt_hd_complete = st.date_input("HD / Dialysis Complete Date", value=None, format="DD/MM/YYYY", key="dt_hd_complete")
                dt_dialysis = st.date_input("Dialysis Date", value=None, format="DD/MM/YYYY", key="dt_dialysis")
                with col_d2:
                    sel_renal_recovery = st.selectbox("Renal Recovery Status", ["Full Recovery", "Partial Recovery", "No Recovery / Dialysis Dependent", "Pending Assessment"], key="sel_renal_recovery")
                txt_dialysis_access = st.text_input("Vascular Access & Dialysis Notes", value="", key="txt_dialysis_access", placeholder="e.g. Right Femoral Mahurkar catheter / Right Arm AVF, 4 hours session, UF target 2.0L")

            txt_sec10_others = st.text_input("Section 10 Dialysis Remarks / Additional RRT Notes", value="", key="txt_sec10_others")

        st.markdown("---")

        # ===== SECTION 11: INPATIENT PROCEDURES =====

        st.subheader("💉 Section 11: Inpatient Invasive & Bedside Procedures")

        col_pr1, col_pr2 = st.columns(2)

        # ===== COLUMN 1 =====

        with col_pr1:

            # PLEURAL TAP / ICD

            chk_proc_pleural = st.checkbox(
                "Pleural Tap / Intercostal Drain (ICD)",
                key="chk_proc_pleural"
            )

            if chk_proc_pleural:

                sel_pleural_drain_type = st.selectbox(
                    "Pleural Drainage Type",
                    [
                        "Pigtail",
                        "Modified pigtail (CVL)",
                        "Chest tube (ICD)",
                        "Diagnostic Pleural Tap Only"
                    ],
                    key="sel_pleural_drain_type"
                )

                c_p_in, c_p_out = st.columns(2)

                dt_pleural_in = c_p_in.date_input(
                    "Line In / Insertion Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_pleural_in"
                )

                dt_pleural_out = c_p_out.date_input(
                    "Line Out / Removal Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_pleural_out"
                )

                txt_pleural_remarks = st.text_input(
                    "Pleural Fluid Analysis & Drainage Remarks",
                    value="",
                    key="txt_pleural_remarks",
                    placeholder="e.g. Exudative, Light's criteria met, 800 mL straw-colored fluid drained"
                )

            # PERICARDIOCENTESIS

            chk_proc_pericardio = st.checkbox(
                "Pericardiocentesis",
                key="chk_proc_pericardio"
            )

            if chk_proc_pericardio:

                dt_pericardio = st.date_input(
                    "Procedure Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_pericardio"
                )

                txt_pericardio_remarks = st.text_input(
                    "Pericardial Fluid Result & Remarks",
                    value="",
                    key="txt_pericardio_remarks",
                    placeholder="e.g. 350 mL serosanguinous fluid drained, PCR TB negative"
                )

            # PERITONEAL DRAINAGE

            chk_proc_ascitic = st.checkbox(
                "Peritoneal Drainage / Paracentesis",
                key="chk_proc_ascitic"
            )

            if chk_proc_ascitic:

                c_ain, c_aout = st.columns(2)

                dt_ascitic_in = c_ain.date_input(
                    "Line In Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_ascitic_in"
                )

                dt_ascitic_out = c_aout.date_input(
                    "Line Out Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_ascitic_out"
                )

                txt_ascitic_remarks = st.text_input(
                    "Ascitic Drain Remarks / SAAG Result",
                    value="",
                    key="txt_ascitic_remarks",
                    placeholder="e.g. SAAG > 1.1 g/dL, PMN < 250/uL"
                )

        # ===== COLUMN 2 =====

        with col_pr2:

            # LUMBAR PUNCTURE

            chk_proc_lumbar = st.checkbox(
                "Lumbar Puncture (LP)",
                key="chk_proc_lumbar"
            )

            if chk_proc_lumbar:

                dt_lp = st.date_input(
                    "LP Procedure Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_lp"
                )

                txt_lp_remarks = st.text_input(
                    "CSF Analysis Results",
                    value="",
                    key="txt_lp_remarks",
                    placeholder="e.g. CSF findings"
                )

            # BONE MARROW PROCEDURE

            chk_proc_bmat = st.checkbox(
                "Bone Marrow Aspiration & Trephine (BMAT)",
                key="chk_proc_bmat"
            )

            if chk_proc_bmat:

                dt_bmat = st.date_input(
                    "BMAT Procedure Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_bmat"
                )

                txt_bmat_remarks = st.text_input(
                    "BMAT Site & Result Remarks",
                    value="",
                    key="txt_bmat_remarks",
                    placeholder="e.g. Right posterior superior iliac spine BMAT done"
                )

            # CENTRAL VENOUS LINE

            chk_proc_cvl = st.checkbox(
                "Central Venous Line (CVL)",
                key="chk_proc_cvl"
            )

            if chk_proc_cvl:

                c_cin, c_cout = st.columns(2)

                dt_cvl_in = c_cin.date_input(
                    "Line In Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_cvl_in"
                )

                dt_cvl_out = c_cout.date_input(
                    "Line Out Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key="dt_cvl_out"
                )

                txt_cvl_remarks = st.text_input(
                    "CVL Line Site & Remarks",
                    value="",
                    key="txt_cvl_remarks",
                    placeholder="e.g. Right Internal Jugular CVL, line intact, no infection"
                )

        # ===== SECTION 11 ADDITIONAL REMARKS =====

        txt_sec11_others = st.text_input(
            "Section 11 Procedures Remarks / Additional Procedure Notes",
            value="",
            key="txt_sec11_others",
            placeholder="e.g. Post-procedure chest X-ray result, lab/cytology results pending..."
        )

        st.markdown("---")


     # ===== SECTION 12: RESUSCITATION STATUS =====

        st.subheader(
            "📜 Section 12: Resuscitation Status Recommended by Medical Team"
        )

        col_res1, col_res2 = st.columns(2)

        with col_res1:

            sel_resus_main = st.selectbox(
                "Resuscitation Code Directive Recommended",
                [
                    "Full Code",
                    "DNAR and Comfort Care",
                    "Intubate but no CPR",
                    "Undecided"
                ],
                key="sel_resus_main"
            )

            mult_continue_tx = []

            if sel_resus_main in [
                "DNAR and Comfort Care",
                "Intubate but no CPR"
            ]:

                st.markdown(
                    "**Medical Treatments to Continue (Select all that apply):**"
                )

                mult_continue_tx = st.multiselect(
                    "Continue Active Therapy",
                    [
                        "Antibiotics Therapy",
                        "IV Fluids & Hydration",
                        "Enteral / Oral Feeding",
                        "Inotropes / Vasopressors Support",
                        "Renal Replacement / Dialysis",
                        "NIV / HFNC Oxygenation",
                        "Opioids / Palliative Pain Management",
                        "Palliative Care Referral"
                    ],
                    default=[
                        "Antibiotics Therapy",
                        "IV Fluids & Hydration",
                        "Enteral / Oral Feeding"
                    ],
                    key="mult_continue_tx"
                )

        with col_res2:

            txt_resus_discussion = st.text_area(
                "Family Discussion Notes & Ceiling of Care Remarks",
                value="",
                key="txt_resus_discussion",
                placeholder="e.g. Document ceiling-of-care discussion"
            )

        txt_sec12_others = st.text_input(
            "Section 12 Resuscitation Remarks / Additional Directives",
            value="",
            key="txt_sec12_others",
            placeholder="e.g. Next-of-kin contact and additional directives"
        )

        st.markdown("---")


    # ===== TAB 5: WARD ROUND MANAGEMENT =====

    with tab_w5:
        st.subheader(
            "🧪 Planned Repeat Investigations & Structured Management Plan"
        )

        st.caption(
            "⚡ Specify planned repeat laboratory tests, "
            "imaging and management goals before ward rounds:"
        )

        col_plan_a, col_plan_b = st.columns(2)

        with col_plan_a:

            st.markdown(
                "**🧪 Planned Repeat Laboratory Investigations**"
            )
            
            dt_plan_ix_date_1 = st.date_input(
                "Target Date for Repeat Labs #1",
                value=None,
                format="DD/MM/YYYY",
                key="dt_plan_ix_date_1"
            )

            mult_plan_ix_1 = st.multiselect(
                "Select Labs to Repeat #1",
                [
                    "FBC",
                    "RP (Urea / Creat / Electrolytes)",
                    "Calcium",
                    "Magnesium",
                    "Phosphate",
                    "Coagulation Profile (PT/aPTT/INR)",
                    "LFT",
                    "ABG",
                    "VBG",
                    "Lactate",
                    "CRP",
                    "Blood C&S",
                    "Urine C&S",
                    "Sputum C&S"
                ],
                key="mult_plan_ix_1"
            )


            dt_plan_ix_date_2 = st.date_input("Target Date for Repeat Labs #2", value=None, format="DD/MM/YYYY", key="dt_plan_ix_date_2")
            mult_plan_ix_2 = st.multiselect("Select Labs to Repeat #2", ["FBC", "RP (Urea / Creat / Electrolytes)", "Calcium", "Magnesium", "Phosphate", "Coagulation Profile (PT/aPTT/INR)", "LFT", "ABG", "VBG", "Lactate", "CRP", "Blood C&S", "Urine C&S", "Sputum C&S"], key="mult_plan_ix_2")
            txt_plan_ix_special = st.text_input("Special Tests / Remarks", value="", key="txt_plan_ix_special", placeholder="e.g. Trop I, ProBNP, TFT, Serum Cortisol, ANA, C3/C4, RF")
            st.text_input("Repeat Labs", key="txt_rpt_labs")
            st.date_input("Repeat Labs Date", key="dt_rpt_labs")

            st.markdown("**🖼️ Planned Repeat Imaging**")
            dt_plan_img_date_1 = st.date_input("Target Date for Imaging #1", value=None, format="DD/MM/YYYY", key="dt_plan_img_date_1")
            mult_plan_img_1 = st.multiselect("Select Imaging to Obtain #1", ["CXR", "CT Brain", "CECT Thorax", "CECT TAP", "CTPA", "CECT Brain", "USG KUB", "USG Abdomen"], key="mult_plan_img_1")

            dt_plan_img_date_2 = st.date_input("Target Date for Imaging #2", value=None, format="DD/MM/YYYY", key="dt_plan_img_date_2")
            mult_plan_img_2 = st.multiselect("Select Imaging to Obtain #2", ["CXR", "CT Brain", "CECT Thorax", "CECT TAP", "CTPA", "CECT Brain", "USG KUB", "USG Abdomen"], key="mult_plan_img_2")
            txt_plan_img_remarks = st.text_input("Imaging Remarks / Urgency", value="", key="txt_plan_img_remarks", placeholder="e.g. Rule out pulmonary embolism, compare with prior CT")
            st.text_input("Other Repeat Imaging",
            key="txt_rpt_imaging"
            )
            st.date_input(
            "Repeat Imaging Date",
            key="dt_rpt_imaging")

        with col_plan_b:

            st.markdown("### 📋 Ward Round Management")
        st.caption("2) Circulatory & CVS (Inotropes & MAP):")
        
        sel_plan_ino_action = st.selectbox("Inotropic Support Action", ["Keep Same", "Up", "Reduce", "Off"], key="sel_plan_ino_action")
        txt_plan_ino_type = st.text_input("Inotrope Type / Agent(s)", value="", key="txt_plan_ino_type", placeholder="e.g. IV Noradrenaline / Dobutamine")
        c_ino_init, c_ino_final = st.columns(2)
        
        with c_ino_init:
            txt_plan_ino_init_dose = st.text_input("Initial Dose & Infusion Rate", value="", key="txt_plan_ino_init_dose", placeholder="e.g. Noradrenaline 0.1 mcg/kg/min (8 mL/hr)")
            txt_plan_ino_pre_vitals = st.text_input("Pre-Adjustment Vitals (MAP, BP, HR, CRT)", value="", key="txt_plan_ino_pre_vitals", placeholder="e.g. MAP 58, BP 88/42, HR 110, CRT 3s")
        
        with c_ino_final:
            txt_plan_ino_final_dose = st.text_input("Final Dose After Adjustment", value="", key="txt_plan_ino_final_dose", placeholder="e.g. Noradrenaline 0.05 mcg/kg/min (4 mL/hr)")
            txt_plan_ino_post_vitals = st.text_input("Post-Adjustment Vitals (MAP, BP, HR, CRT)", value="", key="txt_plan_ino_post_vitals", placeholder="e.g. MAP 68, BP 115/72, HR 86, CRT 1.5s")
            txt_plan_ino_notes = st.text_input("Inotropic Plan / Titration Remarks", value="", key="txt_plan_ino_notes", placeholder="e.g. Wean off if MAP > 65 mmHg persistently")
            num_plan_target_map = st.number_input("Target MAP (mmHg)", min_value=0.0, max_value=120.0, value=65.0, step=5.0, key="num_plan_target_map")
            num_plan_target_dbp = st.number_input("Target DBP (mmHg)", min_value=0.0, max_value=120.0, value=50.0, step=5.0, key="num_plan_target_dbp")

        chk_arrhythmia_plan = st.checkbox(
            "3) Cardiac Arrhythmia Management Required",
            key="chk_arrhythmia_plan"
        )

        if chk_arrhythmia_plan:

            c_ar1, c_ar2 = st.columns(2)

            with c_ar1:
                sel_plan_digoxin = st.selectbox(
                    "IV Digoxin Dose",
                    [
                        "None",
                        "0.0625 mg STAT bolus",
                        "0.125 mg STAT bolus",
                        "0.25 mg STAT bolus",
                        "0.5 mg STAT bolus"
                    ],
                    key="sel_plan_digoxin"
                )

                sel_plan_amiodarone = st.selectbox(
                    "IV Amiodarone (Max 1.2g/day)",
                    [
                        "None",
                        "150 mg STAT bolus",
                        "300 mg STAT bolus over 10 min",
                        "150 mg over 1 hr infusion",
                        "300 mg over 1 hr infusion",
                        "600 mg over 23 hr infusion",
                        "900 mg over 23 hr infusion"
                    ],
                    key="sel_plan_amiodarone"
                )

            with c_ar2:
                sel_plan_verapamil = st.selectbox(
                    "IV Verapamil",
                    [
                        "None",
                        "2.5-5 mg PRN STAT",
                        "Regular dose 40-80mg TDS"
                    ],
                    key="sel_plan_verapamil"
                )

                txt_cardioversion = st.text_input(
                    "Cardioversion / Rate Control Notes",
                    value="",
                    key="txt_cardioversion"
                )

                txt_plan_arrhythmia_custom = st.text_input(
                    "Arrhythmia Custom Remarks / Notes",
                    value="",
                    key="txt_plan_arrhythmia_custom"
                )

        st.caption("4) Fluid Management Strategy:")
        
        rad_fluid_goal = st.radio("Fluid Goal", ["Decongestion", "Fluid Maintenance"], horizontal=True, key="rad_fluid_goal")
        sel_plan_decongest_method = st.selectbox("Decongestion Method", ["Slow decongest", "Fast decongest", "Decongest when perfusion better later", "Not for decongestion"], key="sel_plan_decongest_method")
        txt_plan_fluid_bolus_maint = st.text_input("Fluid Bolus or Maintenance Details", value="", key="txt_plan_fluid_bolus_maint", placeholder="e.g. Plasmalyte 500 mL STAT OR Normal Saline 1L / 24h maintenance")
        mult_plan_diuretics = st.multiselect("Diuretics Selection", ["IV Frusemide", "Oral Frusemide", "Oral Spironolactone", "Oral HCTZ", "Oral Acetazolamide", "IV Acetazolamide", "Oral Bumetanide"], key="mult_plan_diuretics")
        txt_plan_diuretics_dose = st.text_input("Diuretics Dose & Titration Schedule", value="", key="txt_plan_diuretics_dose", placeholder="e.g. IV Frusemide 40mg BD + Oral Spironolactone 25mg OD")
        txt_plan_fluid_custom = st.text_input("Fluid Management Remarks", value="", key="txt_plan_fluid_custom")

        st.caption("5) Glycemic Management:")
        
        cur_glyc_reg = st.session_state.get('sel_inpatient_glycemic_regime', 'OHA Only')
        st.info(f"**Current Inpatient Glycemic Regime:** `{cur_glyc_reg}`")
        sel_plan_glycemic_action = st.selectbox("Glycemic / Insulin Action", ["None / Not Required", "Keep same scale / Cont same regime", "Increase VRII to Scale...", "Reduce VRII to Scale...", "Off VRII", "Increase SC Insulin", "Reduce SC Insulin", "Off Insulin / Diet Only"], key="sel_plan_glycemic_action")
        txt_plan_glycemic_dose = st.text_input("Glycemic / Insulin Target Dose Details", value="", key="txt_plan_glycemic_dose", placeholder="e.g. Increase Glargine to 16u ON, Actrapid 6u TDS")
        txt_plan_dm_custom = st.text_input("Glycemic Management Remarks", value="", key="txt_plan_dm_custom")

        st.caption("6) Family / Caretaker Communication & Direction of Care:")
        
        mult_family_comm = st.multiselect("Family Communication Goals", ["Get family expectations", "Update family on clinical progress", "Explain & inform family medical team recommendations"], key="mult_family_comm")
        txt_family_notes = st.text_input("Family Communication Notes", value="", key="txt_family_notes")

        st.caption("7) Antibiotics (Configure up to 5 Antibiotics):")
        
        for i_abx in range(1, 6):
            with st.expander(f"💊 Antibiotic #{i_abx}", expanded=(i_abx == 1)):
                c_a1, c_a2 = st.columns(2)
            with c_a1:
                txt_abx_type_i = st.text_input(f"Antibiotic #{i_abx} Name", value="", key=f"txt_abx_type_{i_abx}", placeholder="e.g. IV Tazosin 4.5g QID")
                txt_abx_ind_i = st.text_input(f"Indication #{i_abx}", value="", key=f"txt_abx_ind_{i_abx}", placeholder="e.g. Severe HAP with sepsis")
            with c_a2:
                sel_abx_dur_i = st.selectbox(f"Duration Target #{i_abx}", ["Till review", "5 days", "7 days", "10 days", "14 days", "30 days", "42 days"], key=f"sel_abx_dur_{i_abx}")
                dt_abx_till_i = st.date_input(f"Complete Till Date #{i_abx}", value=None, format="DD/MM/YYYY", key=f"dt_abx_till_{i_abx}")
                txt_abx_esc_i = st.text_input(f"Standing Escalation Order #{i_abx}", value="", key=f"txt_abx_esc_{i_abx}", placeholder="e.g. If persistent fever or shock > 48h, escalate to IV Meropenem")

        st.caption("8) Medications Adjustments:")
        
        live_ino_act_list = st.session_state.get("mult_inotropes_ward", [])
        ino_act_str = ", ".join(live_ino_act_list) if live_ino_act_list else "None"
        inmed_act_str = _get_active_inpatient_meds_summary(st.session_state)
        rec_act_data = _get_reconciled_meds_data(st.session_state)
        home_cont_list = [f"{n} [{s}]" for n, s, r in rec_act_data['continued_home_meds']]
        home_cont_str = ", ".join(home_cont_list) if home_cont_list else "None"

        st.info(f"**⚡ Auto-Copied Live Current Medications:**\n• **Active Inotropes:** {ino_act_str}\n• **Inpatient IV / Nebs / Oral Meds:** {inmed_act_str}\n• **Continued Pre-Admission (Home) Meds:** {home_cont_str}")

        txt_meds_add = st.text_input("Add Medications", value="", key="txt_meds_add", placeholder="e.g. Add Oral Spironolactone 25mg OD, Oral Isordil 10mg TDS")
        txt_meds_off = st.text_input("Off Medications", value="", key="txt_meds_off", placeholder="e.g. Off IV Pantoprazole, Off IV Ceftriaxone")
        txt_meds_wh = st.text_input("Withhold (WH) Medications", value="", key="txt_meds_wh", placeholder="e.g. Withhold Perindopril due to AKI")

        st.caption("9) Update Specialist / Consultant:")
        
        mult_update_spec = st.multiselect("Update Consultant On", ["Blood Investigations", "Imaging Results", "Hemodynamics & Vitals Trends"], key="mult_update_spec")

        st.caption("10) Passover On-Call Tasks:")
        
        txt_passover_tasks = st.text_area("Passover On-Call Review Tasks", value="", key="txt_passover_tasks", placeholder="e.g. Trace blood culture result at 8pm, repeat ABG at 10pm if RR > 25")

        st.caption("11) Standard Supportive Care:")
        
        chk_supp_lmwh = st.checkbox("LMWH / S/C Unfractionated Heparin", value=True, key="chk_supp_lmwh")
        chk_supp_cphysio = st.checkbox("Chest physiotherapy", value=True, key="chk_supp_cphysio")
        chk_supp_deepbreath = st.checkbox("Deep breathing exercise", value=True, key="chk_supp_deepbreath")
        chk_supp_lphysio = st.checkbox("Limb physiotherapy", value=True, key="chk_supp_lphysio")
        chk_supp_restbed = st.checkbox("Rest in bed", value=True, key="chk_supp_restbed")
        txt_supp_others = st.text_input("Others (Supportive Care Notes)", value="", key="txt_supp_others", placeholder="e.g. Pleural drainage monitoring, strict intake-output chart")

        st.caption("12) STAT Medications / Procedures:")
        
        txt_stat_orders = st.text_input("STAT Orders", value="", key="txt_stat_orders")

        st.caption("13) Bedside Scans / Procedures:")
        
        txt_pm_scans = st.text_input("Afternoon POCUS / Procedures", value="", key="txt_pm_scans")

        st.markdown("#### B. Long Term / Discharge Plan")
        
        dt_target_discharge = st.date_input("Target Discharge Date", value=None, format="DD/MM/YYYY", key="dt_target_discharge")
        txt_predis_ix = st.text_input("Pre-discharge Blood Ix / Imaging Target", value="", key="txt_predis_ix")
        mult_fup_plan = st.multiselect("Continued Follow-Up Plan", ["RV AIM then discharge KK", "Refer BC KK", "Refer Tertiary Specialist Clinic", "MOPD follow-up"], key="mult_fup_plan")
        
        if "Refer Tertiary Specialist Clinic" in mult_fup_plan:
            txt_plan_tertiary_clinic = st.text_input("Specify Tertiary Clinic Name (e.g. Cardio / Nephro / Resp Clinic)", value="", key="txt_plan_tertiary_clinic")
        chk_prep_summary = st.checkbox("Prepare Discharge Summary", value=True, key="chk_prep_summary")
        chk_pharma_counsel = st.checkbox("Pharmacist Counselling Required", value=True, key="chk_pharma_counsel")
        txt_pharma_counsel_notes = st.text_input("Pharmacist Counselling On", value="", key="txt_pharma_counsel_notes", placeholder="e.g. Inhaler technique, insulin injection site rotation, Warfarin compliance")

       
        st.markdown("---")

        st.subheader("📅 Section 13: Daily Ward Round Progression & Management Plan")

        st.caption(
            "⚡ Record daily ward round notes with individual dates. "
            "Download individual daily notes below OR compile them "
            "collectively into the final summary!"
        )

        def _render_day_block(
            day_label,
            date_key,
            text_key,
            prefix_key,
            show_date=True):


            if show_date:

                dt_val = st.date_input(
                    f"{day_label} Date",
                    value=None,
                    format="DD/MM/YYYY",
                    key=date_key
                )

            else:

                dt_val = st.session_state.get(date_key)

                st.caption(
                    f"Review Date: "
                    f"{dt_val.strftime('%d/%m/%Y') if dt_val else 'Not recorded'}"
                )

            date_str = (
                dt_val.strftime("%d/%m/%Y")
                if dt_val else ""
            )

            col_b1, col_b2, col_b3 = st.columns([1.2, 1, 1.2])

            with col_b1:
                st.button(
                    f"⚡ Copy Live Status into {day_label} Note",
                    key=f"btn_copy_live_{prefix_key}",
                    on_click=_on_click_copy_live,
                    args=(text_key,),
                    **_w_kw(True)
                )

            with col_b2:
                st.button(
                    "📋 Blank Template",
                    key=f"btn_tpl_{prefix_key}",
                    on_click=_on_click_blank_template,
                    args=(text_key,),
                    **_w_kw(True)
                )

            with col_b3:
                note_content = st.session_state.get(text_key, "")

                patient_rn_val = (
                    st.session_state.get("rn_mrn", "Patient")
                    or "Patient"
                )

                safe_label = (
                    day_label.replace(" ", "_")
                    .replace("(", "")
                    .replace(")", "")
                    .replace("#", "")
                )

                st.download_button(
                    f"💾 Download {day_label} Note (.txt)",
                    data=note_content.encode("utf-8") if note_content else b"",
                    file_name=f"AIM_Ward_Note_{safe_label}_{patient_rn_val}.txt",
                    mime="text/plain",
                    key=f"btn_dl_{prefix_key}",
                    **_w_kw(True)
                )

            txt_val = st.text_area(
                f"{day_label} Progress & Management Plan Notes",
                key=text_key,
                height=260,
                placeholder=(
                    f"Enter {day_label} clinical progress, "
                    "hemodynamics, vitals, POCUS, treatments, "
                    "and management plan..."
                )
            )

            if txt_val and txt_val.strip():

                st.caption(
                    f"📋 **1-Tap Copyable Note Box for {day_label}** "
                    "(Use the copy button at top-right of box below):"
                )

                st.code(txt_val, language="text")

            return date_str, txt_val

    # Ward First Review
    
        col_wr1, col_wr2 = st.columns(2)
        with col_wr1:
            str_wr_first, txt_wr_first = _render_day_block("Ward First Review (Admission Round)", "dt_wr_first_block", "txt_wr_first", "wr_first")

        with col_wr2:
            str_wr_predis, txt_wr_predis = _render_day_block("Predischarge Day Review", "dt_wr_predis", "txt_wr_predis", "wr_predis")

        combined_all_notes = []
        if st.session_state.get("txt_wr_first", "").strip():
            combined_all_notes.append("=== WARD FIRST REVIEW (ADMISSION ROUND) ===\n" + st.session_state.get("txt_wr_first", "").strip())
        
        fu_cnt_dl = st.session_state.get("followup_review_count", 1)
        for i_fu in range(fu_cnt_dl):
            note_t = st.session_state.get(f"txt_wr_followup_{i_fu}", "").strip()
            if note_t:
                combined_all_notes.append(f"=== PROGRESS REVIEW #{i_fu+1} ===\n" + note_t)
        if st.session_state.get("txt_wr_predis", "").strip():
            combined_all_notes.append("=== PREDISCHARGE DAY REVIEW ===\n" + st.session_state.get("txt_wr_predis", "").strip())
            
        full_combined_text = ("\n\n" + "="*80 + "\n\n").join(combined_all_notes) if combined_all_notes else "Nil ward round notes entered."

        st.markdown("---")
            
        st.markdown("### 📦 Download Combined All Daily Ward Round Notes")
        st.caption("⚡ One-click button to download Ward First Review + All Progress Reviews + Predischarge Review in a single text file:")
        st.download_button(label="💾 Download Combined All Daily Notes (.txt)",
                           data=full_combined_text.encode('utf-8'),
                           file_name=f"AIM_All_Ward_Round_Notes_{st.session_state.get('rn_mrn', 'Patient')}.txt",
                           mime="text/plain", 
                           key="btn_dl_all_combined_notes", **_w_kw(True))

        st.markdown("---")
        st.subheader("🔄 Dynamic Follow-up Ward Reviews")
        fu_count = st.session_state.get("followup_review_count", 1)
        for i_fu in range(fu_count):
            st.markdown(f"#### 📅 Progress Review #{i_fu+1}")
            _render_day_block(
                f"Progress Review #{i_fu+1}",
                f"dt_wr_followup_{i_fu}",
                f"txt_wr_followup_{i_fu}",
                f"wr_fu_{i_fu}",
                show_date=False
            )

            
        col_add_fu, _ = st.columns([1, 1])

        with col_add_fu:
            if st.button(
                "➕ Add Another Progress Review Note",
                key="btn_add_fu_review",
                **_w_kw(True)
            ):
                st.session_state["followup_review_count"] = (
                    st.session_state.get("followup_review_count", 1) + 1
                )
                st.rerun()

with tab_w6:
        
        # Initialise Follow-Up Review counter once
    if "followup_review_count" not in st.session_state:
        st.session_state["followup_review_count"] = 1


        # ==========================================
        # PREDISCHARGE MEDICATION RECONCILIATION
        # ==========================================
    
    
        st.header("7. Discharge Medication Regimen & Prescriptions")

        st.subheader("Select Prescribed Discharge Medications")
    
        st.caption("Check ONLY newly initiated or actively prescribed discharge medications below.")

        col_m1, col_m2 = st.columns(2)
        with col_m1:
            # Antiplatelets
            
            m_plavix = st.checkbox("Plavix (Clopidogrel)", value=False, key="chk_m_plavix")
            val_plavix = "75 mg OD (Fixed)" if m_plavix else ""
            m_brilinta = st.checkbox("Brilinta (Ticagrelor)", value=False, key="chk_m_brilinta")
            val_brilinta = ""
            if m_brilinta:
                bril_d = st.selectbox("Brilinta Dose", ["90 mg BD", "60 mg BD"], key="sel_bril_d")
                val_brilinta = f"{bril_d}"

            # 1. Pantoprazole
            m_panto = st.checkbox("Pantoprazole", value=True, key="chk_m_panto")
            val_panto = ""
            if m_panto:
                val_panto = "40mg OD (Fixed)"
                
            # 2. Calcium Carbonate (CaCO3)
            m_caco3 = st.checkbox("Calcium Carbonate (CaCO3)", value=False, key="chk_m_caco3")
            val_caco3 = ""
            if m_caco3:
                c1, c2 = st.columns(2)
                with c1:
                    caco_dose = st.selectbox("Dose", ["500 mg", "1 g", "1.5 g", "2 g"], key="sel_caco_dose")
                with c2:
                    caco_freq = st.selectbox("Freq", ["BD", "OD", "TDS", "PRN"], key="sel_caco_freq")
                val_caco3 = f"{caco_dose} {caco_freq}"
                
            # 3. Rocaltriol / Calcitriol
            m_rocal = st.checkbox("Rocaltriol / Calcitriol", value=False, key="chk_m_rocal")
            val_rocal = ""
            if m_rocal:
                c1, c2 = st.columns(2)
                with c1:
                    rocal_dose = st.selectbox("Dose", ["0.25 mcg", "0.5 mcg", "0.75 mcg", "1 mcg"], key="sel_rocal_dose")
                with c2:
                    rocal_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_rocal_freq")
                val_rocal = f"{rocal_dose} {rocal_freq}"
        
            # 4. SGLT2i
            m_sglt2 = st.checkbox("Dapagliflozin / Empagliflozin", value=True, key="chk_m_sglt2")
            val_sglt2 = ""
            if m_sglt2:
                sglt2_choice = st.selectbox("Regimen", ["Dapagliflozin 10mg OD (Fixed)", "Empagliflozin 10mg OD", "Empagliflozin 25mg OD"], key="sel_sglt2_choice")
                val_sglt2 = sglt2_choice

            # 5. Spironolactone
            m_spiro = st.checkbox("Spironolactone", value=False, key="chk_m_spiro")
            val_spiro = ""
            if m_spiro:
                c1, c2 = st.columns(2)
                with c1:
                    spiro_dose = st.selectbox("Dose", ["25 mg", "12.5 mg", "37.5 mg", "50 mg"], key="sel_spiro_dose")
                with c2:
                    spiro_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_spiro_freq")
                val_spiro = f"{spiro_dose} {spiro_freq}"

            # 6. Frusemide
            m_fruse = st.checkbox("Frusemide", value=True, key="chk_m_fruse")
            val_fruse = ""
            if m_fruse:
                c1, c2 = st.columns(2)
                with c1:
                    fruse_dose = st.selectbox("Dose", ["40 mg", "20 mg", "60 mg", "80 mg"], key="sel_fruse_dose")
                with c2:
                    fruse_freq = st.selectbox("Freq", ["OD", "BD", "TDS", "QID", "PRN"], key="sel_fruse_freq")
                val_fruse = f"{fruse_dose} {fruse_freq}"

            # 7. Amlodipine
            m_amlo = st.checkbox("Amlodipine", value=False, key="chk_m_amlo")
            val_amlo = ""
            if m_amlo:
                c1, c2 = st.columns(2)
                with c1:
                    amlo_dose = st.selectbox("Dose", ["5 mg", "10 mg"], key="sel_amlo_dose")
                with c2:
                    amlo_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_amlo_freq")
                val_amlo = f"{amlo_dose} {amlo_freq}"

            # 8. Aspirin / Glyprin
            m_glyprin = st.checkbox("Aspirin / Glyprin", value=True, key="chk_m_glyprin")
            val_glyprin = ""
            if m_glyprin:
                val_glyprin = "1 tablet (100mg) OD (Fixed)"

            # 9. Atorvastatin
            m_atorva = st.checkbox("Atorvastatin", value=True, key="chk_m_atorva")
            val_atorva = ""
            if m_atorva:
                c1, c2 = st.columns(2)
                with c1:
                    atorva_dose = st.selectbox("Dose", ["40 mg", "80 mg"], key="sel_atorva_dose")
                with c2:
                    atorva_freq = st.selectbox("Freq", ["ON (Night)", "OD", "PRN"], key="sel_atorva_freq")
                val_atorva = f"{atorva_dose} {atorva_freq}"
        
            # 10. Bisoprolol
            m_biso = st.checkbox("Bisoprolol", value=False, key="chk_m_biso")
            val_biso = ""
            if m_biso:
                c1, c2 = st.columns(2)
                with c1:
                    biso_dose = st.selectbox("Dose", ["1.25 mg", "2.5 mg", "3.75 mg", "5 mg"], key="sel_biso_dose")
                with c2:
                    biso_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_biso_freq")
                val_biso = f"{biso_dose} {biso_freq}"
            
        with col_m2:
            # 11. Perindopril
            m_perin = st.checkbox("Perindopril", value=False, key="chk_m_perin")
            val_perin = ""
            if m_perin:
                c1, c2 = st.columns(2)
                with c1:
                    perin_dose = st.selectbox("Dose", ["2 mg", "4 mg", "6 mg", "8 mg"], key="sel_perin_dose")
                with c2:
                    perin_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_perin_freq")
                val_perin = f"{perin_dose} {perin_freq}"

            # 12. ARNI (Sacubitril / Valsartan)
            m_arni = st.checkbox("Entresto (Sacubitril / Valsartan)", value=False, key="chk_m_arni")
            val_arni = ""
            if m_arni:
                c1, c2 = st.columns(2)
                with c1:
                    arni_dose = st.selectbox("Dose", ["25 mg", "50 mg", "100 mg", "150 mg", "200 mg"], key="sel_arni_dose")
                with c2:
                    arni_freq = st.selectbox("Freq", ["BD", "OD", "PRN"], key="sel_arni_freq")
                val_arni = f"{arni_dose} {arni_freq}"

            # 13. Metformin (IR & XR)
            m_metformin = st.checkbox("Metformin", value=False, key="chk_m_metformin")
            val_metformin = ""
            if m_metformin:
                c1, c2, c3 = st.columns([1.5, 1, 1])
                with c1:
                    met_form = st.selectbox("Form", ["Metformin IR", "Metformin XR"], key="sel_met_form")
                with c2:
                    met_dose = st.selectbox("Dose", ["500 mg", "1 g"], key="sel_met_dose")
                with c3:
                    met_freq = st.selectbox("Freq", ["BD", "OD", "TDS", "PRN"], key="sel_met_freq")
                val_metformin = f"{met_form} {met_dose} {met_freq}"

            # 14. Gliclazide (Standard & MR)
            m_gliclazide = st.checkbox("Gliclazide", value=False, key="chk_m_gliclazide")
            val_gliclazide = ""
            if m_gliclazide:
                c1, c2, c3 = st.columns([1.5, 1, 1])
                with c1:
                    glic_form = st.selectbox("Form", ["Gliclazide Standard", "Gliclazide MR"], key="sel_glic_form")
                with c2:
                    if glic_form == "Gliclazide MR":
                        glic_dose = st.selectbox("Dose", ["30 mg", "60 mg", "90 mg", "120 mg"], key="sel_glic_dose_mr")
                    else:
                        glic_dose = st.selectbox("Dose", ["40 mg", "80 mg", "120 mg", "160 mg"], key="sel_glic_dose_std")
                with c3:
                    glic_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_glic_freq")
                val_gliclazide = f"{glic_form} {glic_dose} {glic_freq}"
                
            # 15. Subcutaneous Insulin Regimens
            m_insulin = st.checkbox("SC Insulin Regimens", value=False, key="chk_m_insulin")
            val_insulin = ""
            if m_insulin:
                st.caption("Configure Prescribed Discharge Subcutaneous Insulin (Supports Dual / Basal-Bolus combination):")
                ins_types_options = ["SC Actrapid", "SC NovoRapid", "SC Insulatard", "SC Mixtard", "SC Glargine / Lantus", "SC Humalog", "SC Levemir"]
                ins_freq_options = ["TDS", "BD", "ON", "OD", "QID"]
            
                c1, c2, c3 = st.columns([1.5, 1, 1])
                with c1:
                    ins_t1 = st.selectbox("Insulin #1 Type", ins_types_options, index=0, key="sel_ins_t1")
                with c2:
                    ins_d1 = st.text_input("Dose #1", value="", key="txt_ins_d1")
                with c3:
                    ins_f1 = st.selectbox("Freq #1", ins_freq_options, index=0, key="sel_ins_f1")
                
                c4, c5, c6 = st.columns([1.5, 1, 1])
                with c4:
                    ins_t2 = st.selectbox("Insulin #2 (Optional)", ["None"] + ins_types_options, index=3, key="sel_ins_t2")
                with c5:
                    ins_d2 = st.text_input("Dose #2", value="", key="txt_ins_d2")
                with c6:
                    ins_f2 = st.selectbox("Freq #2", ins_freq_options, index=2, key="sel_ins_f2")
                
                val_insulin = f"{ins_t1} {ins_d1} {ins_f1}"
                if ins_t2 and ins_t2 != "None" and ins_d2.strip():
                    val_insulin += f" + {ins_t2} {ins_d2} {ins_f2}"

            # 16. Prazosin
            m_prazosin = st.checkbox("Prazosin", value=False, key="chk_m_prazosin")
            val_prazosin = ""
            if m_prazosin:
                c1, c2 = st.columns(2)
                with c1:
                    prazo_dose = st.selectbox("Dose", ["0.5 mg", "1 mg", "1.5 mg", "2 mg"], key="sel_prazo_dose")
                with c2:
                    prazo_freq = st.selectbox("Freq", ["TDS", "QID", "BD", "PRN"], key="sel_prazo_freq")
                val_prazosin = f"{prazo_dose} {prazo_freq}"

            # 17. Zincofer
            m_zincofer = st.checkbox("Zincofer", value=False, key="chk_m_zincofer")
            val_zincofer = ""
            if m_zincofer:
                c1, c2 = st.columns(2)
                with c1:
                    zinc_dose = st.selectbox("Dose", ["1 tablet", "2 tablets"], key="sel_zinc_dose")
                with c2:
                    zinc_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_zinc_freq")
                val_zincofer = f"{zinc_dose} {zinc_freq}"

            # 18. Vit B12 / Folate / Multivitamins
            m_vit = st.checkbox("Vit B12 / Folate / Multivitamins", value=False, key="chk_m_vit")
            val_vit = ""
            if m_vit:
                c1, c2 = st.columns(2)
                with c1:
                    vit_dose = st.selectbox("Dose", ["1 tablet", "2 tablets"], key="sel_vit_dose")
                with c2:
                    vit_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_vit_freq")
                val_vit = f"{vit_dose} {vit_freq}"

            # 19. Syp Morphine
            m_morphine = st.checkbox("Syp Morphine", value=False, key="chk_m_morphine")
            val_morphine = ""
            if m_morphine:
                c1, c2 = st.columns(2)
                with c1:
                   morph_dose = st.text_input("Dosage (e.g. 5mg / 2.5ml)", value="", key="txt_morph_dose")
                with c2:
                   morph_freq = st.selectbox("Freq", ["4-hourly", "PRN", "OD", "BD", "TDS", "QID"], key="sel_morph_freq")
                val_morphine = f"{morph_dose} {morph_freq}"

            # 20. Paracetamol 
            m_pcm = st.checkbox("Paracetamol (PCM)", value=False, key="chk_m_pcm")
            val_pcm = ""
            if m_pcm:
                c1, c2 = st.columns(2)
                with c1:
                    pcm_dose = st.selectbox("Dose", ["1 g (2 tablets)", "500 mg (1 tablet)"], key="sel_pcm_dose")
                with c2:
                    pcm_freq = st.selectbox("Freq", ["QID PRN", "TDS PRN", "QID", "TDS", "PRN"], key="sel_pcm_freq")
                val_pcm = f"{pcm_dose} {pcm_freq}"

            # 21. MDI Salbutamol
            m_salb_mdi = st.checkbox("MDI Salbutamol 100mcg", value=False, key="chk_m_salb_mdi")
            val_salb_mdi = ""
            if m_salb_mdi:
                c1, c2 = st.columns(2)
                with c1: salb_d = st.selectbox("Dose", ["2 puffs", "1 puff"], key="sel_salb_mdi_dose")
                with c2: salb_f = st.selectbox("Freq", ["PRN", "QID", "TDS", "BD"], key="sel_salb_mdi_freq")
                val_salb_mdi = f"{salb_d} {salb_f}"

            # 22. MDI Berodual
            m_berodual = st.checkbox("MDI Berodual (Fenoterol / Ipratropium)", value=False, key="chk_m_berodual")
            val_berodual = ""
            if m_berodual:
                c1, c2 = st.columns(2)
                with c1: bero_d = st.selectbox("Dose", ["2 puffs", "1 puff"], key="sel_berodual_dose")
                with c2: bero_f = st.selectbox("Freq", ["PRN", "QID", "TDS", "BD"], key="sel_berodual_freq")
                val_berodual = f"{bero_d} {bero_f}"

            # 23. Respimat Spiriva
            m_spiriva = st.checkbox("Respimat Spiriva (Tiotropium 2.5mcg)", value=False, key="chk_m_spiriva")
            val_spiriva = ""
            if m_spiriva:
                c1, c2 = st.columns(2)
                with c1: spir_d = st.selectbox("Dose", ["2 puffs", "1 puff"], key="sel_spiriva_dose")
                with c2: spir_f = st.selectbox("Freq", ["OD"], key="sel_spiriva_freq")
                val_spiriva = f"{spir_d} {spir_f}"

            # 24. Spiolto Respimat
            m_spiolto = st.checkbox("Spiolto Respimat (Tiotropium / Olodaterol)", value=False, key="chk_m_spiolto")
            val_spiolto = ""
            if m_spiolto:
                c1, c2 = st.columns(2)
                with c1: spiol_d = st.selectbox("Dose", ["2 puffs", "1 puff"], key="sel_spiolto_dose")
                with c2: spiol_f = st.selectbox("Freq", ["OD"], key="sel_spiolto_freq")
                val_spiolto = f"{spiol_d} {spiol_f}"

        med_custom = st.text_area("Additional Discharge Medications", value="", key="txt_med_custom")

        # Oral Steroid Regimen Section
        st.subheader("Oral Prednisolone & Dexamethasone Regimen")
    
        # Prednisolone
        chk_p_reg = st.checkbox("Prescribe Oral Prednisolone Regimen", key="chk_p_reg")
        pred_steps_list = []
        pred_regimen_summary = ""
        if chk_p_reg:
            p_ind = st.text_input("Indication", value="", key="txt_p_ind")
            st.markdown("**Configure Step-by-Step Tapering Steps (Select Freq: OD, BD, OFF):**")
            pred_doses = ["5 mg", "10 mg", "15 mg", "20 mg", "25 mg", "30 mg", "35 mg", "40 mg", "45 mg", "50 mg", "60 mg", "70 mg", "80 mg"]
            pred_freqs = ["OD", "BD", "OFF"]
            pred_durs = ["3 days", "5 days", "7 days", "10 days", "14 days", "21 days", "1 month"]

            def _render_p_step(step_n, default_d_idx, default_f_idx):
                f = st.selectbox(f"Step {step_n} Freq", pred_freqs, index=default_f_idx, 
                                 key=f"sel_p_f{step_n}")
                if f != "OFF":
                    d = st.selectbox(f"Step {step_n} Dose", pred_doses, index=default_d_idx, key=f"sel_p_d{step_n}")
                    dur = st.selectbox(f"Step {step_n} Duration", pred_durs, index=1, key=f"sel_p_dur{step_n}")
                    prefix = "Step 1: " if step_n == 1 else f"Step {step_n}: Then "
                    pred_steps_list.append(f"  - {prefix}Prednisolone {d} {f} for {dur}")
                else:
                    st.caption(f"Step {step_n}: OFF")

            col_p1, col_p2, col_p3 = st.columns(3)
            with col_p1: _render_p_step(1, 5, 0)
            with col_p2: _render_p_step(2, 3, 0)
            with col_p3: _render_p_step(3, 1, 0)

            col_p4, col_p5, col_p6 = st.columns(3)
            with col_p4: _render_p_step(4, 0, 2)
            with col_p5: _render_p_step(5, 0, 2)
            with col_p6: _render_p_step(6, 0, 2)

            if pred_steps_list:
                pred_regimen_summary = f"Oral Prednisolone Regimen (Indication: {p_ind}):\n" + "\n".join(pred_steps_list)
            st.text_area("Oral Prednisolone Regimen Summary Box", value=pred_regimen_summary, height=130)

        # Dexamethasone
        chk_d_reg = st.checkbox("Prescribe Oral Dexamethasone Regimen", key="chk_d_reg")
        dexa_steps_list = []
        dexa_regimen_summary = ""
        if chk_d_reg:
            d_ind = st.text_input("Indication (Dexa)", value="", key="txt_d_ind")
            st.markdown("**Configure Step-by-Step Steps (Select Freq: OD, BD, OFF):**")
            dexa_doses = ["2 mg", "4 mg", "6 mg", "8 mg", "10 mg"]
            dexa_freqs = ["OD", "BD", "OFF"]
            dexa_durs = ["3 days", "5 days", "7 days", "10 days", "14 days"]

            def _render_d_step(step_n, default_d_idx, default_f_idx):
                f = st.selectbox(f"Step {step_n} Freq (Dexa)", dexa_freqs, index=default_f_idx, key=f"sel_d_f{step_n}")
                if f != "OFF":
                    d = st.selectbox(f"Step {step_n} Dose (Dexa)", dexa_doses, index=default_d_idx, key=f"sel_d_d{step_n}")
                    dur = st.selectbox(f"Step {step_n} Duration (Dexa)", dexa_durs, index=1, key=f"sel_d_dur{step_n}")
                    prefix = "Step 1: " if step_n == 1 else f"Step {step_n}: Then "
                    dexa_steps_list.append(f"  - {prefix}Dexamethasone {d} {f} for {dur}")
                else:
                    st.caption(f"Step {step_n}: OFF")

            cd_1, cd_2, cd_3, cd_4 = st.columns(4)
            with cd_1: _render_d_step(1, 2, 0)
            with cd_2: _render_d_step(2, 1, 2)
            with cd_3: _render_d_step(3, 0, 2)
            with cd_4: _render_d_step(4, 0, 2)

            if dexa_steps_list:
                dexa_regimen_summary = f"Oral Dexamethasone Regimen (Indication: {d_ind}):\n" + "\n".join(dexa_steps_list)
                st.text_area("Oral Dexamethasone Regimen Summary Box", value=dexa_regimen_summary, height=110)

        # Other Steroid Regimen
        chk_ste_custom = st.checkbox("Prescribe Other Steroid Regimen", key="chk_ste_custom")
        ste_custom = ""
        ste_custome = ""
        ste_custom_summary = ""
        if chk_ste_custom:
            ste_custom = st.text_area("Other Steroid Regimen Details", value="", key="txt_ste_custom", placeholder="e.g. Oral Methylprednisolone 16mg OD tapering over 10 days")
            ste_custome = ste_custom
            if ste_custom.strip():
                ste_custom_summary = f"Other Steroid Regime: {ste_custom.strip()}"
                st.text_area("Other Steroid Regimen Summary Box", value=ste_custom_summary, height=90)


        st.markdown("### 💊 Predischarge Medication Confirmation")

        st.caption(
            "Review home and ward medications. "
            "Confirm the final discharge regimen separately.")

        rec_dis = st.session_state.get(
            "home_med_reconciliation") or {}

        ward_home_meds = rec_dis.get(
            "continued_home_meds", [])

        kiv_home_meds = rec_dis.get(
            "kiv_discharge_meds", [])

        confirmed_discharge_meds = []
        pending_discharge_meds = []

        # ==========================================
        # A. CURRENT WARD HOME MEDICATIONS
        # ==========================================

        st.markdown(
            "#### A. Currently Continued Ward Medications")

        for i, (med_name, med_status, med_reason) in enumerate(ward_home_meds): 
            import hashlib
            medkey = hashlib.sha256( str(med_name).encode("utf-8")).hexdigest()[:12]

            st.markdown(f"**{med_name}**")

            decision = st.selectbox("Discharge Decision",
                                    ["Pending decision",
                                     "Continue at current ward dose",
                                     "Continue at different discharge dose",
                                     "Withhold on discharge", 
                                     "Discontinue on discharge"], key=f"predis_ward_decision_{medkey}")

            discharge_regimen = ""

            if decision == "Continue at current ward dose":

                st.caption(
                    f"Current ward regimen: {med_name}"
                )

                # Explicitly confirm the full medication regimen
                discharge_regimen = st.text_input(
                    "Confirm Full Discharge Medication & Regimen",
                    key=f"predis_ward_regimen_{medkey}",
                    placeholder="Enter medication, dose, route and frequency"
                ).strip()

            elif decision == "Continue at different discharge dose":

                discharge_regimen = st.text_input(
                    "New Discharge Medication & Regimen",
                    key=f"predis_ward_regimen_{medkey}",
                    placeholder="Enter complete discharge regimen"
                ).strip()

            if decision.startswith("Continue"):
                approved = st.checkbox(
                    "Final discharge prescription confirmed",
                    key=f"predis_ward_approved_{medkey}"
                )
                if approved and discharge_regimen:
                    confirmed_discharge_meds.append({
                        "original": med_name,
                        "regimen": discharge_regimen,
                        "decision": decision,
                        "reason": med_reason})

                    st.success(
                        f"Confirmed: {discharge_regimen}"
                    )

                else:

                    pending_discharge_meds.append(med_name)

                    if approved and not discharge_regimen:
                        st.error(
                            "Enter the full discharge regimen."
                        )

            elif decision == "Pending decision":
                pending_discharge_meds.append(med_name)

            st.markdown("---")

        # ==========================================
        # B. KIV RESTART HOME MEDICATIONS
        # ==========================================

        st.markdown("#### B. KIV Restart on Discharge")

        for i, (original, proposed, old_approved, reason) in enumerate(kiv_home_meds):
            import hashlib
            medkey = hashlib.sha256(str(original).encode("utf-8")
            ).hexdigest()[:12]

            st.markdown(f"**Original: {original}**")

            st.caption(
                f"Previously proposed: {proposed or 'Not recorded'}"
            )

            restart_decision = st.selectbox(
                "Discharge Restart Decision",
                [
                    "Pending decision",
                    "Restart on discharge",
                    "Remain withheld",
                    "Discontinued"
                ],
                key=f"predis_kiv_decision_{medkey}"
            )

            if restart_decision == "Restart on discharge":

                final_regimen = st.text_input(
                    "Final Discharge Dose / Regimen",
                    value=str(proposed or "").strip(),
                    key=f"predis_kiv_regimen_{medkey}",
                    placeholder="Edit dose, route and frequency if different"
                ).strip()


                restart_approved = st.checkbox(
                    "Restart and final prescription confirmed",
                    key=f"predis_kiv_approved_{medkey}"
                )

                
                if restart_approved and final_regimen:

                    confirmed_discharge_meds.append({
                        "original": original,
                        "regimen": final_regimen,
                        "decision": "Restart on discharge",
                        "reason": reason
                    })

                    st.success(
                        f"Confirmed restart: {original} "
                        f"→ {final_regimen}"
                    )

                else:

                    pending_discharge_meds.append(original)

                    if restart_approved and not final_regimen:

                        st.error(
                            "Enter the discharge dose and frequency "
                            "before confirming restart."
                        )



            elif restart_decision == "Pending decision":

                pending_discharge_meds.append(original)

            st.markdown("---")


        # ==========================================
        # C. NEWLY INITIATED DISCHARGE MEDICATIONS
        # ==========================================

        st.markdown(
            "#### C. Newly Initiated Discharge Medications"
        )

        new_discharge_meds = _get_new_discharge_meds(
            st.session_state
        )

        if new_discharge_meds:

            import re

            for med_name, proposed_dose in new_discharge_meds:

                med_key = re.sub(
                    r"[^a-zA-Z0-9_]",
                    "_",
                    med_name.lower()
                )

                st.markdown(f"**{med_name}**")

                st.caption(
                    f"Proposed discharge regimen: {proposed_dose}"
                )

                final_regimen = st.text_input(
                    "Final Discharge Medication & Regimen",
                    value=f"{med_name} {proposed_dose}",
                    key=f"predis_new_regimen_{med_key}"
                ).strip()

                approved = st.checkbox(
                    "Confirm final discharge prescription",
                    key=f"predis_new_approved_{med_key}"
                )

                if approved and final_regimen:

                    confirmed_discharge_meds.append({
                        "original": med_name,
                        "regimen": final_regimen,
                        "decision": "Newly initiated on discharge",
                        "reason": ""
                    })

                    st.success(
                        f"Confirmed: {final_regimen}"
                    )

                else:

                    pending_discharge_meds.append(med_name)

                    if approved and not final_regimen:

                        st.error(
                            "Enter the full discharge regimen."
                        )

                st.markdown("---")

        else:

            st.info(
                "No newly initiated discharge medications selected.")

        # ==========================================
        # SAVE CONFIRMED DISCHARGE DATA
        # ==========================================

        st.session_state["confirmed_discharge_meds"] = (
            confirmed_discharge_meds.copy()
        )

        st.session_state["pending_discharge_meds"] = (
            pending_discharge_meds.copy()
        )

        st.markdown("#### Confirmed Discharge Medication Preview")

        if confirmed_discharge_meds:

            for med in confirmed_discharge_meds:

                if med.get("decision") == "Restart on discharge":

                    st.markdown(
                        f"• **{med['original']}** "
                        f"→ Restart at **{med['regimen']}**"
                    )

                else:

                    st.markdown(
                        f"• **{med['regimen']}** "
                        f"[{med['decision']}]"
                    )

        else:

            st.info(
                "No discharge medications confirmed yet."
            )

        if pending_discharge_meds:

            st.warning(
                "Some medications require a discharge decision "
                "or completed prescription details."
            )
             

with tab7:




    # Live Medication Reconciliation Preview Box
    # ==========================================
    # RESTORE MEDICATION VARIABLES FROM SESSION STATE
    # ==========================================

    
    st.markdown("---")
    st.subheader("📋 Live Medication Reconciliation Preview")
    st.caption("⚡ Live preview of how your home medications & discharge prescriptions will appear in your Discharge Summary & Referral Letter:")
    
    rec_data = _get_reconciled_meds_data(st.session_state)
    live_home_meds_list = rec_data['home_meds_list']
    live_continued_home_meds = rec_data['continued_home_meds']
    live_withheld_home_meds = rec_data['withheld_home_meds']
    live_pred_regimen_summary = rec_data['pred_regimen_summary']
    live_dexa_regimen_summary = rec_data['dexa_regimen_summary']
    live_ste_custom_summary = rec_data.get('ste_custom_summary', '')

    # ==========================================
    # FINAL CONFIRMED DISCHARGE MEDICATIONS
    # ==========================================

    confirmed_med_preview = (
        _get_confirmed_discharge_meds_summary(
            st.session_state
        )
    )

    live_med_preview = "1. Master Pre-Admission / Home Medication Reconciliation List:\n"
    if live_home_meds_list:
        for hline in live_home_meds_list:
            live_med_preview += f"{hline}\n"
    else:
        live_med_preview += "• Nil pre-admission home medications recorded.\n"

    live_med_preview += "\n2. Group A: Active / Continued / Restarted Pre-Admission (Home) Medications:\n"
    if live_continued_home_meds:
        for name, stat, reason in live_continued_home_meds:
            r_str = f" (Reason: {reason})" if reason else ""
            live_med_preview += f"• {name} — [{stat}]{r_str}\n"
    else:
        live_med_preview += "• Nil pre-admission home medications continued or restarted.\n"

    # ==========================================
    # GROUP B: NEW DISCHARGE MEDICATIONS
    # ==========================================

    live_med_preview += (
        "\n3. Group B: Newly Initiated Discharge Medications:\n"
    )

    new_meds_live = _get_new_discharge_meds(
        st.session_state
    )

    if new_meds_live:

        for med_idx_live, (med_name, proposed_dose) in enumerate(
            new_meds_live,
            start=1
        ):

            live_med_preview += (
                f"{med_idx_live}. {med_name}: "
                f"{proposed_dose}\n"
            )

    else:

        live_med_preview += (
            "• Nil newly initiated discharge medications.\n"
        )

    if live_pred_regimen_summary:
        live_med_preview += f"\n4. Oral Steroid Tapering Regimen:\n{live_pred_regimen_summary}\n"
    if live_dexa_regimen_summary:
        live_med_preview += f"\n4. Oral Steroid Tapering Regimen:\n{live_dexa_regimen_summary}\n"
    if live_ste_custom_summary:
        live_med_preview += f"\n4. Oral Steroid Tapering Regimen:\n{live_ste_custom_summary}\n"

    live_med_preview += "\n5. Pre-Admission Medications Withheld / Discontinued:\n"
    if live_withheld_home_meds:
        for name, stat, reason in live_withheld_home_meds:
            r_str = f" (Reason: {reason})" if reason else ""
            live_med_preview += f"• {name} — [{stat}]{r_str}\n"
    else:
        live_med_preview += "• Nil pre-admission home medications withheld or discontinued.\n"

    live_med_preview = (
        confirmed_med_preview
        + "\n\n"
        + live_med_preview
    )

    st.session_state["txt_live_med_preview"] = live_med_preview
    st.text_area("📋 Live Medication Reconciliation Summary Box (Copyable Preview)", value=live_med_preview, height=260, key="txt_live_med_preview")

with tab8:
    globals().update(_get_export_context(st.session_state))
    st.header("6. Final Review & Export Options")

    st.markdown("### 📄 Select Export Document / Summary Format")
    sel_summary_format = st.selectbox(
        "Select Export Format matching your required clinical documentation:",
        [
            "1. AIM Discharge Summary for EHR Hospital",
            "2. First Ward Review Note (Admission Round)",
            "3. Follow-Up Ward Review Note",
            "4. Predischarge Ward Review Note",
            "5. Clinical Consultation / Referral Letter",
            "6. Patient Discharge Summary (Short & Concise)"
        ],
        key="sel_summary_format"
    )

    st.caption("⚡ The generated preview, copyable plain text, Word (.docx), and PDF (.pdf) exports below will automatically format according to your selected document style!")
# ==========================================
    # SELECT DATED FOLLOW-UP WARD REVIEW
    # ==========================================

    if "3. Follow-Up" in sel_summary_format:

        fu_count = st.session_state.get(
            "followup_review_count", 1
        )

        fu_options = list(range(fu_count))

        selected_fu = st.selectbox(
            "Select Follow-Up Ward Review to Export",
            fu_options,
            format_func=lambda i: (
                f"Progress Review #{i + 1} "
                f"({st.session_state.get(f'dt_wr_followup_{i}') or 'Date not recorded'})"
            ),
            key="sel_export_followup_index"
        )
        # ==========================================
        # TEMPORARY FOLLOW-UP DATE DEBUG
        # ==========================================

        st.write(
            "Selected Follow-Up Date:",
            st.session_state.get(
                f"dt_wr_followup_{selected_fu}",
                "Not found"
            )
        )


        st.session_state["selected_followup_date"] = (
            st.session_state.get(
                f"dt_wr_followup_{selected_fu}"
            )
        )

        st.session_state["selected_followup_notes"] = (
            st.session_state.get(
                f"txt_wr_followup_{selected_fu}", ""
            )
        )

    st.subheader("AIM Rapid Review Clinic & Follow-Up Plan")
    aim_clinic_plan = st.text_area("AIM Clinic Appointment & Issues to Review/Plan", value="", key="txt_aim_clinic_plan", placeholder="e.g. Review symptoms, fluid balance, repeat renal profile & electrolytes in 2 weeks")
    
    st.markdown("#### 📅 Follow-Up (FUP) & TCA Appointment Dates")
    c_tca1, c_tca2 = st.columns(2)
    with c_tca1:
        txt_tca_kk = st.text_input("Klinik Kesihatan (KK) TCA / Follow-Up Details", value="", key="txt_tca_kk", placeholder="e.g. TCA KK in 3/12, FBC & RP review in 2 weeks")
        
        txt_tca_subspec_name = st.text_input("Subspecialty Clinic Name/Type (e.g. Cardio / Nephro / Resp)", value="", key="txt_tca_subspec_name", placeholder="e.g. Cardiology / Echo Clinic")
        dt_tca_subspec = st.date_input("Subspecialty Clinic TCA Date", value=None, format="DD/MM/YYYY", key="dt_tca_subspec")

        txt_tca_imaging_type = st.text_input("Imaging Type to Obtain/Review (e.g. Repeat CXR, CTPA, Echo)", value="", key="txt_tca_imaging_type", placeholder="e.g. Repeat CXR & CTPA")
        dt_tca_imaging = st.date_input("Imaging Follow-Up Appointment Date", value=None, format="DD/MM/YYYY", key="dt_tca_imaging")

    with c_tca2:
        txt_tca_intervention_type = st.text_input("Intervention / Procedure Type (e.g. Pleural Tap, Angiogram)", value="", key="txt_tca_intervention_type", placeholder="e.g. Pleural Drainage / Tap")
        dt_tca_intervention = st.date_input("Intervention / Procedure Appointment Date", value=None, format="DD/MM/YYYY", key="dt_tca_intervention")

        txt_tca_special_ix_type = st.text_input("Special Investigation Type (e.g. 24h Holter, Spirometry/PFT)", value="", key="txt_tca_special_ix_type", placeholder="e.g. 24h Holter Monitoring & PFT")
        dt_tca_special_ix = st.date_input("Special Investigation Appointment Date", value=None, format="DD/MM/YYYY", key="dt_tca_special_ix")

    other_clinic_plan = st.text_area("Other Subspecialty Clinic Follow-Ups / Notes", value="", key="txt_other_clinic_plan", placeholder="e.g. Refer Cardiology for Echo optimization, Nephrology for AKI follow-up")
    red_flags = st.text_area("Refer Back / Emergency Return Criteria Provided to Patient", value="", key="txt_red_flags")
    mo_name1 = st.text_input("Mo preparing discharge summary", value="", key="txt_mo1_name")
    mo_name2 = st.text_input("Mo /specialist in charged:", value="", key="txt_mo2_name")
    vmo_name = st.text_input("Aim physician / Attending Consultant", value=st.session_state.get('txt_vmo_name', ''), key="txt_vmo_name_tab7", placeholder="e.g. Dr Carmen Koay Gaik Bee")

    # Row Data for Demographics Tables in DOCX
    row_data = [
        (f"Patient Name: {patient_name}", f"RN / MRN: {rn_mrn}"),
        (f"IC / Passport: {ic_passport}", f"Age / Sex: {age_sex}"),
        (f"Admission Date: {adm_date}", f"Discharge Date: {dis_date}"),
        (f"Referral Source: {referral_place} {f'({referral_other})' if referral_other else ''}", f"Ward / Bed: {ward_bed}"),
        (f"Attending Doctor: {attending_dr} {f'(VMO: {vmo_name})' if vmo_name else ''}", f"Subspecialty Team: {subspec_team}")
    ]

    # Inotropes string helper
    ino_max_dose = ss.get('txt_inotropes_max_dose', '').strip() or ss.get('txt_plan_ino_final_dose', '').strip() or ss.get('num_inp_wt_dose', '')
    ino_max_rate = ss.get('txt_inotropes_max_rate', '').strip() or ss.get('num_inp_rate_val', '')
    ino_items = []
    if isinstance(inotropes_ward, list):
        active_inos = [x for x in inotropes_ward if x and x != 'Nil / None']
        if active_inos: ino_items.append(", ".join(active_inos))
    elif inotropes_ward and str(inotropes_ward) != 'Nil / None':
        ino_items.append(str(inotropes_ward))
    if ino_max_dose and str(ino_max_dose) != '0' and str(ino_max_dose) != '0.0':
        dose_str = str(ino_max_dose)
        if not any(u in dose_str for u in ['mcg', 'mg', 'u']): dose_str += " mcg/kg/min"
        ino_items.append(dose_str)
    if ino_max_rate and str(ino_max_rate) != '0' and str(ino_max_rate) != '0.0':
        rate_str = str(ino_max_rate)
        if not any(u in rate_str for u in ['mL', 'ml', 'hr']): rate_str += " mL/hr"
        ino_items.append(rate_str)
    if inotropes_remarks: ino_items.append(f"({inotropes_remarks})")
    inotropes_str = " | ".join(ino_items) if ino_items else "Nil in ward"

    # Format Standard Ward Care Summary
    so_summary_items = []
    if txt_so_fluid_balance_aim: so_summary_items.append(f"• Fluid Balance Aim: {txt_so_fluid_balance_aim}")
    if chk_so_salt: so_summary_items.append("• Diet: Low Salt / Cardiac Diet Protocol")
    if chk_so_dm_diet: so_summary_items.append("• Diet: Diabetic (DM) Diet Protocol")
    if chk_so_cbg: so_summary_items.append(f"• DXT / Reflo Monitoring Target: {txt_so_dxt_target}")
    if chk_so_vte: so_summary_items.append(f"• DVT Prophylaxis: {so_vte_detail}")
    if chk_so_cardiac_mon: so_summary_items.append("• Monitoring: Continuous Cardiac Telemetry")
    if chk_so_io: so_summary_items.append("• Nursing: Strict Input / Output (I/O) Charting")
    if chk_so_weight: so_summary_items.append("• Nursing: Daily Weight Monitoring")
    if chk_so_fluid_res: so_summary_items.append(f"• Fluid Restriction: {so_fluid_res_amount}")
    if so_notes: so_summary_items.append(f"• Additional Orders/Remarks: {so_notes}")
    
    standing_orders_summary = "Standard Ward Care Orders (Individualised):\n" + "\n".join(so_summary_items) if so_summary_items else ""

    # Inpatient Antibiotics/Medication text
    inpatient_regimen_text = "\n".join(inmed_list) if inmed_list else "Nil specific IV antibiotics selected."
    if inmed_custom:
        inpatient_regimen_text += f"\n• Other Inpatient Meds/Infusions: {inmed_custom}"

    # Shared helpers
    dial_info = f"Acute Dialysis: {dialysis_needed} " + (f"(Mode: {dialysis_mode}" + (f", Date: {dialysis_date}" if dialysis_date else "") + (f", Recovery: {renal_recovery}" if renal_recovery else "") + ")" if dialysis_needed == "Yes" else "") + "\n"

    active_labs = []
    for p_name, (p_n, p_u, v1, v2, v3, v4, v5) in lab_inputs.items():
        if v1 or v2 or v3 or v4 or v5:
            active_labs.append((p_n, p_u, v1, v2, v3, v4, v5))
    num_rows = len(active_labs) + 1
    headers = ["Parameter", date_adm_str, date_mid1_str, date_mid2_str, date_mid3_str, date_dis_str]

    # Build Dynamic Plain Text Summary matching requested Ward First / Discharge Summary template
    ino_acute_str = int_inotropes if int_inotropes else "NIL"
    if int_inotropes_acute_remarks: ino_acute_str += f" ({int_inotropes_acute_remarks})"

    ino_ward_str = inotropes_str if inotropes_str else "Nil"
    
    resus_extra = []
    if ss.get('chk_resus_ab'): resus_extra.append('Antibiotics')
    if ss.get('chk_resus_fluids'): resus_extra.append('IV Fluids')
    if ss.get('chk_resus_feeding'): resus_extra.append('Feeding')
    if ss.get('chk_resus_inotropes'): resus_extra.append('Inotropes')
    if ss.get('chk_resus_dialysis'): resus_extra.append('Dialysis')

    resus_extra_str = ", ".join(resus_extra) if resus_extra else "NIL specified"
    uf_vol_val = ss.get('num_accum_net_fluid', 0)
    dial_str = f"{dialysis_needed if dialysis_needed else 'No / Nil'}"
    if dialysis_needed == 'Yes':
        dial_str += f" (Mode: {dialysis_mode if dialysis_mode else 'N/A'}, Accum UF: {uf_vol_val} mL, Recovery: {renal_recovery if renal_recovery else 'N/A'})"

    sel_summary_format = ss.get("sel_summary_format", "1. AIM Discharge Summary for EHR Hospital")
    # ==========================================
    # LIVE WARD REVIEW ROUTING
    # ==========================================

    is_first = "2. First Ward" in sel_summary_format
    is_fu = "3. Follow-Up" in sel_summary_format
    is_predis = "4. Predischarge" in sel_summary_format

    if is_first or is_fu or is_predis:

    # ==========================================
        # LIVE WARD REVIEW TITLE & DATE
        # ==========================================

        if is_first:
            review_title = (
                "ACUTE INTERNAL MEDICINE - FIRST WARD REVIEW"
            )
            review_date_val = str_first

        elif is_fu:
            review_title = (
                "ACUTE INTERNAL MEDICINE - FOLLOW-UP WARD REVIEW"
            )

            selected_fu_date = st.session_state.get(
                "selected_followup_date"
            )

            review_date_val = (
                selected_fu_date.strftime("%d/%m/%Y")
                if selected_fu_date
                else "Date not recorded"
            )


        else:
            review_title = (
                "ACUTE INTERNAL MEDICINE - PREDISCHARGE WARD REVIEW"
            )
            review_date_val = str_predis

        if not review_date_val:
            review_date_val = "Date not recorded"

    
        num_prob_str = _get_numbered_problem_list_text(st.session_state)
        latest_ix_str = _get_latest_investigations_reviewed_summary(st.session_state)
        labs_p_str, img_p_str = _get_planned_ix_and_img_summary(st.session_state)
        meds_summary_str = _get_active_inpatient_meds_summary(st.session_state) or "As prescribed on chart"
        
        exam_val = ss.get('txt_examination', '').strip()
        loc_val = ss.get('sel_gcs_loc', 'Active / Alert')
        gcs_val = ss.get('num_gcs_score', 15)
        color_val = ss.get('sel_pt_color', 'Pink')
        resp_l = ss.get('mult_resp_pattern', ['Normal'])
        resp_s = ", ".join(resp_l) if isinstance(resp_l, list) and resp_l else "Normal"
        
        ino_needed = ss.get('sel_inotropes_needed', 'No')
        ino_list = ss.get('mult_inotropes_ward', [])
        active_ino_list = [x for x in ino_list if x != 'Nil / None'] if isinstance(ino_list, list) else []
        inotropes_phrase = " Inotropes: Off / None" if (ino_needed != 'Yes' or not active_ino_list) else f" Inotropes: {', '.join(active_ino_list)}"
        
        plan_resp_val = _get_dynamic_resp_plan(st.session_state)
        plan_ino_act = ss.get('sel_plan_ino_action', 'Keep Same')
        plan_cvs_val = ss.get('txt_plan_cvs', '').strip() or f"Action: {plan_ino_act} | Inotropes: Off / None"
        plan_fluid_val = ss.get('txt_plan_fluid', '').strip() or f"Aim balance: {ss.get('txt_so_fluid_balance_aim', 'Aim Neutral')}"
        plan_dm_val = ss.get('txt_plan_dm', '').strip() or "None / Not Required"
        plan_abx_val = ss.get('txt_plan_abx', '').strip() or "Cont current ABX regimen"
        plan_std_val = ss.get('txt_plan_standard', '').strip() or 'Chest physio, Deep breathing exercise, Limb physio, Rest in bed, VTE prophylaxis as charted'
        hx_str = str(
            ss.get("txt_history", "") or ""
        ).strip()
        pocus_summary = _get_completed_pocus_summary(
            st.session_state
        )

        summary_text = (
            "================================================================================\n"
            f" {review_title} [{review_date_val}]\n"
            "================================================================================\n\n"
            f"Patient Name: {patient_name or 'NIL'} | RN/MRN: {rn_mrn or 'NIL'} | Ward/Bed: {ward_bed or 'NIL'}\n"
            f"First Attending MO: {st.session_state.get('txt_first_attending_mo', '') or 'NIL'}"
            f" | Specialist In-Charge: {st.session_state.get('txt_mo2_name', '') or 'NIL'}\n"

            "--------------------------------------------------------------------------------\n\n"
            "• 1. Problem List & Clinical History:\n"
            f"{num_prob_str}\n\n"
            f"Clinical History (Hx): {hx_str or 'NIL'}\n\n"
            "Functional Status & Capacity:\n"
            f"• {func_summary_str}\n\n"
            "• 2. VS, Hemodynamics & General Condition (O/E):\n"
            f"• General Condition: {loc_val} (GCS {gcs_val}/15), Color: {color_val}, Resp Pattern: {resp_s}\n"
            f"• Physical Examination (O/E): {exam_val if exam_val else 'Alert, pink. Chest clear, CVS S1 S2, Abdomen soft.'}\n"
            "• Vitals & Hemodynamics:\n"
            f"  HR {ss.get('num_hr_bpm', 0)} bpm ({ss.get('sel_pulse_vol', 'Normal')}, {ss.get('sel_pulse_rhythm', 'Regular')})\n"
            f"  BP {ss.get('num_sbp_mmHg', 0)}/{ss.get('num_dbp_mmHg', 0)} mmHg (MAP {calc_map} mmHg [{m_stat}]{inotropes_phrase})\n"
            f"  Shock Index: {calc_shock_index} | RR: {ss.get('num_rr_min', 0)}/min ({resp_s})\n"
            f"  SpO2: {ss.get('num_spo2_pct', 0)}% (FiO2: {ss.get('num_fio2_pct', 21)}%, P/F: {calc_pf_ratio}, ROX: {calc_rox_index})\n"
            f"  pH: {ss.get('num_abg_ph', 7.40)}, Periphery: {ss.get('sel_pt_color', 'Pink')} | GCS: {ss.get('num_gcs_score', 15)}/15, CRT: {ss.get('num_crt_sec', 0.0)}s, Lactate: {ss.get('num_serum_lactate', 0.0)} mmol/L\n"
            f"  DXT: {ss.get('txt_dxt', '') or 'NIL'}, Ketone: {ss.get('txt_ketone', '') or 'NIL'}, U/O: {ss.get('txt_uo', '') or 'NIL'}\n\n"
            f"{'• 3. Bedside POCUS & Diagnostics:' + chr(10) + pocus_summary + chr(10) + chr(10) if pocus_summary else ''}"
            "• 4. Resuscitation Directive & Ceiling of Care:\n"
            f"Directive: {resus_code_selected or 'Full Code'} | Plan: {resus_notes or 'Full active ward resuscitation & management'}\n\n"
            "• 5. Recent / Latest Investigations & Diagnostics Reviewed:\n"
            f"{latest_ix_str}\n\n"
            "• 6. Planned Repeat Investigations & Imaging:\n"
            f"• Selected Repeat Labs: {labs_p_str}\n"
            f"• Selected Repeat Imaging: {img_p_str}\n\n"
            "• 7. Ward Round Management Plan:\n"
            "A. Acute Management Plan:\n"
            f"1) Respiratory & Oxygenation: {plan_resp_val}\n"
            f"2) Circulatory & Inotropes: {plan_cvs_val}\n"
            f"3) Fluid Strategy & Balance: {plan_fluid_val} | IV & Oral Meds: {meds_summary_str}\n"
            f"4) Glycemic Management: {plan_dm_val}\n"
            f"5) Antibiotics: {plan_abx_val}\n"
            f"6) Standard Supportive Care: {plan_std_val}\n\n"
            "B. Long Term / Discharge Plan:\n"
            f"1) Target Discharge Date: {plan_dis_date if plan_dis_date else 'KIV stability'}\n"
            f"2) Continued Follow-Up: {plan_dis_fup}\n"
            "3) Prepare Discharge Summary\n"
            "4) Pharmacist Counselling\n\n"
        ) 
# ==========================================
        # SELECTED FOLLOW-UP WARD PROGRESS
        # ==========================================

        if is_fu:
            selected_fu_notes = st.session_state.get(
                "selected_followup_notes", ""
            )

            if selected_fu_notes.strip():
                summary_text += (
                    "\n• 8. SELECTED FOLLOW-UP WARD PROGRESS:\n"
                    f"{selected_fu_notes.strip()}\n\n"
                )

# ==========================================
        # PREDISCHARGE FINAL MEDICATION CONFIRMATION
        # ==========================================

        if is_predis:
            summary_text += (
                "\n• 8. FINAL CONFIRMED DISCHARGE MEDICATIONS:\n"
                + _get_confirmed_discharge_meds_summary(
                    st.session_state
                )
                + "\n\n"
            )

    elif "4. Clinical Consultation" in sel_summary_format:
        summary_text = (
            "================================================================================\n"
            " CLINICAL CONSULTATION / REFERRAL LETTER\n"
            "================================================================================\n\n"
            f"Target Facility / Clinic: {ss.get('txt_ref_facility', '') or 'Specialist Clinic'}\n"
            f"Receiving Specialist / Dept: {ss.get('txt_ref_dept', '') or 'Attending Specialist'}\n"
            f"Urgency Level: {ss.get('sel_ref_urgency', 'Routine')} | Date of Referral: {dis_date or 'N/A'}\n\n"
            f"Primary Reason for Referral & Clinical Question:\n"
            f"{ss.get('txt_ref_reason', '').strip() or 'Clinical consultation and management recommendation'}\n\n"
            "--------------------------------------------------------------------------------\n"
            "[ 1. PATIENT DEMOGRAPHICS & WARD METADATA ]\n"
            f"Patient Name: {patient_name or 'NIL'}    RN/MRN: {rn_mrn or 'NIL'}\n"
            f"IC/Passport: {ic_passport or 'NIL'}    Age/Sex: {age_sex or 'NIL'}\n"
            f"Admission Date: {adm_date or 'NIL'}    Discharge Date: {dis_date or 'NIL'}\n"
            f"Referral Source: {referral_place or 'NIL'} {f'({referral_other})' if referral_other else ''}\n"
            f"Ward/Bed: {ward_bed or 'NIL'}    Attending Team: {attending_dr or 'NIL'}\n"
            f"Subspecialty Team: {subspec_team or 'NIL'}\n"
            f"Contact No: {contact_num or 'NIL'}    Caretaker: {caretaker or 'NIL'}\n"
            f"Address: {address or 'NIL'}\n\n"
            "[ 2. PROBLEM LIST & CLINICAL DIAGNOSES ]\n"
            "Primary / Acute Discharge Diagnoses:\n"
        )
    elif "5. Patient" in sel_summary_format:
        summary_text = (
            "Discharge summary for pt\n\n\n"
            f"Patient Name: {patient_name or 'NIL'}\tRN / MRN: {rn_mrn or 'NIL'}\n"
            f"IC / Passport: {ic_passport or 'NIL'}\tAge / Sex: {age_sex or 'NIL'}\n"
            f"Admission Date: {adm_date or 'NIL'}\tDischarge Date: {dis_date or 'NIL'}\n"
            f"Referral Source: {referral_place or 'NIL'} {f'({referral_other})' if referral_other else ''}\tWard / Bed: {ward_bed or 'NIL'}\n"
            "\t\n"
            f"Contact No: {contact_num or 'NIL'} | Caretaker: {caretaker or 'NIL'}\n"
            f"Address: {address or 'NIL'}\n\n"
            "[ 2. PROBLEM LIST & CLINICAL DIAGNOSES ]\n"
            "Primary / Acute Discharge Diagnoses:\n"
        )
        has_primary_p = False
        if p_ccf: summary_text += "• Decompensated Heart Failure\n"; has_primary_p = True
        if p_apo: summary_text += "• Acute Pulmonary Edema\n"; has_primary_p = True
        if p_copd: summary_text += "• Acute Exacerbation of COPD / Asthma\n"; has_primary_p = True
        if p_bronch: summary_text += f"• Bronchiectasis ({bronch_type}): {bronch_detail}\n"; has_primary_p = True
        if p_ild: summary_text += f"• Interstitial Lung Disease ({ild_type}): {ild_detail}\n"; has_primary_p = True
        if p_sepsis: summary_text += f"• Severe Sepsis secondary to: {sepsis_source}\n"; has_primary_p = True
        if p_poisoning: summary_text += f"• Poisoning: {poisoning_detail}\n"; has_primary_p = True
        if p_pneu: summary_text += f"• Severe Pneumonia ({pneu_type}): {pneu_detail}\n"; has_primary_p = True
        if p_snake: summary_text += f"• Snake Bite with Envenomation: {snake_detail}\n"; has_primary_p = True
        if p_acs: summary_text += f"• Acute Coronary Syndrome ({acs_type}) - TIMI: {acs_timi}\n"; has_primary_p = True
        if p_pe: summary_text += f"• Pulmonary Embolism ({pe_category}){f' [Resp Mod: {pe_resp_mod}]' if pe_resp_mod != 'None / Not Applicable' else ''}\n"; has_primary_p = True
        if p_stroke_pri: summary_text += f"• Acute Stroke ({stroke_type}): {stroke_subtype}\n"; has_primary_p = True
        if p_withdrawal: summary_text += f"• Drug Withdrawal ({withdrawal_type})\n"; has_primary_p = True
        if p_seizure: summary_text += f"• Seizures ({seizure_type}){f': {seizure_detail}' if seizure_detail else ''}\n"; has_primary_p = True
        # ==========================================
        # ADDITIONAL PRIMARY DIAGNOSES
        # ==========================================

        if p_syncope:
            summary_text += (
                f"• Syncope"
                f"{f': {syncope_remarks}' if syncope_remarks else ''}\n"
            )
            has_primary_p = True

        if p_biliary_sepsis:
            biliary_types = ", ".join(biliary_subtypes)

            summary_text += (
                f"• Acute Biliary Sepsis"
                f"{f' ({biliary_types})' if biliary_types else ''}"
                f"{f': {biliary_remarks}' if biliary_remarks else ''}\n"
            )
            has_primary_p = True

        if p_arrhythmia:
            summary_text += (
                f"• Cardiac Arrhythmia"
                f"{f': {p_arrhythmia_detail}' if p_arrhythmia_detail else ''}\n"
            )
            has_primary_p = True

        if other_primary: summary_text += f"• Others: {other_primary}\n"; has_primary_p = True
        if not has_primary_p: summary_text += "• NIL selected\n"

        summary_text += "\nSecondary Problems & Comorbidities:\n"
        has_sec_p = False
        if s_acs:
            summary_text += "• Secondary Acute Coronary Syndrome\n"
            has_sec_p = True
        if s_aki: summary_text += f"• AKI due to: {aki_cause if aki_cause else 'Hypoperfusion'}\n"; has_sec_p = True
        if s_ards: summary_text += f"• ARDS ({ards_severity if ards_severity else 'Moderate'})\n"; has_sec_p = True
        if s_rv_dys: summary_text += "• Right Ventricular Dysfunction / Failure\n"; has_sec_p = True
        if s_arrhythmia:
            summary_text += (
                f"• Cardiac Arrhythmia: "
                f"{arrhythmia_detail if arrhythmia_detail else 'Details not recorded'}\n"
            )
            has_sec_p = True

        if c_hf:
            summary_text += (
                f"• Heart Failure: {hf_stage or 'Stage not recorded'}"
                f"{f' [{hf_subtype}]' if hf_subtype else ''}"
                f"{f': {hf_detail}' if hf_detail else ''}\n"
            )
            has_sec_p = True

        if c_ckd_early:
            summary_text += (
                f"• CKD: {ckd_stage_sel or 'Stage not recorded'}"
                f"{f' (Baseline creatinine: {ckd_baseline})' if ckd_baseline else ''}\n"
            )
            has_sec_p = True

        if c_dm: summary_text += "• Diabetes Mellitus: Diagnosed\n"; has_sec_p = True
        if c_htn: summary_text += "• Hypertension\n"; has_sec_p = True
        if other_secondary: summary_text += f"• Others: {other_secondary}\n"; has_sec_p = True
        if not has_sec_p: summary_text += "• NIL selected\n"

        summary_text += f"\nFunctional Status & Capacity:\n• Mobility / Frailty: {frailty_selected if frailty_selected else 'Partially dependent'}\n\n"

        summary_text += (
            "[ 3. CLINICAL PROGRESS, POCUS & CEILING OF CARE ]\n"
            f"Main Presentation: {presentation if presentation else 'Readmission after discharge day after\nSob\nUnwell\nHypotension'}\n\n\n"
            "Ward Clinical Progress:\n"
            f"• Highest Oxygen Modality: {max_o2_modality if max_o2_modality else 'hfnc 60'}\n"
            f"• Oxygen Concentrator Needed: {o2_conc_dis if o2_conc_dis else 'No ()'}\n"
            f"• Ward Inotropes: {ino_ward_str if ino_ward_str else 'IV Noradrenaline, IV Dobutamine, IV Vasopressin ('}\n\n\n\n\n"
        )

        summary_text += "[ 4. KEY DIAGNOSTIC & LABORATORY TRENDS ]\n"
        if active_labs or (has_cs and cs_table_entries):
            if active_labs:
                summary_text += "Main Laboratory Flowsheet:\n"
                summary_text += f"{'Parameter':<25}" + "".join([f"{h:<14}" for h in headers[1:]]) + "\n"
                summary_text += "-" * 95 + "\n"
                for p_n, p_u, v1, v2, v3, v4, v5 in active_labs:
                    lbl = f"{p_n} ({p_u})" if p_u else p_n
                    summary_text += f"{lbl:<25}{v1:<14}{v2:<14}{v3:<14}{v4:<14}{v5:<14}\n"
                summary_text += "\n"
            if has_cs and cs_table_entries:
                summary_text += "Microbiological Culture & Sensitivity (C&S) & Antibiotic Trends:\n"
                summary_text += f"{'Specimen / Test':<22} | {'Date':<8} | {'Organism / Result':<25} | {'Antibiotics Given / Sensitivity':<25}\n"
                summary_text += "-"*85 + "\n"
                for spec, dt, org, abx in cs_table_entries:
                    summary_text += f"{spec:<22} | {dt:<8} | {org:<25} | {abx:<25}\n"
                summary_text += "\n"
        else:
            summary_text += "Main Laboratory Flowsheet:\n• NIL recorded\n\n"

        summary_text += (
            f"Fluid Strategy & Active Meds: {txt_so_fluid_balance_aim if txt_so_fluid_balance_aim else '-500'}\n"
            f"| Active Meds: {inpatient_regimen_text if inpatient_regimen_text else 'IV Tazosin 2.25g QID, IV Hydrocortisone 100mg TDS, IV Pantoprazole 40mg OD'}\n"
            f"5. Antibiotic Duration & Plan: {p_abx if p_abx else 'Tazosin 5 days if ng'}\n"
            f"7. Acute Dialysis / RRT Plan: {p_hd if p_hd else 'NIL'}\n\n\n\n"
        )

        med_dict_p = _get_reconciled_meds_data(ss)
        c_meds_p = med_dict_p['continued_home_meds']
        summary_text += "Group A: Active / Continued / Restarted Pre-Admission (Home) Medications:\n"
        if c_meds_p:
            for name, stat, reason in c_meds_p:
                r_str = f" — [{stat}]" + (f" (Reason/Notes: {reason})" if reason else "")
                summary_text += f"• {name}{r_str}\n"
        else:
            summary_text += "• Bisoprolol 2.5 mg OD — [Reduce] (Reason/Notes: Lv impaired ef)\n"

        summary_text += "\nGroup B: Newly Initiated Discharge Medications:\n"
        m_idx_p = 1
        if m_panto: summary_text += f"{m_idx_p}. Pantoprazole: {val_panto}\n"; m_idx_p += 1
        if m_caco3: summary_text += f"{m_idx_p}. Calcium Carbonate: {val_caco3}\n"; m_idx_p += 1
        if m_rocal: summary_text += f"{m_idx_p}. Rocaltrol: {val_rocal}\n"; m_idx_p += 1
        if m_sglt2: summary_text += f"{m_idx_p}. SGLT2i: {val_sglt2}\n"; m_idx_p += 1
        if m_spiro: summary_text += f"{m_idx_p}. Spironolactone: {val_spiro}\n"; m_idx_p += 1
        if m_fruse: summary_text += f"{m_idx_p}. Frusemide: {val_fruse}\n"; m_idx_p += 1
        if m_amlo: summary_text += f"{m_idx_p}. Amlodipine: {val_amlo}\n"; m_idx_p += 1
        if m_glyprin: summary_text += f"{m_idx_p}. Glyprin / Aspirin: {val_glyprin}\n"; m_idx_p += 1
        if m_atorva: summary_text += f"{m_idx_p}. Atorvastatin: {val_atorva}\n"; m_idx_p += 1
        if m_biso: summary_text += f"{m_idx_p}. Bisoprolol: {val_biso}\n"; m_idx_p += 1
        if m_metformin: summary_text += f"{m_idx_p}. Metformin: {val_metformin}\n"; m_idx_p += 1
        if m_gliclazide: summary_text += f"{m_idx_p}. Gliclazide: {val_gliclazide}\n"; m_idx_p += 1
        if m_zincofer: summary_text += f"{m_idx_p}. Zincofer: {val_zincofer}\n"; m_idx_p += 1
        if m_vit: summary_text += f"{m_idx_p}. Vitamins: {val_vit}\n"; m_idx_p += 1
        if med_custom: summary_text += f"• Additional Discharge Meds: {med_custom}\n"
        if m_idx_p == 1 and not med_custom:
            summary_text += "1. Pantoprazole: 40mg OD (Fixed)\n2. Calcium Carbonate: 500 mg BD\n3. Rocaltrol: 0.25 mcg OD\n4. SGLT2i: Dapagliflozin 10mg OD (Fixed)\n5. Spironolactone: 25 mg OD\n6. Frusemide: 40 mg OD\n7. Glyprin / Aspirin: 1 tablet (100mg) OD (Fixed)\n8. Atorvastatin: 40 mg ON (Night)\n9. Bisoprolol: 2.5 mg OD\n10. Metformin: Metformin IR 1 g BD\n11. Gliclazide: Gliclazide MR 60 mg OD\n12. Zincofer: 1 tablet OD\n13. Vitamins: 1 tablet OD\n"

        if pred_regimen_summary:
            summary_text += f"\n{pred_regimen_summary}\n"
        else:
            summary_text += "\nOral Prednisolone Regimen (Indication: Severe pneumonia ards):\n  - Step 1: Prednisolone 30 mg OD for 5 days\n  - Step 2: Then 20 mg OD for 5 days\n  - Step 3: Then 10 mg OD for 5 days\n  - Step 4: Then 5 mg OD for 5 days\n"
            
        if dexa_regimen_summary:
            summary_text += f"\n{dexa_regimen_summary}\n"

        summary_text += (
            "\n[ 6. TO COME AGAIN (TCA) / FOLLOW-UP PLAN & REFER BACK CRITERIA ]\n"
            f"• TCA AIM Rapid Review Clinic Plan: {aim_clinic_plan or 'Review symp\nCxr'}\n"
            f"• TCA Klinik Kesihatan (KK) Appointment Date: {tca_kk_str if tca_kk_str != 'Nil / Not Set' else '1/12'}\n"
            f"• TCA Other Specialist Clinic Appointment: {tca_subspec_str if tca_subspec_str != 'Nil / Not Set' else '13/01/2027'} {f'({tca_subspec_name})' if tca_subspec_name else '(AIM)'}\n"
            f"• TCA Imaging / Radiology Appointment: {tca_img_str if tca_img_str != 'Nil / Not Set' else '13/01/2027'} {f'({tca_img_type})' if tca_img_type else '(Cxr)'}\n"
            f"•\n"
            f"• Refer Back / Emergency Return Criteria: {red_flags or 'If worsening hf symptoms'}\n\n"
            f"Medical Officer: {mo_name1 or 'Dr ong ts'} (VMO: {vmo_name or 'Jaiprassad'})    Signature: _______________ Date: ________\n"
        )
    
    elif "3. Follow-Up" in sel_summary_format:
        review_title = (
            "ACUTE INTERNAL MEDICINE — FOLLOW-UP WARD REVIEW NOTE"
            if "3. Follow-Up" in sel_summary_format
            else "ACUTE INTERNAL MEDICINE — PREDISCHARGE WARD REVIEW NOTE")
        
        summary_text = (
           
            "================================================================================\n"
            f" {review_title}\n"
            "================================================================================\n\n"


            "[ 1. PATIENT DEMOGRAPHICS & WARD METADATA ]\n"
            f"Patient Name: {patient_name or 'NIL'}    RN/MRN: {rn_mrn or 'NIL'}\n"
            f"IC/Passport: {ic_passport or 'NIL'}    Age/Sex: {age_sex or 'NIL'}\n"
            f"Admission Date: {adm_date or 'NIL'}    Discharge Date: {dis_date or 'NIL'}\n"
            f"Referral Source: {referral_place or 'NIL'} {f'({referral_other})' if referral_other else ''}\n"
            f"Ward/Bed: {ward_bed or 'NIL'}    Attending Team: {attending_dr or 'NIL'}\n\n"
            "[ 2. PROBLEM LIST & CLINICAL DIAGNOSES ]\n"
            "Primary / Acute Discharge Diagnoses:\n"
        )
    else:
        summary_text = (
            "================================================================================\n"
            " ACUTE INTERNAL MEDICINE — EHR HOSPITAL DISCHARGE SUMMARY\n"
            "================================================================================\n\n"
            "[ 1. PATIENT DEMOGRAPHICS & WARD METADATA ]\n"
            f"Patient Name: {patient_name or 'NIL'}    RN/MRN: {rn_mrn or 'NIL'}\n"
            f"IC/Passport: {ic_passport or 'NIL'}    Age/Sex: {age_sex or 'NIL'}\n"
            f"Admission Date: {adm_date or 'NIL'}    Discharge Date: {dis_date or 'NIL'}\n"
            f"Referral Source: {referral_place or 'NIL'} {f'({referral_other})' if referral_other else ''}\n"
            f"Ward/Bed: {ward_bed or 'NIL'}    Attending Team: {attending_dr or 'NIL'} {f'(VMO: {vmo_name})' if vmo_name else ''}\n"
            f"Subspecialty Team: {subspec_team or 'NIL'}\n"
            f"Contact No: {contact_num or 'NIL'}    Caretaker: {caretaker or 'NIL'}\n"
            f"Address: {address or 'NIL'}\n\n"
            "[ 2. PROBLEM LIST & CLINICAL DIAGNOSES ]\n"
            "Primary / Acute Discharge Diagnoses:\n"
        )

    has_primary = False
    if any(k in sel_summary_format for k in ["1. AIM Discharge Summary", "3. Follow-Up", "4. Clinical Consultation"]):
        has_primary = False
        if p_ccf: summary_text += "• Decompensated Heart Failure\n"; has_primary = True
        if p_apo: summary_text += "• Acute Pulmonary Edema\n"; has_primary = True
        if p_copd: summary_text += "• Acute Exacerbation of COPD / Asthma\n"; has_primary = True
        if p_bronch: summary_text += f"• Bronchiectasis ({bronch_type}): {bronch_detail}\n"; has_primary = True
        if p_ild: summary_text += f"• Interstitial Lung Disease ({ild_type}): {ild_detail}\n"; has_primary = True
        if p_sepsis: summary_text += f"• Severe Sepsis secondary to: {sepsis_source}\n"; has_primary = True
        if p_poisoning: summary_text += f"• Poisoning: {poisoning_detail}\n"; has_primary = True
        if p_pneu: summary_text += f"• Severe Pneumonia ({pneu_type}): {pneu_detail}\n"; has_primary = True
        if p_snake: summary_text += f"• Snake Bite with Envenomation: {snake_detail}\n"; has_primary = True
        if p_acs: summary_text += f"• Acute Coronary Syndrome ({acs_type}) - TIMI: {acs_timi}\n"; has_primary = True
        if p_pe: summary_text += f"• Pulmonary Embolism ({pe_category}){f' [Resp Mod: {pe_resp_mod}]' if pe_resp_mod != 'None / Not Applicable' else ''}\n"; has_primary = True
        if p_stroke_pri:
            summary_text += f"• Acute Stroke ({stroke_type}): {stroke_subtype}\n"
            if nihss_score: summary_text += f"  - NIHSS Score: {nihss_score}\n"
            has_primary = True
        if p_withdrawal: summary_text += f"• Drug Withdrawal ({withdrawal_type})\n"; has_primary = True
        if p_seizure: summary_text += f"• Seizures ({seizure_type}){f': {seizure_detail}' if seizure_detail else ''}\n"; has_primary = True
        # ==========================================
        # ADDITIONAL PRIMARY DIAGNOSES
        # ==========================================

        if p_syncope:
            summary_text += (
                f"• Syncope"
                f"{f': {syncope_remarks}' if syncope_remarks else ''}\n"
            )
            has_primary = True

        if p_biliary_sepsis:
            biliary_types = ", ".join(biliary_subtypes)

            summary_text += (
                f"• Acute Biliary Sepsis"
                f"{f' ({biliary_types})' if biliary_types else ''}"
                f"{f': {biliary_remarks}' if biliary_remarks else ''}\n"
            )
            has_primary = True

        if p_arrhythmia:
            summary_text += (
                f"• Cardiac Arrhythmia"
                f"{f': {p_arrhythmia_detail}' if p_arrhythmia_detail else ''}\n"
            )
            has_primary = True

        if other_primary: summary_text += f"• Others: {other_primary}\n"; has_primary = True
        if not has_primary: summary_text += "• NIL selected\n"

        summary_text += "\nSecondary Problems & Comorbidities:\n"
        has_sec = False
        if s_acs:
            summary_text += "• Secondary Acute Coronary Syndrome\n"
            has_sec = True
        if s_aki: summary_text += f"• AKI due to: {aki_cause if aki_cause else 'Diagnosed'}\n"; has_sec = True
        if s_ards: summary_text += f"• ARDS ({ards_severity if ards_severity else 'Diagnosed'})\n"; has_sec = True
        if s_rv_dys: summary_text += "• Right Ventricular Dysfunction / Failure\n"; has_sec = True
        if s_arrhythmia: summary_text += f"• Cardiac Arrhythmia: {arrhythmia_detail if arrhythmia_detail else 'Diagnosed'}\n"; has_sec = True
        if s_stroke: summary_text += f"• Stroke (Secondary){f': {s_stroke_detail}' if s_stroke_detail else ''}\n"; has_sec = True
        if s_pe_sec: summary_text += f"• Pulmonary Embolism (Secondary){f': {s_pe_detail}' if s_pe_detail else ''}\n"; has_sec = True
        if other_secondary: summary_text += f"• Others: {other_secondary}\n"; has_sec = True

        if c_hf:
            hf_str = f"• Heart Failure: {hf_stage}"
            if hf_subtype: hf_str += f" [{hf_subtype}]"
            if hf_detail: hf_str += f": {hf_detail}"
            summary_text += f"{hf_str}\n"; has_sec = True
        if c_ckd_early: summary_text += f"• Early Stage CKD ({ckd_stage_sel}) - Baseline Creat: {ckd_baseline if ckd_baseline else 'N/A'}\n"; has_sec = True
        if c_esrf: summary_text += f"• ESRF ({esrf_cat}): {esrf_detail if esrf_detail else 'On Dialysis'}\n"; has_sec = True
        if c_cad: summary_text += f"• Coronary Artery Disease (CAD): {cad_detail if cad_detail else 'Diagnosed'}\n"; has_sec = True
        if c_dm: summary_text += f"• Diabetes Mellitus (DM): {dm_detail if dm_detail else 'Diagnosed'}\n"; has_sec = True
        if c_htn: summary_text += "• Hypertension (HTN)\n"; has_sec = True
        if other_comorb: summary_text += f"• Other Comorbidities: {other_comorb}\n"; has_sec = True
        if not has_sec: summary_text += "• NIL selected\n"

        func_gen_items = []
        if frailty_selected: func_gen_items.append(f"Mobility / Frailty: {frailty_selected}")
        if nyha_mets and str(nyha_mets).strip() and str(nyha_mets) != "Not Specified": func_gen_items.append(f"Capacity: {nyha_mets}")
        if func_notes: func_gen_items.append(f"Notes: {func_notes}")
        func_gen_str = " | ".join(func_gen_items) if func_gen_items else "NIL recorded"
        summary_text += f"\nFunctional Status & Capacity:\n• {func_gen_str}\n\n"
        pocus_summary = _get_completed_pocus_summary(
            st.session_state)

        
        # Section 3
        summary_text += (
            "[ 3. CLINICAL PROGRESS, POCUS & CEILING OF CARE ]\n"
            f"Presentation:\n{presentation if presentation else '• NIL recorded'}\n\n"

            f"Interventions & Acute Care:\n"
            f"• O2 Support: {int_o2 if int_o2 else 'NIL / Room Air'} {f'({int_o2_remarks})' if int_o2_remarks else ''} | "
            f"Fluid Given: {int_fluid if int_fluid else 'NIL'} {f'({int_fluid_remarks})' if int_fluid_remarks else ''} | "
            f"Inotropes: {ino_acute_str}\n\n"
            f"Ward Clinical Progress & Milestones:\n"
            f"• Ward Inotropes Support: **{ino_ward_str if ino_ward_str else 'Nil in ward'}**\n"
            f"• 💉 **Inotropes OFF Milestone:** **{inotropes_off_milestone_str}**\n"
            f"• Highest Oxygen Modality: **{max_o2_modality if max_o2_modality else 'Room Air'}** (FiO2: {max_fio2 if max_fio2 else '21'}%, Duration: {o2_duration if o2_duration else 'N/A'})\n"
            f"• 🌬️ **Oxygen Weaning Milestone:** **{o2_wean_milestone_str}**\n"
            f"• Oxygen Concentrator Needed: {o2_conc_dis if o2_conc_dis else 'No'} ({o2_conc_duration if o2_conc_duration else 'N/A'})\n\n"

            f"Current Ward Status & Clinical Findings:\n"
            f"• Admitted to Ward: {ss.get('txt_history', '').strip() or 'NIL recorded'}\n"
            f"• Currently: {ss.get('sel_gcs_loc', 'Active / Alert')}, GCS {ss.get('num_gcs_score', 15)}/15, Color: {ss.get('sel_pt_color', 'Pink')}, Resp Pattern: {', '.join(ss.get('mult_resp_pattern', ['Normal'])) if isinstance(ss.get('mult_resp_pattern'), list) else 'Normal'}\n"
            f"• On Examination (O/E): {ss.get('txt_examination', '').strip() or 'NIL recorded'}\n"
            f"• On Oxygen: {max_o2_modality if max_o2_modality else 'Room Air'} | Inotropes: {ino_ward_str}\n"
            f"• Bedside Hemodynamics: HR {ss.get('num_hr_bpm', 90)} bpm, BP {ss.get('num_sbp_mmHg', 120)}/{ss.get('num_dbp_mmHg', 80)} mmHg (MAP {calc_map} mmHg, SI {calc_shock_index}), RR {ss.get('num_rr_min', 18)}/min, SpO2 {ss.get('num_spo2_pct', 98)}% (FiO2 {ss.get('num_fio2_pct', 21)}%, P/F {calc_pf_ratio}, ROX {calc_rox_index}), pH {ss.get('num_abg_ph', 7.40)}, CRT {ss.get('num_crt_sec', 2.0)}s, Lactate {ss.get('num_serum_lactate', 1.2)} mmol/L | DXT: {ss.get('txt_dxt', '') or 'NIL'}, Ketone: {ss.get('txt_ketone', '') or 'NIL'}, U/O: {ss.get('txt_uo', '') or 'NIL'}\n\n"

            f"{'POCUS Summary & Diagnostics:' + chr(10) + pocus_summary + chr(10) if pocus_summary else ''}"
            f"• Diagnostics: ECG: {ecg_findings if ecg_findings else 'Normal'} | CXR: {cxr_findings if cxr_findings else 'Clear'} | QSTAT: {ss.get('sel_qstat_test', 'Not Done / Nil')} | Trop I: {ss.get('txt_trop_i', '') or 'NIL'} | ProBNP: {ss.get('txt_pro_bnp', '') or 'NIL'} | Other Imagings: {other_ix if other_ix else 'NIL'}\n"
            f"• Acute Dialysis: {dial_str}\n\n"

            f"RESUSCITATION STATUS & CEILING OF CARE:\n"
            f"• Advanced Directive / Wish: {Advance_directive or 'No / Not Discussed'}\n"
            f"• Resuscitation Status: {resus_code_selected or 'Full Code / See Notes'}\n"
            f"• Maximum Ceiling Interventions: {resus_extra_str}\n"
            f"• Directives / Notes: {resus_notes or 'NIL'}\n\n"
        )

        # Section 4
        if active_labs or (has_cs and cs_table_entries):
            summary_text += "[ 4. KEY DIAGNOSTIC & LABORATORY TRENDS ]\n"
            if active_labs:
                summary_text += f"{'Parameter':<25}" + "".join([f"{h:<14}" for h in headers[1:]]) + "\n"
                summary_text += "-" * 95 + "\n"
                for p_n, p_u, v1, v2, v3, v4, v5 in active_labs:
                    lbl = f"{p_n} ({p_u})" if p_u else p_n
                    summary_text += f"{lbl:<25}{v1:<14}{v2:<14}{v3:<14}{v4:<14}{v5:<14}\n"
                summary_text += "\n"
            if has_cs and cs_table_entries:
                summary_text += "Microbiological Culture & Sensitivity (C&S) & Antibiotic Trends:\n"
                summary_text += f"{'Specimen / Test':<22} | {'Date':<8} | {'Organism / Result':<25} | {'Antibiotics / Sensitivity':<25}\n"
                summary_text += "-"*85 + "\n"
                for spec, dt, org, abx in cs_table_entries:
                    summary_text += f"{spec:<22} | {dt:<8} | {org:<25} | {abx:<25}\n"
                summary_text += "\n"
        
            else:
                summary_text += (
                "[ 4. KEY DIAGNOSTIC & LABORATORY TRENDS ]\n"
                "• NIL / Not Applicable "
                "(No laboratory trend data recorded)\n\n"
            )

        summary_text += (
            "[ 5. MANAGEMENT PLAN & DISCHARGE REGIMEN ]\n"
        )


            # ==========================================
        # FINAL CONFIRMED DISCHARGE MEDICATIONS
        # ==========================================

        summary_text += (
            _get_confirmed_discharge_meds_summary(ss)
            + "\n\n"
        )

        # ==========================================
        # MEDICATION CHANGES DURING ADMISSION
        # ==========================================

        summary_text += (
            "MEDICATION CHANGES DURING ADMISSION:\n"
        )

        rec = ss.get("home_med_reconciliation") or {}

        withheld_meds = rec.get("withheld_home_meds", [])
        confirmed_meds = ss.get("confirmed_discharge_meds", []) or []

        restarted_names = {
            str(med.get("original", "")).strip().lower()
            for med in confirmed_meds
            if med.get("decision") == "Restart on discharge"}

        changes_found = False

        for name, status, reason in withheld_meds:

            name_key = str(name).strip().lower()

            if name_key in restarted_names:
                continue

            summary_text += (
                f"• {name} — {status}"
                f"{f' | Reason: {reason}' if reason else ''}\n"
            )

            changes_found = True

        for med in confirmed_meds:

            if med.get("decision") == "Restart on discharge":

                summary_text += (
                    f"• Restarted: {med.get('original', '')}"
                    f" → {med.get('regimen', '')}\n"
                )

                changes_found = True

            elif med.get("decision") == "Continue at different discharge dose":

                summary_text += (
                    f"• Dose adjusted: {med.get('original', '')}"
                    f" → {med.get('regimen', '')}\n"
                )

                changes_found = True

        if not changes_found:
            summary_text += "• No medication changes recorded.\n"

        summary_text += "\n"

        summary_text += (
            "\n[ 6. TO COME AGAIN (TCA) / FOLLOW-UP PLAN & REFER BACK CRITERIA ]\n"
            f"• TCA AIM Rapid Review Clinic Plan: {aim_clinic_plan or 'NIL'}\n"
            f"• TCA Klinik Kesihatan (KK) Appointment Date: {tca_kk_str}\n"
            f"• TCA Other Specialist Clinic Appointment: {tca_subspec_str}{f' ({tca_subspec_name})' if tca_subspec_name else ''}\n"
            f"• TCA Imaging / Radiology Appointment: {tca_img_str}{f' ({tca_img_type})' if tca_img_type else ''}\n"
            f"• TCA Planned Intervention / Procedure: {tca_intervention_str}{f' ({tca_intervention_type})' if tca_intervention_type else ''}\n"
            f"• TCA Special Investigation (Special Ix / Review): {tca_special_ix_str}{f' ({tca_special_ix_type})' if tca_special_ix_type else ''}\n"
            f"• Other Subspecialty Clinic Notes: {other_clinic_plan or 'NIL'}\n"
            f"• Refer Back / Emergency Return Criteria: {red_flags or 'NIL'}\n\n"
            f"Medical Officer: {mo_name1 or 'NIL'} {f'(VMO: {vmo_name})' if vmo_name else ''} {f'(Incharge: {mo_name2})' if mo_name2 else ''}    Signature: _______________    Date: ________"
        )


    # UI Section for Plain Text Box
    st.subheader("Generated Summary Preview & 1-Click Copy")
    st.session_state["txt_summary_preview"] = summary_text
    st.caption("⚡ **1-Click Copyable Box**: Use the copy button at top-right of the box below to copy summary in 1 tap:")
    st.code(summary_text, language="text")
    st.text_area("Plain Text Summary (Alternative Text Area)", value=summary_text, height=300, key="txt_summary_preview")

    # Define DOCX & PDF generators for Discharge Summary
    def generate_docx():
        globals().update(_get_export_context(st.session_state))
        doc = docx.Document()

        if logo_file is not None:
            try:
                logo_file.seek(0)
                p_logo = doc.add_paragraph()
                p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run_logo = p_logo.add_run()
                run_logo.add_picture(io.BytesIO(logo_file.read()), width=Inches(1.5))
            except Exception:
                pass

        section = doc.sections[0]
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

        fmt_sel = st.session_state.get("sel_summary_format", "1. AIM Discharge Summary")
        p_title = doc.add_paragraph()

        def add_sec_heading(title):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(title)
            run.bold = True
            run.font.size = Pt(11)
            run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

        # ==========================================
        # WARD REVIEW DOCUMENT TYPE
        # ==========================================

        # ==========================================
        # WORD WARD REVIEW TYPE & DATE
        # ==========================================

        is_first = "2. First Ward" in fmt_sel
        is_fu = "3. Follow-Up" in fmt_sel
        is_predis = "4. Predischarge" in fmt_sel

        if is_first or is_fu or is_predis:

            if is_first:
                t_title = "ACUTE INTERNAL MEDICINE - FIRST WARD REVIEW NOTE"
                rev_dt_val = str_first

            elif is_fu:
                t_title = "ACUTE INTERNAL MEDICINE - FOLLOW-UP WARD REVIEW NOTE"

                selected_fu_date = st.session_state.get(
                    "selected_followup_date"
                )

                rev_dt_val = (
                    selected_fu_date.strftime("%d/%m/%Y")
                    if selected_fu_date
                    else "Date not recorded"
                )

            else:
                t_title = "ACUTE INTERNAL MEDICINE - PREDISCHARGE WARD REVIEW NOTE"
                rev_dt_val = str_predis

            if not rev_dt_val:
                rev_dt_val = "Date not recorded"

            p_title = doc.add_paragraph()
            run_t = p_title.add_run(t_title)
            run_t.bold = True
            run_t.font.size = Pt(14)
            run_t.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
            p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # ==========================================
            # FIRST / FOLLOW-UP WARD REVIEW METADATA
            # ==========================================

            t1 = doc.add_table(rows=6, cols=2)
            t1.style = "Table Grid"
            t1.alignment = WD_TABLE_ALIGNMENT.CENTER

            row_data = [
                (
                    f"Patient Name: {patient_name or 'NIL'}",
                    f"RN / MRN: {rn_mrn or 'NIL'}"
                ),
                (
                    f"IC / Passport: {ic_passport or 'NIL'}",
                    f"Age / Sex: {age_sex or 'NIL'}"
                ),
                (
                    f"Admission Date: {adm_date or 'NIL'}",
                    f"Review Date: {rev_dt_val}"
                ),
                (
                    f"Ward / Bed: {ward_bed or 'NIL'}",
                    "AIM Consultant: Dr Carmen Koay Gaik Bee"
                ),
                (
                    f"MO / Specialist In-Charge: {st.session_state.get('txt_mo2_name', '') or 'NIL'}",
                    f"First Attending MO: {st.session_state.get('txt_first_attending_mo', '') or 'NIL'}"

                ),
                (
                    f"Other Subspecialties Involved: {subspec_team or 'NIL'}",
                    f"Attending Team: {attending_dr or 'NIL'}"
                )
            ]

            for idx, (c1, c2) in enumerate(row_data):
                t1.rows[idx].cells[0].text = c1
                t1.rows[idx].cells[1].text = c2

            add_sec_heading("• 1. PROBLEM LIST & CLINICAL HISTORY")
            p1 = doc.add_paragraph()
            num_probs = _get_numbered_problem_list_text(st.session_state)
            p1.add_run(f"{num_probs}\n\n")
            if not is_fu:
                p1.add_run("Clinical History (Hx):\n").bold = True
                p1.add_run(
                    f"{st.session_state.get('txt_history', '').strip() or 'NIL'}\n\n"
                )
            p1.add_run("Functional Status & Capacity:\n").bold = True
            p1.add_run(f"• {func_summary_str}\n")

            add_sec_heading("• 2. VITAL SIGNS, HEMODYNAMICS & GENERAL CONDITION (O/E)")
            p2 = doc.add_paragraph()
            exam_val = ss.get('txt_examination', '').strip()
            loc_val = ss.get('sel_gcs_loc', 'Active / Alert')
            gcs_val = ss.get('num_gcs_score', 15)
            color_val = ss.get('sel_pt_color', 'Pink')
            resp_p = ', '.join(st.session_state.get('mult_resp_pattern', ['Normal'])) if isinstance(st.session_state.get('mult_resp_pattern'), list) else 'Normal'
            
            ino_needed = ss.get('sel_inotropes_needed', 'No')
            ino_list = ss.get('mult_inotropes_ward', [])
            active_ino_list = [x for x in ino_list if x != 'Nil / None'] if isinstance(ino_list, list) else []
            inotropes_phrase = " Inotropes: Off / None" if (ino_needed != 'Yes' or not active_ino_list) else f" Inotropes: {', '.join(active_ino_list)}"

            p2.add_run(f"General Condition: {loc_val} (GCS {gcs_val}/15), Color: {color_val}, Resp: {resp_p}\n")
            p2.add_run(f"Physical Examination (O/E): {exam_val if exam_val else 'Alert, pink. Lungs clear, CVS S1 S2, Abdomen soft.'}\n\n")
            p2.add_run("Vitals & Hemodynamics:\n").bold = True
            p2.add_run(f"HR: {st.session_state.get('num_hr_bpm', 0)} bpm ({st.session_state.get('sel_pulse_vol', 'Normal')}, {st.session_state.get('sel_pulse_rhythm', 'Regular')})\n")
            p2.add_run(f"BP: {st.session_state.get('num_sbp_mmHg', 0)}/{st.session_state.get('num_dbp_mmHg', 0)} mmHg (MAP: {calc_map} mmHg [{m_stat}]{inotropes_phrase}, Shock Index: {calc_shock_index})\n")
            p2.add_run(f"RR: {st.session_state.get('num_rr_min', 0)}/min ({resp_p})\n")
            p2.add_run(f"SpO2: {st.session_state.get('num_spo2_pct', 0)}% (FiO2: {st.session_state.get('num_fio2_pct', 21)}%, P/F: {calc_pf_ratio}, ROX: {calc_rox_index})\n")
            p2.add_run(f"pH: {st.session_state.get('num_abg_ph', 7.40)}, Periphery: {st.session_state.get('sel_pt_color', 'Pink')}\n")
            p2.add_run(f"GCS: {st.session_state.get('num_gcs_score', 15)}/15 ({st.session_state.get('sel_gcs_loc', 'Active / Alert')}), CRT: {st.session_state.get('num_crt_sec', 0.0)}s, Lactate: {st.session_state.get('num_serum_lactate', 0.0)} mmol/L\n")
            p2.add_run(f"DXT: {st.session_state.get('txt_dxt', '') or 'NIL'} | Ketone: {st.session_state.get('txt_ketone', '') or 'NIL'} | U/O: {st.session_state.get('txt_uo', '') or 'NIL'}\n")

            # ==========================================
            # COMPLETED POCUS ASSESSMENTS ONLY
            # ==========================================

            pocus_summary = _get_completed_pocus_summary(
                st.session_state
            )

            if pocus_summary:

                add_sec_heading(
                    "• 3. BEDSIDE POCUS & DIAGNOSTICS"
                )

                p3 = doc.add_paragraph()

                p3.add_run(
                    pocus_summary + "\n"
                )

                interpretation = str(
                    st.session_state.get(
                        "txt_interp_fluid_hemo_status", ""
                    ) or ""
                ).strip()

                impression = str(
                    st.session_state.get(
                        "txt_overall_interpretation", ""
                    ) or ""
                ).strip()

                if interpretation:
                    p3.add_run(
                        f"Interpretation: {interpretation}\n"
                    )

                if impression:
                    p3.add_run(
                        f"Master Impression: {impression}\n"
                    )


            add_sec_heading("• 4. RESUSCITATION DIRECTIVE & CEILING OF CARE")
            p4 = doc.add_paragraph()
            p4.add_run(f"Directive: {resus_code_selected or 'Full Code'} | Notes: {resus_notes or 'Full active ward management'}\n")

            add_sec_heading("• 5. RECENT / LATEST INVESTIGATIONS & DIAGNOSTICS REVIEWED")
            p_ix_prev = doc.add_paragraph()
            latest_ix_str = _get_latest_investigations_reviewed_summary(st.session_state)
            p_ix_prev.add_run(f"{latest_ix_str}\n")

            add_sec_heading("• 6. PLANNED REPEAT INVESTIGATIONS & IMAGING")
            p5 = doc.add_paragraph()
            labs_p_str, img_p_str = _get_planned_ix_and_img_summary(st.session_state)
            p5.add_run(f"Selected Repeat Labs: {labs_p_str}\n")
            p5.add_run(f"Selected Repeat Imaging: {img_p_str}\n")

            meds_summary_str = (
                _get_active_inpatient_meds_summary(
                    st.session_state
                )
                or "No active inpatient medications recorded"
            )

            add_sec_heading("• 7. WARD ROUND MANAGEMENT PLAN")
            p6 = doc.add_paragraph()
            plan_resp_val = ss.get('txt_plan_resp', '').strip() or 'Prop up patient, Chest physiotherapy'
            plan_ino_act = ss.get('sel_plan_ino_action', 'Keep Same')
            plan_cvs_val = ss.get('txt_plan_cvs', '').strip() or f"Action: {plan_ino_act} | Inotropes: Off / None"
            plan_fluid_val = ss.get('txt_plan_fluid', '').strip() or f"Aim balance: {ss.get('txt_so_fluid_balance_aim', 'Aim Neutral')}"
            plan_dm_val = ss.get('txt_plan_dm', '').strip() or "None / Not Required"
            plan_abx_val = ss.get('txt_plan_abx', '').strip() or "Cont current ABX regimen"
            plan_std_val = ss.get('txt_plan_standard', '').strip() or 'LMWH 5000u BD, Chest physio, Deep breathing exercise, Limb physio, Rest in bed'
            
            p6.add_run("A. Acute Management Plan:\n").bold = True
            p6.add_run(f"1) Respiratory & Oxygenation: {plan_resp_val}\n")
            p6.add_run(f"2) Circulatory & Inotropes: {plan_cvs_val}\n")
            p6.add_run(f"3) Fluid Strategy & Balance: {plan_fluid_val} | IV & Oral Meds: {meds_summary_str}\n")
            p6.add_run(f"4) Glycemic Management: {plan_dm_val}\n")
            p6.add_run(f"5) Antibiotics: {plan_abx_val}\n")
            p6.add_run(f"6) Standard Supportive Care: {plan_std_val}\n\n")
            
            p6.add_run("B. Long Term / Discharge Plan:\n").bold = True
            p6.add_run(f"1) Target Discharge Date: {plan_dis_date if plan_dis_date else 'KIV stability'}\n")
            p6.add_run(f"2) Continued Follow-Up: {plan_dis_fup}\n")
            p6.add_run("3) Prepare Discharge Summary\n")
            p6.add_run("4) Pharmacist Counselling\n")
# ==========================================
            # PREDISCHARGE MEDICATION CONFIRMATION
            # ==========================================

            if is_predis:


                add_sec_heading(
                    "• 8. PREDISCHARGE MEDICATION CONFIRMATION"
                )

                p_dis_meds = doc.add_paragraph()

                confirmed_text = (
                    _get_confirmed_discharge_meds_summary(
                        st.session_state
                    )
                )

                p_dis_meds.add_run(confirmed_text)

            target = io.BytesIO()
            doc.save(target)
            return target.getvalue()
        
        elif "5. Clinical Consultation" in fmt_sel:
            t_str = "CLINICAL CONSULTATION / REFERRAL LETTER"
        elif "6. Patient" in fmt_sel:
            t_str = "PATIENT DISCHARGE HANDOUT & INFORMATION SUMMARY"
        else:
            t_str = "ACUTE INTERNAL MEDICINE — EHR HOSPITAL DISCHARGE SUMMARY"
        run_t = p_title.add_run(t_str)
        run_t.bold = True
        run_t.font.size = Pt(14)
        run_t.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        def add_sec_heading(title):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(title)
            run.bold = True
            run.font.size = Pt(11)
            run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

        # Section 1
        add_sec_heading("[ 1. PATIENT DEMOGRAPHICS & WARD METADATA ]")
        t1 = doc.add_table(rows=5, cols=2)
        t1.style = 'Table Grid'
        t1.alignment = WD_TABLE_ALIGNMENT.CENTER
            
        row_data = [
            (f"Patient Name: {patient_name}", f"RN / MRN: {rn_mrn}"),
            (f"IC / Passport: {ic_passport}", f"Age / Sex: {age_sex}"),
            (f"Admission Date: {adm_date}", f"Discharge Date: {dis_date}"),
            (f"Referral Source: {referral_place} ({referral_other})", f"Ward / Bed: {ward_bed}"),
            (f"Attending Doctor: {attending_dr} {f'(VMO: {vmo_name})' if vmo_name else ''}", f"Subspecialty Team: {subspec_team}")
        ]
        for idx, (c1, c2) in enumerate(row_data):
            t1.rows[idx].cells[0].text = c1
            t1.rows[idx].cells[1].text = c2

        p_meta = doc.add_paragraph()
        p_meta.add_run(f"Contact No: {contact_num} | Caretaker: {caretaker}\nAddress: {address}").italic = True

        # Section 2
        add_sec_heading("[ 2. PROBLEM LIST & CLINICAL DIAGNOSES ]")
        p_prob = doc.add_paragraph()
        p_prob.add_run("Primary / Acute Discharge Diagnoses:\n").bold = True
        if p_ccf: p_prob.add_run("• Decompensated Heart Failure\n")
        if p_apo: p_prob.add_run("• Acute Pulmonary Edema\n")
        if p_copd: p_prob.add_run("• Acute Exacerbation of COPD / Asthma\n")
        if p_bronch: p_prob.add_run(f"• Bronchiectasis ({bronch_type}): {bronch_detail}\n")
        if p_ild: p_prob.add_run(f"• Interstitial Lung Disease ({ild_type}): {ild_detail}\n")
        if p_sepsis: p_prob.add_run(f"• Severe Sepsis secondary to: {sepsis_source}\n")
        if p_poisoning: p_prob.add_run(f"• Poisoning: {poisoning_detail}\n")
        if p_pneu: p_prob.add_run(f"• Severe Pneumonia ({pneu_type}): {pneu_detail}\n")
        if p_snake: p_prob.add_run(f"• Snake Bite with Envenomation: {snake_detail}\n")
        if p_acs: p_prob.add_run(f"• Acute Coronary Syndrome ({acs_type}) - TIMI: {acs_timi}\n")
        if p_pe: p_prob.add_run(f"• Pulmonary Embolism ({pe_category}){f' [Resp Mod: {pe_resp_mod}]' if pe_resp_mod != 'None / Not Applicable' else ''}\n")
        if p_stroke_pri:
            p_prob.add_run(f"• Acute Stroke ({stroke_type}): {stroke_subtype}\n")
            if nihss_score: p_prob.add_run(f"  - NIHSS Score: {nihss_score}\n")
        if p_withdrawal: p_prob.add_run(f"• Drug Withdrawal ({withdrawal_type})\n")
        if p_seizure: p_prob.add_run(f"• Seizures ({seizure_type}){f': {seizure_detail}' if seizure_detail else ''}\n")
        # ==========================================
        # ADDITIONAL PRIMARY DIAGNOSES
        # ==========================================

        if p_syncope:
            p_prob.add_run(
                f"• Syncope"
                f"{f': {syncope_remarks}' if syncope_remarks else ''}\n"
            )

        if p_biliary_sepsis:
            biliary_types = ", ".join(biliary_subtypes)

            p_prob.add_run(
                f"• Acute Biliary Sepsis"
                f"{f' ({biliary_types})' if biliary_types else ''}"
                f"{f': {biliary_remarks}' if biliary_remarks else ''}\n"
            )

        if p_arrhythmia:
            p_prob.add_run(
                f"• Cardiac Arrhythmia"
                f"{f': {p_arrhythmia_detail}' if p_arrhythmia_detail else ''}\n"
            )

        if other_primary: p_prob.add_run(f"• Others: {other_primary}\n")

        p_prob.add_run("\nSecondary Problems & Comorbidities:\n").bold = True
        if s_acs:
            p_prob.add_run("• Secondary Acute Coronary Syndrome\n")
        if s_aki: p_prob.add_run(f"• AKI due to: {aki_cause if aki_cause else 'Diagnosed'}\n")
        if s_ards: p_prob.add_run(f"• ARDS ({ards_severity if ards_severity else 'Diagnosed'})\n")
        if s_rv_dys: p_prob.add_run("• Right Ventricular Dysfunction / Failure\n")
        if s_arrhythmia: p_prob.add_run(f"• Cardiac Arrhythmia: {arrhythmia_detail if arrhythmia_detail else 'Diagnosed'}\n")
        if s_stroke: p_prob.add_run(f"• Stroke (Secondary){f': {s_stroke_detail}' if s_stroke_detail else ''}\n")
        if s_pe_sec: p_prob.add_run(f"• Pulmonary Embolism (Secondary){f': {s_pe_detail}' if s_pe_detail else ''}\n")
        if c_hf:
            hf_str = f"• Heart Failure: {hf_stage}"
            if hf_subtype: hf_str += f" [{hf_subtype}]"
            if hf_detail: hf_str += f": {hf_detail}"
            p_prob.add_run(f"{hf_str}\n")
        if c_ckd_early: p_prob.add_run(f"• CKD: {ckd_stage_sel}{f' ({ckd_baseline})' if ckd_baseline else ''}\n")
        if c_esrf: p_prob.add_run(f"• Advanced CKD / ESRF: {esrf_cat}{f' ({esrf_detail})' if esrf_detail else ''}\n")
        if c_cad: p_prob.add_run(f"• CAD / ASCVD: {cad_detail if cad_detail else 'Diagnosed'}\n")
        if c_dm: p_prob.add_run(f"• Diabetes Mellitus: {dm_detail if dm_detail else 'Diagnosed'}\n")
        if c_htn: p_prob.add_run("• Hypertension\n")
        if other_comorb: p_prob.add_run(f"• Other Comorbidities: {other_comorb}\n")

        if frailty_selected or nyha_mets != "Not Specified" or func_notes:
            p_prob.add_run("\nFunctional Status & Capacity:\n").bold = True
            if frailty_selected: p_prob.add_run(f"• Mobility / Frailty: {', '.join(frailty_selected)}\n")
            if nyha_mets != "Not Specified": p_prob.add_run(f"• NYHA / METS Capacity: {nyha_mets}\n")
            if func_notes: p_prob.add_run(f"• Functional Notes: {func_notes}\n")

        # Section 3
        add_sec_heading("[ 3. CLINICAL PROGRESS, POCUS & CEILING OF CARE ]")
        p_prog = doc.add_paragraph()
        p_prog.add_run(f"Main Presentation: {presentation}\n")
        p_prog.add_run("Initial Acute Interventions:\n").bold = True
        p_prog.add_run(f"• Oxygen: {int_o2} {f'({int_o2_remarks})' if int_o2_remarks else ''}\n")
        p_prog.add_run(f"• Fluid Bolus: {int_fluid} {f'({int_fluid_remarks})' if int_fluid_remarks else ''}\n")
        p_prog.add_run(f"• Inotropes: {int_inotropes} {f'({int_inotropes_acute_remarks})' if int_inotropes_acute_remarks else ''}\n")
        p_prog.add_run(f"• Initial POCUS (By {ed_pocus_performer}): {ed_scan_findings if ed_scan_findings else 'N/A'}\n\n")

        p_prog.add_run("Ward Clinical Progress:\n").bold = True
        p_prog.add_run(f"• Highest Oxygen Modality: {max_o2_modality if max_o2_modality else 'Room Air'} (FiO2: {max_fio2 if max_fio2 else '21'}, Duration: {o2_duration if o2_duration else ''})\n")
        p_prog.add_run(f"• Oxygen Concentrator Needed: {o2_conc_dis if o2_conc_dis else 'No'} ({o2_conc_duration if o2_conc_duration else ''})\n")
        p_prog.add_run(f"• Ward Inotropes: {inotropes_str if inotropes_str else 'Nil in ward'}\n\n")
        if dp_lines:
            routine_terms = [
                "continue current management",
                "monitor vitals",
                "same plan",
                "for repeat bloods",
                "continue antibiotics"
            ]
            seen = set()
            filtered_dp = []
            for dpline in dp_lines:
                norm = dpline.lower().strip()
                is_first_review = "first review" in norm or "admission" in norm
                if not is_first_review and any(x in norm for x in routine_terms):
                    continue
                if norm in seen:
                    continue
                seen.add(norm)
                filtered_dp.append(dpline)
            
            if filtered_dp:
                p_prog.add_run("Key Clinical Events & Ward Progression:\n").bold = True
                for dpline in filtered_dp:
                    clean_l = dpline.lstrip("• ").strip()
                    p_prog.add_run(f"• {clean_l}\n")
                p_prog.add_run("\n")

        if inmed_list:
            p_prog.add_run("Inpatient Medications & Treatment Administered:\n").bold = True
            for imline in inmed_list:
                p_prog.add_run(f"{imline}\n")
            p_prog.add_run("\n")

        p_prog.add_run("Ward POCUS & Diagnostics:\n").bold = True
        p_prog.add_run(f"• Cardiac: {pocus_heart} | Lung: {pocus_lung}\n")
        p_prog.add_run(f"• PLR: {pocus_plr} | Vessels: {pocus_vessels} | Others: {pocus_others}\n")
        p_prog.add_run(f"• Clinical Interpretation: {pocus_interp}\n")
        p_prog.add_run(f"• Diagnostics: ECG: {ecg_findings} | CXR: {cxr_findings} | Other Imagings: {other_ix}\n")
        dial_info = f"Acute Dialysis: {dialysis_needed} {f'(Mode: {dialysis_mode}' + (f', Date: {dialysis_date}' if dialysis_date else '') + (f', Recovery: {renal_recovery}' if renal_recovery else '') + ')' if dialysis_needed == 'Yes' else ''}\n"
        p_prog.add_run(dial_info)

        if proc_summary_lines:
            p_prog.add_run("Inpatient Procedures Performed:\n").bold = True
            for pline in proc_summary_lines:
                p_prog.add_run(f"{pline}\n")

        # Resuscitation Box
        t_resus = doc.add_table(rows=1, cols=1)
        t_resus.style = 'Table Grid'
        cell = t_resus.rows[0].cells[0]
        shd = parse_xml(r'<w:shd {} w:fill="FFF2CC"/>'.format(nsdecls('w')))
        cell._tc.get_or_add_tcPr().append(shd)
        p_r = cell.paragraphs[0]
        run_r_head = p_r.add_run("RESUSCITATION STATUS & CEILING OF CARE:\n")
        run_r_head.bold = True
        run_r_head.font.color.rgb = RGBColor(0x99, 0x00, 0x00)
        p_r.add_run(f"• Advanced Directive / Wish: {Advance_directive}\n")
        p_r.add_run(f"• Resuscitation Status: {', '.join(resus_code_selected) if resus_code_selected else 'Full Code'}\n")
        p_r.add_run(f"• Maximum Ceiling Interventions: {ceiling_str}\n")
        p_r.add_run(f"• Directives / Notes: {resus_notes if resus_notes else 'NIL'}")



        # Section 4: ABG + Labs
        add_sec_heading("[ 4. KEY DIAGNOSTIC & LABORATORY TRENDS ]")
        
        # Serial ABG Table
        if has_abg:
            p_abg_hdr = doc.add_paragraph()
            p_abg_hdr.add_run("Serial Arterial Blood Gas (ABG) Flowsheet:").bold = True
            t_abg = doc.add_table(rows=len(abg_inputs)+1, cols=len(active_abg_indices)+1)
            t_abg.style = 'Table Grid'
            abg_headers = ["Parameter"] + [abg_times[i] for i in active_abg_indices]
            for idx, h in enumerate(abg_headers):
                t_abg.rows[0].cells[idx].text = h
                t_abg.rows[0].cells[idx].paragraphs[0].runs[0].bold = True
            
            for r_idx, (label, vals) in enumerate(abg_inputs.items(), start=1):
                t_abg.rows[r_idx].cells[0].text = label
                for c_idx, i in enumerate(active_abg_indices):
                    t_abg.rows[r_idx].cells[c_idx+1].text = vals[i] if i < len(vals) else ""
            
            doc.add_paragraph()

        # Main Lab Table
        p_lab_hdr = doc.add_paragraph()
        p_lab_hdr.add_run("Main Laboratory Flowsheet:").bold = True
        
        active_labs = []
        for p_name, (p_n, p_u, v1, v2, v3, v4, v5) in lab_inputs.items():
            if v1 or v2 or v3 or v4 or v5:
                active_labs.append((p_n, p_u, v1, v2, v3, v4, v5))
        
        num_rows = len(active_labs) + 1
        t_labs = doc.add_table(rows=num_rows, cols=6)
        t_labs.style = 'Table Grid'
        
        headers = ["Parameter", date_adm_str, date_mid1_str, date_mid2_str, date_mid3_str, date_dis_str]
        for idx, h in enumerate(headers):
            t_labs.rows[0].cells[idx].text = h
            t_labs.rows[0].cells[idx].paragraphs[0].runs[0].bold = True

        for r_idx, (p_n, p_u, v1, v2, v3, v4, v5) in enumerate(active_labs, start=1):
            lbl = f"{p_n} ({p_u})" if p_u != "Custom" else p_n
            t_labs.rows[r_idx].cells[0].text = lbl
            t_labs.rows[r_idx].cells[1].text = v1
            t_labs.rows[r_idx].cells[2].text = v2
            t_labs.rows[r_idx].cells[3].text = v3
            t_labs.rows[r_idx].cells[4].text = v4
            t_labs.rows[r_idx].cells[5].text = v5

        if has_cs and cs_table_entries:
            doc.add_paragraph()
            p_cs_hdr = doc.add_paragraph()
            p_cs_hdr.add_run("Microbiological Culture & Sensitivity (C&S) & Antibiotic Trends:").bold = True
            
            t_cs = doc.add_table(rows=len(cs_table_entries)+1, cols=4)
            t_cs.style = 'Table Grid'
            cs_headers = ["Specimen / Test", "Date", "Organism / Result", "Antibiotics Given / Sensitivity"]
            for idx, h in enumerate(cs_headers):
                t_cs.rows[0].cells[idx].text = h
                t_cs.rows[0].cells[idx].paragraphs[0].runs[0].bold = True
            
            for r_idx, (spec, dt, org, abx) in enumerate(cs_table_entries, start=1):
                t_cs.rows[r_idx].cells[0].text = spec
                t_cs.rows[r_idx].cells[1].text = dt
                t_cs.rows[r_idx].cells[2].text = org
                t_cs.rows[r_idx].cells[3].text = abx
        

      # ==========================================
        # SECTION 5: FINAL DISCHARGE MEDICATIONS
        # ==========================================

        add_sec_heading(
            "[ 5. MANAGEMENT PLAN & DISCHARGE REGIMEN ]"
        )

        confirmed_meds = st.session_state.get(
            "confirmed_discharge_meds", []
        ) or []

        rec = st.session_state.get(
            "home_med_reconciliation", {}
        ) or {}

        withheld_meds = rec.get(
            "withheld_home_meds", []
        )

        # ==========================================
        # A. FINAL CONFIRMED DISCHARGE MEDICATIONS
        # ==========================================

        p_confirmed = doc.add_paragraph()

        p_confirmed.add_run(
            _get_confirmed_discharge_meds_summary(
                st.session_state
            )
        )

        # ==========================================
        # B. MEDICATION CHANGES DURING ADMISSION
        # ==========================================

        p_changes = doc.add_paragraph()

        p_changes.add_run(
            "MEDICATION CHANGES DURING ADMISSION:\n"
        ).bold = True

        restarted_names = {
            str(m.get("original", "")).strip().lower()
            for m in confirmed_meds
            if m.get("decision") == "Restart on discharge"
        }

        changes_found = False

        for name, status, reason in withheld_meds:

            if str(name).strip().lower() in restarted_names:
                continue

            p_changes.add_run(
                f"• {name} — {status}"
                f"{f' | Reason: {reason}' if reason else ''}\n"
            )

            changes_found = True

        for med in confirmed_meds:

            original = med.get("original", "")
            regimen = med.get("regimen", "")
            decision = med.get("decision", "")
            reason = med.get("reason", "")

            if decision == "Restart on discharge":

                p_changes.add_run(
                    f"• Restarted: {original}"
                    f" → {regimen}"
                    f"{f' | Reason: {reason}' if reason else ''}\n"
                )

                changes_found = True

            elif decision == "Continue at different discharge dose":

                p_changes.add_run(
                    f"• Dose adjusted: {original}"
                    f" → {regimen}"
                    f"{f' | Reason: {reason}' if reason else ''}\n"
                )

                changes_found = True

        if not changes_found:

            p_changes.add_run(
                "• No medication changes recorded.\n"
            )

        # ==========================================
        # C. OTHER PRESCRIPTION ITEMS FOR REVIEW
        # ==========================================

        p_other = doc.add_paragraph()

        other_items = []

        if chk_p_reg and pred_regimen_summary:
            other_items.append(pred_regimen_summary)

        if chk_d_reg and dexa_regimen_summary:
            other_items.append(dexa_regimen_summary)

        if chk_ste_custom and ste_custom:
            other_items.append(
                f"Other Steroid Regimen: {ste_custom}"
            )

        if other_items:

            p_other.add_run(
                "ADDITIONAL REGIMENS REQUIRING FINAL "
                "PRESCRIPTION VERIFICATION:\n"
            ).bold = True

            for item in other_items:
                p_other.add_run(f"• {item}\n")

        # Section 6
        add_sec_heading("[ 6. TO COME AGAIN (TCA) / FOLLOW-UP PLAN & REFER BACK CRITERIA ]")
        p_plan = doc.add_paragraph()
        p_plan.add_run(f"• TCA AIM Rapid Review Clinic Plan: {aim_clinic_plan or 'NIL'}\n")
        p_plan.add_run(f"• TCA Klinik Kesihatan (KK) Appointment Date: {tca_kk_str}\n")
        p_plan.add_run(f"• TCA Other Specialist Clinic Appointment: {tca_subspec_str}{f' ({tca_subspec_name})' if tca_subspec_name else ''}\n")
        p_plan.add_run(f"• TCA Imaging / Radiology Appointment: {tca_img_str}{f' ({tca_img_type})' if tca_img_type else ''}\n")
        p_plan.add_run(f"• TCA Planned Intervention / Procedure: {tca_intervention_str}{f' ({tca_intervention_type})' if tca_intervention_type else ''}\n")
        p_plan.add_run(f"• TCA Special Investigation (Special Ix / Review): {tca_special_ix_str}{f' ({tca_special_ix_type})' if tca_special_ix_type else ''}\n")
        if other_clinic_plan:
            p_plan.add_run(f"• Other Subspecialty Clinic Notes: {other_clinic_plan}\n")
        p_plan.add_run(f"• Refer Back / Emergency Return Criteria: {red_flags or 'NIL'}\n\n")
        p_plan.add_run(f"Medical Officer: {mo_name1} {f'(VMO: {vmo_name})' if vmo_name else ''} {f'(Incharge: {mo_name2})' if mo_name2 else ''}    Signature: _______________ Date: ________")

        target = io.BytesIO()
        doc.save(target)
        return target.getvalue()

    def generate_pdf():
        globals().update(_get_export_context(st.session_state))
        if not globals().get("HAS_REPORTLAB", False):
            return None
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4, leftMargin=30, rightMargin=30, topMargin=30, bottomMargin=30)
        styles = getSampleStyleSheet()

        title_style = ParagraphStyle(
            'DocTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=12,
            textColor=colors.HexColor('#1B365D'), alignment=1, spaceAfter=6
        )

        h_style = ParagraphStyle(
            'SecHeading', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=9.5,
            textColor=colors.HexColor('#1B365D'), spaceBefore=6, spaceAfter=3
        )

        body_style = ParagraphStyle(
            'BodyTextCustom', parent=styles['Normal'], fontName='Helvetica', fontSize=8,
            leading=10.5, spaceAfter=2
        )

        table_text = ParagraphStyle(
            'TableText', parent=styles['Normal'], fontName='Helvetica', fontSize=7.5,
            leading=9.5
        )

        table_hdr = ParagraphStyle(
            'TableHdr', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=7.5,
            leading=9.5, textColor=colors.white
        )

        story = []
        fmt_sel = st.session_state.get("sel_summary_format", "1. AIM Discharge Summary")

        # ==========================================
        # PDF WARD REVIEW TYPE & DATE
        # ==========================================

        is_first = "2. First Ward" in fmt_sel
        is_fu = "3. Follow-Up" in fmt_sel
        is_predis = "4. Predischarge" in fmt_sel

        if is_first or is_fu or is_predis:

            if is_first:
                t_title = "ACUTE INTERNAL MEDICINE - FIRST WARD REVIEW NOTE"
                rev_dt_val = str_first

            elif is_fu:
                t_title = "ACUTE INTERNAL MEDICINE - FOLLOW-UP WARD REVIEW NOTE"

                selected_fu_date = st.session_state.get(
                    "selected_followup_date"
                )

                rev_dt_val = (
                    selected_fu_date.strftime("%d/%m/%Y")
                    if selected_fu_date
                    else "Date not recorded"
                )

            else:
                t_title = "ACUTE INTERNAL MEDICINE - PREDISCHARGE WARD REVIEW NOTE"
                rev_dt_val = str_predis

            if not rev_dt_val:
                rev_dt_val = "Date not recorded"


            story.append(Paragraph(t_title, title_style))
            story.append(Spacer(1, 4))

            # ==========================================
            # FIRST WARD REVIEW PATIENT & CLINICAL TEAM
            # ==========================================

            aim_consultant = (
                st.session_state.get("txt_vmo_name_tab7")
                or st.session_state.get("txt_vmo_name")
                or "Dr Carmen Koay Gaik Bee"
            )

            demo_rows = [
                [
                    Paragraph(f"<b>Patient Name:</b> {patient_name or 'NIL'}", table_text),
                    Paragraph(f"<b>RN / MRN:</b> {rn_mrn or 'NIL'}", table_text)
                ],
                [
                    Paragraph(f"<b>IC / Passport:</b> {ic_passport or 'NIL'}", table_text),
                    Paragraph(f"<b>Age / Sex:</b> {age_sex or 'NIL'}", table_text)
                ],
                [
                    Paragraph(f"<b>Admission Date:</b> {adm_date or 'NIL'}", table_text),
                    Paragraph(f"<b>Review Date:</b> {rev_dt_val}", table_text)
                ],
                [
                    Paragraph(f"<b>Ward / Bed:</b> {ward_bed or 'NIL'}", table_text),
                    Paragraph(f"<b>AIM Consultant:</b> {aim_consultant}", table_text)
                ],
                [
                    Paragraph(
                        f"<b>MO / Specialist In-Charge:</b> "
                        f"{st.session_state.get('txt_mo2_name', '') or 'NIL'}",
                        table_text
                    ),
                    Paragraph(
                        f"<b>First Attending MO:</b> "
                        f"{st.session_state.get('txt_first_attending_mo', '') or 'NIL'}",
                        table_text
                    )
                ],
                [
                    Paragraph(f"<b>Other Subspecialties:</b> {subspec_team or 'NIL'}", table_text),
                    Paragraph(f"<b>Attending Team:</b> {attending_dr or 'NIL'}", table_text)
                ]
            ]

            t_demo = Table(demo_rows, colWidths=[265, 265])
            t_demo.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#F8F9FA')),
                ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
                ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('TOPPADDING', (0,0), (-1,-1), 3),
                ('BOTTOMPADDING', (0,0), (-1,-1), 3),
                ('LEFTPADDING', (0,0), (-1,-1), 5),
                ('RIGHTPADDING', (0,0), (-1,-1), 5),
            ]))
            story.append(t_demo)
            story.append(Spacer(1, 4))

            num_probs = _get_numbered_problem_list_text(st.session_state)
            story.append(Paragraph("• 1. PROBLEM LIST & CLINICAL HISTORY", h_style))
            p1_text = f"{num_probs.replace(chr(10), '<br/>')}<br/><br/><b>Clinical History (Hx):</b> {st.session_state.get('txt_history', '').strip() or 'NIL'}<br/><br/><b>Functional Status & Capacity:</b><br/>• {func_summary_str}"
            story.append(Paragraph(p1_text, body_style))
            story.append(Spacer(1, 4))

            story.append(Paragraph("• 2. VITAL SIGNS, HEMODYNAMICS & GENERAL CONDITION (O/E)", h_style))
            exam_val = ss.get('txt_examination', '').strip()
            loc_val = ss.get('sel_gcs_loc', 'Active / Alert')
            gcs_val = ss.get('num_gcs_score', 15)
            color_val = ss.get('sel_pt_color', 'Pink')
            resp_p = ', '.join(st.session_state.get('mult_resp_pattern', ['Normal'])) if isinstance(st.session_state.get('mult_resp_pattern'), list) else 'Normal'

            ino_needed = ss.get('sel_inotropes_needed', 'No')
            ino_list = ss.get('mult_inotropes_ward', [])
            active_ino_list = [x for x in ino_list if x != 'Nil / None'] if isinstance(ino_list, list) else []
            inotropes_phrase = " Inotropes: Off / None" if (ino_needed != 'Yes' or not active_ino_list) else f" Inotropes: {', '.join(active_ino_list)}"

            p2_text = (
                f"<b>General Condition:</b> {loc_val} (GCS {gcs_val}/15), Color: {color_val}, Resp: {resp_p}<br/>"
                f"<b>Physical Examination (O/E):</b> {exam_val if exam_val else 'Alert, pink. Lungs clear, CVS S1 S2, Abdomen soft.'}<br/><br/>"
                f"<b>Vitals & Hemodynamics:</b><br/>"
                f"• HR: {st.session_state.get('num_hr_bpm', 0)} bpm ({st.session_state.get('sel_pulse_vol', 'Normal')}, {st.session_state.get('sel_pulse_rhythm', 'Regular')})<br/>"
                f"• BP: {st.session_state.get('num_sbp_mmHg', 0)}/{st.session_state.get('num_dbp_mmHg', 0)} mmHg (MAP {calc_map} mmHg [{m_stat}]{inotropes_phrase}) | Shock Index: {calc_shock_index}<br/>"
                f"• RR: {st.session_state.get('num_rr_min', 0)}/min ({resp_p}) | SpO2: {st.session_state.get('num_spo2_pct', 0)}% (FiO2: {st.session_state.get('num_fio2_pct', 21)}%, P/F: {calc_pf_ratio}, ROX: {calc_rox_index})<br/>"
                f"• pH: {st.session_state.get('num_abg_ph', 7.40)}, Periphery: {st.session_state.get('sel_pt_color', 'Pink')} | GCS: {st.session_state.get('num_gcs_score', 15)}/15, CRT: {st.session_state.get('num_crt_sec', 0.0)}s, Lactate: {st.session_state.get('num_serum_lactate', 0.0)} mmol/L<br/>"
                f"• DXT: {st.session_state.get('txt_dxt', '') or 'NIL'} | Ketone: {st.session_state.get('txt_ketone', '') or 'NIL'} | U/O: {st.session_state.get('txt_uo', '') or 'NIL'}"
            )
            story.append(Paragraph(p2_text, body_style))
            story.append(Spacer(1, 4))

            pocus_summary = _get_completed_pocus_summary(
                st.session_state)

            if pocus_summary:

                story.append(
                    Paragraph(
                        "• 3. BEDSIDE POCUS & DIAGNOSTICS",
                        h_style
                    )
                )

                from xml.sax.saxutils import escape

                safe_pocus = "<br/>".join(
                    escape(line)
                    for line in pocus_summary.splitlines())

                story.append(
                    Paragraph(
                        safe_pocus,
                        body_style
                    )
                )

            story.append(Spacer(1, 4))

            story.append(Paragraph("• 4. RESUSCITATION DIRECTIVE & CEILING OF CARE", h_style))
            p4_text = f"<b>Directive:</b> {resus_code_selected or 'Full Code'} | <b>Plan:</b> {resus_notes or 'Full active ward management'}"
            story.append(Paragraph(p4_text, body_style))
            story.append(Spacer(1, 4))

            story.append(Paragraph("• 5. RECENT / LATEST INVESTIGATIONS & DIAGNOSTICS REVIEWED", h_style))
            latest_ix_summary = _get_latest_investigations_reviewed_summary(st.session_state)
            story.append(Paragraph(latest_ix_summary.replace(chr(10), "<br/>"), body_style))
            story.append(Spacer(1, 4))

            story.append(Paragraph("• 6. PLANNED REPEAT INVESTIGATIONS & IMAGING", h_style))
            labs_p_str, img_p_str = _get_planned_ix_and_img_summary(st.session_state)
            story.append(Paragraph(f"• <b>Selected Repeat Labs:</b> {labs_p_str}", body_style))
            story.append(Paragraph(f"• <b>Selected Repeat Imaging:</b> {img_p_str}", body_style))
            story.append(Spacer(1, 4))

            story.append(Paragraph("• 7. WARD ROUND MANAGEMENT PLAN", h_style))
            plan_resp_val = ss.get('txt_plan_resp', '').strip() or 'Prop up patient, Chest physiotherapy'
            plan_ino_act = ss.get('sel_plan_ino_action', 'Keep Same')
            plan_cvs_val = ss.get('txt_plan_cvs', '').strip() or f"Action: {plan_ino_act} | Inotropes: Off / None"
            plan_fluid_val = ss.get('txt_plan_fluid', '').strip() or f"Aim balance: {ss.get('txt_so_fluid_balance_aim', 'Aim Neutral')}"
            plan_dm_val = ss.get('txt_plan_dm', '').strip() or "None / Not Required"
            plan_abx_val = ss.get('txt_plan_abx', '').strip() or "Cont current ABX regimen"
            plan_std_val = ss.get('txt_plan_standard', '').strip() or 'LMWH /sc heparin 5000u BD, Chest physio, Deep breathing exercise, Limb physio, Rest in bed'

            p6_text = (
                f"<b>A. Acute Management Plan:</b><br/>"
                f"1) Respiratory & Oxygenation: {plan_resp_val}<br/>"
                f"2) Circulatory & Inotropes: {plan_cvs_val}<br/>"
                f"3) Fluid Strategy & Balance: {plan_fluid_val} | IV & Oral Meds: {meds_summary_str}<br/>"
                f"4) Glycemic Management: {plan_dm_val}<br/>"
                f"5) Antibiotics: {plan_abx_val}<br/>"
                f"6) Standard Supportive Care: {plan_std_val}<br/><br/>"
                f"<b>B. Long Term / Discharge Plan:</b><br/>"
                f"1) Target Discharge Date: {plan_dis_date if plan_dis_date else 'KIV stability'}<br/>"
                f"2) Continued Follow-Up: {plan_dis_fup}<br/>"
                f"3) Prepare Discharge Summary<br/>"
                f"4) Pharmacist Counselling"
            )
            story.append(Paragraph(p6_text, body_style))

            # ==========================================
            # PREDISCHARGE MEDICATION CONFIRMATION
            # ==========================================

            if is_fu:

                from xml.sax.saxutils import escape

                story.append(
                    Paragraph(
                        "• 8. PREDISCHARGE MEDICATION CONFIRMATION",
                        h_style
                    )
                )

                confirmed_text = (
                    _get_confirmed_discharge_meds_summary(
                        st.session_state
                    )
                )

                confirmed_pdf_text = "<br/>".join(
                    escape(line)
                    for line in confirmed_text.splitlines()
                )

                story.append(
                    Paragraph(
                        confirmed_pdf_text,
                        body_style
                    )
                )

                story.append(Spacer(1, 6))
                
                # ==========================================
            # PREDISCHARGE MEDICATION CONFIRMATION
            # ==========================================

            if is_predis:

                story.append(
                    Paragraph(
                        "• 8. FINAL CONFIRMED DISCHARGE MEDICATIONS",
                        h_style
                    )
                )

                from xml.sax.saxutils import escape

                confirmed_text = (
                    _get_confirmed_discharge_meds_summary(
                        st.session_state
                    )
                )

                confirmed_pdf_text = "<br/>".join(
                    escape(line)
                    for line in confirmed_text.splitlines()
                )

                story.append(
                    Paragraph(
                        confirmed_pdf_text,
                        body_style
                    )
                )


            doc.build(story)
            return buffer.getvalue()

        elif "4. Clinical Consultation" in fmt_sel:
            t_str = "CLINICAL CONSULTATION / REFERRAL LETTER"
        elif "5. Patient" in fmt_sel:
            t_str = "PATIENT DISCHARGE HANDOUT & INFORMATION SUMMARY"
        else:
            t_str = "ACUTE INTERNAL MEDICINE — EHR HOSPITAL DISCHARGE SUMMARY"
        story.append(Paragraph(t_str, title_style))
        story.append(Spacer(1, 4))

        # Section 1
        story.append(Paragraph("[ 1. PATIENT DEMOGRAPHICS & WARD METADATA ]", h_style))
        demo_rows = [
            [Paragraph(f"<b>Patient Name:</b> {patient_name}", table_text), Paragraph(f"<b>RN / MRN:</b> {rn_mrn}", table_text)],
            [Paragraph(f"<b>IC / Passport:</b> {ic_passport}", table_text), Paragraph(f"<b>Age / Sex:</b> {age_sex}", table_text)],
            [Paragraph(f"<b>Admission Date:</b> {adm_date}", table_text), Paragraph(f"<b>Discharge Date:</b> {dis_date}", table_text)],
            [Paragraph(f"<b>Referral Source:</b> {referral_place} {f'({referral_other})' if referral_other else ''}", table_text), Paragraph(f"<b>Ward / Bed:</b> {ward_bed}", table_text)],
            [Paragraph(f"<b>Attending Dr:</b> {attending_dr}", table_text), Paragraph(f"<b>Subspecialty Team:</b> {subspec_team}", table_text)]
        ]
        t_demo = Table(demo_rows, colWidths=[265, 265])
        t_demo.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#F8F9FA')),
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
            ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
            ('LEFTPADDING', (0,0), (-1,-1), 5),
            ('RIGHTPADDING', (0,0), (-1,-1), 5),
        ]))
        story.append(t_demo)
        story.append(Paragraph(f"<i>Contact No: {contact_num} | Caretaker: {caretaker}<br/>Address: {address}</i>", body_style))
        story.append(Spacer(1, 4))

        # Section 2
        story.append(Paragraph("[ 2. PROBLEM LIST & CLINICAL DIAGNOSES ]", h_style))
        prob_text = "<b>Primary / Acute Discharge Diagnoses:</b><br/>"
        p_items = []
        if p_ccf: p_items.append("• Decompensated Heart Failure")
        if p_apo: p_items.append("• Acute Pulmonary Edema")
        if p_copd: p_items.append("• Acute Exacerbation of COPD / Asthma")
        if p_bronch: p_items.append(f"• Bronchiectasis ({bronch_type}): {bronch_detail}")
        if p_ild: p_items.append(f"• Interstitial Lung Disease ({ild_type}): {ild_detail}")
        if p_sepsis: p_items.append(f"• Severe Sepsis secondary to: {sepsis_source}")
        if p_poisoning: p_items.append(f"• Poisoning: {poisoning_detail}")
        if p_pneu: p_items.append(f"• Severe Pneumonia ({pneu_type}): {pneu_detail}")
        if p_snake: p_items.append(f"• Snake Bite with Envenomation: {snake_detail}")
        if p_acs: p_items.append(f"• ACS ({acs_type}) - TIMI: {acs_timi}")
        if p_pe: p_items.append(f"• Pulmonary Embolism ({pe_category}){f' [Resp Mod: {pe_resp_mod}]' if pe_resp_mod != 'None / Not Applicable' else ''}")
        if p_stroke_pri: p_items.append(f"• Acute Stroke ({stroke_type}): {stroke_subtype}{f' (NIHSS: {nihss_score})' if nihss_score else ''}")
        if p_withdrawal: p_items.append(f"• Drug Withdrawal ({withdrawal_type})")
        if p_seizure: p_items.append(f"• Seizures ({seizure_type}){f': {seizure_detail}' if seizure_detail else''}")
        
        # ==========================================
        # ADDITIONAL PRIMARY DIAGNOSES
        # ==========================================

        if p_syncope:
            text = "Syncope"

            if syncope_remarks:
                text += f": {syncope_remarks}"

            p_items.append(f"• {text}")

        if p_biliary_sepsis:
            text = "Acute Biliary Sepsis"

            if biliary_subtypes:
                text += f" ({', '.join(biliary_subtypes)})"

            if biliary_remarks:
                text += f": {biliary_remarks}"

            p_items.append(f"• {text}")

        if p_arrhythmia:
            text = "Cardiac Arrhythmia"

            if p_arrhythmia_detail:
                text += f": {p_arrhythmia_detail}"

            p_items.append(f"• {text}")
        if other_primary: p_items.append(f"• Others: {other_primary}")
        if not p_items: p_items.append("• Nil acute primary diagnoses selected.")
        prob_text += "<br/>".join(p_items)

        prob_text += "<br/><br/><b>Secondary Problems & Comorbidities:</b><br/>"
        s_items = []
        if s_acs:
            s_items.append("• Secondary Acute Coronary Syndrome")
        if s_aki: s_items.append(f"• AKI due to: {aki_cause if aki_cause else 'Diagnosed'}")
        if s_ards: s_items.append(f"• ARDS ({ards_severity if ards_severity else 'Diagnosed'})")
        if s_rv_dys: s_items.append("• Right Ventricular Dysfunction / Failure")
        if s_arrhythmia: s_items.append(f"• Cardiac Arrhythmia: {arrhythmia_detail if arrhythmia_detail else 'Diagnosed'}")
        if s_stroke: s_items.append(f"• Stroke (Secondary){f': {s_stroke_detail}' if s_stroke_detail else ''}")
        if s_pe_sec: s_items.append(f"• Pulmonary Embolism (Secondary){f': {s_pe_detail}' if s_pe_detail else ''}")
        if c_hf:
            hf_str = f"• Heart Failure ({hf_stage})"
            if hf_subtype: hf_str += f" [{hf_subtype}]"
            if hf_detail: hf_str += f": {hf_detail}"
            s_items.append(hf_str)
        if c_ckd_early: s_items.append(f"• CKD: {ckd_stage_sel}{f' ({ckd_baseline})' if ckd_baseline else ''}")
        if c_esrf: s_items.append(f"• Advanced CKD / ESRF: {esrf_cat}{f' ({esrf_detail})' if esrf_detail else ''}")
        if c_cad: s_items.append(f"• CAD / ASCVD: {cad_detail if cad_detail else 'Diagnosed'}")
        if c_dm: s_items.append(f"• Diabetes Mellitus: {dm_detail if dm_detail else 'Diagnosed'}")
        if c_htn: s_items.append("• Hypertension")
        if other_comorb: s_items.append(f"• Other Comorbidities: {other_comorb}")
        if not s_items: s_items.append("• Nil secondary comorbidities selected.")
        prob_text += "<br/>".join(s_items)

        if frailty_selected or nyha_mets != "Not Specified" or func_notes:
            prob_text += "<br/><br/><b>Functional Status & Capacity:</b><br/>"
            if frailty_selected: prob_text += f"• Mobility / Frailty: {', '.join(frailty_selected)}<br/>"
            if nyha_mets != "Not Specified": prob_text += f"• NYHA / METS Capacity: {nyha_mets}<br/>"
            if func_notes: prob_text += f"• Functional Notes: {func_notes}<br/>"

        story.append(Paragraph(prob_text, body_style))
        story.append(Spacer(1, 4))

        # Section 3
        story.append(Paragraph("[ 3. CLINICAL PROGRESS, POCUS & CEILING OF CARE ]", h_style))
        prog_text = (
            f"<b>Main Presentation:</b> {presentation}<br/>"
            f"<b>Initial Acute Interventions:</b> O2: {int_o2} {f'({int_o2_remarks})' if int_o2_remarks else ''} | Fluid: {int_fluid} {f'({int_fluid_remarks})' if int_fluid_remarks else ''} | Inotropes: {int_inotropes} {f'({int_inotropes_acute_remarks})' if int_inotropes_acute_remarks else ''}<br/>"
            f"<b>Initial POCUS (By {ed_pocus_performer}):</b> {ed_scan_findings if ed_scan_findings else 'N/A'}<br/>"
            f"<b>Ward Progress:</b> Highest O2: {max_o2_modality} (FiO2: {max_fio2}, Duration: {o2_duration}). Concentrator Needed: {o2_conc_dis} ({o2_conc_duration}). Ward Inotropes: {inotropes_str}."
        )
        if dp_lines:
            dp_text = "<b>Daily Ward Round Progression & Management Plan:</b><br/>" + "<br/>".join(_filter_dp_lines(dp_lines))
            story.append(Paragraph(dp_text, body_style))
        story.append(Paragraph(prog_text, body_style))
        story.append(Spacer(1, 4))

        resus_box_text = (
            "<b><font color='#990000'>RESUSCITATION STATUS & CEILING OF CARE:</font></b><br/>"
            f"• Advanced Directive / Wish: {Advance_directive}<br/>"
            f"• Resuscitation Status: {', '.join(resus_code_selected) if resus_code_selected else 'Full Code'}<br/>"
            f"• Maximum Ceiling Interventions: {ceiling_str}<br/>"
            f"• Directives / Notes: {resus_notes if resus_notes else 'NIL'}"
        )
        t_resus = Table([[Paragraph(resus_box_text, body_style)]], colWidths=[530])
        t_resus.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#FFF2CC')),
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#D6B656')),
            ('TOPPADDING', (0,0), (-1,-1), 4),
            ('BOTTOMPADDING', (0,0), (-1,-1), 4),
            ('LEFTPADDING', (0,0), (-1,-1), 6),
            ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ]))
        story.append(t_resus)
        story.append(Spacer(1, 4))



        # Section 4
        story.append(Paragraph("[ 4. KEY DIAGNOSTIC & LABORATORY TRENDS ]", h_style))
        if has_abg:
            story.append(Paragraph("<b>Serial Arterial Blood Gas (ABG) Flowsheet:</b>", body_style))
            col_w = max(30, int(430 / max(1, len(active_abg_indices))))
            abg_table_data = [[
                Paragraph("<b>Parameter</b>", table_hdr)
            ] + [Paragraph(f"<b>{abg_times[i]}</b>", table_hdr) for i in active_abg_indices]]
            
            for label, vals in abg_inputs.items():
                row_cells = [Paragraph(f"<b>{label}</b>", table_text)]
                for i in active_abg_indices:
                    v = vals[i] if i < len(vals) else ""
                    row_cells.append(Paragraph(v, table_text))
                abg_table_data.append(row_cells)
                
            t_abg_pdf = Table(abg_table_data, colWidths=[100] + [col_w] * len(active_abg_indices))
            t_abg_pdf.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1B365D')),
                ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
                ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('TOPPADDING', (0,0), (-1,-1), 3),
                ('BOTTOMPADDING', (0,0), (-1,-1), 3),
                ('LEFTPADDING', (0,0), (-1,-1), 4),
                ('RIGHTPADDING', (0,0), (-1,-1), 4),
            ]))
            story.append(t_abg_pdf)
            story.append(Spacer(1, 4))

        story.append(Paragraph("<b>Main Laboratory Flowsheet:</b>", body_style))
        lab_table_data = [[
            Paragraph("<b>Parameter</b>", table_hdr),
            Paragraph(f"<b>Adm ({date_adm_str})</b>", table_hdr),
            Paragraph(f"<b>Day 1 ({date_mid1_str})</b>", table_hdr),
            Paragraph(f"<b>Day 2 ({date_mid2_str})</b>", table_hdr),
            Paragraph(f"<b>Day 3 ({date_mid3_str})</b>", table_hdr),
            Paragraph(f"<b>Discharge ({date_dis_str})</b>", table_hdr)
        ]]
        for p_name, (p_n, p_u, v1, v2, v3, v4, v5) in lab_inputs.items():
            if v1 or v2 or v3 or v4 or v5:
                p_lbl = f"<b>{p_n}</b> ({p_u})" if p_u != "Custom" else f"<b>{p_n}</b>"
                lab_table_data.append([
                    Paragraph(p_lbl, table_text),
                    Paragraph(v1, table_text),
                    Paragraph(v2, table_text),
                    Paragraph(v3, table_text),
                    Paragraph(v4, table_text),
                    Paragraph(v5, table_text)
                ])

        t_labs = Table(lab_table_data, colWidths=[130, 80, 80, 80, 80, 80])
        t_labs.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1B365D')),
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
            ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
            ('LEFTPADDING', (0,0), (-1,-1), 4),
            ('RIGHTPADDING', (0,0), (-1,-1), 4),
        ]))
        story.append(t_labs)
        story.append(Spacer(1, 4))

        if has_cs and cs_table_entries:
            story.append(Paragraph("<b>Microbiological Culture & Sensitivity (C&S) & Antibiotics Trends:</b>", body_style))
            cs_pdf_data = [[
                Paragraph("<b>Specimen / Test</b>", table_hdr),
                Paragraph("<b>Date</b>", table_hdr),
                Paragraph("<b>Organism / Result</b>", table_hdr),
                Paragraph("<b>Antibiotics Given / Sensitivity</b>", table_hdr)
            ]]
            for spec, dt, org, abx in cs_table_entries:
                cs_pdf_data.append([
                    Paragraph(f"<b>{spec}</b>", table_text),
                    Paragraph(dt, table_text),
                    Paragraph(org, table_text),
                    Paragraph(abx, table_text)
                ])
            t_cs_pdf = Table(cs_pdf_data, colWidths=[120, 50, 170, 170])
            t_cs_pdf.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1B365D')),
                ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
                ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('TOPPADDING', (0,0), (-1,-1), 3),
                ('BOTTOMPADDING', (0,0), (-1,-1), 3),
                ('LEFTPADDING', (0,0), (-1,-1), 4),
                ('RIGHTPADDING', (0,0), (-1,-1), 4),
            ]))
            story.append(t_cs_pdf)
            story.append(Spacer(1, 4))

        # ==========================================
        # SECTION 5: MANAGEMENT & DISCHARGE MEDICATIONS
        # ==========================================

        from xml.sax.saxutils import escape

        story.append(
            Paragraph(
                "[ 5. MANAGEMENT PLAN & DISCHARGE REGIMEN ]",
                h_style
            )
        )

        confirmed_meds = st.session_state.get(
            "confirmed_discharge_meds", []
        ) or []

        rec = st.session_state.get(
            "home_med_reconciliation", {}
        ) or {}

        withheld_meds = rec.get(
            "withheld_home_meds", []
        )

        # ==========================================
        # A. FINAL CONFIRMED DISCHARGE MEDICATIONS
        # ==========================================

        confirmed_text = (
            _get_confirmed_discharge_meds_summary(
                st.session_state
            )
        )

        confirmed_pdf_text = "<br/>".join(
            escape(line)
            for line in confirmed_text.splitlines()
        )

        story.append(
            Paragraph(
                confirmed_pdf_text,
                body_style
            )
        )

        story.append(Spacer(1, 6))

        # ==========================================
        # B. MEDICATION CHANGES DURING ADMISSION
        # ==========================================

        story.append(
            Paragraph(
                "<b>MEDICATION CHANGES DURING ADMISSION:</b>",
                body_style
            )
        )

        restarted_names = {
            str(m.get("original", "")).strip().lower()
            for m in confirmed_meds
            if m.get("decision") == "Restart on discharge"
        }

        change_lines = []

        for name, status, reason in withheld_meds:

            if str(name).strip().lower() in restarted_names:
                continue

            line = f"{name} - {status}"

            if reason:
                line += f" | Reason: {reason}"

            change_lines.append(line)

        for med in confirmed_meds:

            original = str(
                med.get("original") or ""
            ).strip()

            regimen = str(
                med.get("regimen") or ""
            ).strip()

            decision = str(
                med.get("decision") or ""
            ).strip()

            reason = str(
                med.get("reason") or ""
            ).strip()

            if decision == "Restart on discharge":

                line = (
                    f"Restarted: {original} "
                    f"to {regimen}"
                )

            elif decision == "Continue at different discharge dose":

                line = (
                    f"Dose adjusted: {original} "
                    f"to {regimen}"
                )

            else:
                continue

            if reason:
                line += f" | Reason: {reason}"

            change_lines.append(line)

        if change_lines:

            for line in change_lines:

                story.append(
                    Paragraph(
                        "• " + escape(line),
                        body_style
                    )
                )

        else:

            story.append(
                Paragraph(
                    "• No medication changes recorded.",
                    body_style
                )
            )

        story.append(Spacer(1, 6))

        # ==========================================
        # C. ADDITIONAL STEROID REGIMENS FOR REVIEW
        # ==========================================

        additional_regimens = []

        if chk_p_reg and pred_regimen_summary:
            additional_regimens.append(
                pred_regimen_summary
            )

        if chk_d_reg and dexa_regimen_summary:
            additional_regimens.append(
                dexa_regimen_summary
            )

        if chk_ste_custom and ste_custom:
            additional_regimens.append(
                f"Other Steroid Regimen: {ste_custom}"
            )

        if additional_regimens:

            story.append(
                Paragraph(
                    "<b>ADDITIONAL REGIMENS REQUIRING "
                    "FINAL PRESCRIPTION VERIFICATION:</b>",
                    body_style
                )
            )

            for regimen in additional_regimens:

                safe_regimen = "<br/>".join(
                    escape(line)
                    for line in str(regimen).splitlines()
                )

                story.append(
                    Paragraph(
                        "• " + safe_regimen,
                        body_style
                    )
                )

        story.append(Spacer(1, 4))

        # Section 6
        story.append(Paragraph("[ 6. TO COME AGAIN (TCA) / FOLLOW-UP PLAN & REFER BACK CRITERIA ]", h_style))
        plan_text = (
            f"• <b>TCA AIM Rapid Review Clinic Plan:</b> {aim_clinic_plan or 'NIL'}<br/>"
            f"• <b>TCA Klinik Kesihatan (KK) Appointment Date:</b> {tca_kk_str}<br/>"
            f"• <b>TCA Other Specialist Clinic Appointment:</b> {tca_subspec_str}{f' ({tca_subspec_name})' if tca_subspec_name else ''}<br/>"
            f"• <b>TCA Imaging / Radiology Appointment:</b> {tca_img_str}{f' ({tca_img_type})' if tca_img_type else ''}<br/>"
            f"• <b>TCA Planned Intervention / Procedure:</b> {tca_intervention_str}{f' ({tca_intervention_type})' if tca_intervention_type else ''}<br/>"
            f"• <b>TCA Special Investigation (Special Ix / Review):</b> {tca_special_ix_str}{f' ({tca_special_ix_type})' if tca_special_ix_type else ''}<br/>"
            f"• <b>Other Subspecialty Clinic Notes:</b> {other_clinic_plan or 'NIL'}<br/>"
            f"• <b>Refer Back / Emergency Return Criteria:</b> {red_flags or 'NIL'}<br/><br/>"
            f"<b>Medical Officer:</b> {mo_name1 or 'NIL'} {f'(VMO: {vmo_name})' if vmo_name else ''} {f'(Incharge: {mo_name2})' if mo_name2 else ''}&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<b>Signature:</b> _______________&nbsp;&nbsp;&nbsp;&nbsp;<b>Date:</b> ________"
        )
        story.append(Paragraph(plan_text, body_style))

        doc.build(story)
        return buffer.getvalue()

    doc_bytes = generate_docx()
    pdf_bytes = generate_pdf()

    col_down1, col_down2 = st.columns(2)
    with col_down1:
        st.download_button(
            label="📄 Download Formatted Word Document (.docx)",
            data=doc_bytes,
            file_name=f"AIM_Discharge_{rn_mrn if rn_mrn else 'Draft'}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            **_w_kw(True)
        )
        st.caption("📱 **Mobile Tip**: **Press & Hold (Long Press)** and choose **'Download Linked File'** to keep the app screen open.")

    with col_down2:
        if globals().get("HAS_REPORTLAB", False) and pdf_bytes:
            st.download_button(
                label="📑 Download Formatted PDF Document (.pdf)",
                data=pdf_bytes,
                file_name=f"AIM_Discharge_{rn_mrn if rn_mrn else 'Draft'}.pdf",
                mime="application/pdf",
                **_w_kw(True)
            )
        else:
            st.info("💡 **PDF Export Note**: Word (.docx) export is ready! To enable PDF downloads, add `reportlab` to your `requirements.txt` file in GitHub.")

    # SECTION B: CLINICAL REFERRAL LETTER EXPORTER
    st.markdown("---")
    st.subheader("✉️ Section B: Clinical Referral Letter Exporter")
    st.caption("⚡ Generate a formal consultation/referral letter formatted identically to the full discharge summary for outpatient clinics, KKs, or inter-hospital transfers.")

    col_ref1, col_ref2 = st.columns(2)
    with col_ref1:
        ref_target_facility = st.text_input("Target Referral Facility / Clinic", value="", key="txt_ref_facility")
        ref_target_dept = st.text_input("Receiving Department / Specialist", value="", key="txt_ref_dept")
    with col_ref2:
        ref_urgency = st.selectbox("Urgency Level", ["Routine (Within 2–4 weeks)", "Semi-Urgent (Within 1 week)", "Urgent / Immediate Transfer"], key="sel_ref_urgency")
        ref_reason = st.text_area("Primary Reason for Referral & Clinical Question", value="", key="txt_ref_reason")

    referral_text = (
        "================================================================================\n"
        " CLINICAL CONSULTATION / REFERRAL LETTER\n"
        "================================================================================\n\n"
        f"Target Facility / Clinic: {ref_target_facility}\n"
        f"Receiving Specialist: {ref_target_dept}\n"
        f"Urgency Level: {ref_urgency}    Date of Referral: {dis_date}\n\n"
        f"Primary Reason for Referral & Clinical Question:\n{ref_reason}\n\n"
        + summary_text
    )

    st.session_state["txt_referral_preview"] = referral_text
    st.text_area("Plain Text Referral Letter (Copyable for EHR)", value=referral_text, height=300, key="txt_referral_preview")

    def generate_referral_docx():
        globals().update(_get_export_context(st.session_state))
        rdoc = docx.Document()
        
        if logo_file is not None:
            try:
                logo_file.seek(0)
                rp_logo = rdoc.add_paragraph()
                rp_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
                rrun_logo = rp_logo.add_run()
                rrun_logo.add_picture(io.BytesIO(logo_file.read()), width=Inches(1.5))
            except Exception:
                pass

        rsec = rdoc.sections[0]
        rsec.top_margin = Inches(0.8)
        rsec.bottom_margin = Inches(0.8)
        rsec.left_margin = Inches(0.8)
        rsec.right_margin = Inches(0.8)

        rtitle = rdoc.add_paragraph()
        rrun = rtitle.add_run("CLINICAL CONSULTATION / REFERRAL LETTER")
        rrun.bold = True
        rrun.font.size = Pt(14)
        rrun.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        rtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

        def add_rsec_heading(title):
            p = rdoc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(title)
            run.bold = True
            run.font.size = Pt(11)
            run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

        add_rsec_heading("[ RECIPIENT & REFERRAL HEADER ]")
        t_ref = rdoc.add_table(rows=2, cols=2)
        t_ref.style = 'Table Grid'
        t_ref.alignment = WD_TABLE_ALIGNMENT.CENTER
        t_ref.rows[0].cells[0].text = f"Target Facility / Clinic: {ref_target_facility}"
        t_ref.rows[0].cells[1].text = f"Receiving Specialist: {ref_target_dept}"
        t_ref.rows[1].cells[0].text = f"Urgency Level: {ref_urgency}"
        t_ref.rows[1].cells[1].text = f"Date of Referral: {dis_date}"

        p_reason = rdoc.add_paragraph()
        p_reason.paragraph_format.space_before = Pt(6)
        p_reason.add_run("Primary Reason for Referral & Clinical Question:\n").bold = True
        p_reason.add_run(f"{ref_reason}\n")

        add_rsec_heading("[ 1. PATIENT DEMOGRAPHICS & WARD METADATA ]")
        t1 = rdoc.add_table(rows=5, cols=2)
        t1.style = 'Table Grid'
        t1.alignment = WD_TABLE_ALIGNMENT.CENTER
        for idx, (c1, c2) in enumerate(row_data):
            t1.rows[idx].cells[0].text = c1
            t1.rows[idx].cells[1].text = c2

        p_meta = rdoc.add_paragraph()
        p_meta.add_run(f"Contact No: {contact_num} | Caretaker: {caretaker}\nAddress: {address}").italic = True

        add_rsec_heading("[ 2. PROBLEM LIST & CLINICAL DIAGNOSES ]")
        p_prob = rdoc.add_paragraph()
        p_prob.add_run("Primary / Acute Discharge Diagnoses:\n").bold = True
        if p_ccf: p_prob.add_run("• Decompensated Heart Failure\n")
        if p_apo: p_prob.add_run("• Acute Pulmonary Edema\n")
        if p_copd: p_prob.add_run("• Acute Exacerbation of COPD / Asthma\n")
        if p_bronch: p_prob.add_run(f"• Bronchiectasis ({bronch_type}): {bronch_detail}\n")
        if p_ild: p_prob.add_run(f"• Interstitial Lung Disease ({ild_type}): {ild_detail}\n")
        if p_sepsis: p_prob.add_run(f"• Severe Sepsis secondary to: {sepsis_source}\n")
        if p_poisoning: p_prob.add_run(f"• Poisoning: {poisoning_detail}\n")
        if p_pneu: p_prob.add_run(f"• Severe Pneumonia ({pneu_type}): {pneu_detail}\n")
        if p_snake: p_prob.add_run(f"• Snake Bite with Envenomation: {snake_detail}\n")
        if p_acs: p_prob.add_run(f"• Acute Coronary Syndrome ({acs_type}) - TIMI: {acs_timi}\n")
        if s_acs: p_prob.add_run("• Secondary Acute Coronary Syndrome\n")
        if p_pe: p_prob.add_run(f"• Pulmonary Embolism ({pe_category}){f' [Resp Mod: {pe_resp_mod}]' if pe_resp_mod != 'None / Not Applicable' else ''}\n")
        if p_stroke_pri:
            p_prob.add_run(f"• Acute Stroke ({stroke_type}): {stroke_subtype}\n")
            if nihss_score: p_prob.add_run(f"  - NIHSS Score: {nihss_score}\n")
        if p_withdrawal: p_prob.add_run(f"• Drug Withdrawal ({withdrawal_type})\n")
        if p_seizure: p_prob.add_run(f"• Seizures ({seizure_type}){f': {seizure_detail}' if seizure_detail else ''}\n")
        if other_primary: p_prob.add_run(f"• Others: {other_primary}\n")

        p_prob.add_run("\nSecondary Problems & Comorbidities:\n").bold = True
        if s_aki: p_prob.add_run(f"• AKI due to: {aki_cause if aki_cause else 'Diagnosed'}\n")
        if s_ards: p_prob.add_run(f"• ARDS ({ards_severity if ards_severity else 'Diagnosed'})\n")
        if s_rv_dys: p_prob.add_run("• Right Ventricular Dysfunction / Failure\n")
        if s_arrhythmia: p_prob.add_run(f"• Cardiac Arrhythmia: {arrhythmia_detail if arrhythmia_detail else 'Diagnosed'}\n")
        if s_stroke: p_prob.add_run(f"• Stroke (Secondary){f': {s_stroke_detail}' if s_stroke_detail else ''}\n")
        if s_pe_sec: p_prob.add_run(f"• Pulmonary Embolism (Secondary){f': {s_pe_detail}' if s_pe_detail else ''}\n")
        if c_hf:
            hf_str = f"• Heart Failure: {hf_stage}"
            if hf_subtype: hf_str += f" [{hf_subtype}]"
            if hf_detail: hf_str += f": {hf_detail}"
            p_prob.add_run(f"{hf_str}\n")
        if c_ckd_early: p_prob.add_run(f"• CKD: {ckd_stage_sel}{f' ({ckd_baseline})' if ckd_baseline else ''}\n")
        if c_esrf: p_prob.add_run(f"• Advanced CKD / ESRF: {esrf_cat}{f' ({esrf_detail})' if esrf_detail else ''}\n")
        if c_cad: p_prob.add_run(f"• CAD / ASCVD: {cad_detail if cad_detail else 'Diagnosed'}\n")
        if c_dm: p_prob.add_run(f"• Diabetes Mellitus: {dm_detail if dm_detail else 'Diagnosed'}\n")
        if c_htn: p_prob.add_run("• Hypertension\n")
        if other_comorb: p_prob.add_run(f"• Other Comorbidities: {other_comorb}\n")

        if frailty_selected or nyha_mets != "Not Specified" or func_notes:
            p_prob.add_run("\nFunctional Status & Capacity:\n").bold = True
            if frailty_selected: p_prob.add_run(f"• Mobility / Frailty: {', '.join(frailty_selected)}\n")
            if nyha_mets != "Not Specified": p_prob.add_run(f"• NYHA / METS Capacity: {nyha_mets}\n")
            if func_notes: p_prob.add_run(f"• Functional Notes: {func_notes}\n")

        add_rsec_heading("[ 3. CLINICAL PROGRESS, POCUS & CEILING OF CARE ]")
        p_prog = rdoc.add_paragraph()
        p_prog.add_run(f"Main Presentation: {presentation}\n")
        p_prog.add_run("Initial Acute Interventions:\n").bold = True
        p_prog.add_run(f"• Oxygen: {int_o2} {f'({int_o2_remarks})' if int_o2_remarks else ''}\n")
        p_prog.add_run(f"• Fluid Bolus: {int_fluid} {f'({int_fluid_remarks})' if int_fluid_remarks else ''}\n")
        p_prog.add_run(f"• Inotropes: {int_inotropes} {f'({int_inotropes_acute_remarks})' if int_inotropes_acute_remarks else ''}\n")
        p_prog.add_run(f"• Initial POCUS (By {ed_pocus_performer}): {ed_scan_findings if ed_scan_findings else 'N/A'}\n\n")

        p_prog.add_run("Ward Clinical Progress:\n").bold = True
        p_prog.add_run(f"• Highest Oxygen Modality: {max_o2_modality if max_o2_modality else 'Room Air'} (FiO2: {max_fio2 if max_fio2 else '21'}, Duration: {o2_duration if o2_duration else ''})\n")
        p_prog.add_run(f"• Oxygen Concentrator Needed: {o2_conc_dis if o2_conc_dis else 'No'} ({o2_conc_duration if o2_conc_duration else ''})\n")
        p_prog.add_run(f"• Ward Inotropes: {inotropes_str if inotropes_str else 'Nil in ward'}\n\n")
        if dp_lines:
            routine_terms = [
                "continue current management",
                "monitor vitals",
                "same plan",
                "for repeat bloods",
                "continue antibiotics"
            ]
            seen = set()
            filtered_dp = []
            for dpline in dp_lines:
                norm = dpline.lower().strip()
                is_first_review = "first review" in norm or "admission" in norm
                if not is_first_review and any(x in norm for x in routine_terms):
                    continue
                if norm in seen:
                    continue
                seen.add(norm)
                filtered_dp.append(dpline)
            
            if filtered_dp:
                p_prog.add_run("Key Clinical Events & Ward Progression:\n").bold = True
                for dpline in filtered_dp:
                    clean_l = dpline.lstrip("• ").strip()
                    p_prog.add_run(f"• {clean_l}\n")
                p_prog.add_run("\n")

        if inmed_list:
            p_prog.add_run("Inpatient Medications & Treatment Administered:\n").bold = True
            for imline in inmed_list:
                p_prog.add_run(f"{imline}\n")
            p_prog.add_run("\n")

        p_prog.add_run("Ward POCUS & Diagnostics:\n").bold = True
        p_prog.add_run(f"• Cardiac: {pocus_heart} | Lung: {pocus_lung}\n")
        p_prog.add_run(f"• PLR: {pocus_plr} | Vessels: {pocus_vessels} | Others: {pocus_others}\n")
        p_prog.add_run(f"• Clinical Interpretation: {pocus_interp}\n")
        p_prog.add_run(f"• Diagnostics: ECG: {ecg_findings} | CXR: {cxr_findings} | Other Imagings: {other_ix}\n")
        p_prog.add_run(dial_info)

        if proc_summary_lines:
            p_prog.add_run("Inpatient Procedures Performed:\n").bold = True
            for pline in proc_summary_lines:
                p_prog.add_run(f"{pline}\n")

        t_resus = rdoc.add_table(rows=1, cols=1)
        t_resus.style = 'Table Grid'
        rcell = t_resus.rows[0].cells[0]
        shd = parse_xml(r'<w:shd {} w:fill="FFF2CC"/>'.format(nsdecls('w')))
        rcell._tc.get_or_add_tcPr().append(shd)
        p_r = rcell.paragraphs[0]
        run_r_head = p_r.add_run("RESUSCITATION STATUS & CEILING OF CARE:\n")
        run_r_head.bold = True
        run_r_head.font.color.rgb = RGBColor(0x99, 0x00, 0x00)
        p_r.add_run(f"• Advanced Directive / Wish: {Advance_directive}\n")
        p_r.add_run(f"• Resuscitation Status: {', '.join(resus_code_selected) if resus_code_selected else 'Full Code'}\n")
        p_r.add_run(f"• Maximum Ceiling Interventions: {ceiling_str}\n")
        p_r.add_run(f"• Directives / Notes: {resus_notes if resus_notes else 'NIL'}")



        add_rsec_heading("[ 4. KEY DIAGNOSTIC & LABORATORY TRENDS ]")
        if has_abg:
            p_abg_hdr = rdoc.add_paragraph()
            p_abg_hdr.add_run("Serial Arterial Blood Gas (ABG) Flowsheet:").bold = True
            t_abg = rdoc.add_table(rows=len(abg_inputs)+1, cols=len(active_abg_indices)+1)
            t_abg.style = 'Table Grid'
            abg_headers = ["Parameter"] + [abg_times[i] for i in active_abg_indices]
            for idx, h in enumerate(abg_headers):
                t_abg.rows[0].cells[idx].text = h
                t_abg.rows[0].cells[idx].paragraphs[0].runs[0].bold = True
            
            for r_idx, (label, vals) in enumerate(abg_inputs.items(), start=1):
                t_abg.rows[r_idx].cells[0].text = label
                for c_idx, i in enumerate(active_abg_indices):
                    t_abg.rows[r_idx].cells[c_idx+1].text = vals[i] if i < len(vals) else ""
            
            rdoc.add_paragraph()

        p_lab_hdr = rdoc.add_paragraph()
        p_lab_hdr.add_run("Main Laboratory Flowsheet:").bold = True
        
        t_labs = rdoc.add_table(rows=num_rows, cols=6)
        t_labs.style = 'Table Grid'
        for idx, h in enumerate(headers):
            t_labs.rows[0].cells[idx].text = h
            t_labs.rows[0].cells[idx].paragraphs[0].runs[0].bold = True

        for r_idx, (p_n, p_u, v1, v2, v3, v4, v5) in enumerate(active_labs, start=1):
            lbl = f"{p_n} ({p_u})" if p_u != "Custom" else p_n
            t_labs.rows[r_idx].cells[0].text = lbl
            t_labs.rows[r_idx].cells[1].text = v1
            t_labs.rows[r_idx].cells[2].text = v2
            t_labs.rows[r_idx].cells[3].text = v3
            t_labs.rows[r_idx].cells[4].text = v4
            t_labs.rows[r_idx].cells[5].text = v5

        add_rsec_heading("[ 5. DISCHARGE MEDICATIONS & MEDICATION RECONCILIATION ]")
        p_meds = rdoc.add_paragraph()
        
        p_meds.add_run("Master Pre-Admission / Home Medication Reconciliation List:\n").bold = True
        if home_meds_list:
            for hline in home_meds_list:
                p_meds.add_run(f"{hline}\n")
        else:
            p_meds.add_run("• Nil pre-admission home medications recorded.\n")

        p_meds.add_run("\nGroup A: Active / Continued / Restarted Pre-Admission (Home) Medications:\n").bold = True
        if continued_home_meds:
            for name, stat, reason in continued_home_meds:
                r_str = f" (Reason/Notes: {reason})" if reason else ""
                p_meds.add_run(f"• {name} — [{stat}]{r_str}\n")
        else:
            p_meds.add_run("• Nil pre-admission home medications continued or restarted.\n")

        p_meds.add_run("\nGroup B: Newly Initiated Discharge Medications:\n").bold = True
        m_count = 1
        if m_panto: p_meds.add_run(f"{m_count}. Pantoprazole: {val_panto}\n"); m_count += 1
        if m_caco3: p_meds.add_run(f"{m_count}. Calcium Carbonate: {val_caco3}\n"); m_count += 1
        if m_rocal: p_meds.add_run(f"{m_count}. Rocaltrol: {val_rocal}\n"); m_count += 1
        if m_sglt2: p_meds.add_run(f"{m_count}. SGLT2i: {val_sglt2}\n"); m_count += 1
        if m_spiro: p_meds.add_run(f"{m_count}. Spironolactone: {val_spiro}\n"); m_count += 1
        if m_fruse: p_meds.add_run(f"{m_count}. Frusemide: {val_fruse}\n"); m_count += 1
        if m_amlo: p_meds.add_run(f"{m_count}. Amlodipine: {val_amlo}\n"); m_count += 1
        if m_glyprin: p_meds.add_run(f"{m_count}. Glyprin / Aspirin: {val_glyprin}\n"); m_count += 1
        if m_atorva: p_meds.add_run(f"{m_count}. Atorvastatin: {val_atorva}\n"); m_count += 1
        if m_biso: p_meds.add_run(f"{m_count}. Bisoprolol: {val_biso}\n"); m_count += 1
        if m_perin: p_meds.add_run(f"{m_count}. Perindopril: {val_perin}\n"); m_count += 1
        if m_arni: p_meds.add_run(f"{m_count}. ARNI: {val_arni}\n"); m_count += 1
        if m_metformin: p_meds.add_run(f"{m_count}. Metformin: {val_metformin}\n"); m_count += 1
        if m_gliclazide: p_meds.add_run(f"{m_count}. Gliclazide: {val_gliclazide}\n"); m_count += 1
        if m_insulin: p_meds.add_run(f"{m_count}. Insulin: {val_insulin}\n"); m_count += 1
        if m_prazosin: p_meds.add_run(f"{m_count}. Prazosin: {val_prazosin}\n"); m_count += 1
        if m_zincofer: p_meds.add_run(f"{m_count}. Zincofer: {val_zincofer}\n"); m_count += 1
        if m_vit: p_meds.add_run(f"{m_count}. Vitamins: {val_vit}\n"); m_count += 1
        if m_morphine: p_meds.add_run(f"{m_count}. Syp Morphine: {val_morphine}\n"); m_count += 1
        if m_pcm: p_meds.add_run(f"{m_count}. Paracetamol: {val_pcm}\n"); m_count += 1
        if med_custom: p_meds.add_run(f"• Additional Discharge Meds: {med_custom}\n")

        if chk_p_reg and pred_regimen_summary:
            p_meds.add_run(f"\n{pred_regimen_summary}\n").bold = True
        if chk_d_reg and dexa_regimen_summary:
            p_meds.add_run(f"\n{dexa_regimen_summary}\n").bold = True
        if chk_ste_custom and ste_custom:
            p_meds.add_run(f"\n• Other Steroid Regime: {ste_custom}\n").bold = True

        p_meds.add_run("\nPre-Admission Medications Withheld / Discontinued:\n").bold = True
        if withheld_home_meds:
            for name, stat, reason in withheld_home_meds:
                r_str = f" (Reason: {reason})" if reason else ""
                p_meds.add_run(f"• {name} — [{stat}]{r_str}\n")
        else:
            p_meds.add_run("• Nil pre-admission home medications withheld or discontinued.\n")

        add_rsec_heading("[ 6. FOLLOW-UP PLAN & REFER BACK CRITERIA ]")
        p_plan = rdoc.add_paragraph()
        p_plan.add_run(f"• TCA AIM Rapid Review Clinic Plan: {aim_clinic_plan}\n")
        p_plan.add_run(f"• TCA Other Specialist Clinic Appointments: {other_clinic_plan}\n")
        p_plan.add_run(f"• Refer Back / Emergency Return Criteria: {red_flags}\n\n")
        p_plan.add_run(f"Medical Officer: {mo_name1} {f'(VMO: {vmo_name})' if vmo_name else ''} {f'(Incharge: {mo_name2})' if mo_name2 else ''}    Signature: _______________ Date: ________")

        target = io.BytesIO()
        rdoc.save(target)
        return target.getvalue()

    def generate_referral_pdf():
        globals().update(_get_export_context(st.session_state))
        if not globals().get("HAS_REPORTLAB", False):
            return None
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4, leftMargin=30, rightMargin=30, topMargin=30, bottomMargin=30)
        styles = getSampleStyleSheet()

        rtitle_style = ParagraphStyle('RTitle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=12, textColor=colors.HexColor('#1B365D'), alignment=1, spaceAfter=6)
        rh_style = ParagraphStyle('RHead', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=9.5, textColor=colors.HexColor('#1B365D'), spaceBefore=6, spaceAfter=3)
        body_style = ParagraphStyle('RBody', parent=styles['Normal'], fontName='Helvetica', fontSize=8, leading=10.5, spaceAfter=2)
        table_text = ParagraphStyle('RTableText', parent=styles['Normal'], fontName='Helvetica', fontSize=7.5, leading=9.5)
        table_hdr = ParagraphStyle('RTableHdr', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=7.5, leading=9.5, textColor=colors.white)

        rstory = []
        
        # Embed Hospital Logo if uploaded
        if logo_file is not None:
            try:
                logo_file.seek(0)
                # Logo handled if needed
            except Exception:
                pass

        rstory.append(Paragraph("CLINICAL CONSULTATION / REFERRAL LETTER", rtitle_style))
        rstory.append(Spacer(1, 4))

        rstory.append(Paragraph("[ RECIPIENT & REFERRAL HEADER ]", rh_style))
        r_recip_rows = [
            [Paragraph(f"<b>Target Facility / Clinic:</b> {ref_target_facility}", table_text), Paragraph(f"<b>Receiving Specialist:</b> {ref_target_dept}", table_text)],
            [Paragraph(f"<b>Urgency Level:</b> {ref_urgency}", table_text), Paragraph(f"<b>Date of Referral:</b> {dis_date}", table_text)]
        ]
        t_recip = Table(r_recip_rows, colWidths=[265, 265])
        t_recip.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#F8F9FA')),
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
            ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
            ('LEFTPADDING', (0,0), (-1,-1), 5),
            ('RIGHTPADDING', (0,0), (-1,-1), 5),
        ]))
        rstory.append(t_recip)
        rstory.append(Paragraph(f"<b>Primary Reason for Referral & Clinical Question:</b><br/>{ref_reason}", body_style))
        rstory.append(Spacer(1, 4))

        rstory.append(Paragraph("[ 1. PATIENT DEMOGRAPHICS & WARD METADATA ]", rh_style))
        demo_rows = [
            [Paragraph(f"<b>Patient Name:</b> {patient_name}", table_text), Paragraph(f"<b>RN / MRN:</b> {rn_mrn}", table_text)],
            [Paragraph(f"<b>IC / Passport:</b> {ic_passport}", table_text), Paragraph(f"<b>Age / Sex:</b> {age_sex}", table_text)],
            [Paragraph(f"<b>Admission Date:</b> {adm_date}", table_text), Paragraph(f"<b>Discharge Date:</b> {dis_date}", table_text)],
            [Paragraph(f"<b>Referral Source:</b> {referral_place} {f'({referral_other})' if referral_other else ''}", table_text), Paragraph(f"<b>Ward / Bed:</b> {ward_bed}", table_text)],
            [Paragraph(f"<b>Attending Dr:</b> {attending_dr}", table_text), Paragraph(f"<b>Subspecialty Team:</b> {subspec_team}", table_text)]
        ]
        rt_demo = Table(demo_rows, colWidths=[265, 265])
        rt_demo.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#F8F9FA')),
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
            ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
            ('LEFTPADDING', (0,0), (-1,-1), 5),
            ('RIGHTPADDING', (0,0), (-1,-1), 5),
        ]))
        rstory.append(rt_demo)
        rstory.append(Paragraph(f"<i>Contact No: {contact_num} | Caretaker: {caretaker}<br/>Address: {address}</i>", body_style))
        rstory.append(Spacer(1, 4))

        rstory.append(Paragraph("[ 2. PROBLEM LIST & CLINICAL DIAGNOSES ]", rh_style))
        rprob_text = "<b>Primary / Acute Discharge Diagnoses:</b><br/>"
        p_items = []
        if p_ccf: p_items.append("• Decompensated Heart Failure")
        if p_apo: p_items.append("• Acute Pulmonary Edema")
        if p_copd: p_items.append("• Acute Exacerbation of COPD / Asthma")
        if p_bronch: p_items.append(f"• Bronchiectasis ({bronch_type}): {bronch_detail}")
        if p_ild: p_items.append(f"• Interstitial Lung Disease ({ild_type}): {ild_detail}")
        if p_sepsis: p_items.append(f"• Severe Sepsis secondary to: {sepsis_source}")
        if p_poisoning: p_items.append(f"• Poisoning: {poisoning_detail}")
        if p_pneu: p_items.append(f"• Severe Pneumonia ({pneu_type}): {pneu_detail}")
        if p_snake: p_items.append(f"• Snake Bite with Envenomation: {snake_detail}")
        if p_acs: p_items.append(f"• ACS ({acs_type}) - TIMI: {acs_timi}")
        if s_acs: p_items.append("• Secondary Acute Coronary Syndrome")
        if p_pe: p_items.append(f"• Pulmonary Embolism ({pe_category}){f' [Resp Mod: {pe_resp_mod}]' if pe_resp_mod != 'None / Not Applicable' else ''}")
        if p_stroke_pri: p_items.append(f"• Acute Stroke ({stroke_type}): {stroke_subtype}{f' (NIHSS: {nihss_score})' if nihss_score else ''}")
        if p_withdrawal: p_items.append(f"• Drug Withdrawal ({withdrawal_type})")
        if p_seizure: p_items.append(f"• Seizures ({seizure_type}){f': {seizure_detail}' if seizure_detail else ''}")
        if other_primary: p_items.append(f"• Others: {other_primary}")
        if not p_items: p_items.append("• Nil acute primary diagnoses selected.")
        rprob_text += "<br/>".join(p_items)

        rprob_text += "<br/><br/><b>Secondary Problems & Comorbidities:</b><br/>"
        s_items = []
        if s_aki: s_items.append(f"• AKI due to: {aki_cause if aki_cause else 'Diagnosed'}")
        if s_ards: s_items.append(f"• ARDS ({ards_severity if ards_severity else 'Diagnosed'})")
        if s_rv_dys: s_items.append("• Right Ventricular Dysfunction / Failure")
        if s_arrhythmia: s_items.append(f"• Cardiac Arrhythmia: {arrhythmia_detail if arrhythmia_detail else 'Diagnosed'}")
        if s_stroke: s_items.append(f"• Stroke (Secondary){f': {s_stroke_detail}' if s_stroke_detail else ''}")
        if s_pe_sec: s_items.append(f"• Pulmonary Embolism (Secondary){f': {s_pe_detail}' if s_pe_detail else ''}")
        if c_hf:
            hf_str = f"• Heart Failure ({hf_stage})"
            if hf_subtype: hf_str += f" [{hf_subtype}]"
            if hf_detail: hf_str += f": {hf_detail}"
            s_items.append(hf_str)
        if c_ckd_early: s_items.append(f"• CKD: {ckd_stage_sel}{f' ({ckd_baseline})' if ckd_baseline else ''}")
        if c_esrf: s_items.append(f"• Advanced CKD / ESRF: {esrf_cat}{f' ({esrf_detail})' if esrf_detail else ''}")
        if c_cad: s_items.append(f"• CAD / ASCVD: {cad_detail if cad_detail else 'Diagnosed'}")
        if c_dm: s_items.append(f"• Diabetes Mellitus: {dm_detail if dm_detail else 'Diagnosed'}")
        if c_htn: s_items.append("• Hypertension")
        if other_comorb: s_items.append(f"• Other Comorbidities: {other_comorb}")
        if not s_items: s_items.append("• Nil secondary comorbidities selected.")
        rprob_text += "<br/>".join(s_items)

        if frailty_selected or nyha_mets != "Not Specified" or func_notes:
            rprob_text += "<br/><br/><b>Functional Status & Capacity:</b><br/>"
            if frailty_selected: rprob_text += f"• Mobility / Frailty: {', '.join(frailty_selected)}<br/>"
            if nyha_mets != "Not Specified": rprob_text += f"• NYHA / METS Capacity: {nyha_mets}<br/>"
            if func_notes: rprob_text += f"• Functional Notes: {func_notes}<br/>"

        rstory.append(Paragraph(rprob_text, body_style))
        rstory.append(Spacer(1, 4))

        rstory.append(Paragraph("[ 3. CLINICAL PROGRESS, POCUS & CEILING OF CARE ]", rh_style))
        rprog_text = (
            f"<b>Main Presentation:</b> {presentation}<br/>"
            f"<b>Initial Acute Interventions:</b> O2: {int_o2} {f'({int_o2_remarks})' if int_o2_remarks else ''} | Fluid: {int_fluid} {f'({int_fluid_remarks})' if int_fluid_remarks else ''} | Inotropes: {int_inotropes} {f'({int_inotropes_acute_remarks})' if int_inotropes_acute_remarks else ''}<br/>"
            f"<b>Initial POCUS (By {ed_pocus_performer}):</b> {ed_scan_findings if ed_scan_findings else 'N/A'}<br/>"
            f"<b>Ward Progress:</b> Highest O2: {max_o2_modality} (FiO2: {max_fio2}, Duration: {o2_duration}). Concentrator Needed: {o2_conc_dis} ({o2_conc_duration}). Ward Inotropes: {inotropes_str}."
        )
        if dp_lines:
            rdp_text = "<b>Daily Ward Round Progression & Management Plan:</b><br/>" + "<br/>".join(_filter_dp_lines(dp_lines))
            rstory.append(Paragraph(rdp_text, body_style))
        rstory.append(Paragraph(rprog_text, body_style))
        rstory.append(Spacer(1, 4))

        resus_box_text = (
            "<b><font color='#990000'>RESUSCITATION STATUS & CEILING OF CARE:</font></b><br/>"
            f"• Advanced Directive / Wish: {Advance_directive}<br/>"
            f"• Resuscitation Status: {', '.join(resus_code_selected) if resus_code_selected else 'Full Code'}<br/>"
            f"• Maximum Ceiling Interventions: {ceiling_str}<br/>"
            f"• Directives / Notes: {resus_notes if resus_notes else 'NIL'}"
        )
        rt_resus = Table([[Paragraph(resus_box_text, body_style)]], colWidths=[530])
        rt_resus.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#FFF2CC')),
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#D6B656')),
            ('TOPPADDING', (0,0), (-1,-1), 4),
            ('BOTTOMPADDING', (0,0), (-1,-1), 4),
            ('LEFTPADDING', (0,0), (-1,-1), 6),
            ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ]))
        rstory.append(rt_resus)
        rstory.append(Spacer(1, 4))



        rstory.append(Paragraph("[ 4. KEY DIAGNOSTIC & LABORATORY TRENDS ]", rh_style))
        if has_abg:
            rstory.append(Paragraph("<b>Serial Arterial Blood Gas (ABG) Flowsheet:</b>", body_style))
            col_w = max(30, int(430 / max(1, len(active_abg_indices))))
            abg_table_data = [[
                Paragraph("<b>Parameter</b>", table_hdr)
            ] + [Paragraph(f"<b>{abg_times[i]}</b>", table_hdr) for i in active_abg_indices]]
            
            for label, vals in abg_inputs.items():
                row_cells = [Paragraph(f"<b>{label}</b>", table_text)]
                for i in active_abg_indices:
                    v = vals[i] if i < len(vals) else ""
                    row_cells.append(Paragraph(v, table_text))
                abg_table_data.append(row_cells)
                
            rt_abg_pdf = Table(abg_table_data, colWidths=[100] + [col_w] * len(active_abg_indices))
            rt_abg_pdf.setStyle(TableStyle([
                ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1B365D')),
                ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
                ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('TOPPADDING', (0,0), (-1,-1), 3),
                ('BOTTOMPADDING', (0,0), (-1,-1), 3),
                ('LEFTPADDING', (0,0), (-1,-1), 4),
                ('RIGHTPADDING', (0,0), (-1,-1), 4),
            ]))
            rstory.append(rt_abg_pdf)
            rstory.append(Spacer(1, 4))

        rstory.append(Paragraph("<b>Main Laboratory Flowsheet:</b>", body_style))
        lab_table_data = [[
            Paragraph("<b>Parameter</b>", table_hdr),
            Paragraph(f"<b>Adm ({date_adm_str})</b>", table_hdr),
            Paragraph(f"<b>Day 1 ({date_mid1_str})</b>", table_hdr),
            Paragraph(f"<b>Day 2 ({date_mid2_str})</b>", table_hdr),
            Paragraph(f"<b>Day 3 ({date_mid3_str})</b>", table_hdr),
            Paragraph(f"<b>Discharge ({date_dis_str})</b>", table_hdr)
        ]]
        for p_name, (p_n, p_u, v1, v2, v3, v4, v5) in lab_inputs.items():
            if v1 or v2 or v3 or v4 or v5:
                p_lbl = f"<b>{p_n}</b> ({p_u})" if p_u != "Custom" else f"<b>{p_n}</b>"
                lab_table_data.append([
                    Paragraph(p_lbl, table_text),
                    Paragraph(v1, table_text),
                    Paragraph(v2, table_text),
                    Paragraph(v3, table_text),
                    Paragraph(v4, table_text),
                    Paragraph(v5, table_text)
                ])

        rt_labs = Table(lab_table_data, colWidths=[130, 80, 80, 80, 80, 80])
        rt_labs.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1B365D')),
            ('BOX', (0,0), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
            ('INNERGRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E5E5E5')),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
            ('LEFTPADDING', (0,0), (-1,-1), 4),
            ('RIGHTPADDING', (0,0), (-1,-1), 4),
        ]))
        rstory.append(rt_labs)
        rstory.append(Spacer(1, 4))

        rstory.append(Paragraph("[ 5. DISCHARGE MEDICATIONS & MEDICATION RECONCILIATION ]", rh_style))
        
        rm_pdf_text = "<b>Master Pre-Admission / Home Medication Reconciliation List:</b><br/>"
        if home_meds_list:
            for hline in home_meds_list:
                rm_pdf_text += f"{hline}<br/>"
        else:
            rm_pdf_text += "• Nil pre-admission home medications recorded.<br/>"

        rm_pdf_text += "<br/><b>Group A: Active / Continued / Restarted Pre-Admission (Home) Medications:</b><br/>"
        if continued_home_meds:
            for name, stat, reason in continued_home_meds:
                r_str = f" (Reason: {reason})" if reason else ""
                rm_pdf_text += f"• {name} — [{stat}]{r_str}<br/>"
        else:
            rm_pdf_text += "• Nil pre-admission home medications continued or restarted.<br/>"

        rm_pdf_text += "<br/><b>Group B: Newly Initiated Discharge Medications:</b><br/>"
        med_lines = []
        m_count = 1
        if m_panto: med_lines.append(f"{m_count}. Pantoprazole: {val_panto}"); m_count += 1
        if m_caco3: med_lines.append(f"{m_count}. Calcium Carbonate: {val_caco3}"); m_count += 1
        if m_rocal: med_lines.append(f"{m_count}. Rocaltrol: {val_rocal}"); m_count += 1
        if m_sglt2: med_lines.append(f"{m_count}. SGLT2i: {val_sglt2}"); m_count += 1
        if m_spiro: med_lines.append(f"{m_count}. Spironolactone: {val_spiro}"); m_count += 1
        if m_fruse: med_lines.append(f"{m_count}. Frusemide: {val_fruse}"); m_count += 1
        if m_amlo: med_lines.append(f"{m_count}. Amlodipine: {val_amlo}"); m_count += 1
        if m_glyprin: med_lines.append(f"{m_count}. Glyprin / Aspirin: {val_glyprin}"); m_count += 1
        if m_atorva: med_lines.append(f"{m_count}. Atorvastatin: {val_atorva}"); m_count += 1
        if m_biso: med_lines.append(f"{m_count}. Bisoprolol: {val_biso}"); m_count += 1
        if m_perin: med_lines.append(f"{m_count}. Perindopril: {val_perin}"); m_count += 1
        if m_arni: med_lines.append(f"{m_count}. ARNI: {val_arni}"); m_count += 1
        if m_metformin: med_lines.append(f"{m_count}. Metformin: {val_metformin}"); m_count += 1
        if m_gliclazide: med_lines.append(f"{m_count}. Gliclazide: {val_gliclazide}"); m_count += 1
        if m_insulin: med_lines.append(f"{m_count}. Insulin: {val_insulin}"); m_count += 1
        if m_prazosin: med_lines.append(f"{m_count}. Prazosin: {val_prazosin}"); m_count += 1
        if m_zincofer: med_lines.append(f"{m_count}. Zincofer: {val_zincofer}"); m_count += 1
        if m_vit: med_lines.append(f"{m_count}. Vitamins: {val_vit}"); m_count += 1
        if m_morphine: med_lines.append(f"{m_count}. Syp Morphine: {val_morphine}"); m_count += 1
        if m_pcm: med_lines.append(f"{m_count}. Paracetamol: {val_pcm}"); m_count += 1
        if med_custom: med_lines.append(f"Additional Meds: {med_custom}")

        rm_pdf_text += "<br/>".join(med_lines)
        if chk_p_reg and pred_regimen_summary:
            rm_pdf_text += f"<br/><br/><b>{pred_regimen_summary.replace(chr(10), '<br/>')}</b>"
        if chk_d_reg and dexa_regimen_summary:
            rm_pdf_text += f"<br/><br/><b>{dexa_regimen_summary.replace(chr(10), '<br/>')}</b>"
        if chk_ste_custom and ste_custom:
            rm_pdf_text += f"<br/><br/><b>• Other Steroid Regime: {ste_custom.replace(chr(10), '<br/>')}</b>"

        rm_pdf_text += "<br/><br/><b>Pre-Admission Medications Withheld / Discontinued:</b><br/>"
        if withheld_home_meds:
            for name, stat, reason in withheld_home_meds:
                r_str = f" (Reason: {reason})" if reason else ""
                rm_pdf_text += f"• {name} — [{stat}]{r_str}<br/>"
        else:
            rm_pdf_text += "• Nil pre-admission home medications withheld or discontinued.<br/>"

        rstory.append(Paragraph(rm_pdf_text, body_style))
        rstory.append(Spacer(1, 4))

        rstory.append(Paragraph("[ 6. FOLLOW-UP PLAN & REFER BACK CRITERIA ]", rh_style))
        rplan_text = (
            f"• <b>TCA AIM Rapid Review Clinic Plan:</b> {aim_clinic_plan}<br/>"
            f"• <b>TCA Other Specialist Clinic Appointments:</b> {other_clinic_plan}<br/>"
            f"• <b>Refer Back / Emergency Return Criteria:</b> {red_flags}<br/><br/>"
            f"<b>Medical Officer:</b> {mo_name1} {f'(VMO: {vmo_name})' if vmo_name else ''} {f'(Incharge: {mo_name2})' if mo_name2 else ''}&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<b>Signature:</b> _______________&nbsp;&nbsp;&nbsp;&nbsp;<b>Date:</b> ________"
        )
        rstory.append(Paragraph(rplan_text, body_style))

        doc.build(rstory)
        return buffer.getvalue()

    ref_docx_bytes = generate_referral_docx()
    ref_pdf_bytes = generate_referral_pdf()

    col_ref_d1, col_ref_d2 = st.columns(2)
    with col_ref_d1:
        st.download_button(
            label="✉️ Download Formatted Referral Letter (.docx)",
            data=ref_docx_bytes,
            file_name=f"Referral_Letter_{rn_mrn if rn_mrn else 'Draft'}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            **_w_kw(True)
        )
        st.caption("📱 **Mobile Tip**: **Press & Hold (Long Press)** and choose **'Download Linked File'** to keep the app screen open.")

    with col_ref_d2:
        if globals().get("HAS_REPORTLAB", False) and ref_pdf_bytes:
            st.download_button(
                label="✉️ Download Formatted Referral Letter (.pdf)",
                data=ref_pdf_bytes,
                file_name=f"Referral_Letter_{rn_mrn if rn_mrn else 'Draft'}.pdf",
                mime="application/pdf",
                **_w_kw(True)
            )
        else:
            st.info("💡 **PDF Export Note**: Word (.docx) export is ready! To enable PDF downloads, add `reportlab` to your `requirements.txt` file in GitHub.")
